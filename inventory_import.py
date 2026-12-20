"""Prepare reviewed accounting values from IDS receipts and consumption.

Items stay in IDS. This module generates no item masters, stock quantities or
department allocations. All inventory/expense mappings must be existing ledgers.
SPDX-License-Identifier: MIT
"""
from collections import defaultdict
from copy import deepcopy
from datetime import date
from decimal import Decimal, InvalidOperation
import json
import re

from bulk_core import BatchItem,_duplicates
from core import validate_draft
from issue_cost_policy import company_policy

ZERO=Decimal('0')


def item_group_code(value):
    match=re.match(r'^\s*([0-9]{3})(?:[0-9]|\s*-|\s*$)',str(value or ''))
    return match[1] if match else ''


def _amount(value):
    try:number=Decimal(str(value))
    except (InvalidOperation,TypeError):raise ValueError('Missing or invalid source value.') from None
    if not number.is_finite() or number<0 or number!=number.quantize(Decimal('.01')):
        raise ValueError('Source value must be a non-negative amount with at most two decimals.')
    return number


def _money(value):return format(value.quantize(Decimal('.01')),'.2f')


def _known(value,profile,label):
    if not isinstance(value,str) or value not in profile.get('ledgers',[]):
        raise ValueError('Choose an existing Tally '+label+' ledger.')
    return value


def _supplier(bill,profile,mappings):
    name=str(bill.get('supplier_name') or '').strip()
    explicit=mappings.get('supplier_aliases',{}).get(name,'')
    if explicit:return _known(explicit,profile,'supplier')
    normalized=lambda value:re.sub(r'\s+',' ',str(value)).strip().casefold()
    candidates=[ledger for ledger in profile.get('ledgers',[]) if normalized(ledger)==normalized(name)] if name else []
    if len(candidates)!=1:raise ValueError('Match supplier '+name+' to its exact existing Tally ledger.')
    return candidates[0]


def _finish(item,profile,errors):
    if not errors:errors.extend(validate_draft(item.draft,profile))
    if errors:
        item.draft['entries']=[]
        item.status='Needs correction';item.message='\n'.join(dict.fromkeys(errors))
    else:item.status='Ready';item.message='Prepared for review. Accounting values only; no stock quantities or department entries.'
    item.parsed.update(deepcopy(item.draft))
    item.parsed.update(entries_complete=not errors,entries_review_required=bool(errors),inventory_required=bool(errors),warnings=errors)
    item.text=json.dumps({'source':item.parsed.get('source'), 'draft':item.draft,'notes':item.message},ensure_ascii=False,indent=2,default=str)
    return item


def prepare_receipt_purchases(receipts,profile,mappings=None):
    """One purchase per final supplier invoice, debiting mapped inventory values."""
    mappings=mappings or {};items=[]
    for bill in receipts.get('bills',[]):
        draft={'kind':'Purchase','date':bill.get('bill_date',''),'reference_date':bill.get('bill_date',''),
               'reference':bill.get('bill_number',''),'voucher_number':'','party':'','total':bill.get('local_value_total',''),
               'persisted_view':'Invoice Voucher View','narration':'IDS store purchase; receipt '+str(bill.get('receipt_number','')),'entries':[]}
        item=BatchItem(str(receipts.get('source','')),'Purchase',draft,parsed={'source':deepcopy(bill)})
        errors=[]
        try:
            if not receipts.get('valid') or not bill.get('valid'):raise ValueError('Receipt and report control totals must be valid. '+'; '.join(bill.get('errors',[])+receipts.get('errors',[])))
            if bill.get('charge_notes'):raise ValueError('This receipt has a printed charge note. Review the supplier invoice in Purchases & consumption before entering it.')
            if mappings.get('receipt_final_total_confirmed') is not True:raise ValueError('Confirm that the Receipt Register GRR total is the final supplier bill amount.')
            if not re.fullmatch(r'Direct(?:\s*\([^)]*\))?',str(bill.get('receipt_type','')).strip(),re.I):raise ValueError('Only the supported Direct purchase receipt type can prepare a new bill; check returns or other receipt types separately.')
            total=_amount(bill.get('local_value_total'))
            if total<=0 or _amount(bill.get('declared_total'))!=total:raise ValueError('Final supplier bill total must be positive and agree with the receipt control.')
            party=_supplier(bill,profile,mappings);draft['party']=party
            allocations=defaultdict(lambda:ZERO);source_total=ZERO
            for line in bill.get('items',[]):
                code=item_group_code(line.get('item_code'))
                if not code:raise ValueError('An item has no supported group code.')
                ledger=_known(mappings.get('inventory_groups',{}).get(code,''),profile,'inventory for item group '+code)
                if ledger==party:raise ValueError('The supplier and inventory ledger must be different.')
                value=_amount(line.get('value'));allocations[ledger]+=value;source_total+=value
            if not allocations or source_total!=total:raise ValueError('Item values do not agree with the final supplier bill total.')
            draft['entries']=[{'ledger':ledger,'debit':_money(value),'credit':'','is_party':False} for ledger,value in sorted(allocations.items()) if value]
            draft['entries'].append({'ledger':party,'debit':'','credit':_money(total),'is_party':True})
            draft.update(party_gstin=profile.get('party_gstins',{}).get(party,''),place_of_supply=profile.get('party_states',{}).get(party,''),gst_registration_type=profile.get('party_registration_types',{}).get(party,''))
        except (ValueError,TypeError) as error:errors.append(str(error))
        items.append(_finish(item,profile,errors))
    _duplicates(items,profile)
    return items


def prepare_consumption(consumption,profile,mappings=None,posting_date=''):
    """Prepare one month-to-cutoff expense Dr / inventory Cr journal for review."""
    mappings=mappings or {};month=str(consumption.get('month') or '')
    draft={'kind':'Journal','date':posting_date,'reference':'IDS-CONS-'+month,'party':'',
           'consumption_month':month,'period_from':month+'-01','period_to':posting_date,'total':consumption.get('total',''),
           'persisted_view':'Accounting Voucher View','narration':'IDS consumption '+month+' through '+str(posting_date)+'; item groups to expense; inventory values only','entries':[]}
    item=BatchItem(str(consumption.get('source') or consumption.get('path') or ''),'Journal',draft,parsed={'source':deepcopy(consumption)})
    errors=[]
    try:
        if not consumption.get('valid'):raise ValueError('Consumption item, group and grand controls must be valid. '+'; '.join(consumption.get('errors',[])))
        if not re.fullmatch(r'[0-9]{4}-(?:0[1-9]|1[0-2])',month):raise ValueError('A single consumption month is required.')
        try:cutoff=date.fromisoformat(posting_date)
        except (ValueError,TypeError):raise ValueError('Enter the confirmed last date included in this consumption report as YYYY-MM-DD.') from None
        if cutoff.strftime('%Y-%m')!=month:raise ValueError('The confirmed cutoff must be within the report month.')
        configured = mappings.get('purchase_issue_policy', {})
        guid = profile.get('posting_history_scope', {}).get('company_guid')
        policy = company_policy(mappings, guid or configured.get('company_guid'))
        split_groups = set()
        if policy and posting_date >= policy['posting_from']:
            for groups in policy['departments'].values():
                for code, rule in groups.items():
                    if rule['ledger'] != mappings.get('consumption_expenses', {}).get(code):
                        split_groups.add(code)
        debits=defaultdict(lambda:ZERO);credits=defaultdict(lambda:ZERO);source_total=ZERO
        for line in consumption.get('rows',[]):
            code=item_group_code(line.get('group')) or item_group_code(line.get('item_code'))
            if not code or code!=item_group_code(line.get('item_code')):raise ValueError('Item group and item code disagree in consumption.')
            if code in split_groups and _amount(line.get('value')):
                raise ValueError('The expense for group '+code+' depends on the department. Open Purchases & consumption and attach the dated Issue Register.')
            inventory=_known(mappings.get('inventory_groups',{}).get(code,''),profile,'inventory for item group '+code)
            expense=_known(mappings.get('consumption_expenses',{}).get(code,''),profile,'expense for item group '+code)
            if expense==inventory:raise ValueError('Expense and inventory ledger must be different for group '+code+'.')
            value=_amount(line.get('value'));debits[expense]+=value;credits[inventory]+=value;source_total+=value
        if not debits or source_total<=0 or source_total!=_amount(consumption.get('total')):raise ValueError('Consumption values do not equal the positive report total.')
        overlap=set(debits)&set(credits)
        if overlap:raise ValueError('An expense ledger is also being used as inventory: '+', '.join(sorted(overlap)))
        draft['entries']=[{'ledger':ledger,'debit':_money(value),'credit':'','is_party':False} for ledger,value in sorted(debits.items()) if value]
        draft['entries'] += [{'ledger':ledger,'debit':'','credit':_money(value),'is_party':False} for ledger,value in sorted(credits.items()) if value]
    except (ValueError,TypeError) as error:errors.append(str(error))
    return _finish(item,profile,errors)
