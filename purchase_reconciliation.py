"""Read-only comparison of receipt valuations and existing supplier bills.

Receipt Local Value is not assumed to be the final tax-inclusive invoice total.
Matching this control never makes a stock purchase eligible for posting.
SPDX-License-Identifier: MIT
"""
from collections import Counter,defaultdict
from copy import deepcopy
from decimal import Decimal,InvalidOperation
import datetime as dt
import re


def _key(value):
    return re.sub(r'\s+',' ',str(value or '').strip()).casefold()


def _amount(value):
    try:amount=Decimal(str(value))
    except (InvalidOperation,TypeError):raise ValueError('Missing or invalid accounting amount.') from None
    if not amount.is_finite():raise ValueError('Non-finite accounting amount.')
    return amount


def _money(value):return format(value.quantize(Decimal('.01')),'.2f')


def compare_receipts(receipts,profile,snapshot,mappings=None):
    """Compare exact supplier references, dates and signed party ledger values."""
    receipts,profile,snapshot,mappings=deepcopy(receipts),profile or {},snapshot or {},mappings or {}
    if profile.get('company')!=snapshot.get('company'):raise ValueError('Receipt check and Tally company do not match.')
    period=receipts.get('period') or {}
    if not period.get('from') or not period.get('to'):raise ValueError('Receipt dates are required for the purchase check.')
    for day in (period['from'],period['to']):dt.date.fromisoformat(day)
    coverage=snapshot.get('date_from','9999')<=period['from'] and snapshot.get('date_to','')>=period['to']
    ledger_names=profile.get('ledgers',[])
    exact=defaultdict(list)
    for name in ledger_names:exact[_key(name)].append(name)
    aliases=mappings.get('supplier_aliases',{})
    vouchers=[];index=defaultdict(list);undated=defaultdict(list);missing_ref=Counter()
    for original in snapshot.get('vouchers',[]):
        if original.get('kind')!='Purchase':raise ValueError('The purchase snapshot contains another voucher type.')
        if original.get('cancelled') or original.get('optional'):continue
        voucher=dict(original)
        dt.date.fromisoformat(voucher.get('date',''))
        if not period['from']<=voucher['date']<=period['to']:continue
        voucher['_index']=len(vouchers);vouchers.append(voucher)
        party,reference=_key(voucher.get('party')),_key(voucher.get('reference'))
        if not reference:missing_ref[party,voucher['date']]+=1;continue
        index[party,reference,voucher['date']].append(voucher)
        undated[party,reference].append(voucher)
    source_keys=Counter((_key(bill.get('supplier_code') or bill.get('supplier_name')),_key(bill.get('bill_number')),bill.get('bill_date')) for bill in receipts.get('bills',[]))
    rows=[];used=set()
    for bill in receipts.get('bills',[]):
        source_name=bill.get('supplier_name','')
        chosen=aliases.get(source_name,'')
        candidates=[chosen] if chosen in ledger_names else exact.get(_key(source_name),[])
        party=candidates[0] if len(candidates)==1 else ''
        row={'bill_number':bill.get('bill_number',''),'bill_date':bill.get('bill_date',''),
             'supplier_name':source_name,'party':party,'receipt_number':bill.get('receipt_number',''),
             'local_value':bill.get('local_value_total'),'tally_gross':None,'difference':None,
             'status':'Cannot compare','reasons':[], 'source_rows':bill.get('source_rows',[])}
        reasons=row['reasons']
        source_key=(_key(bill.get('supplier_code') or source_name),_key(row['bill_number']),row['bill_date'])
        if not receipts.get('valid') or not bill.get('valid'):
            reasons.extend(receipts.get('errors',[])+bill.get('errors',[]));reasons.append('Receipt controls must be valid before comparison.')
        elif source_keys[source_key]!=1:row['status']='Repeated source invoice';reasons.append('The supplier invoice appears in multiple receipt blocks; its total has not been added or guessed.')
        elif not coverage:reasons.append('Tally snapshot does not cover all receipt dates.')
        elif not party:reasons.append('Choose the exact existing supplier ledger in Ledger settings.')
        elif not row['bill_number'] or not row['bill_date']:reasons.append('Supplier invoice number and date are required.')
        elif not period['from']<=row['bill_date']<=period['to']:reasons.append('Supplier invoice date is outside the Tally snapshot period. Expand the check period before entry.')
        else:
            linked=index.get((_key(party),_key(row['bill_number']),row['bill_date']),[])
            if len(linked)>1:row['status']='Duplicate in Tally';reasons.append('Multiple Purchase vouchers have the same supplier, invoice reference and date.')
            elif not linked:
                if undated.get((_key(party),_key(row['bill_number']))):row['status']='Date differs';reasons.append('The same supplier reference exists on another date in this period.')
                elif missing_ref[(_key(party),row['bill_date'])]:reasons.append('An existing supplier purchase has no invoice reference on this date. Absence cannot be proved.')
                else:row['status']='No matching bill in period';reasons.append('No exact supplier invoice reference and date in the selected Tally period. Verify the final supplier bill before entry.')
            else:
                voucher=linked[0];used.add(voucher['_index'])
                try:
                    entries=voucher.get('entries',[])
                    balance=sum((_amount(entry.get('amount')) for entry in entries),Decimal('0'))
                    amounts=[_amount(entry.get('amount')) for entry in entries if entry.get('ledger')==party]
                    gross=sum(amounts,Decimal('0'))
                    if not amounts or gross<=0 or abs(balance)>Decimal('.01'):raise ValueError('Existing Tally purchase has missing/invalid supplier credit or unbalanced accounting lines.')
                    difference=gross-_amount(row['local_value'])
                    row.update(tally_gross=_money(gross),difference=_money(difference))
                    row['status']='Local value agrees' if abs(difference)<=Decimal('.01') else 'Value differs'
                    reasons.append('This compares receipt item value with Tally supplier credit. It does not certify the final invoice gross or GST treatment.')
                except ValueError as error:reasons.append(str(error))
        rows.append(row)
    return {'period':period,'company':profile.get('company'),'rows':rows,
            'summary':{'receipt_bills':len(rows),'status_counts':dict(Counter(row['status'] for row in rows)),
                       'linked':len(used),'tally_only':len(vouchers)-len(used)},
            'notes':['Receipt Local Value and final supplier invoice total can have different tax, charge or rounding treatment.',
                     'No new stock purchase, expense, journal or Tally alteration is prepared by this comparison.']}
