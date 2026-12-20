"""Separate a proven advance application from its complete Sales invoice.

This module prepares local drafts only. Original advances remain Receipts;
checkout application becomes a Journal against the full Sales bill.
SPDX-License-Identifier: MIT
"""
from copy import deepcopy
from decimal import Decimal
import json

from bulk_core import BatchItem
from core import _decimal, _money, validate_draft

PURPOSE='Room advance adjustment'
ZERO=Decimal('0')


def adjustment_reference(reference):
    return 'IDS-ADV-APPLY-'+reference.strip()


def _line(ledger,debit=ZERO,credit=ZERO,party=False):
    return {'ledger':ledger,'debit':_money(debit)if debit else'',
            'credit':_money(credit)if credit else'','is_party':party}


def _transform(original,profile,mappings):
    """Create the exact pair; the caller separately verifies source provenance."""
    if original.get('kind')!='Sales':raise ValueError('Advance applications must link to Sales.')
    if original.get('advance_sales_split')or original.get('advance_split_proof'):
        raise ValueError('This Sales already has a separate advance Journal.')
    rooms=set(mappings.get('room_advance_ledgers',[]))
    known=set(profile.get('ledgers',[]));entries=original.get('entries',[])
    applied=[]
    for entry in entries:
        if entry.get('ledger')not in rooms:continue
        debit,credit=_decimal(entry.get('debit','')),_decimal(entry.get('credit',''))
        if credit:raise ValueError('A credit room transfer must remain separate from an advance application.')
        if debit>0:
            if entry['ledger']not in known:raise ValueError('Confirm the existing room-advance ledger.')
            applied.append(entry)
    if not applied:return deepcopy(original),None
    if any(not e.get('is_party')for e in applied):
        raise ValueError('The source advance must be a checked settlement debit.')
    amount=sum((_decimal(e['debit'])for e in applied),ZERO)
    party_rows=[e for e in entries if e.get('is_party')and e.get('ledger')not in rooms]
    if len(party_rows)>1:raise ValueError('Confirm one customer for the separate advance Journal.')
    if party_rows:
        party=party_rows[0]['ledger']
        if original.get('party')!=party or _decimal(party_rows[0].get('credit','')):
            raise ValueError('The advance must apply against the Sales customer debit.')
    else:
        if original.get('party')not in rooms:raise ValueError('No unambiguous Sales customer is available.')
        party=mappings.get('sales_clearing_ledger','')
    if not party or party not in known or party in rooms:
        raise ValueError('Choose a separate existing Sales clearing/customer ledger.')
    if 'parties'in profile and party not in profile['parties']:
        raise ValueError('The advance Journal must credit a customer/clearing account.')
    if any(e.get('ledger')==party for e in entries if e not in party_rows):
        raise ValueError('Repeated Sales customer lines need review before splitting the advance.')
    total=_decimal(original.get('total',''))
    remainder=_decimal(party_rows[0].get('debit',''))if party_rows else ZERO
    if total<=0 or remainder+amount!=total:
        raise ValueError('The Sales customer amount and advance must equal the full bill exactly.')
    # Bill-wise advance references cannot be manufactured from an aggregate.
    if rooms.intersection(profile.get('billwise_ledgers',[])):
        raise ValueError('Original bill-wise advance references need review before applying this advance.')
    sale=deepcopy(original);sale['party']=party
    sale['entries']=[_line(party,total,party=True)]+[deepcopy(e)for e in entries if e not in applied and e not in party_rows]
    for key in('partial_collection','advance_applied_ledger','advance_applied_amount'):
        sale.pop(key,None)
    proof={'rule_version':1,'company':profile.get('company',''),
           'original_sales_draft':deepcopy(original),'room_advance_ledgers':sorted(rooms),
           'sales_clearing_ledger':mappings.get('sales_clearing_ledger','')}
    sale['advance_sales_split']=True;sale['advance_split_proof']=deepcopy(proof)
    sale['linked_advance_adjustment_reference']=adjustment_reference(sale['reference'])
    advance_debits={}
    for entry in applied:advance_debits[entry['ledger']]=advance_debits.get(entry['ledger'],ZERO)+_decimal(entry['debit'])
    journal={'kind':'Journal','journal_purpose':PURPOSE,'advance_adjustment':True,
             'date':sale['date'],'reference_date':sale['date'],
             'reference':adjustment_reference(sale['reference']),'party':party,
             'total':_money(amount),'persisted_view':'Accounting Voucher View',
             'narration':sale.get('narration','')+'\nAdvance applied against Sales '+sale['reference']+'. Original advance Receipt is unchanged.',
             'linked_sales_reference':sale['reference'],'linked_sales_date':sale['date'],
             'linked_sales_draft':deepcopy(sale),
             'adjustment_advance_ledgers':sorted(advance_debits),
             'advance_split_proof':deepcopy(proof),
             'entries':[_line(ledger,value)for ledger,value in sorted(advance_debits.items())]+
                       [dict(_line(party,credit=amount,party=True),bill_reference=sale['reference'],bill_type='Agst Ref')]}
    return sale,journal


def split_sales_draft(original,profile,mappings):
    """Return full Sales plus its Journal; preserve source revenue/GST exactly."""
    return _transform(original,profile,mappings)


def _checked_pair(draft,profile):
    proof=draft.get('advance_split_proof')
    if not isinstance(proof,dict)or proof.get('rule_version')!=1:
        raise ValueError('The advance split needs its complete checked source Sales.')
    if not proof.get('company')or proof['company']!=profile.get('company'):
        raise ValueError('The advance split belongs to another company.')
    original=proof.get('original_sales_draft')
    if not isinstance(original,dict)or original.get('advance_sales_split')or original.get('advance_split_proof'):
        raise ValueError('The original unsplit Sales draft must be preserved once.')
    source=original.get('xml_hotel_proof')
    if not isinstance(source,dict)or not source.get('gstr_sha256')or not source.get('xml_sha256'):
        raise ValueError('The advance split requires the original GSTR and IDS XML proof.')
    maps=source.get('mappings',{})
    if set(proof.get('room_advance_ledgers',[]))!=set(maps.get('room_advance_ledgers',[]))or proof.get('sales_clearing_ledger','')!=maps.get('sales_clearing_ledger',''):
        raise ValueError('The advance/customer mapping changed; prepare the bill again.')
    errors=validate_draft(original,profile)
    if errors:raise ValueError('Original Sales: '+'; '.join(errors))
    pair=_transform(original,profile,proof)
    if pair[1]is None:raise ValueError('No source-confirmed advance is available to apply.')
    return pair


def validate_split_sales(draft,profile):
    """Validate the source entry and the entire exact Sales transformation."""
    try:
        expected,_=_checked_pair(draft,profile)
        if draft!=expected:raise ValueError('Keep the checked full Sales and its separate advance Journal unchanged.')
        return []
    except (ValueError,KeyError,TypeError,ArithmeticError)as error:return [str(error)]


def validate_advance_adjustment(draft,profile):
    """The Journal only debits proven advances and credits its linked customer."""
    try:
        _,expected=_checked_pair(draft,profile)
        sale=draft.get('linked_sales_draft',{})
        if sale.get('tally_tax_proof'):
            errors=validate_draft(sale,profile)
            if errors:raise ValueError('; '.join(errors))
            if sale['tally_tax_proof']['original']!=expected['linked_sales_draft']:
                raise ValueError('Tally tax must retain the exact linked source Sales.')
            expected['linked_sales_draft']=deepcopy(sale)
        if draft!=expected:raise ValueError('Keep the source-confirmed advance Journal and linked Sales unchanged.')
        return []
    except (ValueError,KeyError,TypeError,ArithmeticError)as error:return [str(error)]


def split_advance_adjustments(items,profile,mappings):
    """Split new ready hotel Sales only; preserve unrelated and saved rows."""
    result=[];updated={};blocked={}
    for original in items:
        if original.kind!='Sales'or original.status!='Ready'or original.draft.get('advance_sales_split'):
            result.append(original);continue
        if not any(e.get('ledger')in mappings.get('room_advance_ledgers',[])and _decimal(e.get('debit',''))>0 for e in original.draft.get('entries',[])):
            result.append(original);continue
        item=deepcopy(original)
        try:
            sale,journal=split_sales_draft(item.draft,profile,mappings)
            errors=validate_split_sales(sale,profile)+validate_advance_adjustment(journal,profile)
            if errors:raise ValueError('\n'.join(dict.fromkeys(errors)))
            item.draft=sale;item.reviewed=False;item._review_signature=''
            item.parsed.update(deepcopy(sale));item.parsed['entries_complete']=True
            item.message+='\nFull Sales debits the customer. A separate Journal applies the existing room advance.'
            item.text=json.dumps({'source':item.parsed.get('source',{}),'draft':sale},ensure_ascii=False,indent=2)
            result.append(item);updated[(sale['reference'],sale['date'])]=sale
            child=BatchItem(item.path,'Journal',journal,status='Ready',
                            message='Apply the original room advance against the full Sales bill. This Journal does not receive new money.',
                            parsed={'source':deepcopy(item.parsed.get('source',{})),'entries_complete':True,'excel_import':True},
                            text=json.dumps({'draft':journal},ensure_ascii=False,indent=2))
            result.append(child)
        except (ValueError,KeyError,TypeError,ArithmeticError)as error:
            item.status='Needs correction';item.reviewed=False;item._review_signature=''
            item.message='Advance adjustment held: '+str(error);item.parsed['entries_review_required']=True
            blocked[(item.draft.get('reference'),item.draft.get('date'))]=item.message
            result.append(item)
    # Existing cash/card/UPI collection amounts do not change when the Sale is
    # grossed up. They must point at the new full Sales rather than the old one.
    for index,original in enumerate(result):
        if original.kind!='Receipt':continue
        key=(original.draft.get('linked_sales_reference'),original.draft.get('linked_sales_date'))
        if key in blocked:
            item=deepcopy(original);item.status='Needs correction';item.message=blocked[key]
            item.reviewed=False;item._review_signature='';result[index]=item;continue
        if key not in updated:continue
        item=deepcopy(original);item.draft['linked_sales_draft']=deepcopy(updated[key])
        item.draft['partial_collection']=True
        item.draft['linked_advance_adjustment_reference']=updated[key]['linked_advance_adjustment_reference']
        item.reviewed=False;item._review_signature=''
        item.parsed.update(deepcopy(item.draft))
        item.text=json.dumps({'source':item.parsed.get('source',{}),'draft':item.draft},ensure_ascii=False,indent=2)
        result[index]=item
    return result


def recover_advance_adjustments(items,comparison,profile,mappings,native_xml_path,sales_snapshot,journal_snapshot,revenue_info=None,tax_masters=None):
    """Prepare a missing Journal only after the exact full Sales is saved."""
    from hotel_sales import _prepare_saved_hotel_recovery,_recovery_with_source_debit
    from sales_receipts import accounting_amounts
    result=list(items);rooms=set(mappings.get('room_advance_ledgers',[]))
    existing={v.get(k)for v in journal_snapshot.get('vouchers',[])if not v.get('cancelled')and not v.get('optional')for k in('reference','voucher_number')}
    queued={i.draft.get('reference')for i in items if i.kind=='Journal'}
    comparison_by={}
    for row in comparison.get('rows',[]):comparison_by.setdefault((row.get('invoice'),row.get('date')),[]).append(row)
    candidates=[];saved_by={}
    for original in items:
        source=original.parsed.get('source',{})
        if original.kind!='Sales'or source.get('module','').upper()!='FOM'or source.get('submodule',source.get('outlet','')).upper()!='BIL':continue
        ref=original.draft.get('reference');day=original.draft.get('date');jref=adjustment_reference(ref or'')
        if jref in existing|queued:continue
        saved=[v for v in sales_snapshot.get('vouchers',[])if not v.get('cancelled')and not v.get('optional')and ref in{v.get('reference'),v.get('voucher_number')}]
        if len(saved)!=1 or saved[0].get('date')!=day:continue
        if tax_masters is not None and(saved[0].get('gst_included')is not True or saved[0].get('gst_uncertain')is not False or saved[0].get('gst_excluded')is not False):continue
        if any(e.get('ledger')in rooms and Decimal(str(e['amount']))<0 for e in saved[0].get('entries',[])):continue
        matches=comparison_by.get((ref,day),[])
        if len(matches)!=1:continue
        if(ref,day)in saved_by:continue
        candidates.append(original);saved_by[(ref,day)]=saved[0]
    if revenue_info is None:
        candidates=_recovery_with_source_debit(candidates,native_xml_path,mappings,rooms)
    prepared_by=_prepare_saved_hotel_recovery(candidates,comparison,profile,mappings,revenue_info,native_xml_path,sales_snapshot,tax_masters)
    for original in candidates:
        ref=original.draft['reference'];day=original.draft['date'];jref=adjustment_reference(ref)
        prepared=prepared_by.get((ref,day),[])
        sales=[i for i in prepared if i.kind=='Sales'];journals=[i for i in prepared if i.kind=='Journal']
        if len(sales)!=1 or len(journals)!=1 or accounting_amounts(saved_by[(ref,day)]['entries'],True)!=accounting_amounts(sales[0].draft['entries']):continue
        child=journals[0];child.message='The complete Sales is already saved with exact checked accounting. Only its missing advance application Journal is prepared.'
        result.append(child);queued.add(jref)
    return result
