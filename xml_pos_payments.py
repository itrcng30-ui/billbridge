"""Verified POS collections from IDS XML; GSTR alone supplies revenue and GST.

Original full invoice/date, clean balanced accounting and configured ledger
roles are mandatory. Credit, room transfers, advances and suspense stay held.
SPDX-License-Identifier: MIT
"""
from collections import defaultdict
from copy import deepcopy
from decimal import Decimal
from pathlib import Path
import hashlib
from functools import lru_cache

from core import _decimal, _money
from collection_summary import _ledger_categories, RECEIVED

ZERO=Decimal('0')


@lru_cache(maxsize=4)
def _gstr_invoices(path,sha256):
    from reconciliation import _source_invoices
    return _source_invoices(path)


@lru_cache(maxsize=4)
def _native_report(path,sha256):
    from ids_native_xml import read_ids_xml
    return read_ids_xml(path)


def _require(condition,message):
    if not condition:raise ValueError(message)


def xml_pos_payment(native,reference,day,gstr_total,mappings,profile):
    """Return a payment bill or a visible hold, never a guessed short-ID join."""
    bill={'invoice':reference,'date':day,'payments':[],'net':None,'errors':[],
          'sheet':'IDS XML voucher','rows':[],'classification':'direct','xml_proof':None}
    try:
        _require(not any(native.get('repairs',{}).values()),'Export clean IDS XML before using its payments.')
        same=[v for v in native['vouchers']if v['reference']==reference]
        _require(len(same)==1 and same[0]['date']==day,'No unique full bill number and date in IDS XML. Add the POS payment report.')
        row=same[0]
        _require(not row['issues'],'XML payment accounting needs review: '+'; '.join(row['issues']))
        aliases=mappings.get('native_ledger_aliases',{})
        categories=_ledger_categories(mappings)
        known=set(profile.get('ledgers',[]))
        credits=set(mappings.get('revenue',{}).values())|set(mappings.get('revenue_defaults',{}).values())|set(mappings.get('taxes',{}).values())|set(mappings.get('service_charge_ledgers',[]))
        discounts=set(mappings.get('discount_ledgers',[]))
        rounding=mappings.get('roundoff','')
        excluded=set(mappings.get('room_advance_ledgers',[]))|{mappings.get('sales_clearing_ledger','')}
        mapped=defaultdict(lambda:ZERO)
        for ledger,raw in row['ledger_amounts'].items():mapped[aliases.get(ledger,ledger)]+=_decimal(raw)
        _require(sum(mapped.values(),ZERO)==0,'XML payment accounting does not balance.')
        payments=[]
        for ledger,value in mapped.items():
            if not value:continue
            _require(ledger in known and ledger not in excluded,'Check the XML account '+ledger+': it is unknown, an advance or a room-clearing account.')
            category=categories.get(ledger)
            if value<0 and category in RECEIVED:
                _require(ledger not in credits|discounts|{rounding},'Payment and revenue account mappings overlap.')
                if 'parties'in profile:_require(ledger in profile['parties'],'XML payment must debit an existing cash/bank/settlement account.')
                payments.append({'mode':{'Cash':'CAS','UPI':'UPI','Card':'CARD','Gateway':'GATEWAY'}[category],
                                 'amount':-value,'ledger':ledger,'description':category+' from IDS XML ledger '+ledger,'row':row['ordinal']})
            elif value>0 and ledger in credits and category not in RECEIVED:pass
            elif value<0 and ledger in discounts:pass
            elif ledger==rounding and abs(value)<=Decimal('2.00'):pass
            else:raise ValueError('Check the XML account '+ledger+': credit, transfer or refund treatment needs review.')
        total=sum((p['amount']for p in payments),ZERO)
        _require(bool(payments) and gstr_total is not None and _decimal(gstr_total)>0,'Positive GSTR bill and XML payment details are required.')
        _require(abs(total-_decimal(gstr_total))<=Decimal('2.00'),'XML payments differ from GSTR by more than ₹2. Add the payment report; no automatic adjustment.')
        _require(total-_decimal(gstr_total)==mapped.get(rounding,ZERO),'XML payments differ from GSTR without the same explicit XML RoundOff. Correct the payment allocation; no automatic adjustment.')
        bill.update(payments=payments,net=total,rows=[row['ordinal']],xml_proof={
            'xml_path':native['path'],'xml_sha256':native['sha256'],'reference':reference,'date':day,
            'gstr_total':_money(_decimal(gstr_total)),'mappings':deepcopy(mappings)})
    except (ValueError,TypeError,KeyError,ArithmeticError)as error:bill['errors'].append(str(error))
    return bill


def validate_xml_pos_proof(draft,profile):
    """Re-read both originals and check the complete prepared accounting."""
    proof=draft.get('xml_payment_proof')
    if not proof:return []
    try:
        from excel_import import _revenue_keys, _amount, _TAXES
        from sales_receipts import accounting_amounts,receipt_reference
        _require(hashlib.sha256(Path(proof['gstr_path']).read_bytes()).hexdigest()==proof['gstr_sha256'],'GSTR changed after XML payment preparation. Check again.')
        _require(hashlib.sha256(Path(proof['xml_path']).read_bytes()).hexdigest()==proof['xml_sha256'],'IDS XML changed after payment preparation. Check again.')
        native=_native_report(proof['xml_path'],proof['xml_sha256'])
        _require(native['sha256']==proof['xml_sha256'],'IDS XML changed after payment preparation. Check again.')
        invoices=[r for r in _gstr_invoices(proof['gstr_path'],proof['gstr_sha256'])if r['invoice']==proof['reference']]
        _require(len(invoices)==1 and invoices[0]['date']==proof['date'] and invoices[0]['module'].upper()=='POS','XML payments require a unique POS GSTR bill and date.')
        source=invoices[0]
        from pos_buyers import source_buyer,registered_buyer
        buyer=source_buyer(source)
        actual_buyer=registered_buyer(buyer,profile,proof['mappings'],proof['date'])if buyer else None
        _require(not source['reasons']and not source['source_duplicate'],'Correct GSTR detail / summary controls before saving XML payments.')
        bill=xml_pos_payment(native,proof['reference'],proof['date'],source['_values']['gross'],proof['mappings'],profile)
        _require(not bill['errors'],' '.join(bill['errors']))
        original=next(row for row in native['vouchers']if row['reference']==proof['reference']and row['date']==proof['date'])
        _require(draft.get('narration')==original['narration'],'Keep the exact original IDS XML narration for this Sales or Receipt.')
        _require(draft['date']==proof['date']and _decimal(draft['total'])==bill['net'],'Keep the original bill date and XML collection total.')
        debits={p['ledger']:-p['amount']for p in bill['payments']}
        expected=defaultdict(lambda:ZERO)
        if draft['kind']=='Receipt':
            _require(draft['linked_sales_reference']==proof['reference'],'Receipt must retain the full original XML/GSTR bill number.')
            if actual_buyer:_require(draft['party']==actual_buyer['party'],'Registered collection must credit the source-confirmed customer ledger.')
            expected.update(debits);expected[draft['party']]+=bill['net']
        else:
            _require(draft['kind']=='Sales'and draft['reference']==proof['reference'],'XML collection evidence belongs to this Sales invoice only.')
            cfg=proof['mappings']
            if draft.get('linked_receipt_reference'):
                target=actual_buyer['party']if actual_buyer else cfg.get('sales_clearing_ledger')
                _require(draft['linked_receipt_reference']==receipt_reference(proof['reference'])and draft['party']==target,'Keep the source-confirmed customer/clearing account and linked Receipt.')
                if actual_buyer:
                    _require(all(draft.get(key)==value for key,value in actual_buyer.items()),'Keep the actual registered buyer GSTIN, name and registration State separate from payment and supply State.')
                expected[draft['party']]-=bill['net']
            else:expected.update(debits)
            for row in source['_detail']:
                key,default=_revenue_keys(row)
                value=_amount(row.get('taxablevalueofinvoice'),True)
                _require(value>=0,'Negative GSTR revenue needs review.')
                if value:
                    ledger=cfg.get('revenue',{}).get(key)or cfg.get('revenue_defaults',{}).get(default)
                    _require(ledger in profile['ledgers'],'Map the GSTR revenue account before saving.')
                    expected[ledger]+=value
                for head,column in _TAXES.items():
                    tax=_amount(row.get(column))
                    _require(tax>=0,'Negative GSTR tax needs review.')
                    if tax:
                        ledger=cfg.get('taxes',{}).get(head)
                        _require(ledger in profile['ledgers'],'Map the GSTR tax account before saving.')
                        expected[ledger]+=tax
            rounding=-sum(expected.values(),ZERO)
            if rounding:
                _require(cfg.get('allow_roundoff')is True and abs(rounding)<=Decimal('2.00')and cfg.get('roundoff')in profile['ledgers'],'The verified collection difference needs an approved RoundOff account.')
                if abs(rounding)>1:
                    aliases=cfg.get('native_ledger_aliases',{})
                    original_heads=defaultdict(lambda:ZERO)
                    for ledger,amount in original['ledger_amounts'].items():
                        original_heads[aliases.get(ledger,ledger)]+=_decimal(amount)
                    for ledger,amount in expected.items():
                        if amount>0:
                            _require(original_heads[ledger]==amount,'IDS and GSTR revenue or GST differs. Review the source amounts before accepting RoundOff.')
                expected[cfg['roundoff']]+=rounding
        expected={k:v for k,v in expected.items()if v}
        _require(accounting_amounts(draft['entries'])==expected,'Prepared amounts differ from original XML payments and GSTR revenue/tax. Check again.')
        for path,key in [('xml_path','xml_sha256'),('gstr_path','gstr_sha256')]:
            _require(hashlib.sha256(Path(proof[path]).read_bytes()).hexdigest()==proof[key],'The original reports changed during validation. Check again.')
        return []
    except (ValueError,KeyError,TypeError,ArithmeticError,OSError)as error:return [str(error)]
