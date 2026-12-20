"""Separate collections from new POS Sales; never manufacture advance history.

SPDX-License-Identifier: MIT
"""
from copy import deepcopy
from decimal import Decimal
import json
import re

from bulk_core import BatchItem
from core import _BAD_CHAR, _decimal, _iso_date, _money, validate_draft


def receipt_reference(sales_reference):
    return 'IDS-RCPT-' + sales_reference.strip()


def validate_receipt(draft, profile):
    """Only a source-backed collection against one linked Sales is supported."""
    errors=[]
    known=set(profile.get('ledgers',[]))
    if not str(profile.get('company','')).strip():errors.append('Confirm the Tally company.')
    for key in ('reference','party','linked_sales_reference','date','linked_sales_date'):
        value=draft.get(key)
        if not isinstance(value,str) or not value.strip() or _BAD_CHAR.search(value):
            errors.append(f'Receipt {key.replace("_"," ")} is required and must be valid text.')
    for key in ('date','linked_sales_date'):
        try:_iso_date(draft.get(key,''))
        except ValueError:errors.append('Receipt and linked Sales dates must be valid ISO dates.')
    ref=draft.get('linked_sales_reference','')
    if isinstance(ref,str) and draft.get('reference')!=receipt_reference(ref):
        errors.append('Keep the original IDS receipt reference linked to its Sales invoice.')
    if draft.get('date')!=draft.get('linked_sales_date'):
        from reviewed_bill_plan import errors as reviewed_errors
        if not draft.get('reviewed_bill_plan')or reviewed_errors(draft,profile)or draft.get('date','')<draft.get('linked_sales_date',''):
            errors.append('This POS collection must use its source bill date, or an exact reviewed later collection date.')
    if draft.get('persisted_view')!='Accounting Voucher View':errors.append('A Receipt must use Accounting Voucher View.')
    if draft.get('party') not in known:errors.append('Choose an existing clearing ledger for the Receipt.')
    for key in ('party_gstin','place_of_supply','gst_registration_type','voucher_number'):
        if draft.get(key):errors.append('This collection Receipt cannot contain '+key.replace('_',' ')+'.')
    narration=draft.get('narration','')
    if not isinstance(narration,str) or _BAD_CHAR.search(narration):errors.append('Receipt narration must be valid text.')
    payments=draft.get('receipt_payment_ledgers')
    if not isinstance(payments,list) or not payments or any(not isinstance(x,str) or x not in known or x==draft.get('party') for x in payments):
        errors.append('Confirm the existing cash, UPI and card ledgers from the payment source.')
        payments=[]
    if 'parties' in profile and any(x not in profile['parties'] for x in payments):
        errors.append('A collection must debit an existing party, bank, cash or settlement account, rather than revenue, tax, inventory or expense.')
    entries=draft.get('entries')
    debits=Decimal('0');credits=Decimal('0');party_rows=0
    if not isinstance(entries,list) or len(entries)<2:
        errors.append('The Receipt needs its collection debits and one clearing credit.')
        entries=[]
    for entry in entries:
        if not isinstance(entry,dict):errors.append('Invalid Receipt accounting line.');continue
        ledger=entry.get('ledger')
        try:debit=_decimal(entry.get('debit',''));credit=_decimal(entry.get('credit',''))
        except ValueError:errors.append('Invalid Receipt amount.');continue
        if debit<0 or credit<0 or (debit>0)==(credit>0):errors.append('Each Receipt line needs one positive debit or credit.')
        debits+=debit;credits+=credit
        if ledger==draft.get('party'):
            party_rows+=1
            if credit<=0 or debit or entry.get('is_party') is not True:errors.append('Receipt must credit the clearing ledger once.')
        elif ledger not in payments or debit<=0 or credit or entry.get('is_party') is not False:
            errors.append('Receipt can only debit the source-confirmed collection ledgers.')
    try:
        total=_decimal(draft.get('total',''))
        if total<=0 or debits!=credits or total!=debits:errors.append('Receipt total and balanced collection amounts must agree exactly.')
    except ValueError:errors.append('Receipt total is invalid.')
    if party_rows!=1:errors.append('Receipt clearing ledger must appear exactly once.')
    sale=draft.get('linked_sales_draft')
    if not isinstance(sale,dict) or sale.get('kind')!='Sales':errors.append('Receipt needs the complete linked Sales draft.')
    else:
        errors.extend('Linked Sales: '+e for e in validate_draft(sale,profile))
        combined=False
        if draft.get('checkout_pair') or sale.get('checkout_pair'):
            from checkout_allocation import receipt_matches
            combined=receipt_matches(draft,sale,profile)
            if not combined:errors.append('The checkout transfer must match its exact prior debit, approval and collection.')
        for key,left,right in [('reference',ref,sale.get('reference')),('date',draft.get('linked_sales_date'),sale.get('date')),('party',draft.get('party'),sale.get('party'))]+([]if combined or draft.get('partial_collection')else[('total',draft.get('total'),sale.get('total'))]):
            if left!=right:errors.append('Receipt '+key+' differs from its linked Sales.')
        party_lines=[e for e in sale.get('entries',[]) if isinstance(e,dict) and e.get('is_party')]
        if draft.get('partial_collection'):
            try:
                allocation_sale=sale.get('advance_split_proof',{}).get('original_sales_draft',{})if sale.get('advance_sales_split')else sale
                allocation_lines=[e for e in allocation_sale.get('entries',[])if isinstance(e,dict)and e.get('is_party')]
                clearing=[e for e in allocation_lines if e.get('ledger')==draft.get('party')]
                advance=[e for e in allocation_lines if e.get('ledger')==allocation_sale.get('advance_applied_ledger')]
                applied=_decimal(allocation_sale.get('advance_applied_amount',''))
                unpaid=_decimal(allocation_sale.get('credit_outstanding_amount',''))
                valid=allocation_sale.get('partial_collection')is True and applied>=0 and unpaid>=0 and applied+unpaid>0
                valid=valid and len(allocation_lines)==(2 if applied else 1) and len(clearing)==1 and len(advance)==(1 if applied else 0)
                valid=valid and _decimal(clearing[0].get('debit',''))==_decimal(draft['total'])+unpaid and not _decimal(clearing[0].get('credit',''))
                if applied:valid=valid and _decimal(advance[0].get('debit',''))==applied and not _decimal(advance[0].get('credit',''))
                valid=valid and _decimal(sale['total'])==_decimal(draft['total'])+applied+unpaid
                valid=valid and allocation_sale['advance_applied_ledger']not in payments and allocation_sale['advance_applied_ledger']not in profile.get('billwise_ledgers',[])
                if sale.get('advance_sales_split'):
                    valid=valid and len(party_lines)==1 and _decimal(party_lines[0]['debit'])==_decimal(sale['total'])
                    valid=valid and draft.get('linked_advance_adjustment_reference')==sale.get('linked_advance_adjustment_reference')
                if not valid:errors.append('Partial Receipt must collect only the clearing debit; the proven advance is not new money received.')
            except (KeyError,IndexError,ValueError,TypeError):errors.append('The partial Receipt needs its exact linked Sales and advance allocation.')
        elif len(party_lines)!=1 or party_lines[0].get('ledger')!=draft.get('party'):
            errors.append('Linked Sales must debit only the clearing ledger; payment already inside Sales cannot be receipted again.')
    source=draft.get('receipt_source')
    if not isinstance(source,dict) or not source.get('workbook') or not source.get('sheet') or not source.get('rows'):
        errors.append('Receipt needs its original payment workbook, sheet and rows.')
    if draft.get('xml_hotel_proof'):
        from xml_hotel_sales import validate_xml_hotel_proof
        errors.extend(validate_xml_hotel_proof(draft,profile))
    if draft.get('xml_payment_proof'):
        from xml_pos_payments import validate_xml_pos_proof
        errors.extend(validate_xml_pos_proof(draft,profile))
    return list(dict.fromkeys(errors))


def accounting_amounts(entries, exported=False):
    values={}
    for row in entries:
        value=Decimal(row['amount']) if exported else _decimal(row.get('credit',''))-_decimal(row.get('debit',''))
        values[row['ledger']]=values.get(row['ledger'],Decimal('0'))+value
    return {k:v for k,v in values.items() if v}


def separate_sales_receipts(items, profile, mappings, sales_snapshot=None, receipt_snapshot=None,tax_masters=None):
    """Convert only ready direct POS drafts, after the existing-Sales comparison.

    Existing or held bills never produce receipts. Company-credit and room
    transfer modes remain held until a dated collection source is supplied.
    """
    if mappings.get('separate_receipts') is not True:return items
    result=[]
    clearing=mappings.get('sales_clearing_ledger','')
    modes=mappings.get('receipt_modes',[])
    if not isinstance(modes,list):modes=[]
    for item in items:
        result.append(item)
        source=item.parsed.get('source',{})
        if item.draft.get('xml_credit_proof'):continue
        recovery=item.status=='Duplicate' and sales_snapshot is not None and receipt_snapshot is not None
        registered_split=item.status=='Needs correction'and item.parsed.get('registered_pos_split')is True and source.get('registered_pos_split')is True
        if registered_split and sales_snapshot is not None:
            ref=str(item.draft.get('reference','')).strip().casefold()
            existing=[v for v in sales_snapshot.get('vouchers',[])if not v.get('cancelled')and not v.get('optional')and ref in{str(v.get('reference','')).strip().casefold(),str(v.get('voucher_number','')).strip().casefold()}]
            if existing:
                # The intermediate registered draft is deliberately held before
                # splitting, so comparison cannot mark it Duplicate yet.
                # Existing Sales can only recover their exact missing Receipt.
                if receipt_snapshot is None:continue
                recovery=True
        if item.kind!='Sales' or (item.status!='Ready' and not recovery and not registered_split) or not item.parsed.get('entries_complete') or source.get('module','').upper()!='POS':continue
        notes=[]
        target=clearing;registered=None
        payments=source.get('settlement_payments',[])
        buyer=source.get('buyer',{})
        if buyer.get('gstin'):
            try:
                from pos_buyers import registered_buyer
                if not source.get('xml_payment_proof'):raise ValueError('Registered POS buyer needs exact XML collection proof.')
                registered=registered_buyer(buyer,profile,mappings,item.draft['date']);target=registered['party']
            except ValueError as error:notes.append(str(error))
        elif buyer.get('registration_type')!='Unregistered/Consumer':
            notes.append('Confirm whether the actual POS buyer is registered or unregistered in IDS.')
        if not registered and clearing not in profile.get('ledgers',[]):notes.append('Choose the Sales clearing ledger in Ledger settings.')
        buyer_state=mappings.get('pos_buyer_state','').strip()
        buyer_country=mappings.get('pos_buyer_country','').strip()
        supply_state=re.sub(r'\s*-\s*[0-9]{2}\s*$','',buyer.get('place_of_supply','')).strip()
        if registered:
            buyer_state=registered['buyer_state'];buyer_country=registered['buyer_country']
        elif not buyer_state or not buyer_country:
            notes.append('Confirm the unregistered POS buyer State and Country in Ledger settings. Place of supply alone does not confirm these buyer details.')
        elif supply_state.casefold()!=buyer_state.casefold():
            notes.append('The IDS place of supply differs from the confirmed local POS buyer default. Review the actual buyer State and Country for this bill.')
        xml_payments=bool(source.get('xml_payment_proof'))
        if not payments or (not xml_payments and any(p.get('mode') not in modes for p in payments)):
            notes.append('Confirm which payment modes are actual cash, UPI or card collections in Ledger settings. Company credit and room transfers need their dated receipt details.')
        originals=[deepcopy(e) for e in item.draft.get('entries',[]) if e.get('is_party')]
        if not originals or any(e.get('ledger')==target for e in originals):notes.append('Collection ledger and customer/clearing ledger must be different.')
        if notes:
            if recovery:continue
            item.status='Needs correction';item.message='\n'.join(notes)
            item.reviewed=False;item._review_signature=''
            item.parsed['requires_tally_manual']=True
            continue
        sale=deepcopy(item.draft)
        sale['linked_receipt_reference']=receipt_reference(sale['reference'])
        sale['party']=target
        # Clearing is a financial account, not evidence of the buyer's GST
        # registration. Tally otherwise inherits its Regular registration.
        sale['party_gstin']=''
        sale['place_of_supply']=supply_state
        sale['buyer_name']=buyer.get('name') or clearing
        sale['buyer_state']=buyer_state
        sale['buyer_country']=buyer_country
        sale['gst_registration_type']='Unregistered/Consumer'
        if registered:sale.update(registered)
        sale['verify_gst_after_save']=True
        sale['persisted_view']='Accounting Voucher View'
        sale['entries']=[{'ledger':target,'debit':sale['total'],'credit':'','is_party':True}]+[deepcopy(e) for e in sale['entries'] if not e.get('is_party')]
        receipt={'kind':'Receipt','date':sale['date'],'reference_date':sale['date'],'reference':receipt_reference(sale['reference']),
                 'party':target,'total':sale['total'],'persisted_view':'Accounting Voucher View',
                 'narration':sale.get('narration','')if xml_payments else'IDS collection for Sales '+sale['reference'],
                 'linked_sales_reference':sale['reference'],'linked_sales_date':sale['date'],'linked_sales_draft':deepcopy(sale),
                 'receipt_source':deepcopy(source.get('settlement',{})),
                 'receipt_payment_ledgers':list(dict.fromkeys(e['ledger'] for e in originals)),
                 'entries':[dict(e,is_party=False) for e in originals]+[{'ledger':target,'debit':'','credit':sale['total'],'is_party':True}]}
        if xml_payments:receipt['xml_payment_proof']=deepcopy(source['xml_payment_proof'])
        errors=validate_draft(sale,profile)+validate_receipt(receipt,profile)
        if errors:
            if recovery:continue
            item.status='Needs correction';item.message='\n'.join(dict.fromkeys(errors));item.parsed['requires_tally_manual']=True
            continue
        if recovery:
            ref=sale['reference'].strip().casefold()
            matching=[v for v in sales_snapshot.get('vouchers',[]) if not v.get('cancelled') and not v.get('optional') and ref in {str(v.get('reference','')).strip().casefold(),str(v.get('voucher_number','')).strip().casefold()}]
            if tax_masters is not None:
                if len(matching)!=1 or matching[0].get('gst_included')is not True or matching[0].get('gst_uncertain')is not False or matching[0].get('gst_excluded')is not False:continue
                from sales_tax_policy import adjust_sales
                try:sale=adjust_sales(sale,profile,tax_masters,mappings)
                except (ValueError,KeyError,TypeError,ArithmeticError):continue
                receipt['linked_sales_draft']=deepcopy(sale)
            if len(matching)!=1 or matching[0]['date']!=sale['date'] or accounting_amounts(matching[0]['entries'],True)!=accounting_amounts(sale['entries']):continue
        item.draft=sale
        if registered_split:item.status='Duplicate'if recovery else'Ready'
        item.reviewed=False;item._review_signature=''
        item.parsed.update(deepcopy(sale));item.parsed['entries_complete']=True
        item.parsed['linked_receipt_reference']=receipt['reference']
        item.message=('Sales already exists with the exact clearing entry. Check its separate Receipt.' if recovery else 'Sales credits revenue and taxes and debits the clearing ledger. Check the separate Receipt as well.')
        if registered and not recovery:item.message='Sales debits the actual registered customer and retains its GSTIN. The separate Receipt records only the proved cash/UPI/card collection.'
        item.text=json.dumps({'source':source,'draft':sale},ensure_ascii=False,indent=2)
        child=BatchItem(str(receipt['receipt_source']['workbook']),'Receipt',receipt,status='Ready',
                        text=json.dumps({'source':receipt['receipt_source'],'draft':receipt},ensure_ascii=False,indent=2),
                        parsed={'source':deepcopy(source),'entries_complete':True,'excel_import':True},
                        message='Collection only. This Receipt can save after its exact linked Sales is confirmed in Tally. Review both rows.')
        if receipt_snapshot:
            ref=receipt['reference'].casefold()
            matching=[v for v in receipt_snapshot.get('vouchers',[]) if not v.get('cancelled') and not v.get('optional') and ref in {str(v.get('reference','')).strip().casefold(),str(v.get('voucher_number','')).strip().casefold()}]
            if matching:
                if len(matching)==1 and matching[0]['date']==receipt['date'] and accounting_amounts(matching[0]['entries'],True)==accounting_amounts(receipt['entries']):
                    child.status='Duplicate';child.message='This Receipt already exists with matching accounting in Tally.'
                else:
                    child.status='Needs correction';child.message='An existing Receipt has this reference with different or repeated accounting. Check Tally.'
                    child.parsed['requires_tally_manual']=True
        result.append(child)
    return result
