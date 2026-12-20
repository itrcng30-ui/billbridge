"""Show bill-wise XML narration and collections without creating accounting."""
from copy import deepcopy
from decimal import Decimal


def attach_bill_support(result,native_report):
    native=(native_report or{}).get('vouchers',[])
    for row in result.get('rows',[]):
        if row.get('kind')!='Sales':continue
        reference,day=row.get('invoice'),row.get('date')
        found=[v for v in native if v.get('reference')==reference and v.get('date')==day]
        clean=len(found)==1 and not found[0].get('issues')and not any((native_report or{}).get('repairs',{}).values())
        settlements=[]
        for collection in result.get('collections',{}).get('rows',[]):
            if collection.get('invoice')!=reference or collection.get('date')!=day or collection.get('collection_type')=='New advance':continue
            part={k:deepcopy(collection.get(k))for k in('category','source_amount','tally_amount','status','ledger')}
            if part['category']=='Credit':part['note']='Company credit outstanding; no payment Receipt without actual collection.'
            elif part['category']=='Advance applied':part['note']='Earlier advance applied; this is not new money received.'
            elif part['category']=='Room transfer':part['note']='Room posting only; not another sale or payment.'
            else:part['note']='Bill collection; check the linked Receipt and payment account.'
            settlements.append(part)
        receipts=[]
        for receipt in result.get('receipt_snapshot',{}).get('vouchers',[]):
            if receipt.get('cancelled')or receipt.get('optional')or receipt.get('date')!=day:continue
            if 'IDS-RCPT-'+str(reference)not in{receipt.get('reference'),receipt.get('voucher_number')}:continue
            total=-sum((Decimal(str(e['amount']))for e in receipt.get('entries',[])if Decimal(str(e['amount']))<0),Decimal(0))
            receipts.append({'reference':receipt.get('reference',''),'voucher_number':receipt.get('voucher_number',''),
                             'date':day,'total':format(total,'.2f'),'status':'Saved linked Receipt'})
        for part in settlements:
            if part['category']in('Cash','UPI','Card','Gateway')and Decimal(str(part['source_amount']or'0'))>0 and Decimal(str(part['tally_amount']or'0'))==0:
                part['note']='Payment is in IDS; its linked Tally collection remains pending. Check before saving a Receipt.'
        advance=next((deepcopy(p)for p in settlements if p['category']=='Advance applied'),None)
        journals=[deepcopy(j)for j in result.get('collections',{}).get('advance_journals',[])if j.get('invoice')==reference and j.get('date')==day]
        row['bill_support']={'narration':found[0].get('narration','')if clean else'',
            'narration_status':'Matched'if clean else'Needs checking'if found else'Missing or ambiguous',
            'settlements':settlements,'receipt_references':receipts,'advance_applied':advance,'journal_references':journals,
            'sales_amount_source':'GSTR','xml_scope':'Payments, advances, room links and narration'}
    return result
