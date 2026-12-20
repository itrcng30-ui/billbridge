"""Read-only collection decisions bound to exact source and saved accounting.

These records describe already reviewed payments. They never prepare, approve,
create or alter a voucher, and cannot be carried into another month/company.
"""
from decimal import Decimal

SOURCE_FIELDS=('gross','taxable','revenue','service_charges','cgst','sgst','igst','cess','other_taxes')
VOUCHER_FIELDS=('kind','date','reference','voucher_number','master_id','guid','party','party_gstin','buyer_name')


def amounts(entries):
    result={}
    for entry in entries:
        number=Decimal(str(entry['amount']))
        if not number.is_finite():raise ValueError('Invalid accounting amount.')
        result[entry['ledger']]=result.get(entry['ledger'],Decimal(0))+number
    return {k:str(v)for k,v in result.items()if v}


def voucher_signature(voucher):
    return {**{k:voucher.get(k,'')for k in VOUCHER_FIELDS},'entries':amounts(voucher['entries'])}


def native_signature(voucher):
    return {'reference':voucher['reference'],'date':voucher['date'],
            'ledger_amounts':{k:str(Decimal(str(v)))for k,v in voucher['ledger_amounts'].items()},
            'narration':voucher.get('narration','')}


def checked_reviews(records,comparison,sales,receipts,native,categories,period):
    """Return only exact live matches; stale reviews remain visible as warnings."""
    accepted={};controls=set();notes=[];attention=[]
    company=comparison.get('company')or sales.get('company')or receipts.get('company')
    for record in records or []:
        if not isinstance(record,dict):attention.append('Invalid collection review; source remains unconfirmed.');continue
        if record.get('month')!=period.get('from','')[:7]:continue
        try:
            if not company or record.get('version')!=1 or record.get('company')!=company or record.get('approved_by_user')is not True or not record.get('authorization'):
                raise ValueError('Confirm the company and collection decision.')
            if not record.get('sources')or not record.get('native_controls')or not record.get('receipts')or not record.get('payments'):
                raise ValueError('The collection review is incomplete.')
            keys=set()
            for source in record['sources']:
                key=(source['invoice'],source['date']);keys.add(key)
                found=[r for r in comparison.get('rows',[])if (r.get('invoice'),r.get('date'))==key]
                if len(found)!=1 or found[0].get('source_duplicate'):raise ValueError('The source bill is missing or repeated.')
                if any(Decimal(str(found[0]['source'][k]))!=Decimal(str(source['amounts'][k]))for k in SOURCE_FIELDS):
                    raise ValueError('The reviewed source amounts changed.')
            if len(record.get('sales',[]))!=len(keys):raise ValueError('Keep every reviewed Sales identity.')
            for signature in record['sales']:
                found=[v for v in sales.get('vouchers',[])if v.get('master_id')==signature['master_id']and not v.get('cancelled')and not v.get('optional')]
                if len(found)!=1 or voucher_signature(found[0])!=signature:raise ValueError('The reviewed Sales changed.')
                v=found[0]
                if not any(day==v['date']and ref in{v.get('reference'),v.get('voucher_number')}for ref,day in keys):raise ValueError('The Sales belongs to another bill.')
            reviewed_controls=set()
            for signature in record['native_controls']:
                found=[v for v in(native or{}).get('vouchers',[])if (v.get('reference'),v.get('date'))==(signature['reference'],signature['date'])]
                if len(found)!=1 or native_signature(found[0])!=signature or found[0].get('cancelled')or found[0].get('optional')or any((native or{}).get('repairs',{}).values()):
                    raise ValueError('The original XML payment control changed.')
                reviewed_controls.add((signature['reference'],signature['date']))
            actual={}
            for signature in record['receipts']:
                found=[v for v in receipts.get('vouchers',[])if v.get('master_id')==signature['master_id']and not v.get('cancelled')and not v.get('optional')]
                if len(found)!=1 or voucher_signature(found[0])!=signature:raise ValueError('The reviewed Receipt changed.')
                v=found[0];ref=v.get('reference','')
                if not ref.startswith('IDS-RCPT-'):raise ValueError('Keep the exact linked Receipt reference.')
                matching=[key for key in keys if key[0]==ref[9:]]
                if len(matching)!=1 or not matching[0][1]<=v['date']<=period['to']or v['date']<period['from']:
                    raise ValueError('The collection date is outside this review.')
                for entry in v['entries']:
                    amount=Decimal(str(entry['amount']))
                    if amount<0:
                        if categories.get(entry['ledger'])not in('Cash','UPI','Card','Gateway'):raise ValueError('The collection ledger changed.')
                        key=(matching[0],v['date'],entry['ledger']);actual[key]=actual.get(key,Decimal(0))-amount
            expected={};overrides={}
            for payment in record['payments']:
                key=(payment['invoice'],payment['invoice_date']);day=payment['collection_date'];ledger=payment['ledger'];amount=Decimal(str(payment['amount']))
                if key not in keys or not amount.is_finite()or amount<=0 or categories.get(ledger)not in('Cash','UPI','Card','Gateway')or payment.get('category')!=categories.get(ledger):raise ValueError('Invalid reviewed payment allocation or changed collection mode.')
                k=(key,day,ledger);expected[k]=expected.get(k,Decimal(0))+amount
                overrides.setdefault(key,[]).append(dict(payment,category=categories[ledger]))
            if actual!=expected:raise ValueError('Reviewed payments no longer match the exact saved Receipts.')
            if any(key in accepted for key in keys):raise ValueError('Repeated collection review for one bill.')
            accepted.update({key:{'payments':overrides.get(key,[]),'note':record.get('note','User-confirmed collection.')}for key in keys})
            controls.update(reviewed_controls);notes.append(record.get('note','User-confirmed collection checked against its exact saved entries.'))
        except (KeyError,ValueError,TypeError,ArithmeticError)as error:
            attention.append('Collection review needs checking: '+str(error))
    return accepted,controls,notes,attention
