"""Explicit, company-bound separation of bills sharing a source invoice number.

Original invoices and GRRs remain unchanged. One receipt retains the legacy
posting identity; additional receipts use a reviewed GRR-qualified reference.
"""
from collections import defaultdict
from copy import deepcopy
from pathlib import Path
import hashlib,json

COLLISION='The same supplier bill/date spans multiple receipts. Confirm final invoice grouping before entry.'

def digest(value):
    return hashlib.sha256(json.dumps(value,sort_keys=True,ensure_ascii=False,separators=(',',':')).encode()).hexdigest()

def identity(bill):return [bill['supplier_code'],bill['bill_number'],bill['bill_date']]

def fingerprint(bill):
    return digest({key:bill.get(key,'')for key in ('supplier_code','supplier_name','bill_number','bill_date','receipt_number','receipt_date','receipt_type','local_value_total','declared_total','delivery_slip')}|
        {'items':sorted((x['item_code'],x['description'],x['uom'],x['currency'],x['quantity'],x['rate'],x['value'],x.get('department_hint',''))for x in bill['items']),
         'charges':sorted((x['label'],x['amount'])for x in bill.get('charge_notes',[]))})

def groups(info):
    grouped=defaultdict(list)
    for bill in info['bills']:grouped[tuple(identity(bill))].append(bill)
    return [bills for bills in grouped.values()if len(bills)>1]

def make_review(bills,company,guid,original_grr):
    if not company or not guid:raise ValueError('Choose the verified company first.')
    if len(bills)<2 or len({tuple(identity(b))for b in bills})!=1:
        raise ValueError('Choose one repeated supplier bill/date group.')
    numbers=[b['receipt_number']for b in bills]
    if not all(numbers)or len(set(numbers))!=len(numbers)or original_grr not in numbers:
        raise ValueError('Each separate bill needs its own unique GRR; choose the GRR retaining the original reference.')
    if any(error!=COLLISION for bill in bills for error in bill['errors']):
        raise ValueError('Correct the other receipt errors before reviewing repeated bill numbers.')
    record=dict(schema=1,company=company,guid=guid,identity=identity(bills[0]),original_grr=original_grr,
        receipts={b['receipt_number']:fingerprint(b)for b in bills},confirmed_separate=True)
    return dict(record,hash=digest(record))

def validate(record,company,guid):
    payload={k:v for k,v in record.items()if k!='hash'}
    if record.get('schema')!=1 or(record.get('company'),record.get('guid'))!=(company,guid)or record.get('confirmed_separate')is not True or record.get('hash')!=digest(payload):
        raise ValueError('The separate-bill review changed or belongs to another company. Review the receipt references again.')

def folder(data,company,guid):return Path(data)/'receipt_reference_reviews'/digest([company,guid])[:24]

def legacy_grrs(data,company,guid,group):
    """Keep the identity already used in saved company reviews, even before posting."""
    vendor,invoice,day=group;year=int(day[:4])-(day[5:7]<'04')
    legacy=digest([company,guid,vendor,invoice,str(year)])[:24]
    key=hashlib.sha256((company+'\0'+guid).encode()).hexdigest()[:24]
    found=set()
    for path in (Path(data)/'stock_workflow_batches'/key).glob('*.json'):
        batch=json.loads(path.read_text(encoding='utf-8')).get('batch',{})
        if(batch.get('company'),batch.get('guid'))!=(company,guid):continue
        for bill in batch.get('bills',[]):
            if bill.get('id')==legacy and not bill.get('posting_reference')and bill.get('grr'):found.add(bill['grr'])
    return found

def load_reviews(data,company,guid):
    records=[]
    for path in sorted(folder(data,company,guid).glob('*.json')):
        record=json.loads(path.read_text(encoding='utf-8'));validate(record,company,guid)
        known=legacy_grrs(data,company,guid,record['identity'])
        if known and known!={record['original_grr']}:raise ValueError('The original GRR differs from saved supplier-bill history. Review the existing posting identity first.')
        records.append(record)
    return records

def save_review(data,record):
    company,guid=record['company'],record['guid'];validate(record,company,guid)
    known=legacy_grrs(data,company,guid,record['identity'])
    if known and known!={record['original_grr']}:raise ValueError('Retain the original GRR from saved supplier-bill history: '+', '.join(sorted(known)))
    target=folder(data,company,guid)/(digest(record['identity'])+'.json')
    if target.exists():
        old=json.loads(target.read_text(encoding='utf-8'));validate(old,company,guid)
        if old['original_grr']!=record['original_grr']or any(record['receipts'].get(k)!=v for k,v in old['receipts'].items()):
            raise ValueError('A previously reviewed receipt or original reference changed. Review its saved posting before replacing this decision.')
    target.parent.mkdir(parents=True,exist_ok=True)
    from tempfile import NamedTemporaryFile
    with NamedTemporaryFile(mode='w',encoding='utf-8',dir=target.parent,delete=False)as stream:
        temporary=Path(stream.name);json.dump(record,stream,ensure_ascii=False,indent=2)
    try:temporary.replace(target)
    finally:temporary.unlink(missing_ok=True)
    return target

def resolve(info,records,company,guid):
    if not records:return info
    by_key={}
    for record in records:
        validate(record,company,guid);key=tuple(record['identity'])
        if key in by_key:raise ValueError('The supplier bill has more than one separate-bill review.')
        by_key[key]=record
    result=deepcopy(info)
    applied=[]
    # A confirmed receipt remains qualified when a later export contains only
    # that receipt. Its identity never depends on order or current group size.
    for bill in result['bills']:
        record=by_key.get(tuple(identity(bill)))
        if record is None:continue
        if record['receipts'].get(bill['receipt_number'])!=fingerprint(bill):
            raise ValueError('Receipt '+bill['receipt_number']+' changed or is new in a repeated bill group. Review repeated bill numbers again.')
        bill['errors']=[e for e in bill['errors']if e!=COLLISION]
        bill['valid']=not bill['errors']
        if bill['receipt_number']!=record['original_grr']:
            bill['posting_reference']=bill['bill_number']+' / GRR '+bill['receipt_number']
            bill['identity_grr']=bill['receipt_number']
        applied.append(record)
    for supplier in result.get('supplier_controls',[]):
        matching=[b for b in result['bills']if b['supplier_code']==supplier['supplier_code']and b['sheet']==supplier['sheet']]
        if all(b['valid']for b in matching):
            supplier['errors']=[e for e in supplier['errors']if e!='Supplier includes a receipt that needs checking.']
        supplier['valid']=not supplier['errors']
    if all(b['valid']for b in result['bills']):result['errors']=[e for e in result['errors']if e!='One or more receipts need checking.']
    if all(s['valid']for s in result.get('supplier_controls',[])):result['errors']=[e for e in result['errors']if e!='One or more supplier controls need checking.']
    result['valid']=not result['errors']
    result['reference_reviews']=list({r['hash']:r for r in applied}.values())
    # The qualified reference must not collide with another real source bill.
    refs=[(b['supplier_code'],b.get('posting_reference',b['bill_number']),int(b['bill_date'][:4])-(b['bill_date'][5:7]<'04'))for b in result['bills']]
    if len(refs)!=len(set(refs)):raise ValueError('Reviewed supplier references still collide. Check the original invoice numbers and GRRs.')
    return result
