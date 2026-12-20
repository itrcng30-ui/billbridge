"""Source-bound item stock plans. All Tally mutations live in stock_workflow_tally."""
from collections import defaultdict,Counter
from copy import deepcopy
from datetime import date
from decimal import Decimal,InvalidOperation
from pathlib import Path
from tempfile import NamedTemporaryFile
from zipfile import BadZipFile
import hashlib,json,re
from excel_import import _sheet_rows
from ids_receipts import inspect_receipts,_header as receipt_header
from ids_issues import inspect_issues,header_rows as issue_headers
import stock_narration
from issue_cost_policy import company_policy, posting_expense

D=Decimal
def digest(value):return hashlib.sha256(json.dumps(value,sort_keys=True,ensure_ascii=False,separators=(',',':')).encode()).hexdigest()
def money(value):return format(D(value),'.2f')
def company_key(company,guid):return hashlib.sha256((company+'\0'+guid).encode()).hexdigest()[:24]
def fiscal_year(day):
    return int(day[:4])-(day[5:7]<'04')
def bill_source_hash(bill):
    return digest({**{k:v for k,v in bill.items()if k!='items'},'items':[{k:v for k,v in x.items()if k!='source_rows'}for x in bill['items']]})
def context_key(x,store,department):return digest([x['code'],x['unit'],' '.join(store.casefold().split()),' '.join(department.casefold().split())])
def issue_key(x):return digest([x['date'],x['store'],x['department'],x['reference'],x['code'],x['unit'],format(D(x['quantity']).normalize(),'f'),money(x['value'])])
def verify_sources(batch):
    if any(b.get('posting_reference')for b in batch.get('bills',[]))and not batch.get('receipt_reference_reviews'):
        raise ValueError('A separate receipt reference requires its confirmed source review.')
    for s in batch['sources']:
        try:actual=hashlib.sha256(Path(s['path']).read_bytes()).hexdigest()
        except OSError:raise ValueError('Close/save the Excel workbook and attach it again: '+Path(s['path']).name)from None
        if actual!=s['sha256']:raise ValueError('Source changed. Attach and review the current report again: '+Path(s['path']).name)
    if batch.get('receipt_reference_reviews'):
        source=next(s['path']for s in batch['sources']if s['role']=='receipts')
        parsed=_read_receipts(source,batch['company'],batch['guid'],batch['receipt_reference_reviews'])
        expected={b['receipt_number']:_receipt_bill(batch['company'],batch['guid'],b)for b in parsed['bills']}
        for bill in batch['bills']:
            original=expected.get(bill['grr'])
            if original is None or any(bill.get(k)!=v for k,v in original.items()):
                raise ValueError('Reviewed receipt reference or source values changed. Attach the reports again.')

def _read_receipts(path,company,guid,records=None):
    if not records:return _read_report(path,'Receipt Register',inspect_receipts)
    from receipt_references import resolve
    return _read_report(path,'Receipt Register',lambda p:resolve(inspect_receipts(p),records,company,guid))

def _read_report(path, role, parser):
    name=Path(path).name
    try:
        result=parser(path)
    except PermissionError:
        raise ValueError(f'{name} is busy. Save and close it in Excel, then attach it again.') from None
    except (OSError,BadZipFile,ValueError) as error:
        raise ValueError(f'{role} ({name}): {error}') from None
    if result['valid']:
        return result
    details=[f"GRR {b['receipt_number'] or '(missing)'}: {error}"
             for b in result.get('bills',[]) for error in b['errors']]
    details.extend(row['reason'] for row in result.get('orphan_rows',[]))
    details.extend(f"Supplier {s['supplier_name']}: {error}"
                   for s in result.get('supplier_controls',[]) for error in s['errors']
                   if error!='Supplier includes a receipt that needs checking.')
    details.extend(result['errors'])
    shown='\n'.join(details[:8])
    if len(details)>8:
        shown+=f'\n{len(details)-8} more checks need review.'
    raise ValueError(f'{role} ({name})\n{shown}')

def _receipt_bill(company,guid,bill):
    identity=[company,guid,bill['supplier_code'],bill['bill_number'],str(fiscal_year(bill['bill_date']))]
    if bill.get('identity_grr'):identity+=['separate-receipt',bill['identity_grr']]
    key=digest(identity)[:24]
    copied=dict(id=key,supplier=bill['supplier_name'],supplier_code=bill['supplier_code'],invoice=bill['bill_number'],invoice_date=bill['bill_date'],date=bill['receipt_date'],grr=bill['receipt_number'],type=bill['receipt_type'],total=bill['local_value_total'],items=[])
    if bill.get('posting_reference'):copied['posting_reference']=bill['posting_reference']
    if bill.get('charge_notes'):
        copied['charge_notes']=bill['charge_notes']
    counts=Counter()
    for x in bill['items']:
        code=x['item_code'];counts[code]+=1
        copied['items'].append(dict(id=key+':'+code+':'+str(counts[code]),code=code,description=x['description'],unit=x['uom'],quantity=x['quantity'],value=x['value'],department=x.get('department_hint',''),source_rows=x['source_rows']))
    return copied

def attached_earlier_bills(batch,through):
    verify_sources(batch)
    receipt=next(s['path'] for s in batch['sources'] if s['role']=='receipts')
    result=_read_receipts(receipt,batch['company'],batch['guid'],batch.get('receipt_reference_reviews'))
    verify_sources(batch)
    return [_receipt_bill(batch['company'],batch['guid'],b) for b in result['bills'] if b['receipt_date']<=through]

def _bill_review_path(data,batch,bill,folder):
    return Path(data)/folder/company_key(batch['company'],batch['guid'])/(bill['id']+'.json')

def _read_bill_review(data,batch,bill,folder):
    path=_bill_review_path(data,batch,bill,folder)
    if path.exists():
        return json.loads(path.read_text(encoding='utf-8'))
    return None

def _write_bill_review(data,batch,bill,folder,record):
    target=_bill_review_path(data,batch,bill,folder)
    target.parent.mkdir(parents=True,exist_ok=True)
    with NamedTemporaryFile(mode='w',encoding='utf-8',dir=target.parent,delete=False) as f:
        temporary=Path(f.name)
        json.dump(record,f,indent=2,ensure_ascii=False)
    try:
        temporary.replace(target)
    finally:
        temporary.unlink(missing_ok=True)

def _verify_review_bill(batch,bill):
    verify_sources(batch)
    if bill not in batch['bills'] or not re.fullmatch(r'[0-9a-f]{24}',bill['id']):
        raise ValueError('Select the receipt from the attached reports.')

def _invoice_source(bill):
    return [bill[k] for k in ('supplier_code','invoice','invoice_date','date','grr','total')]

def read_invoice_date_review(data,batch,bill):
    return _read_bill_review(data,batch,bill,'stock_workflow_invoice_dates')

def invoice_date_reviews(data,batch):
    return {bill['id']:review for bill in batch['bills']
            if (review:=read_invoice_date_review(data,batch,bill))}

def received_order_reviews(data,batch):
    return {bill['id']:review for bill in batch['bills']
            if(review:=_read_bill_review(data,batch,bill,'stock_workflow_received_orders'))}

def reviewed_received_order(batch,bill,review):
    if not re.fullmatch(r'Purchase Order(?:\s*\(\d+\))?',bill['type'],re.I):
        raise ValueError('Only a received Purchase Order GRR can use this invoice review.')
    if not review or review.get('company')!=batch['company']or review.get('guid')!=batch['guid']or review.get('source')!=bill_source_hash(bill):
        raise ValueError('Review the received PO invoice and confirm its final supplier invoice and goods received.')
    if review.get('final_invoice')is not True or review.get('goods_received')is not True or not str(review.get('evidence')or'').strip():
        raise ValueError('The final supplier invoice and goods received must both be confirmed.')
    return review

def save_received_order_review(data,batch,bill,evidence,final_invoice,goods_received):
    _verify_review_bill(batch,bill)
    record=dict(company=batch['company'],guid=batch['guid'],source=bill_source_hash(bill),evidence=str(evidence).strip(),
        final_invoice=final_invoice,goods_received=goods_received)
    reviewed_received_order(batch,bill,record)
    _write_bill_review(data,batch,bill,'stock_workflow_received_orders',record)
    return record

def _validate_invoice_date(invoice_date,receipt_date):
    try:
        if date.fromisoformat(invoice_date).isoformat()!=invoice_date:
            raise ValueError
    except ValueError:
        raise ValueError('Enter the supplier invoice date as YYYY-MM-DD.') from None
    if fiscal_year(invoice_date)!=fiscal_year(receipt_date):
        raise ValueError('The invoice and receipt are in different financial years. Check both years before entering the bill.')
    if invoice_date>receipt_date and invoice_date[:7]!=receipt_date[:7]:
        raise ValueError('The invoice is dated after the receipt in a later month. Review the supplier invoice and receipt dates.')

def reviewed_invoice_date(bill,review):
    actual=bill['invoice_date']
    if review and actual!=review['invoice_date']:
        if review['source']!=_invoice_source(bill):
            raise ValueError('The receipt details changed after the invoice date was verified. Review the supplier invoice date again.')
        actual=review['invoice_date']
    _validate_invoice_date(actual,bill['date'])
    if fiscal_year(actual)!=fiscal_year(bill['invoice_date']):
        raise ValueError('Changing the invoice financial year requires a separate duplicate review.')
    return actual

def save_invoice_date_review(data,batch,bill,invoice_date,evidence):
    _verify_review_bill(batch,bill)
    evidence=evidence.strip()
    if not evidence:
        raise ValueError('Identify the supplier invoice used to verify the date.')
    record=dict(source=_invoice_source(bill),invoice_date=invoice_date,evidence=evidence)
    reviewed_invoice_date(bill,record)
    _write_bill_review(data,batch,bill,'stock_workflow_invoice_dates',record)
    return record

def freight_reviews(data,batch):
    return {bill['id']:review for bill in batch['bills']
            if (review:=_read_bill_review(data,batch,bill,'stock_workflow_freight'))}

def printed_freight(bill):
    notes=[D(note['amount']) for note in bill.get('charge_notes',[]) if note['label']=='FRC']
    if len(notes)!=1 or notes[0]<=0:
        raise ValueError('This receipt must have one positive FRC note before you can review freight.')
    return notes[0]

def proportional_freight(bill):
    amount=printed_freight(bill)
    total=D(bill['total'])
    gross=D(0)
    allocated=D(0)
    shares={}
    for row in bill['items']:
        gross+=D(row['value'])
        cumulative=(amount*gross/total).quantize(D('.01'))
        shares[row['id']]=money(cumulative-allocated)
        allocated=cumulative
    return shares

def reviewed_freight(bill,review):
    amount=printed_freight(bill)
    if review['source']!=_invoice_source(bill) or D(review['amount'])!=amount:
        raise ValueError('The receipt or freight changed after review. Confirm the supplier payable again.')
    total=D(bill['total'])
    included=review.get('included') is True
    if included and amount>=total:
        raise ValueError('Included freight must be less than the receipt total.')
    if D(review['payable'])!=(total if included else total+amount) or not review['ledger']:
        raise ValueError('Confirm the final supplier payable and freight ledger.')
    if 'item_freight' in review:
        shares=review['item_freight']
        if not included or review.get('item_source')!=bill_source_hash(bill) or set(shares)!={x['id'] for x in bill['items']}:
            raise ValueError('The receipt items changed. Open Review freight and confirm the split again.')
        allocated=D(0)
        for row in bill['items']:
            try:share=D(str(shares[row['id']]).strip())
            except InvalidOperation:raise ValueError('Enter the freight per item in rupees and paise.') from None
            if not share.is_finite() or not 0<=share<D(row['value']) or D(money(share))!=share:
                raise ValueError('Each freight amount must be in paise, zero or more, and below the item value.')
            allocated+=share
        if allocated!=amount:
            raise ValueError('Item freight amounts must total ₹'+money(amount)+'.')
    return review

def save_freight_review(data,batch,bill,payable,ledger,cost_centre,item_freight=None):
    _verify_review_bill(batch,bill)
    amount=printed_freight(bill)
    try:payable=D(str(payable).strip().replace(',',''))
    except InvalidOperation:raise ValueError('Enter the final supplier payable as a number.') from None
    total=D(bill['total'])
    if not payable.is_finite() or payable not in (total,total+amount):
        raise ValueError('The supplier payable must equal the receipt total or the receipt total plus freight.')
    record=dict(source=_invoice_source(bill),amount=money(amount),payable=money(payable),
                ledger=ledger.strip(),cost_centre=cost_centre.strip())
    if payable==total:record['included']=True
    if item_freight is not None:
        record.update(item_source=bill_source_hash(bill),item_freight=item_freight)
    reviewed_freight(bill,record)
    _write_bill_review(data,batch,bill,'stock_workflow_freight',record)
    return record

def attach_reports(first,second,company,guid,date_filter=None,receipt_reviews=None):
    """Recognize report roles by their headers and run both full validators."""
    if Path(first).resolve()==Path(second).resolve():
        raise ValueError('Choose two different workbooks, one Receipt Register and one dated Issue Register.')
    reports={}
    for path in (first,second):
        name=Path(path).name
        try:
            sheets=_sheet_rows(path)
        except (OSError,BadZipFile,ValueError) as error:
            raise ValueError(f'Cannot read IDS report {name}: {error}') from None
        receipt=any(receipt_header(rows) is not None for _,rows,_ in sheets)
        issue=any(issue_headers(rows) for _,rows,_ in sheets)
        if receipt==issue:
            raise ValueError(f'{name}: choose an original IDS Receipt Register or dated Issue Register with its original headings.')
        role='Receipt Register' if receipt else 'Dated Issue Register'
        if role in reports:
            raise ValueError(f'Both selected files are {role} reports. Choose one Receipt Register and one dated Issue Register.')
        reports[role]=path
    return load_batch(reports['Receipt Register'],reports['Dated Issue Register'],company,guid,date_filter,**({'receipt_reviews':receipt_reviews}if receipt_reviews else{}))

def apply_review_dates(batch,date_filter):
    """Apply a different range to the same source bytes."""
    verify_sources(batch)
    sources={source['role']:source for source in batch['sources']}
    selected=load_batch(sources['receipts']['path'],sources['issues']['path'],batch['company'],batch['guid'],date_filter,**({'receipt_reviews':batch['receipt_reference_reviews']}if batch.get('receipt_reference_reviews')else{}))
    if any(source['sha256']!=sources[source['role']]['sha256'] for source in selected['sources']):
        raise ValueError('The reports changed while applying review dates. Attach them again.')
    return selected

def load_batch(receipts_path,issues_path,company,guid,date_filter=None,receipt_reviews=None):
    if not company or not guid:raise ValueError('Load the verified company profile first.')
    if Path(receipts_path).resolve()==Path(issues_path).resolve():
        raise ValueError('Choose two different workbooks. Select the Receipt Register first and the dated Issue Register second.')
    if date_filter:
        start,end=date_filter['from'],date_filter['to']
        try:
            if date.fromisoformat(start).isoformat()!=start or date.fromisoformat(end).isoformat()!=end or start>end:
                raise ValueError
        except ValueError:
            raise ValueError('Enter both review dates in YYYY-MM-DD order, or leave both blank for the full reports.') from None
        if start[:7]!=end[:7]:
            raise ValueError('Choose review dates within one month.')
    sources=[]
    for role,path in [('receipts',receipts_path),('issues',issues_path)]:
        source=Path(path).resolve()
        try:
            fingerprint=hashlib.sha256(source.read_bytes()).hexdigest()
        except OSError:
            raise ValueError(f'Cannot read {source.name}. Save and close it in Excel, then attach the report again.') from None
        sources.append(dict(role=role,path=str(source),sha256=fingerprint))
    a=_read_receipts(receipts_path,company,guid,receipt_reviews)
    b=_read_report(issues_path,'Dated Issue Register',inspect_issues)
    receipts,issues=a['bills'],b['rows']
    batch=dict(schema=1,company=company,guid=guid,sources=sources,bills=[],issues=issues,supplier_total=a['total'],issue_total=b['total'])
    if date_filter:
        receipts=[bill for bill in receipts if start<=bill['receipt_date']<=end]
        issues=[row for row in issues if start<=row['date']<=end]
        batch.update(date_filter=dict(date_filter),issues=issues,
                     supplier_total=money(sum(D(bill['local_value_total']) for bill in receipts)),
                     issue_total=money(sum(D(row['value']) for row in issues)),
                     outside_range=dict(receipts=len(a['bills'])-len(receipts),issues=len(b['rows'])-len(issues)))
    batch['bills']=[_receipt_bill(company,guid,bill) for bill in receipts]
    if a.get('reference_reviews'):batch['receipt_reference_reviews']=a['reference_reviews']
    days=[b['date']for b in batch['bills']]+[x['date']for x in batch['issues']]
    if not days:raise ValueError('No receipts or issues fall within these review dates.')
    if len({d[:7]for d in days})!=1:raise ValueError('Review one month of receipt and issue dates at a time.')
    batch.update(month=days[0][:7],period={'from':min(days),'to':max(days)})
    if len({b['id']for b in batch['bills']})!=len(batch['bills']):raise ValueError('The same supplier invoice appears in more than one receipt. Review split receipts before posting.')
    for x in batch['issues']:x['id']=digest([x['date'],x['store'],x['department'],x['reference'],x['code'],x['unit'],x['source_row']])[:24]
    verify_sources(batch);return batch

def _active_path(data,company,guid):
    return Path(data)/'stock_active_reviews'/(company_key(company,guid)+'.json')


def _snapshot_reports(data,batch):
    sources=deepcopy(batch['sources'])
    for entry in sources:
        path=Path(entry['path'])
        contents=path.read_bytes()
        if hashlib.sha256(contents).hexdigest()!=entry['sha256']:
            raise ValueError('Source changed before archiving. Reattach it.')
        snapshot=Path(data)/'stock_workflow_sources'/entry['sha256']/path.name
        snapshot.parent.mkdir(parents=True,exist_ok=True)
        if not snapshot.exists():
            with NamedTemporaryFile(dir=snapshot.parent,delete=False) as stream:
                temporary=Path(stream.name)
                stream.write(contents)
            try:temporary.replace(snapshot)
            finally:temporary.unlink(missing_ok=True)
        if snapshot.read_bytes()!=contents:
            raise ValueError('Saved source snapshot differs. Review it before continuing.')
        entry['original_path']=entry.get('original_path',entry['path'])
        entry['path']=str(snapshot)
    return sources


def remember_active_review(data,batch):
    """Persist the current source selection even before a mapping is edited."""
    company,guid=batch['company'],batch['guid']
    record={k:deepcopy(batch[k]) for k in ('company','guid','date_filter','backdated_review',
            'receipt_reference_reviews','review_seed') if k in batch}
    record['sources']=_snapshot_reports(data,batch)
    path=_active_path(data,company,guid)
    path.parent.mkdir(parents=True,exist_ok=True)
    with NamedTemporaryFile(mode='w',encoding='utf-8',dir=path.parent,delete=False) as stream:
        temporary=Path(stream.name)
        json.dump(record,stream,ensure_ascii=False)
    try:temporary.replace(path)
    finally:temporary.unlink(missing_ok=True)


def _restore_source_review(b,company,guid):
    verify_sources(dict(b,bills=[]))
    sources={s['role']:s for s in b['sources']}
    options={'receipt_reviews':b['receipt_reference_reviews']} if b.get('receipt_reference_reviews') else {}
    batch=load_batch(sources['receipts']['path'],sources['issues']['path'],
                     company,guid,b.get('date_filter'),**options)
    for entry in batch['sources']:
        prior=sources[entry['role']]
        if entry['sha256']!=prior['sha256']:
            raise ValueError('Saved source changed while reopening the reports. Attach the original reports.')
        if prior.get('original_path'):entry['original_path']=prior['original_path']
    if b.get('backdated_review'):
        from stock_backdated import restore
        batch=restore(batch,b['backdated_review'])
    if b.get('review_seed'):batch['review_seed']=b['review_seed']
    return batch


def load_saved_review(data,company,guid):
    active=_active_path(data,company,guid)
    if active.is_file():
        record=json.loads(active.read_text(encoding='utf-8'))
        if (record.get('company'),record.get('guid'))!=(company,guid):
            raise ValueError('The saved active review belongs to another company.')
        return _restore_source_review(record,company,guid)
    saved=Path(data)/'stock_workflow_batches'/company_key(company,guid)
    for p in sorted(saved.glob('*.json'),key=lambda p:p.stat().st_mtime,reverse=True):
        record=json.loads(p.read_text(encoding='utf-8'));b=record.get('batch',{})
        if(b.get('company'),b.get('guid'))!=(company,guid):continue
        sources={s['role']:s for s in b.get('sources',[])}
        if set(sources)!={'receipts','issues'}:continue
        if b.get('backdated_review'):
            from stock_backdated import full_report, restore
            return restore(full_report(b), b['backdated_review'])
        verify_sources(b)
        args=(sources['receipts']['path'],sources['issues']['path'],company,guid)
        options={'receipt_reviews':b['receipt_reference_reviews']}if b.get('receipt_reference_reviews')else{}
        return load_batch(*args,b['date_filter'],**options) if b.get('date_filter') else load_batch(*args,**options)
    folder=Path(data)/'stock_workflow_reviews'/company_key(company,guid)
    candidates=sorted(folder.glob('*.json'),key=lambda p:p.stat().st_mtime,reverse=True)
    if not candidates:raise ValueError('No saved source review. Attach the receipt and dated issue reports.')
    for p in candidates:
        r=json.loads(p.read_text(encoding='utf-8'))
        if r.get('company')!=company or r.get('company_guid')!=guid:continue
        sources={}
        for s in r['sources']:
            q=Path(s.get('snapshot',s['path']))
            if hashlib.sha256(q.read_bytes()).hexdigest()!=s['sha256']:raise ValueError('Saved source snapshot changed. Reattach the original reports.')
            sources['receipts'if 'Receipt'in q.name else'issues']=str(q)
        batch=load_batch(sources['receipts'],sources['issues'],company,guid)
        batch['review_seed']=r;return batch
    raise ValueError('No saved source review belongs to this company.')

def matching_reviews(batch,data):
    """Yield saved decisions only for the exact source bytes and parsed rows."""
    sources=sorted((s['role'],s['sha256']) for s in batch['sources'])
    folder=Path(data)/'stock_workflow_batches'/company_key(batch['company'],batch['guid'])
    for path in sorted(folder.glob('*.json'),key=lambda p:p.stat().st_mtime,reverse=True):
        review=json.loads(path.read_text(encoding='utf-8'))
        saved=review.get('batch',{})
        if (saved.get('company'),saved.get('guid'))!=(batch['company'],batch['guid']):
            continue
        if sorted((s['role'],s['sha256']) for s in saved.get('sources',[]))!=sources:
            continue
        if saved.get('bills')==batch['bills'] and saved.get('issues')==batch['issues']:
            yield review

def defaults(batch,data,maps,masters=None):
    """Reuse only company-bound item/account matches; CAPEX stays invoice-specific."""
    settings_path=Path(data)/'stock_workflow_settings'/(company_key(batch['company'],batch['guid'])+'.json')
    settings=json.loads(settings_path.read_text(encoding='utf-8'))if settings_path.exists()else{}
    if settings and (settings.get('company'),settings.get('guid'))!=(batch['company'],batch['guid']):raise ValueError('Stock settings belong to another company.')
    settings=deepcopy(settings);settings.update(company=batch['company'],guid=batch['guid'])
    settings.setdefault('items',{});settings.setdefault('suppliers',{});settings.setdefault('expense_groups',{});settings.setdefault('departments',{});settings['suppliers']={**maps.get('supplier_aliases',{}),**settings['suppliers']}
    settings.setdefault('invoice_choices',{})
    settings.setdefault('contexts',{});settings.setdefault('issue_choices',{})
    orders=received_order_reviews(data,batch)
    if orders:settings['received_order_reviews']=orders
    else:settings.pop('received_order_reviews',None)
    invoice_dates=invoice_date_reviews(data,batch)
    if invoice_dates:settings['invoice_dates']=invoice_dates
    else:settings.pop('invoice_dates',None)
    freight=freight_reviews(data,batch)
    if freight:settings['freight_reviews']=freight
    else:settings.pop('freight_reviews',None)
    decisions=dict(lines={},confirmed_totals=False,actual_use=False,gross_cost=False)
    store_accounts={};code_stores=defaultdict(set);opening_dates=[]
    for p in (Path(data)/'stock_openings'/company_key(batch['company'],batch['guid'])).glob('*.json'):
        o=json.loads(p.read_text(encoding='utf-8'))
        if(o.get('company'),o.get('company_guid'))!=(batch['company'],batch['guid'])or not o.get('valid'):raise ValueError('Saved opening belongs to another company or needs review.')
        opening_dates.append(o['opening_date'])
        if o.get('opening_date','')>batch['period']['from']:continue
        for f in o['files']:
            store_accounts[f['store']]=f['ledger']
            for x in f['rows']:code_stores[x['code'].split('-')[0]].add(f['store'])
    if opening_dates:
        batch['minimum_date']=min(opening_dates)
        if batch['period']['from']<batch['minimum_date']:raise ValueError('This stock workflow starts on '+batch['minimum_date']+'. Earlier purchases and issues are excluded.')
    seeded=batch.get('review_seed',{})
    if seeded and {s['sha256']for s in batch['sources']}!={s['sha256']for s in seeded['sources']}:seeded={}
    seed_capex=seeded.get('user_decisions',{}).get('capex_overrides_expense_for_named_bills',{})
    if seeded:decisions.update(confirmed_totals=seeded['user_decisions'].get('grr_totals_are_final_supplier_payables')is True,actual_use=seeded['user_decisions'].get('all_issue_rows_are_actual_use')is True,gross_cost=seeded['user_decisions'].get('tax_treatment')=='User confirmed full bill cost; no separate input GST')
    live_items=masters.get('items',[])if masters else[];live_ledgers=set(masters.get('ledgers',{}))if masters else set()
    pairs=direct_links(batch);issue_by_id={x['id']:x for x in batch['issues']}
    policy = company_policy(maps, batch['guid'])
    for b in batch['bills']:
        if b['supplier']not in settings['suppliers']and live_ledgers:
            found=[n for n in live_ledgers if re.sub('[^a-z0-9]','',n.lower())==re.sub('[^a-z0-9]','',b['supplier'].lower())]
            if len(found)==1:settings['suppliers'][b['supplier']]=found[0]
        for x in b['items']:
            i=deepcopy(settings['items'].get(x['code'],{}));i.pop('inventory',None);i.pop('expense',None)
            related=[z for z in batch['issues']if z['code']==x['code']and z['date']==b['date']and z['unit']==x['unit']]
            department=issue_by_id[pairs[x['id']]]['department']if x['id']in pairs else x['department']
            if x['id']in pairs:i['store']=issue_by_id[pairs[x['id']]]['store']
            stores={z['store']for z in related}or code_stores[x['code']]
            if not i.get('store')and len(stores)==1:i['store']=next(iter(stores))
            i.setdefault('inventory',store_accounts.get(i.get('store'))or maps.get('inventory_groups',{}).get(x['code'][:3],''))
            i.setdefault('expense',settings['expense_groups'].get(x['code'][:3],maps.get('consumption_expenses',{}).get(x['code'][:3],'')))
            found=[n['name']for n in live_items if re.match('^'+re.escape(x['code'])+r'(?:-\d+)? - ',n['name'])and n['unit']==x['unit']]
            i.setdefault('item',found[0]if len(found)==1 else x['code']+' - '+x['description'])
            i.update(settings['contexts'].get(context_key(x,i.get('store',''),department),{}));i['_department']=department
            if x['id'] in pairs:
                expense = posting_expense(policy, issue_by_id[pairs[x['id']]], i.get('expense',''))
                if expense:
                    i['expense'] = expense
            i.update(treatment='Inventory',asset='')
            cap=seed_capex.get(b['invoice'])
            if cap and cap['supplier']==b['supplier']and cap['value']==b['total']:i.update(treatment='CAPEX',asset=seeded['user_decisions']['capex_account'])
            prior=settings['invoice_choices'].get(b['id'],{})
            if prior.get('source_hash')==bill_source_hash(b)and x['id']in prior.get('lines',{}):
                i.update({k:v for k,v in prior['lines'][x['id']].items()if k in('treatment','asset','item','store','inventory','expense','cost_centre')})
            decisions['lines'][x['id']]=i
    receipt_items={}
    for b in batch['bills']:
        for x in b['items']:
            key=(x['code'],x['unit']);receipt_items.setdefault(key,decisions['lines'][x['id']]['item'])
            if decisions['lines'][x['id']]['item']not in{n['name']for n in live_items}:decisions['lines'][x['id']]['item']=receipt_items[key]
    for x in batch['issues']:
        i=deepcopy(settings['items'].get(x['code'],{}));i.pop('inventory',None);i.pop('expense',None);i['store']=x['store']
        centre=settings['departments'].get(x['department'],'')
        if not centre and masters:
            key=re.sub('[^a-z0-9]','',x['department'].casefold());matches=[n for n in masters.get('cost_centres',{})if re.sub('[^a-z0-9]','',n.casefold())==key]
            if len(matches)==1:centre=matches[0]
        i['cost_centre']=centre
        i.setdefault('inventory',store_accounts.get(x['store'])or maps.get('inventory_groups',{}).get(x['code'][:3],''));i.setdefault('expense',settings['expense_groups'].get(x['code'][:3],maps.get('consumption_expenses',{}).get(x['code'][:3],'')))
        found=[n['name']for n in live_items if re.match('^'+re.escape(x['code'])+r'(?:-\d+)? - ',n['name'])and n['unit']==x['unit']]
        i.setdefault('item',found[0]if len(found)==1 else receipt_items.get((x['code'],x['unit']),x['code']+' - '+x['description']))
        i.update(settings['contexts'].get(context_key(x,x['store'],x['department']),{}))
        expense = posting_expense(policy, x, i.get('expense',''))
        if expense:
            i['expense'] = expense
        i.update(settings['issue_choices'].get(issue_key(x),{}))
        i['_department']=x['department'];decisions['lines'].setdefault(x['id'],i)
    # Exact source bytes may reuse a previously reviewed CAPEX/actual-use
    # decision. New files, months and revised reports never inherit it.
    for review in matching_reviews(batch,data):
        decisions=deepcopy(review['decisions']);break
    return settings,decisions

def direct_links(batch):
    # Index the register once. Ambiguous matches still stay unlinked.
    result={};used=set();by_item=defaultdict(list)
    for row in batch['issues']:
        if not row.get('issue_return'):
            by_item[(row['date'],row['code'],row['unit'])].append(row)
    for b in batch['bills']:
        for x in b['items']:
            if not x['department']:continue
            candidates=by_item.get((b['date'],x['code'],x['unit']),())
            found=[z for z in candidates if z['id'] not in used and
                   (D(z['quantity']),D(z['value']))==(D(x['quantity']),D(x['value']))]
            if len(found)==1:result[x['id']]=found[0]['id'];used.add(found[0]['id'])
    return result

def grouped_direct_issues(batch, links):
    """Find one exact issue covering all direct receipt lines for an item on its date."""
    receipts=defaultdict(list);issues=defaultdict(list)
    for bill in batch['bills']:
        for row in bill['items']:
            receipts[(bill['date'],row['code'],row['unit'])].append((bill,row))
    for row in batch['issues']:
        issues[(row['date'],row['code'],row['unit'])].append(row)
    groups=[];used=set(links.values())
    for key,rows in receipts.items():
        candidates=issues.get(key,[])
        if len(rows)<2 or len(candidates)!=1:continue
        issue=candidates[0]
        if issue.get('issue_return') or issue['id'] in used:continue
        if any(row['id'] in links or not row['department'] or
               not re.fullmatch(r'Direct(?:\s*\([^)]*\))?',bill['type'],re.I) for bill,row in rows):continue
        if len({(bill['supplier_code'],row['department']) for bill,row in rows})!=1:continue
        if any(D(row['quantity'])<=0 or D(row['value'])<=0 for _,row in rows):continue
        if sum(D(row['quantity']) for _,row in rows)!=D(issue['quantity']):continue
        if sum(D(row['value']) for _,row in rows)!=D(issue['value']):continue
        groups.append((issue,[row['id'] for _,row in rows]))
    return groups


def capex_issue_links(batch, decisions, links):
    """Exclude a grouped issue only when every covered receipt shares one asset and store."""
    choices=decisions['lines']
    result={issue:dict(source=receipt,asset=choices[receipt].get('asset',''))
            for receipt,issue in links.items() if choices.get(receipt,{}).get('treatment')=='CAPEX'}
    for issue,receipts in grouped_direct_issues(batch,links):
        lines=[choices.get(receipt,{}) for receipt in receipts]
        selections={(line.get('treatment'),line.get('asset'),line.get('store')) for line in lines}
        if len(selections)!=1:continue
        treatment,asset,store=next(iter(selections))
        if treatment=='CAPEX' and asset and store==issue['store']:
            result[issue['id']]=dict(sources=receipts,asset=asset,store=store)
    return result


def prepare(batch,settings,decisions,masters,scope,issue_values=None):
    issue_values=issue_values or {}
    eligible={x['id'] for x in batch['issues'] if not x.get('issue_return')}
    if set(issue_values)-eligible:raise ValueError('A reviewed cost does not match the original issue rows.')
    """Build financial and quantity steps together; no request is sent here."""
    verify_sources(batch);errors=[];documents=[];missing={};links=direct_links(batch);asset_issues=capex_issue_links(batch,decisions,links);ledgers=masters['ledgers'];items={x['name']:x for x in masters['items']};units=set(masters['units']);stores=set(masters['stores'])
    capital_receipts={receipt for entry in asset_issues.values() for receipt in entry.get('sources',[entry.get('source')])}
    if batch.get('minimum_date')and batch['period']['from']<batch['minimum_date']:raise ValueError('Source dates are before the confirmed stock workflow opening.')
    if not decisions.get('confirmed_totals'):errors.append('Confirm final supplier invoice amounts and any reviewed freight.')
    if not decisions.get('gross_cost'):errors.append('Confirm full bill cost with no separate input GST for these reports.')
    if not decisions.get('actual_use'):errors.append('Confirm the issue register is actual use, rather than department stock transfers.')
    # Classifications and displayed totals remain complete even while a
    # supplier/account is unmatched. Never show only the ready subset as total.
    for x in [x for b in batch['bills']for x in b['items']if decisions['lines'].get(x['id'],{}).get('treatment')!='CAPEX']+[x for x in batch['issues']if x['id']not in asset_issues]:
        m=decisions['lines'].get(x['id'],{});n=m.get('item','')
        if n and n not in items:missing[n]=dict(name=n,unit=x['unit'],code=x['code'])
    def ledger(name,label):
        if name not in ledgers:raise ValueError('Choose an existing '+label+' account.')
        return name
    def movement(x,m,store_override=None):
        name=m.get('item','');store=store_override or m.get('store','')
        if not name:raise ValueError('Match the Tally stock item.')
        if store not in stores:raise ValueError('Choose an existing stock location.')
        if x['unit']not in units:raise ValueError('Unit '+x['unit']+' is missing in Tally; no conversion is assumed.')
        value=D(x['value'])
        if x.get('issue_return'):
            if value>=0:raise ValueError('Issue returns require a negative source value.')
            value=-value
        if value<=0 or D(x['quantity'])<=0:raise ValueError('Stock movements require positive quantities and a positive valuation.')
        if D(x['quantity'])!=D(x['quantity']).quantize(D(1).scaleb(-masters['units'][x['unit']])):raise ValueError('Quantity exceeds the existing unit decimal precision.')
        if name in items and items[name]['unit']!=x['unit']:raise ValueError('Source and Tally units differ; no conversion is assumed.')
        if name not in items:missing[name]=dict(name=name,unit=x['unit'],code=x['code'])
        return dict(item=name,store=store,unit=x['unit'],quantity=x['quantity'],value=money(value))
    def step(kind,day,reference,entries=None,stock=None,party='',invoice_date=''):
        return dict(kind=kind,date=day,reference=reference,entries=entries or[],stock=stock or[],party=party,invoice_date=invoice_date)
    def cost(allocations,account,m,amount):
        if not ledgers[account].get('cost_centres'):return
        centre=m.get('cost_centre','');native=masters.get('cost_centres',{}).get(centre)
        if not native:raise ValueError('Choose the Tally cost centre for this department; '+account+' requires allocation.')
        if native['category']not in masters.get('cost_categories',{}):raise ValueError('Cost centre category changed. Refresh Tally lists.')
        allocations[(account,native['category'],centre)]+=amount
    def accounts(debits,credits,allocations=None):
        entries=sorted([dict(ledger=k,amount=money(-v))for k,v in debits.items()if v]+[dict(ledger=k,amount=money(v))for k,v in credits.items()if v],key=lambda x:x['ledger'])
        for e in entries:
            a=[dict(category=cat,name=centre,amount=money(value))for(account,cat,centre),value in(allocations or{}).items()if account==e['ledger']and value]
            if a:
                if sum((D(x['amount'])for x in a),D(0))!=D(e['amount']):raise ValueError('Cost centre allocations do not equal the account amount.')
                e['cost_allocations']=sorted(a,key=lambda x:(x['category'],x['name']))
        return entries
    for b in batch['bills']:
        capex=sum((D(x['value'])for x in b['items']if decisions['lines'].get(x['id'],{}).get('treatment')=='CAPEX'),D(0))
        doc=dict(id='P'+b['id'],label=b['supplier']+' / '+b['invoice'],kind='Purchase',date=b['date'],steps=[],errors=[],capex=money(capex));debits=defaultdict(lambda:D(0));stock=[];allocations=defaultdict(lambda:D(0))
        try:
            invoice_date=reviewed_invoice_date(b,settings.get('invoice_dates',{}).get(b['id']))
            payable=D(b['total'])
            shares={}
            freight=settings.get('freight_reviews',{}).get(b['id'])
            if not freight and any(note['label']=='FRC' and D(note['amount'])!=0 for note in b.get('charge_notes',[])):
                raise ValueError('Select this bill and choose Review freight. Confirm the full supplier invoice total before saving.')
            if freight:
                freight=reviewed_freight(b,freight)
                payable=D(freight['payable'])
                if freight.get('included') is True:
                    shares=freight.get('item_freight',{})
                    if shares:
                        capex-=sum(D(shares[x['id']]) for x in b['items'] if decisions['lines'].get(x['id'],{}).get('treatment')=='CAPEX')
                    elif all(decisions['lines'].get(x['id'],{}).get('treatment')=='CAPEX' for x in b['items']):
                        capex-=D(freight['amount'])
                    elif len(b['items'])!=1:
                        raise ValueError('Select an item on this supplier bill and open Review freight to confirm the freight for each item.')
                    doc['capex']=money(capex)
                    doc['freight_included']=True
                doc['freight']=freight['amount']
            party=ledger(settings['suppliers'].get(b['supplier'],''),'supplier')
            if ledgers[party].get('parent')!='Sundry Creditors':raise ValueError('Supplier must use its existing Sundry Creditors account; no cash payment is inferred.')
            if ledgers[party].get('cost_centres'):raise ValueError('This supplier account requires a non-revenue cost allocation. Review it in Tally before posting.')
            if not re.fullmatch(r'Direct(?:\s*\([^)]*\))?',b['type'],re.I):
                reviewed_received_order(batch,b,settings.get('received_order_reviews',{}).get(b['id']))
            for x in b['items']:
                m=decisions['lines'].get(x['id'],{})
                value=D(x['value'])-D(shares.get(x['id'],'0'))
                if m.get('treatment')not in('Inventory','CAPEX'):raise ValueError('Choose Inventory or CAPEX for every receipt line.')
                if m.get('treatment')=='CAPEX':
                    target=ledger(m.get('asset',''),'asset')
                    if ledgers[target].get('parent')!='Fixed Assets':raise ValueError('CAPEX requires a Fixed Assets ledger.')
                    if x['id'] not in capital_receipts and any(z['code']==x['code']for z in batch['issues']):raise ValueError('CAPEX item has an ambiguous issue quantity/value. Review its asset use before posting.')
                else:
                    target=ledger(m.get('inventory',''),'inventory');stock.append(movement(x,m))
                    if shares:stock[-1]['value']=money(value)
                    if ledgers[target].get('parent')!='INVENTORYS':raise ValueError('Choose an existing INVENTORYS asset account for store stock.')
                if target==party:raise ValueError('Supplier and receiving account must differ.')
                debits[target]+=value
                cost(allocations,target,m,-value)
            reviewed_shares=sum((D(v) for v in shares.values()),D(0))
            if sum(debits.values(),D(0))+reviewed_shares!=D(b['total']):raise ValueError('Item values do not equal the supplier bill total.')
            if freight:
                target=ledger(freight['ledger'],'freight expense')
                if ledgers[target].get('parent') in ('Fixed Assets','INVENTORYS','Sundry Creditors'):
                    raise ValueError('Choose an existing freight expense ledger.')
                amount=D(freight['amount'])
                if freight.get('included') is True and not shares:
                    if len(debits)!=1:
                        raise ValueError('Included freight requires a single asset ledger for this receipt.')
                    asset=next(iter(debits))
                    debits[asset]-=amount
                    if stock:
                        stock[0]['value']=money(D(stock[0]['value'])-amount)
                    if ledgers[asset].get('cost_centres'):
                        asset_allocations=[key for key in allocations if key[0]==asset]
                        if len(asset_allocations)!=1:
                            raise ValueError('Included freight requires one asset cost centre for this receipt.')
                        allocations[asset_allocations[0]]+=amount
                debits[target]+=amount
                cost(allocations,target,freight,-amount)
            doc['steps'].append(step('Purchase',b['date'],b.get('posting_reference',b['invoice']),accounts(debits,{party:payable},allocations),party=party,invoice_date=invoice_date))
            if stock:doc['steps'].append(step('Stock In',b['date'],'BBS-IN-'+doc['id'],stock=stock))
            doc['capex']=money(capex)
            doc['narrations']=stock_narration.purchase(dict(b,invoice_date=invoice_date,total=money(payable)),decisions,doc['steps'],freight)
        except (ValueError,KeyError)as e:doc['errors'].append(str(e))
        documents.append(doc)
    groups=defaultdict(list)
    for x in batch['issues']:
        if x['id']not in asset_issues:
            key=(x['date'],x['store'],x['department'],x['reference'])
            if x.get('issue_return'):key+=('IRT',)
            groups[key].append(x)
    for key,rows in sorted(groups.items()):
        returned=len(key)==5
        identity=digest([batch['company'],batch['guid'],key])[:24];doc=dict(id='C'+identity,label=' / '.join(x for x in key if x),kind='Consumption',date=key[0],steps=[],errors=[]);debits=defaultdict(lambda:D(0));credits=defaultdict(lambda:D(0));stock=[];allocations=defaultdict(lambda:D(0))
        doc['issue_ids']=[x['id'] for x in rows]
        costs={x['id']:dict(source=x['value'],booked=issue_values[x['id']]) for x in rows if x['id'] in issue_values}
        if costs:
            doc['issue_costs']=costs
            rows=[dict(x,register_value=x['value'],value=issue_values[x['id']]) if x['id'] in costs else x for x in rows]
        try:
            for x in rows:
                m=decisions['lines'].get(x['id'],{});inv=ledger(m.get('inventory',''),'inventory');expense=ledger(m.get('expense',''),'expense')
                if ledgers[inv].get('parent')!='INVENTORYS'or inv==expense or ledgers[expense].get('parent')in('Fixed Assets','INVENTORYS','Sundry Creditors'):raise ValueError('Choose separate inventory and expense accounts. CAPEX must be linked to its purchase.')
                stock.append(movement(x,m,x['store']));debits[expense]+=D(x['value']);credits[inv]+=D(x['value'])
                cost(allocations,expense,m,-D(x['value']));cost(allocations,inv,m,D(x['value']))
            if set(debits)&set(credits):raise ValueError('An inventory account is also used as an expense account.')
            doc['steps']=[step('Stock In' if returned else 'Stock Out',key[0],('BBS-RET-' if returned else 'BBS-OUT-')+doc['id'],stock=stock),step('Journal',key[0],('BBS-REV-' if returned else 'BBS-USE-')+doc['id'],accounts(debits,credits,allocations))]
            if returned:doc['steps'][1]['issue_return']=True
            doc['narrations']=(stock_narration.issue_return if returned else stock_narration.consumption)(key[:4],rows,decisions,doc['steps'])
        except (ValueError,KeyError)as e:doc['errors'].append(str(e))
        documents.append(doc)
    # Never post an issue when a source receipt has an unresolved mapping.
    for d in documents:
        d['hash']=digest([scope,batch['company'],batch['guid'],d['id'],d['steps']])
    freight_total=sum((D(d.get('freight','0')) for d in documents),D(0))
    extra_freight=sum((D(d.get('freight','0')) for d in documents if not d.get('freight_included')),D(0))
    purchases=D(batch['supplier_total'])+extra_freight
    totals=dict(purchases=money(purchases),source_issues=batch['issue_total'],capex=money(sum((D(d.get('capex','0'))for d in documents),D(0))))
    if freight_total:totals['freight']=money(freight_total)
    totals['inventory_receipts']=money(purchases-D(totals['capex'])-freight_total);totals['expenses']=money(sum((D(x['value'])for x in batch['issues']if x['id']not in asset_issues),D(0)))
    if issue_values:
        if set(issue_values).intersection(asset_issues):raise ValueError('An asset cannot be charged to consumption.')
        totals['expenses']=money(sum((D(issue_values.get(x['id'],x['value'])) for x in batch['issues'] if x['id'] not in asset_issues),D(0)))
    coverage=[]
    for day,store in sorted({(x['date'],x['store'])for x in batch['issues']}):
        rows=sorted((issue_key(x),'CAPEX:'+asset_issues[x['id']]['asset']if x['id']in asset_issues else'Consumption')for x in batch['issues']if(x['date'],x['store'])==(day,store))
        coverage.append(dict(date=day,store=store,hash=digest(rows)))
    result=dict(company=batch['company'],guid=batch['guid'],scope=scope,month=batch['month'],period=batch['period'],sources=batch['sources'],receipt_grrs=[b['grr']for b in batch['bills']],issue_coverage=coverage,documents=documents,errors=errors,missing_items=list(missing.values()),direct_links=links,asset_issue_links=asset_issues,totals=totals,signature=digest([batch,settings,decisions,scope]),invoice_dates=settings.get('invoice_dates',{}),freight_reviews=settings.get('freight_reviews',{}))
    if issue_values:result['signature']=digest([result['signature'],issue_values])
    if settings.get('received_order_reviews'):result['received_order_reviews']=settings['received_order_reviews']
    return result

def remember(data,batch,settings,decisions):
    verify_sources(batch);saved=deepcopy(settings)
    saved.pop('invoice_dates',None)
    saved.pop('freight_reviews',None)
    saved.pop('received_order_reviews',None)
    saved.setdefault('invoice_choices',{});saved.setdefault('contexts',{});saved.setdefault('issue_choices',{})
    for b in batch['bills']:
        saved['invoice_choices'][b['id']]=dict(source_hash=bill_source_hash(b),lines={x['id']:{k:v for k,v in decisions['lines'].get(x['id'],{}).items()if k in('treatment','asset','item','store','inventory','expense','cost_centre')}for x in b['items']})
        for x in b['items']:
            m=decisions['lines'].get(x['id'],{})
            if m.get('treatment')!='CAPEX':
                saved['items'][x['code']]={k:v for k,v in m.items()if k in('item','store')}
                saved['contexts'][context_key(x,m.get('store',''),m.get('_department',x['department']))]={k:v for k,v in m.items()if k in('item','inventory','expense','cost_centre')}
    for x in batch['issues']:
        m=decisions['lines'].get(x['id'],{})
        if m:
            saved['items'][x['code']]={**saved['items'].get(x['code'],{}),**{k:v for k,v in m.items()if k=='item'}}
            saved['contexts'][context_key(x,x['store'],x['department'])]={k:v for k,v in m.items()if k in('item','inventory','expense','cost_centre')}
            saved['issue_choices'][issue_key(x)]={k:v for k,v in m.items()if k in('item','inventory','expense','cost_centre')}
    folder=Path(data)/'stock_workflow_settings';folder.mkdir(exist_ok=True);p=folder/(company_key(batch['company'],batch['guid'])+'.json');temp=p.with_suffix('.tmp');temp.write_text(json.dumps(saved,indent=2,ensure_ascii=False),encoding='utf-8');temp.replace(p)
    # Retain exact classifications in this source review, never as future supplier defaults.
    folder=Path(data)/'stock_workflow_batches'/company_key(batch['company'],batch['guid']);folder.mkdir(parents=True,exist_ok=True)
    review_key=[batch['sources'],decisions]
    if batch.get('backdated_review'):review_key.append(batch['backdated_review'])
    if batch.get('date_filter'):review_key.append(batch['date_filter'])
    if settings.get('invoice_dates'):review_key.append(settings['invoice_dates'])
    if settings.get('freight_reviews'):review_key.append(settings['freight_reviews'])
    p=folder/(digest(review_key)+'.json')
    stored=deepcopy(batch)
    stored['sources']=_snapshot_reports(data,batch)
    if not p.exists():p.write_text(json.dumps(dict(batch=stored,settings=settings,decisions=decisions),indent=2,ensure_ascii=False),encoding='utf-8')
