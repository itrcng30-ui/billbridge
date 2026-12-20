"""Read-only item/expense consumption reports and explicit ABC ranking."""
from collections import Counter,defaultdict
from copy import deepcopy
from datetime import date,datetime
from decimal import Decimal as D,InvalidOperation
from pathlib import Path
import json

from stock_workflow import capex_issue_links,company_key,digest,direct_links,issue_key,verify_sources
from stock_backdated import _history
from stock_entry_reviews import expense_names


def period(start,end):
    try:
        if date.fromisoformat(start).isoformat()!=start or date.fromisoformat(end).isoformat()!=end or start>end:raise ValueError
    except ValueError:raise ValueError('Enter From and To dates in YYYY-MM-DD order.')from None
    return dict(start=start,end=end)


def _quantity(row):
    value=D(row['quantity'])
    if not value.is_finite()or value<=0:raise ValueError('A report source has an invalid quantity.')
    return value


def _source(row,choice,source='',**extra):
    value=D(row['value']);quantity=_quantity(row);returned=bool(row.get('issue_return'))
    if not value.is_finite()or (value>=0 if returned else value<0):raise ValueError('A report source has an invalid consumption/return value.')
    return dict(date=row['date'],store=row['store'],department=row['department'],cost_centre='',
                code=row['code'],description=row['description'],item=choice.get('item',''),unit=row['unit'],
                issued_qty=D(0)if returned else quantity,returned_qty=quantity if returned else D(0),net_qty=-quantity if returned else quantity,
                issued_value=D(0)if returned else value,returned_value=-value if returned else D(0),net_value=value,
                source_value=value,
                expense=choice.get('expense',''),inventory=choice.get('inventory',''),treatment='Issue return'if returned else'Consumption',
                posting='Review only',verification='Not checked live',journal_ref='',journal_number='',stock_ref='',stock_number='',
                source=source,sheet=row.get('sheet',''),source_row=row.get('source_row'),notes='',eligible=True,**extra)


def current_review(batch,decisions,start,end):
    dates=period(start,end);verify_sources(batch)
    capital=capex_issue_links(batch,decisions,direct_links(batch));ambiguous=set()
    linked={receipt for entry in capital.values() for receipt in entry.get('sources',[entry.get('source')])}
    for bill in batch['bills']:
        for row in bill['items']:
            choice=decisions['lines'].get(row['id'],{})
            if choice.get('treatment')=='CAPEX' and row['id'] not in linked:
                ambiguous.add((bill['date'],row['code']))
    source=next((Path(x.get('original_path',x['path'])).name for x in batch['sources']if x['role']=='issues'),'')
    rows=[]
    for item in batch['issues']:
        if not start<=item['date']<=end:continue
        choice=decisions['lines'].get(item['id'],{});row=_source(item,choice,source)
        row['cost_centre']=choice.get('cost_centre','')
        if item['id']in capital:
            row.update(treatment='CAPEX — excluded',expense='',eligible=False,issued_value=D(0),returned_value=D(0),net_value=D(0),notes='Asset use: '+capital[item['id']]['asset'])
        elif (item['date'],item['code'])in ambiguous:
            row.update(eligible=False,notes='CAPEX source link needs review before attributing expense.')
        elif not row['expense']or not row['inventory']or row['expense']==row['inventory']:
            row.update(eligible=False,notes='Match separate expense and inventory accounts first.')
        rows.append(row)
    notes=[f"The attached review covers {batch['period']['from']} to {batch['period']['to']}. Other dates are not included in this review source; use Posted history for recorded postings."]
    if not rows:notes.append('No issue/return rows in this review fall within the selected dates.')
    return _report(batch['company'],batch['guid'],'Current review',dates,rows,{},batch['sources'],notes)


def _report(company,guid,mode,dates,rows,docs,sources,notes=None):
    return dict(company=company,guid=guid,mode=mode,period=dates,rows=rows,documents=docs,
                generated=datetime.now().astimezone().isoformat(timespec='seconds'),verified_at='',
                protected_paths=sorted({str(Path(x[k]).resolve())for x in sources for k in('path','original_path')if x.get(k)}),notes=notes or[])


def _projection(item,store,unit,quantity,value):return(item,store,unit,D(quantity),abs(D(value)))


def _posted_costs(rows,choices,doc,stock):
    """Keep the register identity intact while proving each posted amount."""
    ids=doc.get('issue_ids')
    costs=doc.get('issue_costs',{})
    if (not isinstance(ids,list) or not all(isinstance(k,str) and k for k in ids)
            or len(ids)!=len(set(ids)) or len(ids)!=len(stock['stock'])
            or not isinstance(costs,dict) or not costs.keys()<=set(ids)):
        return None
    by_id={r['id']:r for r in rows}
    if len(by_id)!=len(rows) or not set(ids)<=by_id.keys():return None
    selected=[]
    for key,movement in zip(ids,stock['stock']):
        row=by_id[key]
        returned=bool(row.get('issue_return'))
        if returned!=(stock['kind']=='Stock In'):return None
        choice=choices['lines'].get(key,{})
        try:
            source=value=D(row['value'])
            if not source.is_finite() or (source>=0 if returned else source<=0):return None
            if key in costs:
                record=costs[key]
                if returned or not isinstance(record,dict) or D(record['source'])!=source:return None
                value=D(record['booked'])
                if (not value.is_finite() or value<=0 or value==source
                        or value!=value.quantize(D('0.01'))):return None
            expected=_projection(choice.get('item',''),row['store'],row['unit'],row['quantity'],value)
            actual=_projection(movement['item'],movement['store'],movement['unit'],movement['quantity'],movement['value'])
            if expected!=actual or D(movement['value'])<=0:return None
        except (InvalidOperation,KeyError,TypeError,ValueError):
            return None
        selected.append((row,choice,value))
    return selected


def _legacy_selection(rows,choices,stock):
    """Vouchers recorded before per-issue IDs used the register cost."""
    returned=stock['kind']=='Stock In'
    wanted=Counter(_projection(x['item'],x['store'],x['unit'],x['quantity'],x['value'])for x in stock['stock'])
    available=defaultdict(list)
    for row in rows:
        if bool(row.get('issue_return'))!=returned:continue
        choice=choices['lines'].get(row['id'],{})
        projection=_projection(choice.get('item',''),row['store'],row['unit'],row['quantity'],row['value'])
        if projection in wanted:available[projection].append((row,choice))
    selected=[]
    for projection,count in wanted.items():
        found=available[projection]
        if len(found)<count:return None
        if len(found)>count and len({(issue_key(row),choice.get('expense',''),choice.get('inventory',''),choice.get('cost_centre',''))for row,choice in found})!=1:return None
        selected.extend((row,choice,D(row['value'])) for row,choice in found[:count])
    return selected


def _match_group(rows,choices,doc):
    stock=next((x for x in doc['steps']if x['stock']),None)
    journal=next((x for x in doc['steps']if x['kind']=='Journal'),None)
    if not stock or not journal:return None
    selected=(_posted_costs(rows,choices,doc,stock) if 'issue_ids' in doc or 'issue_costs' in doc
              else _legacy_selection(rows,choices,stock))
    if not selected:return None
    actual=defaultdict(lambda:D(0));actual_cost=defaultdict(lambda:D(0))
    for entry in journal['entries']:
        actual[entry['ledger']]+=D(entry['amount'])
        for cost in entry.get('cost_allocations',[]):actual_cost[(entry['ledger'],cost['category'],cost['name'])]+=D(cost['amount'])
    expected=defaultdict(lambda:D(0));expected_cost=defaultdict(lambda:D(0))
    for row,choice,value in selected:
        expense,inventory=choice.get('expense',''),choice.get('inventory','')
        if not expense or not inventory or expense==inventory:return None
        expected[expense]-=value;expected[inventory]+=value
        for account,amount in((expense,-value),(inventory,value)):
            costs=[key for key in actual_cost if key[0]==account]
            if costs:
                names=[key for key in costs if key[2]==choice.get('cost_centre','')]
                if len(names)!=1:return None
                expected_cost[names[0]]+=amount
    if {k:v for k,v in expected.items()if v}!={k:v for k,v in actual.items()if v}or dict(expected_cost)!=dict(actual_cost):return None
    return selected


def posted_history(adapter,start,end):
    dates=period(start,end);phases,_=_history(adapter);data=adapter.path.parent.parent
    key=company_key(adapter.company,adapter.guid);archives=[];authorities=[];sources=[];notes=[]
    for file in sorted((data/'stock_workflow_batches'/key).glob('*.json')):
        record=json.loads(file.read_text(encoding='utf-8'));batch=record.get('batch',{})
        if(batch.get('company'),batch.get('guid'))!=(adapter.company,adapter.guid):continue
        archives.append(record)
    completed=data/'stock_workflow_completed'/(key+'.json')
    if completed.is_file():
        record=json.loads(completed.read_text(encoding='utf-8'));plan=record.get('plan',{})
        if record.get('scope')==adapter.scope and record.get('plan_hash')==digest(plan):
            from stock_completed import source_identity
            for archive in archives:
                if json.loads(json.dumps(source_identity(archive['batch'])))==record.get('source_identity'):
                    authorities.append(dict(batch=archive['batch'],plan=plan));break
    for file in sorted((data/'stock_source_baselines'/key).rglob('*.json')):
        record=json.loads(file.read_text(encoding='utf-8'))
        if record.get('scope')!=adapter.scope or record.get('hash')!=digest([record.get('batch'),record.get('plan'),record.get('decisions')]):
            raise ValueError('A saved source report changed. Review its local posting record.')
        if(record['batch']['company'],record['batch']['guid'])==(adapter.company,adapter.guid):authorities.append(record)
    rows=[];docs={};seen=set();journal_keys=set()
    for authority in authorities:
        batch,plan=authority['batch'],authority['plan']
        source_counts=Counter();source_ids=Counter()
        for item in batch['issues']:
            source_key=issue_key(item)
            source_counts[source_key]+=1
            source_ids[item.get('id'),source_key]+=1
        sources+=batch['sources']
        for doc in plan['documents']:
            if doc.get('kind')!='Consumption'or not start<=doc['date']<=end:continue
            journal_index=next((i for i,s in enumerate(doc['steps'])if s['kind']=='Journal'),None)
            stock_index=next((i for i,s in enumerate(doc['steps'])if s['stock']),None)
            if journal_index is None or stock_index is None:continue
            journal_key=adapter.phase_key(doc,journal_index)
            if journal_key in seen:continue
            proof={};valid=True
            for i,step in enumerate(doc['steps']):
                saved=phases.get(adapter.phase_key(doc,i))
                if not saved or saved['state']!='verified'or not saved['proof']or saved['hash']!=digest(step):valid=False;break
                proof[str(i)]=saved['proof']
            if not valid:continue
            seen.add(journal_key);journal_keys.add(journal_key)
            candidates={};stock=doc['steps'][stock_index];journal=doc['steps'][journal_index]
            for archive in archives:
                other=archive['batch']
                groups=defaultdict(list)
                for row in other['issues']:
                    if row['date']==doc['date']and source_counts[issue_key(row)]:
                        key_=(row['date'],row['store'],row['department'],row['reference'])
                        if row.get('issue_return'):key_+=('IRT',)
                        groups[key_].append(row)
                exact=[group for group in groups if ' / '.join(x for x in group if x)==doc['label']]
                for group in exact or groups:
                    match=_match_group(groups[group],archive['decisions'],doc)
                    if not match:continue
                    if Counter(issue_key(x)for x,c,v in match)-source_counts:continue
                    if 'issue_ids' in doc and any(source_ids[x['id'],issue_key(x)]!=1 for x,c,v in match):continue
                    identity=digest(sorted((issue_key(x),c.get('item',''),c.get('expense',''),c.get('inventory',''),c.get('cost_centre',''),format(v.normalize(),'f'))for x,c,v in match))
                    candidates[identity]=(match,other['sources'])
            doc_id=journal_key;docs[doc_id]=dict(doc=doc,proofs=proof)
            stock_proof,journal_proof=proof[str(stock_index)],proof[str(journal_index)]
            try:
                renamed = expense_names(adapter,doc,journal_index,journal_proof)
                review_error = ''
            except ValueError as error:
                renamed = {}
                review_error = str(error)
            shared=dict(posting='Recorded as posted',verification='Not checked live',journal_ref=journal['reference'],journal_number=journal_proof.get('voucher_number',''),
                        stock_ref=stock['reference'],stock_number=stock_proof.get('voucher_number',''),doc_id=doc_id,
                        journal_master_id=journal_proof.get('master_id',''),stock_master_id=stock_proof.get('master_id',''))
            if len(candidates)==1:
                match,source_files=next(iter(candidates.values()));sources+=source_files
                source=next((Path(x.get('original_path',x['path'])).name for x in source_files if x['role']=='issues'),'')
                for item,choice,booked in match:
                    row=_source(item,choice,source);row.update(shared)
                    if booked!=row['source_value']:
                        row.update(issued_value=booked,net_value=booked,
                                   notes=f"Register ₹{row['source_value']:,.2f}. Posted ₹{booked:,.2f}.")
                    costs=[c['name']for entry in journal['entries']if entry['ledger']==row['expense']for c in entry.get('cost_allocations',[])]
                    row['cost_centre']=choice.get('cost_centre','')if choice.get('cost_centre','')in costs else''
                    row['expense'] = renamed.get(row['expense'],row['expense'])
                    if review_error:
                        row.update(eligible=False, notes=review_error)
                    rows.append(row)
            else:
                returned=stock['kind']=='Stock In'
                for entry in journal['entries']:
                    amount=D(entry['amount'])
                    if not(amount>0 if returned else amount<0):continue
                    value=-amount
                    row=dict(date=doc['date'],store=', '.join(sorted({x['store']for x in stock['stock']})),department='',cost_centre='',code='',description='Item allocation needs review',item='',unit='',
                             issued_qty=None,returned_qty=None,net_qty=None,issued_value=max(value,D(0)),returned_value=max(-value,D(0)),net_value=value,source_value=None,expense=renamed.get(entry['ledger'],entry['ledger']),inventory='',
                             treatment='Unresolved allocation',posting='Recorded as posted',verification='Not checked live',source='',sheet='',source_row=None,eligible=False,
                             notes='Saved voucher amounts are known; no unique historical item-to-ledger allocation could be proven.')
                    row.update(shared);rows.append(row)
    for key,saved in phases.items():
        proof=saved['proof']or{};reference=proof.get('reference','');day=proof.get('date','')
        if saved['state']=='verified'and start<=day<=end and reference.startswith(('BBS-USE-','BBS-REV-'))and key not in journal_keys:
            rows.append(dict(date=day,store='',department='',cost_centre='',code='',description='Saved consumption source unavailable',item='',unit='',issued_qty=None,returned_qty=None,net_qty=None,
                             issued_value=None,returned_value=None,net_value=None,source_value=None,expense='',inventory='',treatment='Source unavailable',posting='Recorded as posted',verification='Not checked live',
                             journal_ref=reference,journal_number=proof.get('voucher_number',''),stock_ref='',stock_number='',source='',sheet='',source_row=None,eligible=False,notes='This saved voucher has no usable source-bound report record. Totals are incomplete.'))
    if not rows:notes.append('No saved consumption source records were found for these dates.')
    return _report(adapter.company,adapter.guid,'Posted history',dates,rows,docs,sources,notes)


def verify_posted(report,adapter):
    """Exports existing vouchers only; never imports, alters or reconciles history."""
    if report['mode']!='Posted history':raise ValueError('Live verification applies to Posted history reports.')
    if(report['company'],report['guid'])!=(adapter.company,adapter.guid):raise ValueError('The report belongs to another company.')
    result=deepcopy(report);adapter.identity();phases,_=_history(adapter);cache={};status={}
    for identity,record in report['documents'].items():
        try:
            for index,step in enumerate(record['doc']['steps']):
                saved=phases.get(adapter.phase_key(record['doc'],index))
                if not saved or saved['state']!='verified'or saved['hash']!=digest(step)or saved['proof']!=record['proofs'][str(index)]:raise ValueError('Local posting proof changed; reload the report.')
                group=(adapter.kind(step),step['date'])
                if group not in cache:cache[group]=adapter.vouchers(group[0],group[1],group[1])
                native=[n for n in cache[group]if adapter.matches(n,step)]
                if len(native)!=1:raise ValueError('Voucher is missing or its reference is repeated.')
                if adapter.verify(native[0],record['doc'],index)!=saved['proof']:raise ValueError('Saved voucher identity changed.')
            status[identity]=('Verified in Tally','')
        except ValueError as error:status[identity]=('Needs Tally review',str(error))
    for row in result['rows']:
        state,note=status.get(row.get('doc_id'),('Not verified','No source-bound voucher plan is available.'))
        row['verification']=state
        if note:row['notes']=' '.join(filter(None,[row['notes'],note]));row['eligible']=False
        if state=='Verified in Tally':
            record=report['documents'][row['doc_id']]
            for step in record['doc']['steps']:
                group=(adapter.kind(step),step['date'])
                native=next(n for n in cache[group]if adapter.matches(n,step))
                if step['kind']=='Journal':row['journal_number']=native.findtext('VOUCHERNUMBER')or''
                elif step['stock']:row['stock_number']=native.findtext('VOUCHERNUMBER')or''
    result['verified_at']=datetime.now().astimezone().isoformat(timespec='seconds')
    return result


def filtered(report,expense='All',department='All',search=''):
    result=deepcopy(report);term=search.strip().casefold()
    result['rows']=[r for r in report['rows']if(expense=='All'or r['expense']==expense)and(department=='All'or r['department']==department)and
                    (not term or term in' '.join(str(r.get(k,''))for k in('code','description','item','store','expense','department')).casefold())]
    result['filters']=dict(expense=expense,department=department,search=search)
    return result


def tables(report,a=70,b=90):
    try:
        a,b=D(str(a)),D(str(b))
        if not a.is_finite()or not b.is_finite()or not D(0)<a<b<D(100):raise ValueError
    except(InvalidOperation,ValueError):raise ValueError('Enter ABC targets between 0% and 100%, with A lower than B.')from None
    ledger=defaultdict(lambda:dict(issued=D(0),returned=D(0),net=D(0),held=D(0),unknown=0));items={}
    included=[];held=[]
    for row in report['rows']:
        if row['treatment'].startswith('CAPEX'):continue
        group=ledger[(row['expense']or'Unmatched',row['department'],row['cost_centre'])]
        if not row['eligible']:
            held.append(row)
            if row['net_value']is None:group['unknown']+=1
            else:group['held']+=row['net_value']
            continue
        included.append(row)
        group['issued']+=row['issued_value'];group['returned']+=row['returned_value'];group['net']+=row['net_value']
        key=(row['code'],row['item']or row['description'],row['unit'])
        item=items.setdefault(key,dict(code=key[0],item=key[1],unit=key[2],issued_qty=D(0),returned_qty=D(0),net_qty=D(0),issued=D(0),returned=D(0),net=D(0),ledgers=set()))
        for name,source in(('issued_qty','issued_qty'),('returned_qty','returned_qty'),('net_qty','net_qty'),('issued','issued_value'),('returned','returned_value'),('net','net_value')):item[name]+=row[source]
        item['ledgers'].add(row['expense'])
    ranked=sorted(items.values(),key=lambda x:(-x['net'],x['code'],x['unit'],x['item']))
    positive=sum((x['net']for x in ranked if x['net']>0),D(0));cumulative=D(0);rank=0
    for item in ranked:
        item['ledgers']=', '.join(sorted(item['ledgers']))
        if item['net']>0:
            rank+=1;before=cumulative/positive*100
            item['class']='A'if before<a else'B'if before<b else'C'
            item['share']=item['net']/positive;cumulative+=item['net'];item['cumulative']=cumulative/positive;item['rank']=rank
        else:item.update(rank=None,**{'class':'Return balance'if item['net']<0 else'No net value'},share=D(0),cumulative=None)
    return dict(details=report['rows'],abc=ranked,ledger=[dict(expense=k[0],department=k[1],cost_centre=k[2],**v)for k,v in sorted(ledger.items())],
                issued=sum((x['issued_value']for x in included),D(0)),returned=sum((x['returned_value']for x in included),D(0)),net=sum((x['net_value']for x in included),D(0)),
                held_value=sum((x['net_value']for x in held if x['net_value']is not None),D(0)),held_rows=len(held),unknown_value_rows=sum(x['net_value']is None for x in held),
                included_rows=len(included),abc_base=positive,a=a,b=b)
