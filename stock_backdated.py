"""Compare full source reports and review additive backdated entries only."""
from collections import Counter,defaultdict
from contextlib import closing
from copy import deepcopy
from decimal import Decimal
from pathlib import Path
import json

from stock_workflow import (bill_source_hash,capex_issue_links,company_key,digest,direct_links,
                            grouped_direct_issues,issue_key,load_batch,money,verify_sources)
from stock_completed import source_identity
import stock_roundoff


def full_report(batch):
    verify_sources(batch)
    sources={s['role']:s for s in batch['sources']}
    from calendar import monthrange
    year,month=map(int,batch['month'].split('-'))
    full=load_batch(sources['receipts']['path'],sources['issues']['path'],batch['company'],batch['guid'],
                    {'from':f'{year:04d}-{month:02d}-01','to':f'{year:04d}-{month:02d}-{monthrange(year,month)[1]:02d}'},
                    **({'receipt_reviews':batch['receipt_reference_reviews']}if batch.get('receipt_reference_reviews')else{}))
    if {s['role']:s['sha256'] for s in full['sources']}!={k:s['sha256'] for k,s in sources.items()}:
        raise ValueError('Reports changed during the full backdated check. Attach them again.')
    return full


def bill_value(bill):
    return digest({k:bill.get(k,'') for k in ('supplier','supplier_code','invoice','invoice_date','date','grr','type','total')}|
                  {'items':sorted((x['code'],x['description'],x['unit'],x['quantity'],x['value'],x.get('department','')) for x in bill['items']),
                   'charges':sorted((x['label'],str(x['amount'])) for x in bill.get('charge_notes',[]))})


def _bill_items(bill):
    return Counter((x['code'],x['description'],x['unit'],x['quantity'],x['value'],x.get('department',''))
                   for x in bill['items'])


def _bill_change(old,current):
    heading=f"{old['supplier']} / bill {old['invoice']} / GRR {old['grr']} / {old['date']}"
    if current is None:
        return f"{heading}: receipt missing from the current report. Saved source total ₹{old['total']}."
    lines=[f"{heading}: saved source ₹{old['total']} → current source ₹{current['total']}."]
    for field,title in (('supplier','Supplier'),('invoice_date','Invoice date'),('date','Receipt date'),
                        ('grr','GRR'),('type','Receipt type')):
        if old.get(field)!=current.get(field):lines.append(f"  {title}: {old.get(field,'')} → {current.get(field,'')}.")
    before,after=_bill_items(old),_bill_items(current)
    for label,items in (('Saved source',(before-after).elements()),('Current source',(after-before).elements())):
        for code,description,unit,quantity,value,department in sorted(items):
            suffix=f" / {department}" if department else ''
            lines.append(f"  {label}: {code} {description} / {quantity} {unit} / ₹{value}{suffix}")
    if old.get('charge_notes',[])!=current.get('charge_notes',[]):
        for label,bill in (('Saved source',old),('Current source',current)):
            charges=', '.join(f"{note['label']} ₹{note['amount']}" for note in bill.get('charge_notes',[]))
            lines.append(f"  {label} printed charges: {charges or 'none'}.")
    lines.append('  Compare the final supplier invoice with the existing Tally purchase and this report.')
    return '\n'.join(lines)


def _issue_change(group,old_rows,remaining,additions):
    lines=[f"{group[0]} / {group[1]}: {sum(remaining.values())} posted source row(s) changed or removed."]
    missing=remaining.copy()
    for row in old_rows:
        key=issue_key(row)
        if not missing[key]:continue
        missing[key]-=1
        lines.append(_issue_detail('Saved source',row))
    for row in additions:lines.append(_issue_detail('Unmatched current source',row))
    lines.append('  Compare the revised issue register with the posted stock and expense entries before posting additions for this date.')
    return '\n'.join(lines)


def _issue_detail(label,row):
    return (f"  {label}: {row['code']} {row['description']} / {row['department']} / "
            f"{row['quantity']} {row['unit']} / ₹{row['value']}")


def split_confirmed_issue(current, original):
    """Recover the pending portion of a confirmed combined issue row."""
    fields=('date','store','department','reference','code','unit')
    if any(current[k]!=original[k] for k in fields) or current.get('issue_return') or original.get('issue_return'):
        raise ValueError('Combined issue must match the original item, date, store, department and reference.')
    quantity=Decimal(current['quantity'])-Decimal(original['quantity'])
    value=Decimal(current['value'])-Decimal(original['value'])
    if quantity<=0 or value<=0 or Decimal(original['quantity'])<=0 or Decimal(original['value'])<=0:
        raise ValueError('Combined issue needs a positive additional quantity and value.')
    return dict(current,quantity=format(quantity,'f'),value=money(value))


def _find_confirmed_row(rows, key):
    matches=[row for row in rows if issue_key(row)==key]
    if len(matches)!=1:
        raise ValueError('A combined issue row changed or has more than one match.')
    return matches[0]


def _check_split_evidence(split, group):
    original=split['original'];current=split['current']
    if (original['date'],original['store'])!=(group['date'],group['store']):
        raise ValueError('Combined issue has a different date or store.')
    _find_confirmed_row(group['before_rows'],issue_key(original))
    delta=split_confirmed_issue(current,original)
    if issue_key(delta)!=split['delta_key']:
        raise ValueError('The confirmed combined issue difference changed.')
    return delta


def pairs(batch,decisions):
    capital=capex_issue_links(batch,decisions,direct_links(batch))
    grouped=defaultdict(list)
    for row in batch['issues']:
        grouped[(row['date'],row['store'])].append((issue_key(row),'CAPEX:'+capital[row['id']]['asset'] if row['id'] in capital else 'Consumption'))
    return {key:sorted(value) for key,value in grouped.items()}


def _history(adapter):
    if not adapter.path.is_file():return {},{}
    with closing(adapter.history(read_only=True)) as db:
        phases={key:dict(hash=hash_,state=state,proof=json.loads(proof) if proof else None)
                for key,hash_,state,proof in db.execute('SELECT key,hash,state,proof FROM phase')}
        coverage=dict(db.execute('SELECT key,hash FROM coverage'))
    return phases,coverage


def _verified(adapter,plan,phases):
    return bool(plan['documents']) and all(
        (old:=phases.get(adapter.phase_key(doc,i))) and old['state']=='verified' and old['proof'] and old['hash']==digest(step)
        for doc in plan['documents'] for i,step in enumerate(doc['steps']))


def _baseline(adapter,full,phases,coverage):
    data=adapter.path.parent.parent;key=company_key(full['company'],full['guid'])
    bills={};groups={};documents={};records=[]
    completed=data/'stock_workflow_completed'/(key+'.json')
    archives=[]
    for file in sorted((data/'stock_workflow_batches'/key).glob('*.json')):
        record=json.loads(file.read_text(encoding='utf-8'));batch=record.get('batch',{})
        if (batch.get('company'),batch.get('guid'),batch.get('month'))==(full['company'],full['guid'],full['month']):archives.append(record)
    if completed.is_file():
        record=json.loads(completed.read_text(encoding='utf-8'));plan=record.get('plan',{})
        if record.get('scope')==adapter.scope and record.get('plan_hash')==digest(plan) and _verified(adapter,plan,phases):
            for archive in archives:
                if json.loads(json.dumps(source_identity(archive['batch'])))==record.get('source_identity'):
                    records.append(dict(batch=archive['batch'],plan=plan,decisions=archive['decisions']))
                    break
    for file in sorted((data/'stock_source_baselines'/key/full['month']).glob('*.json'),key=lambda p:p.stat().st_mtime):
        record=json.loads(file.read_text(encoding='utf-8'))
        if record.get('scope')!=adapter.scope or record.get('hash')!=digest([record.get('batch'),record.get('plan'),record.get('decisions')]):
            raise ValueError('A saved source comparison changed. Review the local posting record.')
        if _verified(adapter,record['plan'],phases):records.append(record)
    for record in records:
        batch,plan=record['batch'],record['plan']
        if (batch['company'],batch['guid'],batch['month'])!=(full['company'],full['guid'],full['month']):continue
        for bill in batch['bills']:bills[bill['id']]=bill
        for doc in plan['documents']:documents[doc['id']]=doc
        semantic=pairs(batch,record['decisions'])
        for update in plan.get('coverage_updates',[]):
            group=(update['date'],update['store'])
            semantic[group]=[tuple(x) for x in update['after_pairs']]
        recorded={(x['date'],x['store']):x['hash']for x in plan['issue_coverage']}
        recorded.update({(x['date'],x['store']):x['after_hash']for x in plan.get('coverage_updates',[])})
        for group,entries in semantic.items():
            row=dict(date=group[0],store=group[1])
            saved_hash=coverage.get(adapter.coverage_key(row))
            if saved_hash==recorded.get(group):
                source_rows=[x for x in batch['issues'] if (x['date'],x['store'])==group]
                update=next((x for x in plan.get('coverage_updates',[])if(x['date'],x['store'])==group),None)
                if update:source_rows=update['before_rows']+source_rows
                groups[group]=dict(rows=source_rows,pairs=sorted(entries)if digest(sorted(entries))==saved_hash else None)
                if update:
                    splits=update.get('prior_splits',[])+update.get('confirmed_splits',[])
                    if splits:groups[group]['splits']=splits
    # Older cumulative completions may combine multiple separately approved
    # CAPEX reviews. Reuse a classification only if its entire coverage hash
    # and source multiset agree with the saved history.
    for archive in archives:
        semantic=pairs(archive['batch'],archive['decisions'])
        for group,entries in semantic.items():
            old=groups.get(group)
            if not old or old['pairs']is not None:continue
            rows=[x for x in archive['batch']['issues']if(x['date'],x['store'])==group]
            if Counter(issue_key(x)for x in rows)==Counter(issue_key(x)for x in old['rows'])and digest(entries)==coverage.get(adapter.coverage_key(dict(date=group[0],store=group[1]))):old['pairs']=entries
    return bills,groups,list(documents.values())


def related_documents(full, documents, group):
    """Include asset purchases that cover a date/store without stock movements."""
    links=direct_links(full)
    issues={row['id'] for row in full['issues'] if (row['date'],row['store'])==group}
    grouped={receipt for issue,receipts in grouped_direct_issues(full,links)
             if issue['id'] in issues for receipt in receipts}
    purchases={'P'+bill['id'] for bill in full['bills']
               if any(links.get(item['id']) in issues or item['id'] in grouped for item in bill['items'])}
    return [doc for doc in documents if doc['id'] in purchases or
            any((step['date'],row['store'])==group for step in doc['steps'] for row in step['stock'])]


def scan(adapter,batch):
    """Local, read-only comparison; date filters never hide older additions."""
    return compare_full_report(adapter, full_report(batch))


def compare_full_report(adapter, full):
    """Compare a freshly read full month with its saved postings."""
    phases,coverage=_history(adapter)
    through=max((p['proof'].get('date','')for p in phases.values()if p['state']=='verified'and p['proof']),default='')
    result=dict(full=full,through=through,bills=[],issues=[],changed=[],uncompared=[],later_bills=0,later_issues=0,
                uncertain=any(p['state']!='verified'for p in phases.values())or any(x.startswith('backdated-pending:')for x in coverage.values()),base_documents=[],groups={},roundoff_documents=[])
    if not through:return result
    base_bills,base_groups,documents=_baseline(adapter,full,phases,coverage)
    result['base_documents']=documents;result['groups']=base_groups
    docs_by_id={doc['id']:doc for doc in documents}
    current_bills={bill['id']:bill for bill in full['bills']};blocked_dates=set()
    for identity,old in base_bills.items():
        current=current_bills.get(identity)
        if old['date']<=through and (current is None or bill_value(current)!=bill_value(old)):
            doc=docs_by_id.get('P'+identity)
            if current is not None and doc is not None:
                record=stock_roundoff.read_record(adapter,doc)
                if record and stock_roundoff.accepts_revision(record,old,current):
                    result['roundoff_documents'].append(doc)
                    continue
            result['changed'].append(_bill_change(old,current))
            result.setdefault('source_actions',{})[result['changed'][-1]]=(old['date'],identity,'changed purchase')
            blocked_dates.add(old['date'])
            if current:blocked_dates.add(current['date'])
    grouped=defaultdict(list)
    for row in full['issues']:grouped[(row['date'],row['store'])].append(row)
    changed_issue_codes=defaultdict(set)
    for group in sorted(set(grouped)|set(base_groups)):
        if group[0]>through:
            result['later_issues']+=len(grouped[group]);continue
        current=grouped[group];old=base_groups.get(group)
        saved_hash=coverage.get(adapter.coverage_key(dict(date=group[0],store=group[1])))
        if saved_hash and old is None:
            result['uncompared'].append(f'{group[0]} / {group[1]}: original source comparison is unavailable. Review saved entries.')
            blocked_dates.add(group[0]);continue
        remaining=Counter(issue_key(row)for row in (old or {}).get('rows',[]))
        combined={}
        for split in (old or {}).get('splits',[]):
            original=split['original'];merged=split['current'];delta=split_confirmed_issue(merged,original)
            if issue_key(delta)!=split['delta_key']:
                raise ValueError('Saved combined issue evidence changed.')
            combined[issue_key(merged)]=(issue_key(original),issue_key(delta))
        current_counts=Counter(issue_key(row)for row in current)
        if any(current_counts[key] and (current_counts[key]!=1 or any(current_counts[part]for part in parts))
               for key,parts in combined.items()):
            result['changed'].append(f'{group[0]} / {group[1]}: a confirmed combined issue appears alongside a component or more than once. Review the source rows.')
            blocked_dates.add(group[0]);continue
        additions=[]
        for row in current:
            identity=issue_key(row)
            if remaining[identity]:remaining[identity]-=1
            elif identity in combined and not (Counter(combined[identity])-remaining):
                remaining.subtract(combined[identity])
            else:additions.append(row)
        if any(remaining.values()):
            result['changed'].append(_issue_change(group,old['rows'],remaining,additions))
            result.setdefault('source_actions',{})[result['changed'][-1]]=(group[0],group[1],'changed issues')
            changed_issue_codes[group[0]].update(row['code'] for row in old['rows']+current)
            result.setdefault('revised_groups',{}).setdefault(group[0],[]).append(
                dict(store=group[1],remaining=dict(+remaining),additions=additions))
            continue
        if additions and saved_hash:
            related=related_documents(full,documents,group)
            if not related or old['pairs']is None:
                result['uncompared'].append(f'{group[0]} / {group[1]}: original vouchers require a separate review before adding consumption.')
                blocked_dates.add(group[0]);continue
        result['issues'].extend(additions)
    for bill in full['bills']:
        if bill['date']>through:result['later_bills']+=1;continue
        if bill['id'] in base_bills:continue
        old=phases.get(adapter.phase_key({'id':'P'+bill['id']},0))
        if old:
            result['uncompared'].append(f"Bill {bill['invoice']} on {bill['date']}: posting exists; verify its original source before changing it.")
            blocked_dates.add(bill['date'])
        else:result['bills'].append(bill)
    result['blocked_dates']=sorted(blocked_dates)
    issue_hold_dates=blocked_dates | set(changed_issue_codes)
    result['held_issues']=[x for x in result['issues'] if x['date'] in issue_hold_dates]
    for issue in result['held_issues']:
        changed_issue_codes[issue['date']].add(issue['code'])
    def hold_bill(bill):
        day=bill['date']
        return day in blocked_dates or any(row['code'] in changed_issue_codes.get(day, ())
                                           for row in bill['items'])
    result['held_bills']=[bill for bill in result['bills'] if hold_bill(bill)]
    result['bills']=[bill for bill in result['bills'] if not hold_bill(bill)]
    result['issues']=[x for x in result['issues'] if x['date'] not in issue_hold_dates]
    return result


def summary(result):
    if not result['through']:return 'Backdated check: no earlier verified posting dates.'
    prefix='Backdated check: '
    if result['uncertain']:return prefix+'an interrupted posting must be reconciled first.'
    return (prefix+f"{len(result['bills'])} older supplier bills and {len(result['issues'])} older issue/return rows to check. "
            f"{len(result['changed'])+len(result['uncompared'])} source changes / comparisons need review. "
            f"Later dates: {result['later_bills']} bills, {result['later_issues']} issue/return rows. Use Backdated entries for details.")


def checked_scan(adapter,batch):
    result=scan(adapter,batch)
    if not result['through']or result['uncertain']:return result
    stock_roundoff.verify_live(adapter,result['roundoff_documents'])
    _,references=adapter.check_earlier_bills(result['full'])
    references={b['id']:b for b in references};blocked=set();missing=[]
    for bill in result['bills']:
        match=references.get(bill['id'])
        if match is None or match['purchase_matches']or match['receipt_matches']:
            result['uncompared'].append(f"{bill['date']} / {bill['supplier']} / {bill['invoice']}: an existing Tally reference or posting needs review; excluded from new entries.")
            result['held_bills'].append(bill);blocked.add(bill['date'])
        else:missing.append(bill)
    result['bills']=missing
    result['held_issues'] += [x for x in result['issues']if x['date']in blocked]
    result['issues']=[x for x in result['issues']if x['date']not in blocked]
    return result


def select_missing(result):
    if result['uncertain']:raise ValueError('Reconcile the interrupted posting before reviewing backdated additions.')
    if not result['bills'] and not result['issues']:raise ValueError('No safe missing older entries to prepare. Review the listed changes separately.')
    batch=deepcopy(result['full']);batch['bills']=deepcopy(result['bills']);batch['issues']=deepcopy(result['issues'])
    groups={(x['date'],x['store'])for x in batch['issues']};before=[]
    for day,store in sorted(groups):
        original=result['groups'].get((day,store),dict(rows=[],pairs=[]))
        docs=related_documents(result['full'],result['base_documents'],(day,store))
        before.append(dict(date=day,store=store,before_rows=original['rows'],before_pairs=original['pairs'],documents=docs))
        if original.get('splits'):before[-1]['prior_splits']=original['splits']
    batch['backdated_review']=dict(bill_ids=[b['id']for b in batch['bills']],issue_ids=[x['id']for x in batch['issues']],groups=before)
    return _totals(batch)


def _totals(batch):
    from decimal import Decimal
    batch['supplier_total']=money(sum((Decimal(b['total'])for b in batch['bills']),Decimal(0)))
    batch['issue_total']=money(sum((Decimal(x['value'])for x in batch['issues']),Decimal(0)))
    days=[b['date']for b in batch['bills']]+[x['date']for x in batch['issues']]
    batch['period']=dict(zip(('from','to'),(min(days),max(days))))
    batch.pop('date_filter',None);batch.pop('outside_range',None)
    return batch


def _selected_rows(rows, selected_ids):
    # The review groups issues by day and store. A register can list them in any order.
    wanted = set(selected_ids)
    matches = [row for row in rows if row['id'] in wanted]
    by_id = {row['id']: row for row in matches}
    if len(matches) != len(wanted) or len(selected_ids) != len(wanted) or by_id.keys() != wanted:
        raise ValueError('Backdated source selection changed. Open Backdated entries and check the reports again.')
    return [by_id[row_id] for row_id in selected_ids]


def restore(full,review):
    full = deepcopy(full)
    full['bills'] = _selected_rows(full['bills'], review['bill_ids'])
    full['issues'] = _selected_rows(full['issues'], review['issue_ids'])
    for group in review['groups']:
        for split in group.get('confirmed_splits',[]):
            delta=_check_split_evidence(split,group)
            current=_find_confirmed_row(full['issues'],issue_key(split['current']))
            if current!=split['current']:
                raise ValueError('Combined issue source row changed. Review it again.')
            full['issues'][full['issues'].index(current)]=delta
    full['backdated_review']=deepcopy(review)
    return _totals(full)


def prepare_additions(batch,settings,decisions,masters,scope,issue_values=None):
    from stock_workflow import prepare
    full=full_report(batch);restored=restore(full,batch['backdated_review'])
    if restored['bills'] != batch['bills'] or restored['issues'] != batch['issues']:
        raise ValueError('Backdated entries changed after selection. Open Backdated entries and review the current bills and stock rows again.')
    plan=prepare(batch,settings,decisions,masters,scope,issue_values)
    grouped={key:set(link['sources']) for key,link in plan['asset_issue_links'].items() if link.get('sources')}
    if grouped:
        originals={issue['id']:set(receipts) for issue,receipts in grouped_direct_issues(full,direct_links(full))}
        if any(originals.get(key)!=receipts for key,receipts in grouped.items()):
            raise ValueError('A grouped CAPEX issue needs all of its original receipts and the complete issue row.')
    for doc in plan['documents']:
        if doc['kind']=='Consumption':
            original=doc['id']
            baseline=[(g['date'],g['store'],g['before_pairs'])for g in batch['backdated_review']['groups']if g['date']==doc['date']]
            identity=digest([original,sorted(issue_key(x)for x in batch['issues']if x['date']==doc['date']),baseline])[:24]
            doc['id']='A'+identity
            for step in doc['steps']:step['reference']=step['reference'].replace(original,doc['id'])
            doc['hash']=digest([scope,batch['company'],batch['guid'],doc['id'],doc['steps']])
    semantic=pairs(batch,decisions);updates=[]
    for old in batch['backdated_review']['groups']:
        key=(old['date'],old['store']);added=semantic.get(key,[])
        if not added:raise ValueError('The backdated issue selection no longer matches its coverage.')
        before_pairs=[tuple(x)for x in old['before_pairs']]
        if Counter(x[0]for x in before_pairs)!=Counter(issue_key(x)for x in old['before_rows']):raise ValueError('Original backdated source evidence changed.')
        updates.append(dict(old,before_hash=digest(sorted(before_pairs)) if before_pairs else None,
                            after_pairs=sorted(before_pairs+added),after_hash=digest(sorted(before_pairs+added))))
    plan['coverage_updates']=updates
    plan['signature']=digest([plan['signature'],updates,[d['id']for d in plan['documents']]])
    return plan


def reservation(plan,update):
    original=plan.get('valuation',{}).get('original',plan['signature'])
    return 'backdated-pending:'+digest([original,update['before_hash'],update['after_hash']])


def verify_originals(adapter,plan):
    """Read back affected original vouchers; never alter them."""
    phases,_=_history(adapter);seen=set();snapshots={}
    for group in plan.get('coverage_updates',[]):
        for doc in group['documents']:
            for index,step in enumerate(doc['steps']):
                key=adapter.phase_key(doc,index)
                if key in seen:continue
                seen.add(key);old=phases.get(key)
                if not old or old['state']!='verified'or not old['proof']or old['hash']!=digest(step):raise ValueError('An original posting changed. Review it before adding backdated consumption.')
                day=(adapter.kind(step),step['date'])
                if day not in snapshots:snapshots[day]=adapter.vouchers(day[0],day[1],day[1])
                matches=[n for n in snapshots[day]if adapter.matches(n,step)]
                if len(matches)!=1 or adapter.verify(matches[0],doc,index)!=old['proof']:raise ValueError('An original voucher changed or is missing. Backdated posting was stopped.')


def save_baseline(adapter,plan,batch):
    """Keep the verified source evidence for the next cumulative report."""
    if not _verified(adapter,plan,_history(adapter)[0]):raise ValueError('Source comparison requires every phase to be verified.')
    if plan.get('verified_cumulative_review'):
        return
    # Only exact source evidence and classifications needed for coverage are stored.
    decisions={'lines':{}}
    for entry in plan.get('asset_issue_links',{}).values():
        if not entry['asset']:continue
        for row in entry.get('sources',[entry.get('source')]):
            choice=dict(treatment='CAPEX',asset=entry['asset'])
            if entry.get('store'):choice['store']=entry['store']
            decisions['lines'][row]=choice
    record=dict(scope=adapter.scope,batch=batch,plan=plan,decisions=decisions)
    record['hash']=digest([batch,plan,decisions])
    folder=adapter.path.parent.parent/'stock_source_baselines'/company_key(batch['company'],batch['guid'])/batch['month']
    folder.mkdir(parents=True,exist_ok=True);path=folder/(digest([plan['signature'],batch['sources']])+'.json')
    temporary=path.with_suffix('.tmp');temporary.write_text(json.dumps(record,ensure_ascii=False),encoding='utf-8');temporary.replace(path)
