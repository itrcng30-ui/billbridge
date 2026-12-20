"""Retain audited GSTR corrections only across otherwise identical bills."""
from collections import defaultdict,Counter
from decimal import Decimal
from pathlib import Path
import hashlib,json
from excel_import import _load,_date,_string
from report_corrections import NUMERIC_FIELDS,BUYER_FIELDS,_save_corrections


def _hash(path):return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def _value(key,value):
    if key in NUMERIC_FIELDS or key in ('quantity','outletref'):
        try:return str(Decimal(str(value or 0)).normalize())
        except ArithmeticError:pass
    if key=='invoicedate':return _date(value)
    return _string(value)


def _signature(row):
    return tuple(sorted((k,_value(k,v))for k,v in row.items()if not k.startswith('_')))


def _groups(path):
    form,rows,_=_load(path)
    if form!='gstr':raise ValueError('Correction history is not a GSTR report.')
    groups=defaultdict(list)
    for r in rows:
        if r.get('_errors'):raise ValueError('Correction history has invalid source rows.')
        groups[(_string(r.get('invoicenumber')),_date(r.get('invoicedate')))].append(r)
    return groups


def _retain_current_corrections(reports,period,base,company,session):
    previous=(session or{}).get('reports',{}).get('sales',{})
    result=dict(reports=reports,warnings=[],corrections=[])
    if not previous.get('corrected_copy')or not reports.get('sales')or reports['sales']['sha256']==previous.get('sha256'):return result
    try:
        audit=json.loads(Path(previous['correction_audit_path']).read_text(encoding='utf-8'))
        approved=audit['sources_after']['sales']
        if (audit['company']!=company or _hash(previous['path'])!=previous['sha256']
            or previous['sha256']!=approved['sha256']or Path(previous['path']).resolve()!=Path(approved['path']).resolve()
            or _hash(previous['original_path'])!=previous['original_sha256']):
            raise ValueError('The saved correction or original source changed.')
        raw=reports['sales']
        if (audit.get('period')==period and raw['sha256']==previous['original_sha256']
                and Path(raw['path']).resolve()==Path(previous['original_path']).resolve()):
            # Only the verified Sales workbook is reusable. XML and supporting
            # attachments still come from the current selection.
            result['reports']={**reports,'sales':dict(previous)}
            result['warnings'].append('Reused the verified Sales corrections for the same original workbook.')
            return result
        before=_groups(previous['original_path']);after=_groups(previous['path']);incoming=_groups(raw['path'])
    except (OSError,KeyError,ValueError,TypeError)as error:
        result['warnings'].append('Earlier bill corrections could not be retained: '+str(error));return result
    pending=[]
    for identity,old in before.items():
        ref,day=identity;new=after.get(identity,[]);now=incoming.get(identity,[])
        if not now or not period['from']<=day<=period['to']:continue
        if Counter(map(_signature,old))==Counter(map(_signature,new)):continue
        if Counter(map(_signature,now))==Counter(map(_signature,new)):continue
        if Counter(map(_signature,now))!=Counter(map(_signature,old)):
            result['warnings'].append(ref+': incoming bill changed; review its earlier correction again.');continue
        targets={(r['_sheet'],r['_row']):r for r in new}
        by_signature=defaultdict(list)
        for r in old:
            target=targets.get((r['_sheet'],r['_row']))
            if target is not None:by_signature[_signature(r)].append(target)
        # Reordered source rows are safe only if every identical source row has
        # the same reviewed result. Ambiguous duplicate detail stays for review.
        if len(old)!=len(new)or any(len({_signature(r)for r in group})!=1 for group in by_signature.values()):
            result['warnings'].append(ref+': ambiguous correction detail; review it again.');continue
        changes=[];buyer_values=defaultdict(set);unsupported=False
        for row in now:
            candidates=by_signature.get(_signature(row),[])
            if not candidates:unsupported=True;break
            target=candidates[0];values={}
            for key in set(row)|set(target):
                if key.startswith('_')or _value(key,row.get(key))==_value(key,target.get(key)):continue
                if key in NUMERIC_FIELDS:values[key]=_value(key,target[key])
                elif key in BUYER_FIELDS.values():
                    buyer_values[next(k for k,v in BUYER_FIELDS.items()if v==key)].add(_string(target[key]))
                else:unsupported=True
            if values:changes.append(dict(row=row['_row'],sheet=row['_sheet'],values=values))
        if unsupported or any(len(values)!=1 for values in buyer_values.values()):
            result['warnings'].append(ref+': correction includes unsupported changes; review it again.');continue
        buyer={key:next(iter(values))for key,values in buyer_values.items()}
        if changes or buyer:pending.append((bool(changes),ref,day,dict(gstr_rows=changes,buyer=buyer)))
    # Keep an audit for each bill. Numeric revisions stay last and separate so
    # the tax proof still refers directly to its bill and exact workbook.
    buyers=[(ref,day,values) for numeric,ref,day,values in sorted(pending) if not numeric]
    groups=[buyers] if buyers else []
    groups.extend([(ref,day,values)] for numeric,ref,day,values in sorted(pending) if numeric)
    reason='Retained earlier audited correction: the incoming complete bill exactly matches its original source. Previous reviewed copy SHA256 '+previous['sha256']
    for updates in groups:
        saved=_save_corrections(result['reports'],period,company,base,updates,reason)
        result['reports']=saved['reports']
        result['corrections'].extend(saved['corrections'])
        result['warnings'].extend(ref+': earlier reviewed correction retained in a new audited report copy.' for ref,day,values in updates)
    return result


def _restore_historical_buyers(result,period,base,company,session):
    """Recover a lost buyer review from verified before/after bill evidence.

    The latest decision for an invoice wins, including an invalid or changed
    decision: never fall back to an older buyer when the latest cannot be used.
    Amount/payment edits are deliberately outside this recovery path.
    """
    history=(session or {}).get('report_corrections',[])
    if not history or not result['reports'].get('sales'):
        return result
    if (session or {}).get('company',company)!=company:
        return result
    cache={}
    def verified_groups(record):
        path=Path(record['path']);key=(str(path.resolve()),record['sha256'])
        if key not in cache:
            if _hash(path)!=record['sha256']:
                raise ValueError('The saved source file changed.')
            cache[key]=_groups(path)
        return cache[key]
    try:
        incoming=verified_groups(result['reports']['sales'])
    except (OSError,KeyError,ValueError,TypeError) as error:
        result['warnings'].append('Earlier buyer reviews could not be restored: '+str(error))
        return result
    seen=set();updates=[]
    buyer_keys=set(BUYER_FIELDS.values())
    for record in reversed(history):
        identity=(record.get('reference'),record.get('date'))
        if identity in seen:continue
        seen.add(identity)
        ref,day=identity
        if not ref or not day or not period['from']<=day<=period['to'] or identity not in incoming:
            continue
        try:
            audit_path=Path(record['revision_dir'])/'correction-audit.json'
            audit=json.loads(audit_path.read_text(encoding='utf-8'))
            if (audit['company']!=company or record.get('company')!=company
                    or audit['revision']!=record['revision']
                    or audit['sources_before']!=record['sources_before']
                    or audit['sources_after']!=record['sources_after']):
                raise ValueError('The saved buyer review does not match its audit.')
            if audit.get('reference'):
                if (audit['reference'],audit['date'])!=identity:
                    raise ValueError('The saved buyer review belongs to another bill.')
                changes=audit['changes']
            else:
                changes=[c for c in audit['changes'] if (c.get('reference'),c.get('date'))==identity]
            explicit=[c for c in changes if not c.get('derived')]
            if not explicit or any(c.get('file')!='GSTR' or c.get('field') not in buyer_keys for c in explicit):
                continue
            before=verified_groups(audit['sources_before']['sales']).get(identity,[])
            after=verified_groups(audit['sources_after']['sales']).get(identity,[])
            now=incoming[identity]
            if Counter(map(_signature,now))==Counter(map(_signature,after)):
                continue
            if not before or not after or Counter(map(_signature,now))!=Counter(map(_signature,before)):
                result['warnings'].append(ref+': earlier buyer review needs checking because the complete incoming bill changed.')
                continue
            def amounts(rows):
                return Counter(_signature({k:v for k,v in row.items() if k not in buyer_keys}) for row in rows)
            if amounts(before)!=amounts(after):
                raise ValueError('The saved buyer review also changed bill amounts or details.')
            buyer={}
            for key,field in BUYER_FIELDS.items():
                values={_string(row.get(field)) for row in after}
                if len(values)!=1:
                    raise ValueError('The saved buyer review has conflicting buyer details.')
                buyer[key]=next(iter(values))
            updates.append((ref,day,dict(buyer=buyer)))
        except (OSError,KeyError,ValueError,TypeError) as error:
            result['warnings'].append(str(ref)+': earlier buyer review could not be restored: '+str(error))
    if updates:
        saved=_save_corrections(result['reports'],period,company,base,updates,
            'Restored earlier audited buyer reviews: each complete incoming bill exactly matches its verified pre-correction source; amounts and payments unchanged.')
        result['reports']=saved['reports']
        result['corrections'].extend(saved['corrections'])
        result['warnings'].append(str(len(updates))+' earlier buyer reviews restored together. Bill amounts and payment accounts are unchanged.')
    return result


def retain_corrections(reports,period,base,company,session):
    result=_retain_current_corrections(reports,period,base,company,session)
    return _restore_historical_buyers(result,period,base,company,session)
