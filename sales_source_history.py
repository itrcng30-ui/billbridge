"""Retain company-bound IDS XML evidence across successive sales uploads.

Only missing exact bill/date matches and explicitly referenced original POS
vouchers may be reused. This file never connects to or imports into Tally.
"""
from collections import defaultdict
from copy import deepcopy
from pathlib import Path
from tempfile import NamedTemporaryFile
from xml.etree import ElementTree as E
import hashlib,json,re

from core import _sanitized_xml,_tag,_text
from ids_native_xml import inspect_ids_xml,_voucher
from stock_workflow import company_key


def _hash(path):return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def _read(path):
    from ids_native_xml import read_ids_xml
    read_ids_xml(path)  # Size, parse and safe-character checks.
    with _sanitized_xml(path)as(stream,repairs):
        if any(repairs.values()):raise ValueError('Re-export this XML without invalid control characters: '+Path(path).name)
        root=E.parse(stream).getroot()
    return [deepcopy(n)for n in root.iter()if _tag(n)=='VOUCHER']


def _key(node):
    return (_text(node,'VOUCHERTYPENAME')or node.get('VCHTYPE','')).casefold(),_text(node,'VOUCHERNUMBER')or _text(node,'REFERENCE')or _text(node,'NEWREF'),_text(node,'DATE')


def _canonical(node):
    return (_tag(node),tuple(sorted(node.attrib.items())),node.text if _tag(node)=='NARRATION'else(node.text or'').strip(),tuple(_canonical(x)for x in node))


def _write(path,contents):
    path.parent.mkdir(parents=True,exist_ok=True)
    if path.exists():
        if path.read_bytes()!=contents:raise ValueError('Saved sales source evidence changed. Attach the original export again.')
        return
    with NamedTemporaryFile(dir=path.parent,delete=False)as stream:
        temporary=Path(stream.name);stream.write(contents)
    try:temporary.replace(path)
    finally:temporary.unlink(missing_ok=True)


def _archive(path,base,company,guid,month,expected=None):
    contents=Path(path).read_bytes();sha=hashlib.sha256(contents).hexdigest()
    if expected and sha!=expected:raise ValueError('Saved XML evidence changed: '+Path(path).name)
    _read(path)
    folder=Path(base)/'sales_source_history'/company_key(company,guid)
    snapshot=folder/'sources'/sha/'IDS.xml';_write(snapshot,contents)
    record=dict(company=company,guid=guid,month=month,path=str(snapshot.resolve()),sha256=sha,original_name=Path(path).name)
    manifest=folder/'manifests'/(month+'-'+sha+'.json')
    if manifest.is_file():
        previous=json.loads(manifest.read_text(encoding='utf-8'))
        if any(previous.get(k)!=record[k]for k in('company','guid','month','path','sha256')):raise ValueError('Saved sales source archive metadata changed.')
        return previous
    _write(manifest,json.dumps(record,sort_keys=True,ensure_ascii=False).encode('utf-8'))
    return record


def _previous(session):
    """Only sources already bound to this company/month workspace are seeds."""
    found=[]
    for name in('reports','original_reports'):
        item=session.get(name,{}).get('native_xml',{})
        if item.get('path')and item.get('sha256'):found.append(item)
    evidence=session.get('room_source_evidence',{})
    item=evidence.get('evidence_xml',{})
    if item.get('path')and item.get('sha256'):found.append(item)
    for path,sha in evidence.get('original_xml_sha256',{}).items():
        if str(path).lower().endswith('.xml'):found.append(dict(path=path,sha256=sha))
    return found


def _needs(gstr):
    from reconciliation import _source_invoices
    from excel_import import _amount,_string
    from room_postings import POS_ROOM_OUTLETS
    wanted=set();originals=defaultdict(set)
    for invoice in _source_invoices(gstr):
        wanted.add(('sales',invoice['invoice'],invoice['date'].replace('-','')))
        if invoice.get('module','').upper()!='FOM'or invoice.get('outlet','').upper()!='BIL':continue
        match=re.fullmatch(r'(.+)FMBIL[0-9]+',invoice['invoice'])
        if not match:continue
        for row in invoice.get('_detail',[]):
            outlet=_string(row.get('outletcode')).upper();short=_string(row.get('outletref'))
            if short.endswith('.0'):short=short[:-2]
            if outlet not in POS_ROOM_OUTLETS or not short.isascii() or not short.isdigit() or not int(short):continue
            if not any(_amount(row.get(k))for k in('taxablevalueofinvoice','cgst','sgstutgst','igst','cessamount','othertaxes')):continue
            reference=match[1]+'PS'+outlet+str(int(short)).zfill(7)
            originals[reference].add(invoice['date'].replace('-',''))
    return wanted,originals


def compose(reports,xml_paths,base,company,guid,period,session=None):
    """Prepare a private proof-only XML from selected and saved source evidence."""
    if not company or not guid:raise ValueError('Load the verified company profile before retaining sales sources.')
    month=period['from'][:7];session=session or{}
    if session and(session.get('company')not in(None,company)or session.get('month')not in(None,month)):
        raise ValueError('Earlier sales evidence belongs to another company or month.')
    result=deepcopy(reports);warnings=[];primary={};primary_guards=[];selected=[]
    for raw in xml_paths:
        path=Path(raw).resolve();sha=_hash(path);nodes=_read(path);seen=set()
        for node in nodes:
            key=_key(node)
            if key in seen:raise ValueError('Repeated full voucher/date in '+path.name+': '+key[1]+'. Export one complete copy of the bill.')
            seen.add(key)
            if key in primary and _canonical(primary[key])!=_canonical(node):raise ValueError('The selected XML exports disagree for '+key[1]+'. Choose the authoritative export for this bill.')
            primary[key]=node
        if _hash(path)!=sha:raise ValueError('XML changed while attaching. Save it and attach again: '+path.name)
        primary_guards.append(dict(path=str(path),sha256=sha))
        selected.append(_archive(path,base,company,guid,month,sha))
    if not primary:raise ValueError('The selected XML has no vouchers to review.')
    wanted,originals=_needs(result['sales']['path'])if result.get('sales')else(set(),{})
    # Archive earlier bound XML before replacing a source selection. Bad or
    # moved originals are not trusted; a valid immutable snapshot can remain.
    for item in _previous(session):
        try:_archive(item['path'],base,company,guid,month,item['sha256'])
        except(OSError,ValueError)as error:warnings.append(str(error))
    folder=Path(base)/'sales_source_history'/company_key(company,guid)
    candidates=defaultdict(dict);candidate_files=defaultdict(list)
    for file in sorted((folder/'manifests').glob('*.json')):
        record=json.loads(file.read_text(encoding='utf-8'))
        if(record.get('company'),record.get('guid'))!=(company,guid):raise ValueError('A saved XML archive belongs to another company.')
        path=Path(record['path'])
        if not path.is_file()or _hash(path)!=record['sha256']:
            warnings.append('Changed or missing saved XML evidence was ignored: '+record.get('original_name',path.name));continue
        for node in _read(path):
            key=_key(node);kind,reference,day=key
            needed=key in wanted or reference in originals and any(day<=checkout and day[:4]==checkout[:4]for checkout in originals[reference])
            if kind!='sales'or key in primary or not needed:continue
            parsed=_voucher(node,1)
            if parsed['issues']:continue
            identity=hashlib.sha256(repr(_canonical(node)).encode('utf-8')).hexdigest()
            candidates[key][identity]=node;candidate_files[(key,identity)].append(record)
    reused=[];conflicts=[]
    for key,versions in sorted(candidates.items()):
        if len(versions)!=1:
            conflicts.append(key[1]+' / '+key[2]+': older XML versions disagree; attach the authoritative source.');continue
        identity,node=next(iter(versions.items()));primary[key]=node
        reused.extend(candidate_files[(key,identity)])
    root=E.Element('BILLBRIDGE_SOURCE_EVIDENCE',purpose='Review only - not a Tally import file')
    for key in sorted(primary):root.append(primary[key])
    contents=E.tostring(root,encoding='utf-8',xml_declaration=True);sha=hashlib.sha256(contents).hexdigest()
    output=folder/'reviews'/month/sha/'IDS-source-review.xml';_write(output,contents)
    info=inspect_ids_xml(output)
    evidence={r['sha256']:r for r in selected+reused}
    raw_guards={str(Path(x['path']).resolve()):x for x in primary_guards}
    for record in evidence.values():raw_guards[record['path']]=dict(path=record['path'],sha256=record['sha256'])
    result['native_xml']=dict(path=str(output.resolve()),sha256=sha,info=info,source_files=list(raw_guards.values()),
                              source_support=dict(primary_names=[Path(x).name for x in xml_paths],reused_vouchers=len(candidates)-len(conflicts),
                                                  source_count=len(evidence),conflicts=conflicts,warnings=list(dict.fromkeys(warnings))))
    return result


def attach_sources(paths,period,base,company,guid,session=None,previous=None):
    from monthly_workflow import inspect_month_files
    if not guid:
        legacy=inspect_month_files(paths,period);legacy['reports']={**(previous or{}),**legacy['reports']}
        legacy['warnings'].append('Load a verified company profile to retain earlier XML evidence automatically.')
        return legacy
    xml=[p for p in paths if Path(p).suffix.lower()=='.xml'];other=[p for p in paths if Path(p).suffix.lower()!='.xml']
    inspected=inspect_month_files(other,period)if other else dict(reports={},warnings=[])
    reports={**(previous or{}),**inspected['reports']}
    if xml:
        infos=[inspect_ids_xml(path)for path in xml]
        if not any(info.get('observed_period',{}).get('from','')<=period['to']and info.get('observed_period',{}).get('to','')>=period['from']for info in infos):
            raise ValueError('Attach an IDS XML export covering the selected month as well as any earlier supporting XML.')
        reports=compose(reports,xml,base,company,guid,period,session)
        support=reports['native_xml']['source_support']
        if support['reused_vouchers']:inspected['warnings'].append(str(support['reused_vouchers'])+' missing bill/original POS voucher(s) retained from saved XML evidence. Current exports take priority; amounts are still checked.')
        inspected['warnings']+=support['conflicts']+support['warnings']
    from sales_correction_carry import retain_corrections
    retained=retain_corrections(reports,period,base,company,session)
    return dict(reports=retained['reports'],warnings=inspected['warnings']+retained['warnings'],corrections=retained['corrections'])
