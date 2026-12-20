"""Explicit OTA-payer buyer corrections in audited working copies only.

OTA booking labels are not evidence that the actual guest is GST registered.
The caller must confirm the payer-only/B2C treatment. Genuine buyer GSTINs are
never selected by a payment account, a partial name, or a GSTIN alone.
"""
from collections import defaultdict
from copy import deepcopy
from datetime import datetime,timezone
from pathlib import Path
import hashlib,json,re,uuid
from ota_registry import company_index, label_key, load_companies

from excel_import import _load,_string,_date,_key,_summary_index,_reconcile_summary
from monthly_workflow import verify_report_files,_period_check,inspect_month_files
from report_corrections import _header,_safe_text,_json,_write


## Community distribution: no real-world payer labels or tax IDs bundled.
# Company-specific automatic buyer correction candidates are disabled by default.
OTA_BUYERS={}
OTA_TAG_ONLY={}
REGISTERED={'registeredperson','registered','regular','b2b'}
UNREGISTERED={'unregisteredperson','unregistered','consumer','b2c'}


def ota_label(name, companies=None):
    return 'OTA' if label_key(name) in company_index(companies) else ''


def _fingerprints(reports):
    return {role:item.get('sha256','')for role,item in reports.items()if item.get('path')}


def ids_guest_name(reference, narration):
    """Read the guest from an IDS room narration for this exact bill."""
    prefix = reference + '/'
    if not narration.startswith(prefix):
        return ''
    segment = narration[len(prefix):].split('/', 1)[0].strip()
    match = re.fullmatch(r'(.+)-([0-9]+[A-Za-z]?)', segment)
    if not match:
        return ''
    guest = match[1].strip()
    if not any(char.isalpha() for char in guest) or re.fullmatch(
            r'\d{1,4}[-. ](?:\d{1,2}|[A-Za-z]{3,9})(?:[-. ]\d{1,4})?', guest):
        return ''
    return guest


def _guest_names(reports):
    if not reports.get('native_xml'):return {}
    from ids_native_xml import read_ids_xml
    native=read_ids_xml(reports['native_xml']['path']);index=defaultdict(list)
    if any(native['repairs'].values()):return {}
    for row in native['vouchers']:index[(row['reference'],row['date'])].append(row)
    result={}
    for identity,rows in index.items():
        if len(rows)!=1 or rows[0]['issues']:continue
        guest=ids_guest_name(identity[0],rows[0]['narration'])
        if guest:result[identity]=guest
    return result


def _buyer_pairs(base_dir,company):
    pairs=OTA_BUYERS.copy()
    if base_dir is None or not company:return pairs
    from einvoice_details import policy
    profile_path=Path(base_dir)/'profile.json'
    if not profile_path.is_file():return pairs
    profile=json.loads(profile_path.read_text(encoding='utf-8-sig'))
    rules=policy(profile)
    if profile.get('company')==company and rules.get('company')==company and rules.get('enabled') is True:
        for name,gstin in OTA_TAG_ONLY.items():
            if gstin in rules.get('ota_payer_gstins',[]):pairs[name]=gstin
    return pairs


def plan_ota_buyers(reports,period,companies=None,*,base_dir=None,company=''):
    """List exact source-label/GSTIN pairs; no file or Tally writes."""
    _period_check(period);verify_report_files(reports)
    if not reports.get('sales'):raise ValueError('Attach GSTR Output Tax Excel first.')
    form,records,sheets=_load(reports['sales']['path'])
    if form!='gstr':raise ValueError('OTA buyer review needs the GSTR detailed report and Tax Summary.')
    by_bill=defaultdict(list)
    for row in records:
        identity=(_string(row.get('invoicenumber')),_date(row.get('invoicedate')))
        if period['from']<=identity[1]<=period['to']:by_bill[identity].append(row)
    summaries=_summary_index(sheets);guests=_guest_names(reports);fingerprints=_fingerprints(reports)
    result={'candidates':[],'already_unregistered':[],'preserved_registered':[],'tagged_only':[],
            'blocked':[],'period':deepcopy(period),'source_fingerprints':fingerprints}
    channels = company_index(companies)
    pairs = _buyer_pairs(base_dir,company)
    printed = {}
    if base_dir and company:
        settings_path = Path(base_dir) / 'excel_mappings.json'
        if settings_path.is_file():
            settings = json.loads(settings_path.read_text(encoding='utf-8-sig'))
            printed = settings.get(company, {}).get('printed_invoice_reviews', {})
    for (reference,day),rows in by_bill.items():
        names={_string(r.get('nameofrecipient'))for r in rows}
        gstins={_string(r.get('gstinuinofrecipient')).upper()for r in rows}
        kinds={_key(r.get('counterpartytype'))for r in rows}
        base={'reference':reference,'date':day,'names':sorted(names),'gstins':sorted(gstins)}
        recognised = {name for name in names if label_key(name) in channels}
        evidence = printed.get(reference, {})
        if evidence.get('date') == day and evidence.get('guest_buyer_confirmed'):
            if names == {evidence.get('buyer_name')} and gstins == {''} and kinds <= UNREGISTERED:
                result['already_unregistered'].append(base)
            else:
                result['blocked'].append(dict(base, reason='Source buyer differs from the confirmed guest. Review the saved bill correction.'))
            continue
        if evidence.get('date') == day and evidence.get('buyer_gstin'):
            if gstins == {evidence['buyer_gstin']} and names == {evidence.get('buyer_name')}:
                result['preserved_registered'].append(base)
            else:
                result['blocked'].append(dict(base, reason='Compare the buyer with the reviewed printed tax invoice before changing this bill.'))
            continue
        if recognised and not names.intersection(pairs):
            if len(names)!=1 or len(gstins)!=1 or len(kinds)!=1:
                result['blocked'].append(dict(base,reason='Source buyer details conflict across this full invoice/date.'))
            else:
                result['tagged_only'].append(dict(base,name=next(iter(names)),classification='OTA',
                    explanation='OTA channel tag only. Invoice buyer, GSTIN, registration and all amounts are unchanged.'))
            continue
        if not recognised:
            if any(gstins):result['preserved_registered'].append(base)
            continue
        if len(names)!=1 or len(gstins)!=1 or len(kinds)!=1:
            result['blocked'].append(dict(base,reason='Source buyer details conflict across this full invoice/date.'));continue
        name=next(iter(names));gstin=next(iter(gstins));kind=next(iter(kinds))
        if not gstin and kind in UNREGISTERED:
            result['already_unregistered'].append(base);continue
        if gstin!=pairs[name] or kind not in REGISTERED:
            result['blocked'].append(dict(base,reason='The exact OTA label, GSTIN and registered buyer type do not agree.'));continue
        groups={(_string(r.get('modulecode')),_string(r.get('submodule')),reference,day)for r in rows}
        if len(groups)!=1:
            result['blocked'].append(dict(base,reason='This full invoice/date occurs in multiple source sections.'));continue
        key=next(iter(groups));control=summaries.get(key,[])
        if len(control)!=1 or any(r.get('_errors')for r in rows+control):
            result['blocked'].append(dict(base,reason='A unique, calculated Tax Summary control is required.'));continue
        errors=_reconcile_summary(key,rows,summaries)
        if errors:
            result['blocked'].append(dict(base,reason='GSTR detail/summary controls disagree: '+'; '.join(errors)));continue
        result['candidates'].append(dict(reference=reference,date=day,name=name,gstin=gstin,
            registration=_string(rows[0].get('counterpartytype')),
            detail_rows=[{'sheet':r['_sheet'],'row':r['_row']}for r in rows],
            summary_row={'sheet':control[0]['_sheet'],'row':control[0]['_row']},
            source_fingerprints=deepcopy(fingerprints),xml_guest_name=guests.get((reference,day)),
            source_gross=_string(rows[0].get('invoicevalue')),
            explanation='OTA is the payment/booking account. Confirm that the actual invoice recipient is unregistered before applying this buyer correction.'))
    verify_report_files(reports)
    result['candidates'].sort(key=lambda row:(row['date'],row['reference']))
    return result


def _cell_snapshot(book):
    return {(sheet.title,cell.row,cell.column):(cell.value,cell.data_type)
            for sheet in book.worksheets for row in sheet.iter_rows()for cell in row if cell.value is not None}


def save_ota_buyers(reports,period,company,base_dir,selected,reason,confirmed_ota_payer=False):
    """Save one explicit buyer-only revision; amounts and XML stay intact."""
    if confirmed_ota_payer is not True:
        raise ValueError('Confirm that OTA is the payer and these invoices are for unregistered guests; preserve genuine buyer GSTINs.')
    company=_safe_text(company,'Company',True);reason=_safe_text(reason,'Buyer correction reason',True)
    if not isinstance(selected,list)or not selected:raise ValueError('Select the reviewed OTA invoices first.')
    companies=load_companies(base_dir,company)['companies']
    plan=plan_ota_buyers(reports,period,companies,base_dir=base_dir,company=company);index={(r['reference'],r['date']):r for r in plan['candidates']}
    targets=[];seen=set()
    for selection in selected:
        if not isinstance(selection,dict):raise ValueError('Select the source-bound OTA review rows.')
        identity=(selection.get('reference'),selection.get('date'))
        if identity in seen or identity not in index:raise ValueError('An invoice is repeated or is not an exact eligible OTA buyer.')
        candidate=index[identity]
        if selection.get('source_fingerprints')!=plan['source_fingerprints']:
            raise ValueError('The reports changed after OTA buyer review. Review the current files again.')
        for field in ('name','gstin','registration','detail_rows','summary_row'):
            if field in selection and selection[field]!=candidate[field]:raise ValueError('The selected OTA source details changed. Review again.')
        use_guest=selection.get('use_xml_guest_name',False)
        if not isinstance(use_guest,bool):raise ValueError('Choose whether to use the exact IDS guest name.')
        if use_guest and not candidate['xml_guest_name']:raise ValueError('No unique clean IDS guest name is available for this invoice.')
        targets.append((candidate,use_guest));seen.add(identity)
    from openpyxl import load_workbook
    book=load_workbook(reports['sales']['path'],data_only=False,keep_links=False)
    before=_cell_snapshot(book);edits=set();changes=[]
    def edit(sheet,row,column,field,value,derived=False):
        cell=book[sheet].cell(row,column);old=cell.value
        if old==value:return
        if cell.data_type=='f':raise ValueError('A buyer formula must be corrected in Excel before this source copy can be edited.')
        changes.append({'file':'GSTR','sheet':sheet,'row':row,'field':field,'before':_json(old),'after':value,'derived':derived})
        edits.add((sheet,row,column));_write(cell,value)
    try:
        for candidate,use_guest in targets:
            for source in candidate['detail_rows']:
                _,columns=_header(book[source['sheet']],{'modulecode','submodule','invoicenumber','invoicedate','gstinuinofrecipient','counterpartytype'})
                edit(source['sheet'],source['row'],columns['gstinuinofrecipient'],'gstinuinofrecipient','')
                edit(source['sheet'],source['row'],columns['counterpartytype'],'counterpartytype','Unregistered Person')
                if use_guest:edit(source['sheet'],source['row'],columns['nameofrecipient'],'nameofrecipient',candidate['xml_guest_name'])
            control=candidate['summary_row']
            _,columns=_header(book[control['sheet']],{'modulecode','submodule','billdate','invoice','invoicevalue','taxableamount'})
            if 'gstn'in columns:edit(control['sheet'],control['row'],columns['gstn'],'gstn','',True)
        if not changes:raise ValueError('No buyer fields changed.')
        verify_report_files(reports)
        revision=datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S')+'-'+uuid.uuid4().hex[:8]
        company_key=hashlib.sha256(company.encode('utf-8')).hexdigest()[:24]
        folder=Path(base_dir)/'corrections'/company_key/period['from'][:7]/revision
        folder.mkdir(parents=True,exist_ok=False);target=folder/'GSTR-corrected.xlsx';book.save(target)
        check=load_workbook(target,data_only=False,keep_links=False)
        try:
            after=_cell_snapshot(check)
            if {k:v for k,v in before.items()if k not in edits}!={k:v for k,v in after.items()if k not in edits}:
                raise ValueError('An unrelated workbook cell changed. Do not use this correction copy.')
        finally:check.close()
        new=inspect_month_files([target],period)['reports']['sales'];final=deepcopy(reports)
        previous=reports['sales'];audit_path=folder/'correction-audit.json'
        new.update(corrected_copy=True,original_path=previous.get('original_path',previous['path']),
            original_sha256=previous.get('original_sha256',previous['sha256']),
            correction_audit_path=str(audit_path.resolve()),correction_revision=revision)
        final['sales']=new
        verify_report_files(reports)
        audit={'revision':revision,'revision_dir':str(folder.resolve()),'created_at':datetime.now(timezone.utc).isoformat(),
            'company':company,'period':deepcopy(period),'reason':reason,'confirmed_ota_payer':True,
            'correction_kind':'OTA payer / unregistered actual recipient','selected_invoices':[{'reference':r['reference'],'date':r['date'],'booking_label':r['name'],'use_xml_guest_name':guest}for r,guest in targets],
            'changes':changes,'sources_before':{k:{'path':v['path'],'sha256':v['sha256']}for k,v in reports.items()},
            'sources_after':{k:{'path':v['path'],'sha256':v['sha256']}for k,v in final.items()},
            'numeric_values_unchanged':True,'unrelated_workbook_cells_unchanged':True,'original_IDS_files_changed':False,
            'XML_changed':False,'Tally_updated':False,'status':'Buyer correction copy saved; check with Tally again. Existing Tally invoices require separate verified correction.'}
        audit_path.write_text(json.dumps(_json(audit),indent=2,ensure_ascii=False),encoding='utf-8')
        return {'reports':final,'audit':audit}
    finally:book.close()


def ota_source_summary(result,reports):
    """Read existing checked source buyer proof without changing IRN flags."""
    output={'already_unregistered':0,'ota_registered_review':0,'genuine_registered_preserved':0}
    if result.get('report_fingerprints')!=_fingerprints(reports):return dict(output,needs_fresh_check=True)
    for row in result.get('comparison',{}).get('rows',[]):
        proof=row.get('source_buyer_gst')or{}
        if proof.get('registration_type')=='Unregistered/Consumer':output['already_unregistered']+=1
        elif proof.get('gstin'):
            if proof['gstin']in set(OTA_BUYERS.values()):output['ota_registered_review']+=1
            else:output['genuine_registered_preserved']+=1
    return output
