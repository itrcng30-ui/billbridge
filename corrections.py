"""Read-only correction lists and explicit local pending-bill decisions.

These helpers never write invoices, contact Tally or change source reports.
SPDX-License-Identifier: MIT
"""
from copy import deepcopy
from datetime import date,datetime,timezone
from decimal import Decimal,InvalidOperation
from pathlib import Path
from types import SimpleNamespace
import hashlib
import json
import os
import re
import tempfile

from review_guidance import next_step


def _texts(value):
    if isinstance(value,(list,tuple)):return [str(x).strip()for x in value if str(x).strip()]
    return [str(value).strip()]if value else[]


def _saved_matches(result,reference,day):
    return [v for v in result.get('sales_snapshot',{}).get('vouchers',[])
            if not v.get('cancelled')and not v.get('optional')and v.get('date')==day
            and reference in {v.get('reference'),v.get('voucher_number')}]


def correction_rows(result,reports,mappings):
    """Return actionable Sales only; IRN/address completion stays in its own list."""
    output=[];comparison={}
    for row in result.get('comparison',{}).get('rows',[]):
        comparison.setdefault((row.get('invoice'),row.get('date')),[]).append(row)
    extra=result.get('correction_review',[])
    if isinstance(extra,dict):extra=[dict(value,reference=key)for key,value in extra.items()if isinstance(value,dict)]
    if not isinstance(extra,list):extra=[]
    gstr_hash=reports.get('sales',{}).get('sha256','')
    for original in result.get('rows',[]):
        if original.get('kind','Sales')!='Sales':continue
        reference=original.get('invoice',original.get('reference',''));day=original.get('date','')
        matches=comparison.get((reference,day),[]);comp=matches[0]if len(matches)==1 else{}
        saved=bool(comp.get('tally')or original.get('entries')or _saved_matches(result,reference,day))
        source=deepcopy(comp.get('source')or{});tally=deepcopy(comp.get('tally')or{})
        status=original.get('status','')
        if status=='Zero-value bill':continue
        try:zero=bool(source)and all(v is not None and Decimal(str(v))==0 for v in source.values())
        except (InvalidOperation,ValueError,TypeError):zero=False
        if zero and not saved:continue
        hold=mappings.get('invoice_holds',{}).get(reference,{})
        held=bool(not saved and isinstance(hold,dict)and gstr_hash and hold.get('date')==day and hold.get('gstr_sha256')==gstr_hash)
        alerts=[a.get('message','')for a in result.get('source_alerts',[])if a.get('reference')==reference]
        review=[r for r in extra if isinstance(r,dict)and r.get('reference',r.get('invoice'))==reference and(not r.get('date')or r['date']==day)]
        review_errors=[r for r in review if r.get('status')not in ('Ready','Saved','Duplicate')]
        clean=status in ('Saved and matched','Saved — approved adjustment','Matched','Matched with RoundOff')
        clean=clean or(status=='Saved — Tally tax retained'and bool(comp.get('tally_tax_retained')))
        if clean and not original.get('gst_pending')and not alerts and not review_errors:continue
        notes=_texts(original.get('notes'))+_texts(comp.get('reasons'))
        for alert in alerts:notes+=_texts(alert)
        for record in review_errors:
            notes+=_texts(record.get('message',record.get('reason',record.get('notes'))))
        if held:notes+=_texts(hold.get('reason'))
        if len(matches)>1:notes.append('Repeated full invoice/date controls need review before continuing.')
        notes=list(dict.fromkeys(notes))
        if saved:
            state='Saved — GST correction'if original.get('gst_pending')else'Saved — amount correction'
            step='Already saved in Tally. Confirm the corrected IDS figures, then correct that existing voucher in Tally. Do not create this bill again. Check again afterwards.'
            if original.get('source_buyer_pending')and not original.get('native_gst_pending'):
                state='Saved — source buyer review'
                step='Compare the final invoice buyer with the current source report and existing Tally voucher. Correct the record that disagrees with the invoice. Do not post this bill again.'
        else:
            state='Kept pending'if held else'Needs correction / review'
            # A released hold is not approval and does not make a bill Ready.
            if status=='Pending by your choice'and not held:
                status=comp.get('status','Missing in Tally')
                notes=[n for n in notes if not n.casefold().startswith(('pending by your choice','user requested: keep this hotel bill pending','kept pending'))]
            step=next_step(SimpleNamespace(status=status,message=' '.join(notes),parsed={}))
            reviewed_steps=[r['next_step']for r in review if r.get('next_step')]
            if len(reviewed_steps)==1:step=reviewed_steps[0]
            if held:step='Kept pending as requested. Attach corrected reports if needed, then choose Release for review and Check again. Release does not approve or save the bill.'
        review_ready=bool(not saved and not held and len(review)==1 and review[0].get('status')=='Ready')
        if review_ready:state='Ready to review and post'
        output.append({'invoice':reference,'date':day,'party':original.get('party',''),'total':original.get('total'),
                       'state':state,'status':status,'reason':'\n'.join(notes)or'Check this bill against the source reports.',
                       'next_step':step,'saved':saved,'held':held,'review_ready':review_ready,'gst_pending':bool(original.get('gst_pending')),
                       'source_buyer_pending':bool(original.get('source_buyer_pending')),'native_gst_pending':bool(original.get('native_gst_pending')),
                       'source':source,'tally':tally,'entries':deepcopy(original.get('entries')or[]),
                       'company':result.get('company',''),'gstr_sha256':gstr_hash,
                       'hold_snapshot':deepcopy(hold)if held else None})
    return output


def apply_invoice_holds(items,mappings):
    """Apply current holds after every promotion; no amount or ledger changes."""
    hashes={}
    holds=mappings.get('invoice_holds',{})
    if not isinstance(holds,dict):raise ValueError('Saved pending decisions need review before preparing bills.')
    for item in items:
        if item.status in ('Saved','Duplicate')or item.kind not in ('Sales','Receipt'):continue
        draft=item.draft
        sale=draft.get('linked_sales_draft',{})if item.kind=='Receipt'else draft
        if not isinstance(sale,dict):sale={}
        reference=draft.get('linked_sales_reference')if item.kind=='Receipt'else draft.get('reference')
        day=draft.get('linked_sales_date')if item.kind=='Receipt'else draft.get('date')
        proof=next((obj[key]for obj in(draft,sale)for key in('xml_hotel_proof','xml_credit_proof','xml_payment_proof','invoice_hold_source')
                    if isinstance(obj.get(key),dict)and obj[key].get('gstr_sha256')),None)
        if proof is None and item.status=='Ready':
            source=item.parsed.get('source',{})
            for raw in(source.get('workbook','')if isinstance(source,dict)else'',item.path):
                if not raw:continue
                path=Path(raw)
                if path.suffix.lower()!='.xlsx' or not path.is_file():continue
                key=str(path.resolve())
                if key not in hashes:hashes[key]=hashlib.sha256(path.read_bytes()).hexdigest()
                proof={'gstr_path':str(path),'gstr_sha256':hashes[key],'reference':reference,'date':day}
                draft['invoice_hold_source']=deepcopy(proof)
                item.parsed['invoice_hold_source']=deepcopy(proof)
                # This provenance becomes part of the review signature, so an
                # older approval must be renewed even when accounting is equal.
                item.reviewed=False;item._review_signature=''
                break
        current=holds.get(reference,{})
        if item.status!='Ready'or not isinstance(current,dict)or current.get('date')!=day:continue
        if proof is None:
            message='Cannot verify the source of this pending bill. Attach the original GSTR Excel and check again.'
        elif current.get('gstr_sha256')!=proof['gstr_sha256']:continue
        else:message='Pending by your choice: '+str(current.get('reason','Review this invoice before posting.'))+' Release for review, then check again before saving.'
        item.status='Needs correction';item.message=message+('\n'+item.message if item.message else'')
        item.reviewed=False;item._review_signature='';item.parsed['entries_review_required']=True
    return items


def change_hold(settings_path,company,row,reports,hold,reason=''):
    """Set/release one reviewed hold; atomically preserve every other setting."""
    from monthly_workflow import verify_report_files
    if not isinstance(hold,bool):raise ValueError('Choose Keep pending or Release for review.')
    if not isinstance(company,str)or not company.strip():raise ValueError('Choose the company first.')
    if row.get('company')and row['company']!=company:raise ValueError('This correction belongs to another company. Check again.')
    if row.get('saved'):raise ValueError('This bill is already saved. Correct its existing Tally voucher; do not prepare another entry.')
    reference=row.get('invoice','');day=row.get('date','')
    if not isinstance(reference,str)or not reference.strip()or reference!=reference.strip()or re.search(r'[\x00-\x1f]',reference):
        raise ValueError('Select one full invoice number before changing its pending decision.')
    if not isinstance(day,str)or not re.fullmatch(r'\d{4}-\d{2}-\d{2}',day):raise ValueError('Check the invoice date before continuing.')
    date.fromisoformat(day)
    digest=reports.get('sales',{}).get('sha256','')
    if not re.fullmatch(r'[0-9a-f]{64}',digest)or row.get('gstr_sha256')!=digest:
        raise ValueError('The reports changed since this correction was shown. Check again before changing its pending decision.')
    verify_report_files(reports)
    path=Path(settings_path)
    try:raw=path.read_bytes()
    except FileNotFoundError:raw=None
    try:data=json.loads(raw.decode('utf-8'))if raw is not None else{}
    except (ValueError,UnicodeError)as error:raise ValueError('Saved settings cannot be read. No pending decisions were changed.')from error
    if not isinstance(data,dict)or not isinstance(data.get(company,{}),dict):
        raise ValueError('Saved company settings need review. No pending decisions were changed.')
    settings=deepcopy(data.get(company,{}));holds=settings.get('invoice_holds',{})
    history=settings.get('invoice_hold_history',[])
    if not isinstance(holds,dict)or any(not isinstance(v,dict)for v in holds.values())or not isinstance(history,list):
        raise ValueError('Saved pending decisions need review. No pending decisions were changed.')
    current=holds.get(reference)
    at=datetime.now(timezone.utc).isoformat()
    if hold:
        if not isinstance(reason,str):raise ValueError('Use a short explanation for keeping the bill pending.')
        message=reason.strip()or'Kept pending by user for review.'
        holds[reference]={'date':day,'gstr_sha256':digest,'reason':message,'recorded_at':at}
    else:
        if not isinstance(current,dict)or current.get('date')!=day or current.get('gstr_sha256')!=digest:
            raise ValueError('This bill has no matching current hold to release. Check again.')
        if row.get('hold_snapshot')!=current:
            raise ValueError('The pending decision changed since it was shown. Check again before releasing it.')
        del holds[reference];message=current.get('reason','')
    history.append({'action':'hold'if hold else'release','invoice':reference,'date':day,'gstr_sha256':digest,
                    'xml_sha256':reports.get('native_xml',{}).get('sha256',''),'reason':message,'recorded_at':at})
    settings['invoice_holds']=holds;settings['invoice_hold_history']=history;data[company]=settings
    path.parent.mkdir(parents=True,exist_ok=True)
    temporary=None
    try:
        with tempfile.NamedTemporaryFile(mode='w',encoding='utf-8',prefix=path.stem+'-',suffix='.tmp',dir=path.parent,delete=False)as stream:
            temporary=Path(stream.name);json.dump(data,stream,indent=2,ensure_ascii=False);stream.flush();os.fsync(stream.fileno())
        try:latest=path.read_bytes()
        except FileNotFoundError:latest=None
        if latest!=raw:raise ValueError('Settings changed in another window. Check again before changing the pending decision.')
        temporary.replace(path)
    finally:
        if temporary is not None and temporary.exists():temporary.unlink()
    return deepcopy(settings)
