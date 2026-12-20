"""Prepare an explicit GSTR posting preview, then post only approved ready bills."""
from copy import deepcopy
from decimal import Decimal
import hashlib,json

from bulk_core import approve_item,save_reviewed
from core import validate_draft
from monthly_workflow import verify_report_files,check_month

FIELDS=('revenue','service_charges','taxable','cgst','sgst','igst','cess','other_taxes','gross')


def _apply_buyer_holds(items,profile):
    """Hold a final Sales and all its new linked financial entries together."""
    from customer_ledgers import validate_party_gst
    from einvoice_details import validate_sale
    held={}
    for item in items:
        if item.kind=='Sales' and (item.status=='Ready' or
                (item.status=='Needs correction' and item.draft.get('entries'))):
            errors=validate_sale(item.draft,profile)
            if item.status=='Ready':errors+=validate_party_gst(item.draft,profile)
            if errors:
                item.status='Needs correction';item.message='\n'.join(errors)
                item.reviewed=False;item._review_signature=''
                held[(item.draft.get('reference'),item.draft.get('date'))]=item.message
    for item in items:
        if item.kind in('Receipt','Journal')and item.status=='Ready':
            key=(item.draft.get('linked_sales_reference'),item.draft.get('linked_sales_date'))
            if key in held:
                item.status='Needs correction';item.message=held[key]
                item.reviewed=False;item._review_signature=''


def finalize_prepared(items,profile,mappings,tax_masters=None,progress=None):
    """Shared offline final checks for monthly review and the posting preview.

    No approval or Tally request is made here. A blocked Sales also blocks its
    linked new collection and advance application.
    """
    total=sum(item.status=='Ready'for item in items);count=0
    for item in items:
        if item.status=='Ready':
            count+=1
            if callable(progress):progress(f'Verifying prepared bill {count} of {total}…')
            errors=validate_draft(item.draft,profile)
            if errors:item.status='Needs correction';item.message='\n'.join(errors)
        item.reviewed=False;item._review_signature=''
    if profile.get('sales_tax_policy',{}).get('mode')=='Tally flat local tax':
        from sales_tax_policy import apply_tax_policy
        if callable(progress):progress('Checking dated Tally tax rates and the source-proven checkout RoundOff limit…')
        items=apply_tax_policy(items,profile,mappings,tax_masters or [])
        for item in items:
            if item.status=='Ready':
                errors=validate_draft(item.draft,profile)
                if errors:item.status='Needs correction';item.message='\n'.join(errors)
    _apply_buyer_holds(items,profile)
    held={(i.draft.get('reference'),i.draft.get('date')):i.message for i in items
          if i.kind=='Sales'and i.status=='Needs correction'}
    for item in items:
        if item.kind in('Receipt','Journal')and item.status=='Ready':
            key=(item.draft.get('linked_sales_reference'),item.draft.get('linked_sales_date'))
            if key in held:
                item.status='Needs correction';item.message=held[key]
                item.reviewed=False;item._review_signature=''
    return items


def preview_totals(check,items,profile=None):
    """Show the full target and actual ready additions; missing money stays visible."""
    summary=check['comparison']['summary']
    target=summary.get('source_totals',{})
    # Compare the attached bills with their own Tally vouchers.
    actual=summary.get('linked_tally_totals',summary.get('tally_totals',{}))
    index={}
    for row in check['comparison']['rows']:index.setdefault((row['invoice'],row['date']),[]).append(row)
    additions={key:Decimal(0)for key in FIELDS};seen=set();roundoff=Decimal(0)
    for item in items:
        if item.kind!='Sales'or item.status!='Ready':continue
        d=item.draft;identity=(d['reference'],d['date']);matches=index.get(identity,[])
        if identity in seen or len(matches)!=1 or matches[0]['status']!='Missing in Tally':
            raise ValueError('A ready Sales bill is repeated or already in Tally. Check again before posting.')
        seen.add(identity);source=matches[0]['source']
        for key in FIELDS:
            if source.get(key)is None:raise ValueError('A GSTR amount is incomplete for '+d['reference'])
            additions[key]+=Decimal(str(source[key]))
        delta=Decimal(d['total'])-Decimal(str(source['gross']))
        if abs(delta)>Decimal('1')and(not profile or not d.get('xml_hotel_proof')or validate_draft(d,profile)):
            raise ValueError('A ready Sales total differs from GSTR beyond proven bill rounding.')
        additions['gross']+=delta;roundoff+=delta
        if d.get('tally_tax_proof'):
            proof=d['tally_tax_proof']
            if not profile or validate_draft(d,profile):raise ValueError('The Tally tax calculation changed. Prepare again.')
            roundoff+=Decimal(proof['calculation']['roundoff'])-delta
            for head in('cgst','sgst'):
                additions[head]+=Decimal(proof['calculation']['taxes'][head.upper()])-Decimal(str(source[head]))
    rows=[]
    for key in FIELDS:
        a,b=target.get(key),actual.get(key)
        after=Decimal(str(b))+additions[key]if b is not None else None
        rows.append({'field':key,'gstr':a,'tally':b,'ready_new':format(additions[key],'.2f'),
            'after_posting':format(after,'.2f')if after is not None else None,
            'remaining':format(Decimal(str(a))-after,'.2f')if a is not None and after is not None else None})
    missing={key for key,value in index.items()if len(value)==1 and value[0]['status']=='Missing in Tally'}
    existing_review={(r.get('invoice'),r.get('date'))for r in check.get('rows',[])
        if r.get('kind','Sales')=='Sales'and r.get('entries')and
        (r.get('gst_pending')or r.get('status')=='Saved — check difference')}
    existing_review.update((i.draft.get('reference'),i.draft.get('date'))for i in items
        if i.kind=='Sales'and i.status=='Needs correction'and(i.draft.get('reference'),i.draft.get('date'))not in missing)
    return {'rows':rows,'ready_sales':len(seen),'ready_receipts':sum(i.kind=='Receipt'and i.status=='Ready'for i in items),
            'ready_journals':sum(i.kind=='Journal'and i.status=='Ready'for i in items),
            'zero_sales':sum(i.kind=='Sales'and i.status=='Zero-value bill'for i in items),
            'ready_roundoff':format(roundoff,'.2f'),'held_sales':sum(i.kind=='Sales'and i.status=='Needs correction'and(i.draft.get('reference'),i.draft.get('date'))in missing for i in items),
            'existing_review':len(existing_review)}


def prepare_posting(profile,mappings,reports,period,port=9000,approved_adjustments=None,progress=None,collection_reviews=None,transfer_dir=None):
    """Fresh read-only check; no master or voucher import happens here."""
    from tally_client import TallyClient
    from customer_ledgers import read_masters,refreshed_profile
    from excel_import import prepare_excel
    from excel_ui import apply_comparison_status
    from xml_pos_credit import prepare_pos_credit
    from sales_receipts import separate_sales_receipts
    from hotel_sales import prepare_hotel_sales,recover_hotel_receipts
    from ids_native_xml import read_ids_xml
    from room_postings import build_room_postings,apply_room_posting_policy,room_sales_context
    from corrections import apply_invoice_holds
    verify_report_files(reports)
    if not {'sales','native_xml'}<=set(reports):raise ValueError('Upload GSTR Output Tax Excel and IDS XML for the same dates first.')
    if reports['sales'].get('info',{}).get('format')!='gstr':raise ValueError('Use the original GSTR Output Tax Report for full amount checking.')
    client=TallyClient(port)
    if profile['company']not in client.companies():raise ValueError('Open the selected company in Tally before preparing posting.')
    if profile.get('posting_history_scope',{}).get('company_guid')and getattr(client,'_company_guids',{}).get(profile['company'])!={profile['posting_history_scope']['company_guid']}:
        raise ValueError('The open Tally company does not match this saved company profile. Select the correct company before preparing.')
    current=refreshed_profile(profile,read_masters(client,profile['company']))
    from sales_mapping_refresh import refreshed_mappings
    mappings,mapping_notes=refreshed_mappings(reports['sales']['path'],reports['native_xml']['path'],current,mappings)
    tax_masters=None
    if current.get('sales_tax_policy',{}).get('mode')=='Tally flat local tax':
        from sales_tax_policy import read_tax_masters
        tax_masters=read_tax_masters(client,current['company'])
    check=check_month(current,mappings,reports,period,port,approved_adjustments,progress=progress,prepare_review=False,collection_reviews=collection_reviews,transfer_dir=transfer_dir)
    check['refreshed_mapping_notes']=list(dict.fromkeys(check.get('refreshed_mapping_notes',[])+mapping_notes))
    if callable(progress):progress('Preparing supported new bills for your review…')
    gstr=reports['sales']['path'];xml=reports['native_xml']['path'];payment=reports.get('settlements',{}).get('path','')
    items=prepare_excel(gstr,current,mappings,payment,native_xml_path=xml)
    apply_comparison_status(items,check['comparison'])
    items=prepare_pos_credit(items,check['comparison'],current,mappings,xml)
    items=separate_sales_receipts(items,current,mappings,check['sales_snapshot'],check['receipt_snapshot'],tax_masters=tax_masters)
    revenue=None
    if reports.get('ids_billwise_revenue'):
        from ids_revenue import inspect_revenue
        revenue=inspect_revenue(reports['ids_billwise_revenue']['path'])
    room_context=room_sales_context(check['sales_snapshot'],check.get('prior_room_sales_snapshot'),check.get('credit_snapshot'))
    hotel_context=deepcopy(check['sales_snapshot']);hotel_context['_pos_original_snapshot']=room_context
    from checkout_allocation import confirmed_mappings
    hotel_maps=confirmed_mappings(mappings,check,transfer_dir)
    items=prepare_hotel_sales(items,check['comparison'],current,hotel_maps,revenue,xml,hotel_context)
    items=recover_hotel_receipts(items,check['comparison'],current,hotel_maps,xml,check['sales_snapshot'],check['receipt_snapshot'],revenue,tax_masters=tax_masters)
    room=build_room_postings(gstr,read_ids_xml(xml),current,mappings,check['sales_snapshot'],period,check.get('prior_room_sales_snapshot'),check.get('credit_snapshot'))
    items=apply_room_posting_policy(items,room);items=apply_invoice_holds(items,mappings)
    from advance_adjustments import split_advance_adjustments,recover_advance_adjustments
    items=split_advance_adjustments(items,current,mappings)
    items=recover_advance_adjustments(items,check['comparison'],current,mappings,xml,check['sales_snapshot'],check.get('journal_snapshot',{}),revenue,tax_masters=tax_masters)
    from correction_review import summarize_prepared
    missing={(r['invoice'],r['date'])for r in check.get('comparison',{}).get('rows',[])if r.get('status')=='Missing in Tally'}
    check['correction_review']=summarize_prepared(items,missing)
    saved={(r['invoice'],r['date'])for r in check.get('rows',[])if r.get('kind')=='Sales'and r.get('entries')and r.get('status')in('Saved and matched','Saved — approved adjustment','Saved — Tally tax retained')and not r.get('gst_pending')}
    zero={(r['invoice'],r['date'])for r in check.get('rows',[])if r.get('kind')=='Sales'and r.get('status')=='Zero-value bill'}
    for item in items:
        if item.kind=='Sales'and(item.draft.get('reference'),item.draft.get('date'))in zero:
            item.status='Zero-value bill';item.message='All GSTR amounts are zero; no financial entry is needed.'
        if item.kind=='Sales'and(item.draft.get('reference'),item.draft.get('date'))in saved:
            item.status='Duplicate';item.message='Already saved in Tally; GSTR sales/GST match. Recorded bill rounding is separate.'
    items=finalize_prepared(items,current,mappings,tax_masters,progress)
    items.sort(key=lambda i:(i.draft.get('date',''),i.draft.get('linked_sales_reference',i.draft.get('reference','')),{'Sales':0,'Journal':1,'Receipt':2}.get(i.kind,3)))
    # Apply buyer-master compatibility only after advance/collection splits;
    # their intermediate financial party is not the final Sales buyer ledger.
    check['correction_review']=summarize_prepared(items,missing)
    verify_report_files(reports)
    bundle={'company':current['company'],'profile':current,'mappings':deepcopy(mappings),'reports':deepcopy(reports),
        'period':deepcopy(period),'check':check,'items':items,'totals':preview_totals(check,items,current)}
    bundle['ready_hash']=ready_hash(items)
    return bundle


def ready_hash(items):
    drafts=[i.draft for i in items if i.status=='Ready']
    return hashlib.sha256(json.dumps(drafts,sort_keys=True,ensure_ascii=False).encode('utf-8')).hexdigest()


def post_ready(bundle,client,db_path,on_progress=None,cancel_event=None):
    """Called only after the displayed batch is explicitly approved."""
    verify_report_files(bundle['reports'])
    if bundle['company']!=bundle['profile']['company']or bundle['ready_hash']!=ready_hash(bundle['items']):
        raise ValueError('The prepared batch changed. Check again before posting.')
    items=deepcopy(bundle['items']);profile=deepcopy(bundle['profile'])
    for item in items:
        if item.status=='Ready':approve_item(item,item.draft,profile)
    return save_reviewed(items,profile,client,db_path,on_progress=on_progress,cancel_event=cancel_event)
