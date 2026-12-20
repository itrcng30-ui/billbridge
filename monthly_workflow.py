"""Company-scoped monthly workspaces and read-only Tally checks.

Opening, attaching, checking and reporting never import vouchers.
SPDX-License-Identifier: MIT
"""
from __future__ import annotations
import calendar
from collections import Counter
from copy import deepcopy
from datetime import date,datetime,timezone
from decimal import Decimal as D
import hashlib
from html import escape
import json
from pathlib import Path
import re

ROLES={'sales':'GSTR sales','settlements':'POS bill payments','ids_billwise_revenue':'Hotel bill-wise revenue','native_xml':'IDS XML narrations and advances','fo_settlements':'Hotel settlement summary','pos_tax':'POS tax check','receipts':'Purchase receipt register','invoice':'Purchase invoices','consumption':'Consumption'}

def month_period(year,month,cutoff=None):
    year,month=int(year),int(month)
    if not 2000<=year<=2099:raise ValueError('Choose a year from 2000 to 2099.')
    last=calendar.monthrange(year,month)[1]
    day=last if cutoff in(None,'')else int(cutoff)
    return {'from':date(year,month,1).isoformat(),'to':date(year,month,day).isoformat()}

def _period_check(period):
    a,b=(date.fromisoformat(period[k])for k in('from','to'))
    if a.day!=1 or b<a or(a.year,a.month)!=(b.year,b.month):raise ValueError('Use dates within one month, beginning on day 1.')
    return a.strftime('%Y-%m')

def _file_hash(path):
    h=hashlib.sha256()
    with Path(path).open('rb')as stream:
        for block in iter(lambda:stream.read(1024*1024),b''):h.update(block)
    return h.hexdigest()

def _json_safe(obj):
    if isinstance(obj,dict):return {str(k):_json_safe(v)for k,v in obj.items()}
    if isinstance(obj,(list,tuple,set)):return [_json_safe(x)for x in obj]
    if isinstance(obj,(D,Path,date,datetime)):return str(obj)
    return obj

class LaterSalesDate(ValueError):
    def __init__(self,observed):
        self.observed=observed
        super().__init__('The GSTR dates '+observed['from']+' to '+observed['to']+' are outside the selected period. Choose the correct month / last day.')


def inspect_month_files(paths,period):
    """Recognize original column layouts, retaining observed source date ranges."""
    _period_check(period)
    from ids_sources import classify_report,inspect_support
    from excel_import import inspect_workbook
    from reconciliation import source_period
    from purchase_ui import classify_purchase_report,inspect_purchase_batch
    reports={};warnings=[]
    for raw in paths:
        p=Path(raw).resolve()
        if p.suffix.lower()=='.xml':
            from ids_native_xml import inspect_ids_xml
            role='native_xml';info=inspect_ids_xml(p)
        elif p.suffix.lower()=='.xlsx':
            try:kind=classify_report(p)
            except ValueError as source_error:
                try:
                    role=classify_purchase_report(p)
                    purchase=inspect_purchase_batch([p])
                    info=purchase[role]['info']
                except ValueError:raise source_error
            else:
                role='sales'if kind in('gstr','simple')else kind
                if kind in('gstr','simple','settlements'):info=inspect_workbook(p)
                elif kind=='ids_billwise_revenue':
                    from ids_revenue import inspect_revenue
                    info=inspect_revenue(p)
                else:info=inspect_support(p,kind)
                if kind=='gstr':
                    observed=source_period(p)
                    if observed['from']>=period['from'] and observed['to']>period['to'] and observed['to'][:7]==period['from'][:7]:
                        raise LaterSalesDate(observed)
                    if observed['from']<period['from']or observed['to']>period['to']:
                        raise ValueError('The GSTR dates '+observed['from']+' to '+observed['to']+' are outside the selected period. Choose the correct month / last day.')
                    info['observed_period']=observed
                    if observed!=period:warnings.append('GSTR contains bill dates '+observed['from']+' to '+observed['to']+'. Check that the export includes all bills through '+period['to']+'.')
        else:raise ValueError('Choose original .xlsx reports or an IDS .xml file.')
        if role in reports:raise ValueError('Choose one '+ROLES.get(role,role)+' report at a time. Two files have the same report columns.')
        if role in('receipts','invoice')and any(x in reports for x in('receipts','invoice')):raise ValueError('Choose one purchase source: final invoices OR Receipt Register.')
        observed=info.get('period') or {}
        first=observed.get('from',observed.get('date_from',''));last=observed.get('to',observed.get('date_to',''))
        if role in('ids_billwise_revenue','receipts','invoice')and first and last and(first<period['from']or last>period['to']):
            raise ValueError(ROLES[role]+' contains dates outside the selected period. Choose the correct month / last day.')
        if role=='consumption':
            heading=str(info.get('month',''))
            if heading and re.fullmatch(r'\d{4}-\d{2}',heading)and heading!=period['from'][:7]:raise ValueError('Consumption report is for another month.')
        if role=='native_xml':
            observed=info.get('observed_period',{})
            if observed.get('from')and observed.get('to')and(observed['to']<period['from']or observed['from']>period['to']):
                raise ValueError('The IDS XML is for another period. Export XML for the selected month / last day.')
        reports[role]={'path':str(p),'info':_json_safe(info),'sha256':_file_hash(p)}
    if not reports:raise ValueError('Select at least one report.')
    return {'reports':reports,'warnings':warnings}

def _month_path(base_dir,company,month_key):
    if not isinstance(company,str)or not company.strip():raise ValueError('Choose the Tally company first.')
    if not re.fullmatch(r'20\d{2}-(?:0[1-9]|1[0-2])',month_key):raise ValueError('Use month YYYY-MM.')
    digest=hashlib.sha256(company.encode('utf-8')).hexdigest()[:24]
    return Path(base_dir)/'months'/digest/(month_key+'.json')

def save_month(base_dir,company,month_key,data):
    target=_month_path(base_dir,company,month_key)
    if data.get('period')and _period_check(data['period'])!=month_key:raise ValueError('Workspace dates do not match the chosen month.')
    payload={'schema':1,'company':company,'month':month_key,**_json_safe(data)}
    payload['company']=company;payload['month']=month_key
    target.parent.mkdir(parents=True,exist_ok=True)
    temp=target.with_suffix('.tmp');temp.write_text(json.dumps(payload,ensure_ascii=False,indent=2),encoding='utf-8');temp.replace(target)
    return target

def load_month(base_dir,company,month_key):
    target=_month_path(base_dir,company,month_key)
    if not target.exists():return {}
    data=json.loads(target.read_text(encoding='utf-8'))
    if data.get('company')!=company or data.get('month')!=month_key or data.get('schema')!=1:raise ValueError('This saved month does not belong to the selected company.')
    return data

def check_review_source(base_dir,company,period,reports):
    """An open editor may still reference valid files from a superseded revision."""
    saved=load_month(base_dir,company,_period_check(period))
    if saved and (saved.get('reports',{})!=reports or saved.get('period')!=period):
        raise ValueError('A newer review exists. Reopen this month before editing. Your open changes have been kept.')

def verify_report_files(reports):
    for role,item in reports.items():
        if not Path(item['path']).is_file():raise ValueError('Report missing: '+Path(item['path']).name+'. Attach the current file again.')
        if not item.get('sha256')or _file_hash(item['path'])!=item['sha256']:raise ValueError('Report changed: '+Path(item['path']).name+'. Attach the updated reports again before checking or preparing entries.')
        for source in item.get('source_files',[]):
            if not source.get('sha256')or not Path(source['path']).is_file()or _file_hash(source['path'])!=source['sha256']:
                raise ValueError('Attached XML source changed or moved: '+Path(source['path']).name+'. Attach the updated reports again before checking or preparing entries.')

def _active(snapshot):return [v for v in snapshot.get('vouchers',[])if not v.get('cancelled')and not v.get('optional')]


def attach_source_buyer_gst(comparison,gstr_path):
    """Bind buyer registration proof to each full source bill/date, read-only."""
    from reconciliation import _source_tables
    from excel_import import _string,_key
    details,_=_source_tables(gstr_path);by_bill={}
    for record in details:
        by_bill.setdefault((_string(record.get('invoicenumber')),record['_date']),[]).append(record)
    unregistered={'unregisteredperson','unregistered','consumer','b2c'}
    registered={'registeredperson','registered','regular','b2b'}
    for row in comparison['rows']:
        records=by_bill.get((row['invoice'],row['date']),[]);issues=[]
        gstins={_string(r.get('gstinuinofrecipient')).upper()for r in records}
        kinds={_key(r.get('counterpartytype'))for r in records}
        groups={(_string(r.get('modulecode')),_string(r.get('submodule')))for r in records}
        proof={'gstin':'','registration_type':'','issues':issues}
        if not records:issues.append('GSTR detailed buyer GST information is missing for this full bill number and date.')
        elif len(groups)!=1 or row.get('source_duplicate'):
            issues.append('The GSTR buyer GST details do not identify one source bill for this full number and date.')
        elif len(gstins)!=1 or len(kinds)!=1:
            issues.append('The GSTR detailed rows have conflicting buyer GSTIN or registration types.')
        else:
            gstin=next(iter(gstins));kind=next(iter(kinds))
            if kind in unregistered and not gstin:
                proof.update(gstin='',registration_type='Unregistered/Consumer')
            elif kind in registered and re.fullmatch(r'[0-9]{2}[A-Z0-9]{13}',gstin):
                proof.update(gstin=gstin,registration_type='Regular')
            elif kind in unregistered or kind in registered:
                issues.append('The GSTR buyer GSTIN and explicit registration type conflict or are incomplete.')
            else:issues.append('The GSTR buyer registration type is missing or unsupported; confirm it before accepting the saved GST details.')
        row['source_buyer_gst']=proof


def _saved_buyer_gst_issues(row,sale):
    proof=row.get('source_buyer_gst')
    if proof is None:return []
    issues=list(proof.get('issues',[]))
    if issues:return issues
    expected=proof['registration_type']
    if str(sale.get('party_gstin','')).strip().upper()!=proof['gstin']:
        issues.append('Saved buyer GSTIN differs from the original GSTR buyer GSTIN.')
    if sale.get('gst_registration_type')!=expected:
        issues.append('Saved buyer GST registration differs from the original GSTR registration type.')
    if sale.get('vat_dealer_type')!=expected:
        issues.append('Saved party dealer classification differs from the original GSTR registration type.')
    return issues


def report_coverage(comparison,native_report=None):
    """Explain source coverage without changing any amount or readiness status.

    Date ranges are observed voucher dates, not proof of a complete export.
    Zero-value bills need no XML payment evidence or financial entry.
    """
    rows=comparison.get('rows',[])
    def observed(values):
        days=sorted(value for value in values if isinstance(value,str)and re.fullmatch(r'\d{4}-\d{2}-\d{2}',value))
        return {'from':days[0],'to':days[-1]}if days else{}
    def zero(row):
        values=list((row.get('source')or{}).values())
        try:return bool(values)and all(value is not None and D(str(value))==0 for value in values)
        except ArithmeticError:return False
    def dates(period):
        if not period:return 'unknown'
        return period['from']+' to '+period['to']
    needed=[row for row in rows if not zero(row)]
    vouchers=(native_report or{}).get('vouchers',[])
    gstr_period=observed(row.get('date')for row in rows)
    xml_period=observed(row.get('date')for row in vouchers)
    identities=Counter((row.get('reference'),row.get('date'))for row in vouchers)
    unmatched=[row for row in needed if identities[row.get('invoice'),row.get('date')]!=1]
    ambiguous=sum(identities[row.get('invoice'),row.get('date')]>1 for row in needed)
    outside=sum(bool(xml_period)and bool(row.get('date'))and(row['date']<xml_period['from']or row['date']>xml_period['to'])for row in unmatched)
    inside=sum(bool(xml_period)and bool(row.get('date'))and xml_period['from']<=row['date']<=xml_period['to']for row in unmatched)
    result={'gstr_period':gstr_period,'xml_period':xml_period,'source_bills':len(rows),
        'bills_needing_xml':len(needed),'zero_bills_excluded':len(rows)-len(needed),
        'matched_bills':len(needed)-len(unmatched),'unmatched_bills':len(unmatched),
        'ambiguous_bills':ambiguous,'outside_xml_range':outside,'inside_xml_range':inside,
        'needs_attention':bool(unmatched),'note':''}
    if not needed:
        result['note']='No nonzero GSTR bills need XML payment evidence.'
    elif native_report is None:
        result['note']='IDS XML is not attached. Payment, advance and narration evidence is unavailable for '+str(len(needed))+' nonzero GSTR bills. GSTR / Tally Sales comparison remains available.'
    elif not xml_period:
        result['note']='IDS XML has no usable voucher dates. '+str(len(unmatched))+' nonzero GSTR bills have no unique XML link. Attach XML for the same bill dates; GSTR / Tally Sales comparison remains available.'
    elif unmatched:
        result['note']='GSTR bill dates: '+dates(gstr_period)+'. XML voucher dates: '+dates(xml_period)+'. '+str(len(unmatched))+' of '+str(len(needed))+' nonzero GSTR bills have no unique XML link.'
        if outside:result['note']+=' '+str(outside)+' are outside the observed XML dates; attach XML covering the GSTR bill dates.'
        if inside:result['note']+=' '+str(inside)+' are within those dates; check their full bill references and duplicate XML vouchers.'
        result['note']+=' GSTR / Tally Sales comparison remains available.'
    else:
        result['note']='XML has a unique bill-number/date link for all '+str(len(needed))+' nonzero GSTR bills. Payment and amount checks are shown separately.'
    return result

def analyze_month(comparison,sales_snapshot,receipt_snapshot,credit_snapshot=None,approved_adjustments=None):
    """Separate saved accounting, source differences and GST/IRN status."""
    report=deepcopy(comparison);approved_adjustments=approved_adjustments or{}
    sales=_active(sales_snapshot);receipts=_active(receipt_snapshot);credits=_active(credit_snapshot or{})
    sales_by={};rows=[];linked=[];refs=set();counts=Counter();gst_pending=irn_pending=address_pending=0
    for v in sales:
        for ref in {v.get('reference'),v.get('voucher_number')} - {'',None}:sales_by.setdefault(ref,[]).append(v)
    for row in report['rows']:
        ref=row['invoice'];matches=[v for v in sales_by.get(ref,[])if v['date']==row['date']]
        source=row['source'];zero=all(x is not None and D(x)==0 for x in source.values())
        sale=matches[0]if len(matches)==1 else None
        refs.add(ref)
        status=row['status'];notes=list(row.get('reasons',[]));gst=False;irn=False;address=False
        if zero and not matches:status='Zero-value bill';notes=['All source amounts are zero; no financial entry needed.'];counts['zero_bills']+=1
        elif sale:
            linked.append(sale);counts['sales_saved']+=1
            buyer_issues=_saved_buyer_gst_issues(row,sale)
            native_gst=not(sale.get('gst_included')is True and not sale.get('gst_uncertain')and not sale.get('gst_excluded'))
            source_buyer=bool(buyer_issues)
            gst=source_buyer or native_gst
            counts['native_gst_pending']+=native_gst;counts['source_buyer_pending']+=source_buyer
            irn=bool(sale.get('party_gstin')and not sale.get('irn'))
            address=bool(irn and(not sale.get('billing_address',sale.get('buyer_address'))or not re.fullmatch(r'[1-9]\d{5}',str(sale.get('buyer_pincode','')))or('bill_to_place'in sale and not str(sale.get('bill_to_place','')).strip())))
            gst_pending+=gst;irn_pending+=irn;address_pending+=address
            dif=row.get('differences',{})
            exact=bool(row.get('tally'))and all(dif.get(k)is not None and D(dif[k])==0 for k in source if k!='gross')
            roundoff=D((row.get('tally')or{}).get('roundoff','0'))
            gross_diff=D(dif['gross'])if dif.get('gross')is not None else None
            ledger_amounts={}
            for e in sale['entries']:ledger_amounts[e['ledger']]=ledger_amounts.get(e['ledger'],D(0))+D(e['amount'])
            approval=approved_adjustments.get(ref,{})
            from approved_decisions import matches
            approved=matches(approval,sale,row,sales_snapshot.get('company',''))
            # A large gross delta or exact tax totals alone is not rounding proof.
            balanced=sum(ledger_amounts.values(),D(0))==0
            supported_rounding=balanced and gross_diff is not None and gross_diff==roundoff and(abs(roundoff)<=D('1')or row.get('gross_control_verified'))and not row.get('source_issues')and not row.get('source_duplicate')and not row.get('unclassified_ledgers')
            if approved:
                status='Saved — approved adjustment';notes=[approval.get('note','Approved accounting adjustment retained.')];counts['approved_adjustments']+=1
            elif row.get('housekeeping_rounding_approved')and balanced and not native_gst:
                status='Saved — approved adjustment';notes=['Housekeeping rounding is within the explicitly approved ₹2 limit. Source revenue and every tax head match; recorded RoundOff explains the total.'];counts['approved_adjustments']+=1
            elif row.get('tally_tax_retained')and balanced and not native_gst:
                status='Saved — Tally tax retained';notes=['Tally tax matches its dated ledger calculation and GST return checks. Original GSTR differences remain visible. '+('Recorded POS component rounding and the Tally tax adjustment are source verified.'if row.get('gross_control_verified')else'Bill rounding is within ₹1.')];counts['matched']+=1;counts['tally_tax_retained']+=1
            elif exact and balanced and not row.get('source_issues')and(gross_diff==0 or supported_rounding):
                status='Saved and matched';notes=['Revenue and every tax head match IDS. Recorded bill rounding is shown separately.'];counts['matched']+=1
            else:status='Saved — check difference';counts['amount_pending']+=1
            notes.extend(buyer_issues)
            if native_gst:notes.append('Saved accounting retained; Tally has a native GST exception to review. Do not post this existing bill again.')
            if source_buyer:notes.append('The source-report buyer differs from the saved invoice. Review the source buyer separately; this bill is already posted.')
            if irn and (gst or status=='Saved — check difference'):
                notes.append('Resolve the buyer, GST or amount difference before reviewing IRN.')
            elif irn:
                notes.append('Registered invoice with no saved IRN. Review e-invoice applicability and buyer details.')
                if address:notes.append('Check buyer billing address, locality and PIN before IRN. These details were not established by this snapshot.')
            if not gst and not sale.get('party_gstin')and sale.get('gst_registration_type')=='Unregistered/Consumer':
                counts['b2c_sales']+=1
                notes.append('Unregistered guest / B2C: e-invoice is not required. An OTA paying account does not make this a registered buyer invoice.')
            row['monthly_status']=status;row['gst_review_pending']=gst
            row['buyer_gst_issues']=buyer_issues
        elif not zero:counts['not_saved']+=1
        rows.append({'kind':'Sales','invoice':ref,'date':row['date'],'party':(sale.get('buyer_name')or sale.get('party',''))if sale else row.get('party',''),'total':(row.get('tally')or source).get('gross'),'status':status,'notes':' '.join(notes),'gst_pending':gst,'native_gst_pending':native_gst if sale else False,'source_buyer_pending':source_buyer if sale else False,'irn_pending':irn,'address_pending':address,'entries':sale.get('entries',[])if sale else[]})
    linked_receipts=[]
    for v in receipts:
        ref=v.get('reference','')
        if ref.startswith('IDS-RCPT-')and ref[9:]in refs:
            linked_receipts.append(v)
            rows.append({'kind':'Receipt','invoice':ref,'date':v['date'],'party':v['party'],'total':f'{-sum(D(e["amount"])for e in v["entries"]if D(e["amount"])<0):.2f}','status':'Saved and checked','notes':'Collection Receipt linked to a source Sales bill.','gst_pending':False,'irn_pending':False,'address_pending':False,'entries':v['entries']})
    linked_credit=[]
    for v in credits:
        # Credit Notes are reported separately. The snapshot may cover the whole selected month.
        linked_credit.append(v)
        party_amount=abs(sum((D(e['amount'])for e in v['entries']if e['ledger']==v['party']),D(0)))
        rows.append({'kind':'Credit Note','invoice':v.get('reference')or v.get('voucher_number'),'date':v['date'],'party':v['party'],'total':f'{party_amount:.2f}','status':'GST review pending'if v.get('gst_uncertain')or v.get('gst_excluded')else'Saved','notes':'All Credit Notes in the selected calendar month are shown separately from source Sales. Confirm the original invoice and reporting date.','gst_pending':bool(v.get('gst_uncertain')or v.get('gst_excluded')),'irn_pending':False,'address_pending':False,'entries':v['entries']})
    dashboard=dict(counts)
    dashboard.update(source_bills=len(report['rows']),sales_total=report['summary'].get('linked_tally_totals',{}).get('gross','0'),gst_pending=gst_pending,irn_pending=irn_pending,address_pending=address_pending,receipts_saved=len(linked_receipts),receipt_total=f'{sum(D(r["total"])for r in rows if r["kind"]=="Receipt"):.2f}',credit_notes=len(linked_credit),credit_total=f'{sum(D(r["total"])for r in rows if r["kind"]=="Credit Note"):.2f}',needs_attention=sum(r['gst_pending']or r['address_pending']or r['status']in('Saved — check difference','Missing in Tally','Needs full folio','Cannot compare')for r in rows))
    return {'comparison':report,'dashboard':dashboard,'rows':rows}

def apply_invoice_decisions(result,mappings,reports,company):
    """Describe only decisions bound to the current files and invoice date."""
    from xml_pos_credit import _hash_matches
    gstr_path=reports.get('sales',{}).get('path','');gstr_hash=reports.get('sales',{}).get('sha256')
    xml_path=reports.get('native_xml',{}).get('path','');xml_hash=reports.get('native_xml',{}).get('sha256')
    for row in result['rows']:
        if row.get('kind')!='Sales':continue
        ref=row.get('invoice')
        hold=mappings.get('invoice_holds',{}).get(ref,{})
        if isinstance(hold,dict)and gstr_hash and hold.get('date')==row.get('date')and hold.get('gstr_sha256')==gstr_hash and row.get('status')=='Missing in Tally':
            row['status']='Pending by your choice';row['notes']=str(hold.get('reason','Held for review.'))
        correction=mappings.get('confirmed_buyer_corrections',{}).get(ref,{})
        if isinstance(correction,dict)and correction.get('confirmed_company_invoice')is True and correction.get('company')==company and correction.get('date')==row.get('date')and gstr_hash and xml_hash and _hash_matches(correction.get('gstr_sha256'),gstr_path,gstr_hash,'sales',ref)and _hash_matches(correction.get('xml_sha256'),xml_path,xml_hash,'native_xml',ref):
            row['notes']+=' Company buyer details confirmed for Tally; update the IDS source buyer details too.'


def check_month(profile,mappings,reports,period,port=9000,approved_adjustments=None,progress=None,prepare_review=True,collection_reviews=None,transfer_dir=None):
    """All network operations here are Export requests through existing readers."""
    _period_check(period);verify_report_files(reports)
    if 'sales'not in reports:raise ValueError('Attach the GSTR Output Tax Report to check Sales and collections.')
    from tally_client import TallyClient
    from reconciliation import source_period,reconcile_sales
    def announce(message):
        if callable(progress):progress(message)
    client=TallyClient(port);company=profile['company']
    announce('Connecting to your Tally company…')
    if company not in client.companies():raise ValueError('Open the selected company in Tally: '+company)
    mapping_notes=[]
    if profile.get('posting_history_scope',{}).get('company_guid'):
        if getattr(client,'_company_guids',{}).get(company)!={profile['posting_history_scope']['company_guid']}:
            raise ValueError('The open Tally company does not match this saved company profile. Select the correct company before checking.')
        from customer_ledgers import read_masters,refreshed_profile
        from sales_mapping_refresh import refreshed_mappings
        announce('Refreshing existing Tally customer and income accounts…')
        profile=refreshed_profile(profile,read_masters(client,company))
        mappings,mapping_notes=refreshed_mappings(reports['sales']['path'],reports.get('native_xml',{}).get('path',''),profile,mappings)
    gstr=reports['sales']['path'];observed=source_period(gstr)
    if observed['from']<period['from']or observed['to']>period['to']:raise ValueError('GSTR dates are outside the selected month / last day.')
    announce('Reading saved Sales from Tally…')
    sales=client.sales_snapshot(company,period['from'],period['to'])
    announce('Reading collections, Credit Notes and advance Journals…')
    receipts=client.voucher_snapshot(company,period['from'],period['to'],'Receipt')
    credits=client.voucher_snapshot(company,period['from'],period['from'][:7]+'-'+str(calendar.monthrange(int(period['from'][:4]),int(period['from'][5:7]))[1]),'Credit Note')
    journals=client.voucher_snapshot(company,period['from'],period['to'],'Journal')
    payment=reports.get('settlements',{}).get('path','');native=reports.get('native_xml',{}).get('path','')
    announce('Comparing GSTR bill amounts with Tally…')
    comp=reconcile_sales(gstr,profile,sales,payment,mappings,native_xml_path=native)
    from housekeeping_rounding import mark_saved
    mark_saved(comp,gstr,mappings)
    attach_source_buyer_gst(comp,gstr)
    tax_masters=None
    if profile.get('sales_tax_policy',{}).get('mode')=='Tally flat local tax':
        from sales_tax_policy import read_tax_masters,mark_retained_tax
        announce('Checking saved Tally tax and the source-proven checkout RoundOff limit…')
        tax_masters=read_tax_masters(client,company)
        mark_retained_tax(comp,sales,profile,mappings,tax_masters)
    if reports.get('ids_billwise_revenue'):
        from revenue_reconciliation import attach_revenue_check
        comp=attach_revenue_check(comp,reports['ids_billwise_revenue']['path'],profile,sales,mappings)
        support=reports['ids_billwise_revenue']['info']
        for row in comp['rows']:
            if row.get('module','').upper()!='FOM'or row.get('outlet','').upper()!='BIL'or not row.get('tally'):continue
            suffix=re.search(r'(\d+)$',row['invoice'])
            matching=[b for b in support.get('bills',[])if b['date']==row['date']and suffix and int(b['short_bill'])==int(suffix.group(1))]
            if support.get('valid')and len(matching)==1 and matching[0].get('valid'):
                b=matching[0];amounts=b['amounts']
                if amounts.get('net_amount')is not None and amounts.get('advances')is not None and D(amounts['net_amount'])-D(amounts['advances'])==D(row['tally']['gross']):
                    row['gross_control_verified']=True
                    row['gross_control_source']={'path':reports['ids_billwise_revenue']['path'],'sha256':reports['ids_billwise_revenue']['sha256'],'rows':b['source_rows']}
    from collection_summary import build_collection_summary
    native_report=None
    hotel_controls=reports.get('ids_billwise_revenue',{}).get('info')
    announce('Checking XML payments, advances and room links…')
    if native:
        from ids_native_xml import read_ids_xml
        native_report=read_ids_xml(native)
        if hotel_controls is None:
            from xml_hotel_sales import xml_hotel_controls
            hotel_controls=xml_hotel_controls(native,profile,mappings,gstr=gstr)
        if profile.get('ledgers'):
            from xml_hotel_sales import verify_existing_compound_rounding
            verify_existing_compound_rounding(comp,gstr,native,profile,mappings,sales,tax_masters=tax_masters)
    collections=build_collection_summary(comp,sales,receipts,mappings,hotel_controls,payment,period,native_report=native_report,journal_snapshot=journals,collection_reviews=collection_reviews)
    source_missing=set(collections.get('source_missing_invoices',[]))
    missing_support=[]
    if 'settlements'not in reports and any(r['invoice']in source_missing and r.get('module','').upper()=='POS'for r in comp['rows']):missing_support.append('POS payment report for unsupported bills')
    if 'ids_billwise_revenue'not in reports and any(r['invoice']in source_missing and r.get('module','').upper()=='FOM'for r in comp['rows']):missing_support.append('hotel Bill Wise Revenue')
    collections['missing_supporting_reports']=missing_support
    if missing_support:
        collections['notes'].insert(0,'Partial collection check: '+', '.join(missing_support)+' not attached. Totals cover supported rows only; missing amounts are not confirmed as zero.')
    result=analyze_month(comp,sales,receipts,credits,approved_adjustments)
    result['refreshed_mapping_notes']=mapping_notes
    if profile.get('posting_history_scope',{}).get('company_guid'):result['refreshed_profile']=deepcopy(profile)
    result['report_coverage']=report_coverage(comp,native_report)
    support=reports.get('native_xml',{}).get('source_support',{})
    if support:
        result['report_coverage']['retained_xml_evidence']=deepcopy(support)
        if support.get('reused_vouchers'):result['report_coverage']['note']+=' '+str(support['reused_vouchers'])+' earlier bill/original POS voucher(s) were recovered from saved company-bound XML evidence.'
        if support.get('conflicts'):result['report_coverage']['note']+=' Conflicting older XML evidence remains excluded and needs the authoritative export.'
    if native_report and profile.get('ledgers'):
        from room_postings import build_room_postings,read_prior_room_sales
        room=build_room_postings(gstr,native_report,profile,mappings,sales,period,credit_snapshot=credits)
        if any(r.get('checkout_bill')for r in room.get('rows',[])):
            announce('Checking restaurant bills already saved before this month…')
            prior=read_prior_room_sales(client,room,company,period)
            result['prior_room_sales_snapshot']=prior
            room=build_room_postings(gstr,native_report,profile,mappings,sales,period,prior,credits)
        result['room_postings']=room
    apply_invoice_decisions(result,mappings,reports,company)
    from source_alerts import source_alerts
    result['source_alerts']=source_alerts(gstr,native_report if 'ids_billwise_revenue' not in reports else None,mappings,sales)
    from guest_transfers import attach_transfers
    from checkout_allocation import confirmed_mappings
    result.update(company=company,period=deepcopy(period),sales_snapshot=sales,receipt_snapshot=receipts,
                  credit_snapshot=credits,journal_snapshot=journals,collections=collections)
    attach_transfers(result,native_report,mappings,profile,transfer_dir,client)
    mappings=confirmed_mappings(mappings,result,transfer_dir)
    if prepare_review and native and profile.get('ledgers')and any(r.get('status')=='Missing in Tally'for r in comp['rows']):
        announce('Checking what the missing bills still need…')
        try:
            from correction_review import prepare_correction_review
            revenue_info=None
            if reports.get('ids_billwise_revenue'):
                from ids_revenue import inspect_revenue
                revenue_info=inspect_revenue(reports['ids_billwise_revenue']['path'])
            from room_postings import room_sales_context
            room_context=room_sales_context(sales,result.get('prior_room_sales_snapshot'),credits)if result.get('prior_room_sales_snapshot')else None
            result['correction_review']=prepare_correction_review(gstr,native,profile,mappings,comp,sales,receipts,revenue_info,room_register=result.get('room_postings'),room_context=room_context,tax_masters=tax_masters,payment_path=payment)
        except (OSError,ValueError,KeyError,TypeError,ArithmeticError)as error:
            result['correction_review']=[{'reference':r['invoice'],'date':r['date'],'status':'Needs correction',
                'message':'The detailed bill check could not finish: '+str(error),'next_step':'Check ledger settings and the attached reports, then check again.'}
                for r in comp['rows']if r.get('status')=='Missing in Tally']
    announce('Completing this month’s check…')
    verify_report_files(reports)
    result.update(company=company,period=deepcopy(period),checked_at=datetime.now(timezone.utc).isoformat(),sales_snapshot=sales,receipt_snapshot=receipts,credit_snapshot=credits,journal_snapshot=journals,collections=collections,source_period=observed,coverage_note='GSTR bill dates observed: '+observed['from']+' to '+observed['to']+'. Source dates alone do not prove that every bill was exported.')
    from bill_support import attach_bill_support
    attach_bill_support(result,native_report)
    result['report_fingerprints']={role:report['sha256']for role,report in reports.items()}
    return _json_safe(result)

def export_month_report(data,path):
    """Export the current saved result without browser launch or network access."""
    result=data.get('result',data);dash=result.get('dashboard',{});coll=result.get('collections',{})
    e=lambda x:escape(str(x if x is not None else''),quote=True)
    from monthly_ui import money
    from einvoice_review import pending_irn_counts, pending_tally_vouchers
    irn = pending_irn_counts(result)
    metrics = [(dash.get('sales_saved',0),'Sales saved'), (dash.get('receipts_saved',0),'Receipts'),
               (dash.get('credit_notes',0),'Credit Notes'), (irn['registered'],'Registered IRN review')]
    pending = pending_tally_vouchers(result)
    metrics.insert(3, (len(pending) if pending is not None else 'Refresh', 'Tally Sales awaiting IRN'))
    if irn['buyer']:
        metrics.append((irn['buyer'],'Buyer mismatches before IRN'))
    if irn['other']:
        metrics.append((irn['other'],'GST or amount checks before IRN'))
    cards = ''.join('<div class="card"><strong>'+e(value)+'</strong><br>'+e(label)+'</div>' for value,label in metrics)
    collection=''.join('<tr><td>'+e(k)+'</td><td>'+money(x.get('source_amount'))+'</td><td>'+money(x.get('tally_amount'))+'</td><td>'+money(x.get('difference'))+'</td></tr>'for k,x in coll.get('totals',{}).items())
    fields=('date','kind','invoice','party','total','status','notes')
    rows=''.join('<tr>'+''.join('<td>'+e(r.get(k,''))+'</td>'for k in fields)+'</tr>'for r in result.get('rows',[]))
    period=result.get('period',{});period_text=period.get('from','')+' to '+period.get('to','')
    stamp=result.get('checked_at','')
    try:
        from datetime import timedelta
        stamp=datetime.fromisoformat(stamp).astimezone(timezone(timedelta(hours=5,minutes=30))).strftime('%d %b %Y, %I:%M %p IST')
    except ValueError:pass
    daily=''.join('<tr><td>'+e(day)+'</td>'+''.join('<td>'+money(cats.get(mode,{}).get('source_amount'))+'</td>'for mode in('Cash','UPI','Card','Gateway','Credit'))+'</tr>'for day,cats in coll.get('daily',{}).items())
    coll_rows=''.join('<tr data-mode="'+e(r['category'])+'">'+''.join('<td>'+e(r.get(k,''))+'</td>'for k in('date','invoice','collection_type','category'))+'<td>'+money(r.get('source_amount'))+'</td><td>'+money(r.get('tally_amount'))+'</td><td>'+e(r.get('status'))+'</td><td>'+e('; '.join(r.get('notes',[])))+'</td></tr>'for r in coll.get('rows',[]))
    summary=result.get('comparison',{}).get('summary',{});st=summary.get('source_totals')or summary.get('linked_source_totals',{});tt=summary.get('tally_totals')or summary.get('linked_tally_totals',{})
    metric_rows=''
    for k,label in(('revenue','Net revenue'),('service_charges','Service charges'),('taxable','Taxable including service charges'),('cgst','CGST'),('sgst','SGST'),('igst','IGST'),('gross','Invoice total')):
        a,b=st.get(k),tt.get(k);diff=D(b)-D(a)if a is not None and b is not None else None
        metric_rows+='<tr><td>'+label+'</td><td>'+money(a)+'</td><td>'+money(b)+'</td><td>'+money(diff)+'</td></tr>'
    title='Monthly IDS and Tally report'
    page='<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>'+title+'</title><style>body{font:16px Segoe UI,Arial;color:#193449;margin:28px}h1{font-size:28px}.cards{display:flex;gap:12px;flex-wrap:wrap}.card{background:#edf5f4;padding:18px;min-width:160px}strong{font-size:24px}table{border-collapse:collapse;width:100%;font-size:14px}td,th{padding:10px;border:1px solid #d7e1e6;text-align:left}th{background:#edf2f5}input,select{padding:10px;font:inherit;margin:14px 0}li{margin:8px 0}.scroll{overflow:auto}section{margin:25px 0;padding:18px;border:1px solid #d7e1e6;border-radius:10px}</style></head><body><h1>'+title+'</h1><p>'+e(result.get('company',''))+'<br>'+e(period_text)+'<br>Last checked '+e(stamp)+'</p><div class="cards">'+cards+'</div><section><h2>Collections</h2><p>Cash + UPI + Card received: <b>'+money(coll.get('received_totals',{}).get('source_amount'))+'</b>. Credit is charged to customers and is separate from money received. Advances applied use earlier receipts.</p><div class="scroll"><table><tr><th>Category</th><th>IDS</th><th>Linked Tally</th><th>Tally minus IDS</th></tr>'+collection+'</table></div><ul>'+''.join('<li>'+e(n)+'</li>'for n in coll.get('notes',[]))+'</ul></section><section><h2>Daily IDS settlement totals</h2><table><tr><th>Date</th><th>Cash</th><th>UPI</th><th>Card</th><th>Credit billed</th></tr>'+daily+'</table></section><section><h2>IDS and Tally Sales amounts</h2><p>Amounts cover linked source bills before Credit Notes. Credit Notes cover the selected calendar month and reduce Sales separately. '+e(result.get('coverage_note',''))+'</p><table><tr><th>Amount</th><th>IDS</th><th>Tally</th><th>Difference</th></tr>'+metric_rows+'</table></section><section><h2>Collection bill details</h2><select id="mode"><option>All modes</option>'+''.join('<option>'+e(k)+'</option>'for k in coll.get('totals',{}))+'</select><input id="cq" placeholder="Search collection bill, date or account"><div class="scroll"><table id="collection-rows"><thead><tr><th>Date</th><th>Bill</th><th>Mode</th><th>IDS</th><th>Tally</th><th>Status</th><th>Details</th></tr></thead><tbody>'+coll_rows+'</tbody></table></div></section><section><h2>Sales, Receipts and Credit Notes</h2><input id="q" placeholder="Search bill, customer or status"><div class="scroll"><table id="rows"><thead><tr>'+''.join('<th>'+e(k.title())+'</th>'for k in fields)+'</tr></thead><tbody>'+rows+'</tbody></table></div></section><script>document.getElementById("q").oninput=function(){const q=this.value.toLowerCase();document.querySelectorAll("#rows tbody tr").forEach(r=>r.hidden=!r.textContent.toLowerCase().includes(q));};function filterCollections(){const q=document.getElementById("cq").value.toLowerCase(),mode=document.getElementById("mode").value;document.querySelectorAll("#collection-rows tbody tr").forEach(r=>r.hidden=!(r.textContent.toLowerCase().includes(q)&&(mode==="All modes"||r.dataset.mode===mode)));}document.getElementById("cq").oninput=filterCollections;document.getElementById("mode").onchange=filterCollections;</script></body></html>'
    page=page.replace('Cash + UPI + Card received','Cash + UPI + Card + Gateway received')
    page=page.replace('<th>Card</th><th>Credit billed</th>','<th>Card</th><th>Gateway</th><th>Credit billed</th>')
    if result.get('support_note'):page=page.replace('<div class="cards">','<p>'+e(result['support_note'])+'</p><div class="cards">',1)
    # The same payment modes can contain invoice settlements and fresh advances.
    page=page.replace('Amounts cover linked source bills before Credit Notes.','Full GSTR targets are compared with linked Tally Sales before Credit Notes. Missing source bills remain in the difference until resolved.')
    # Keep this distinction beside the headline, rather than hiding it in notes.
    breakdown='<p>Collections include bill settlements and new room advances from the attached IDS XML. Advances applied to bills are shown separately and are excluded from money received.</p>'
    if not coll.get('advance_receipt_controls',{}).get('native_available'):
        breakdown='<p>These totals cover linked bill settlements only. Attach the IDS XML to include new room advances. This is not the full collection total.</p>'
    if coll.get('invoice_totals'):
        breakdown+='<div class="scroll"><table><tr><th>Mode</th><th>Against bills</th><th>New advances received</th><th>Total IDS collections</th></tr>'
        for mode in('Cash','UPI','Card','Gateway'):
            breakdown+='<tr><td>'+e(mode)+'</td><td>'+money(coll['invoice_totals'].get(mode,{}).get('source_amount'))+'</td><td>'+money(coll.get('advance_receipt_totals',{}).get(mode,{}).get('source_amount','0'))+'</td><td>'+money(coll.get('totals',{}).get(mode,{}).get('source_amount'))+'</td></tr>'
        breakdown+='</table></div>'
    pending=coll.get('advance_receipt_controls',{}).get('pending_vouchers',0)
    if pending:
        breakdown+='<p><strong>'+e(pending)+' new advance records need a matching Tally voucher.</strong> They are included in IDS collections, with their Tally differences shown below.</p>'
    for row in coll.get('excluded_native_controls',[]):
        breakdown+='<p>Excluded XML control '+e(row.get('reference',row.get('invoice','')))+' ('+e(row.get('date',''))+'): '+e(row.get('reason','Needs review.'))+'</p>'
    page=page.replace('<h2>Collections</h2>','<h2>Collections</h2>'+breakdown)
    page=page.replace('<th>Date</th><th>Bill</th><th>Mode</th>','<th>Date</th><th>Bill / advance reference</th><th>Collection type</th><th>Mode</th>')
    if result.get('source_alerts'):
        alert_section='<section><h2>IDS source needs correction</h2><ul>'+''.join('<li>'+e(a['reference'])+': '+e(a['message'])+'</li>' for a in result['source_alerts'])+'</ul><p>Already saved bills must be corrected in place after confirming IDS. Do not post them again.</p></section>'
        page=page.replace('<section><h2>Collections</h2>',alert_section+'<section><h2>Collections</h2>',1)
    room=result.get('room_postings',{})
    if room:
        section='<section><h2>POS to room postings</h2><p>Tracking records only. Sales and GST are recorded once under the final GSTR checkout bill. These room amounts are not new cash, advances or another Sales entry.</p><table><tr><th>POS date</th><th>Original POS bill</th><th>Room amount</th><th>GSTR checkout bill</th><th>Status</th><th>Reason / narration</th></tr>'
        for row in room.get('rows',[]):
            section+='<tr><td>'+e(row.get('date'))+'</td><td>'+e(row.get('original_bill'))+'</td><td>'+money(row.get('amount'))+'</td><td>'+e(row.get('checkout_bill'))+'</td><td>'+e(row.get('status'))+'</td><td style="white-space:pre-wrap">'+e(row.get('reason','')+'\n'+row.get('narration',''))+'</td></tr>'
        section+='</table></section>';page=page.replace('</body>',section+'</body>')
    support_rows=[r for r in result.get('rows',[])if r.get('bill_support')]
    if support_rows:
        section='<section><h2>Bill payments, advances and narrations</h2><p>GSTR supplies sales and GST. XML supplies payment, advance, room-link and narration controls. Applied advances are not received a second time.</p><table><tr><th>Bill</th><th>Payments / advance applied</th><th>Linked Receipts</th><th>Linked advance Journals</th><th>IDS narration</th></tr>'
        for row in support_rows:
            support=row['bill_support']
            payments='\n'.join(str(p.get('category'))+': IDS '+money(p.get('source_amount'))+'; Tally '+money(p.get('tally_amount'))+' — '+str(p.get('status'))for p in support.get('settlements',[]))
            receipts='\n'.join(str(r.get('voucher_number')or r.get('reference'))+' '+money(r.get('total'))for r in support.get('receipt_references',[]))
            journals='\n'.join(str(r.get('reference')or r.get('voucher_number'))+' '+money(r.get('total'))for r in support.get('journal_references',[]))
            section+='<tr><td>'+e(row['invoice'])+'</td><td style="white-space:pre-wrap">'+e(payments)+'</td><td>'+e(receipts)+'</td><td>'+e(journals)+'</td><td style="white-space:pre-wrap">'+e(support.get('narration')or support.get('narration_status','Missing'))+'</td></tr>'
        section+='</table></section>';page=page.replace('</body>',section+'</body>')
    if coll.get('advance_journals'):
        section='<section><h2>Room advance adjustment Journals</h2><p>These Journals debit the earlier Room Advance and credit the full Sales customer. They apply existing money and do not add another collection or GST sale.</p><table><tr><th>Date</th><th>Sales bill</th><th>Journal reference</th><th>Customer / clearing</th><th>Advance applied</th><th>Status</th></tr>'
        for row in coll['advance_journals']:
            section+='<tr>'+''.join('<td>'+e(row.get(k,''))+'</td>'for k in('date','invoice','reference','party'))+'<td>'+money(row.get('total'))+'</td><td>'+e(row.get('status'))+'</td></tr>'
        page=page.replace('</body>',section+'</table></section></body>')
    Path(path).write_text(page,encoding='utf-8')
    return Path(path)
