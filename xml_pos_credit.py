"""Source-proven POS credit Sales. No collection Receipt is manufactured."""
from collections import defaultdict
from copy import deepcopy
from decimal import Decimal
from functools import lru_cache
from pathlib import Path
import hashlib,json,re

from bulk_core import BatchItem
from core import validate_draft
from sales_receipts import accounting_amounts

ZERO=Decimal(0)
def require(ok,message):
    if not ok:raise ValueError(message)
def _fingerprint(path):return hashlib.sha256(Path(path).read_bytes()).hexdigest()

def _hash_matches(expected,path,current_sha,role,reference):
    if not expected:return False
    if expected==current_sha:return True
    cur_path,cur_sha=Path(path),current_sha
    for _ in range(32):
        audit_path=cur_path.parent/'correction-audit.json'
        if not audit_path.is_file():break
        try:audit=json.loads(audit_path.read_text(encoding='utf-8'))
        except (OSError,ValueError,TypeError):break
        after=audit.get('sources_after',{}).get(role,{})
        if after.get('sha256')!=cur_sha:break
        if audit.get('reference')==reference or any(c.get('reference')==reference for c in audit.get('changes',[])if isinstance(c,dict)):break
        before=audit.get('sources_before',{}).get(role,{})
        cur_sha=before.get('sha256')or''
        if cur_sha==expected:return True
        prev_path=before.get('path')or''
        if not prev_path or not cur_sha:break
        cur_path=Path(prev_path)
    return False

@lru_cache(maxsize=4)
def _credit_sources(path,fingerprint):
    from reconciliation import _source_invoices
    rows=_source_invoices(path)
    require(_fingerprint(path)==fingerprint,'GSTR changed while reading credit bill evidence. Check again.')
    return rows

@lru_cache(maxsize=4)
def _credit_native(path,fingerprint):
    from ids_native_xml import read_ids_xml
    native=read_ids_xml(path)
    require(native['sha256']==fingerprint and _fingerprint(path)==fingerprint,'IDS XML changed while reading credit bill evidence. Check again.')
    return native

def money(value):return format(value.quantize(Decimal('.01')),'.2f')
def line(ledger,amount,party=False):
    return {'ledger':ledger,'debit':money(-amount)if amount<0 else'','credit':money(amount)if amount>0 else'','is_party':party}

def credit_draft(gstr_path,xml_path,reference,profile,mappings,attach_proof=True):
    from excel_import import _amount,_string,_key,_revenue_keys,_TAXES
    from collection_summary import _ledger_categories
    gstr_hash=_fingerprint(gstr_path);xml_hash=_fingerprint(xml_path)
    sources=[s for s in _credit_sources(str(Path(gstr_path).resolve()),gstr_hash)if s['invoice']==reference]
    require(len(sources)==1,'A unique GSTR invoice is required.')
    source=sources[0];rr=source['_detail'];day=source['date']
    require(source['module'].upper()=='POS'and not source['reasons']and not source['source_duplicate'],'Correct the GSTR bill controls before preparing credit Sales.')
    require(mappings.get('use_net_sales')is True,'Confirm GSTR net sales in Ledger settings.')
    native=_credit_native(str(Path(xml_path).resolve()),xml_hash)
    require(not any(native['repairs'].values()),'Use clean IDS XML without repaired characters.')
    found=[v for v in native['vouchers']if v['reference']==reference]
    require(len(found)==1 and found[0]['date']==day,'The full XML bill number and date must match GSTR uniquely.')
    v=found[0];require(not v['issues']and not v.get('cancelled')and not v.get('optional'),'The IDS XML credit bill has invalid controls.')
    aliases=mappings.get('native_ledger_aliases',{});a=defaultdict(lambda:ZERO)
    for ledger,value in v['ledger_amounts'].items():a[aliases.get(ledger,ledger)]+=Decimal(value)
    require(sum(a.values(),ZERO)==0,'IDS XML credit accounting must balance.')
    known=set(profile['ledgers']);parties=set(profile.get('parties',[]))
    rev=defaultdict(lambda:ZERO);tax=defaultdict(lambda:ZERO)
    for row in rr:
        amount=_amount(row.get('taxablevalueofinvoice'),True);require(amount>=0,'Credit-note or refund detail needs separate review.')
        key,default=_revenue_keys(row);ledger=mappings.get('revenue',{}).get(key)or mappings.get('revenue_defaults',{}).get(default)
        if amount:require(ledger in known,'Map the GSTR revenue account: '+key);rev[ledger]+=amount
        for head,column in _TAXES.items():
            amount=_amount(row.get(column));require(amount>=0,'Negative GST needs separate review.')
            if amount:
                ledger=mappings.get('taxes',{}).get(head);require(ledger in known,'Map the '+head+' account.');tax[ledger]+=amount
    gross=sum(rev.values(),ZERO)+sum(tax.values(),ZERO)
    require(gross>0 and gross==source['_values']['gross'],'GSTR invoice total and revenue/GST must agree.')
    revenues=set(mappings.get('revenue',{}).values())|set(mappings.get('revenue_defaults',{}).values())|set(mappings.get('service_charge_ledgers',[]))
    taxes=set(mappings.get('taxes',{}).values());discounts=set(mappings.get('discount_ledgers',[]));ro=mappings.get('roundoff','')
    excluded=set(mappings.get('room_advance_ledgers',[]))|{mappings.get('sales_clearing_ledger','')}
    cats=_ledger_categories(mappings);debt={}
    for ledger,amount in a.items():
        if not amount:continue
        require(ledger in known and ledger not in excluded,'Credit bill contains an unknown, advance or clearing account: '+ledger)
        if amount<0 and ledger not in revenues|taxes|discounts|{ro}:
            require(ledger in parties and cats.get(ledger)in(None,'Credit'),'Credit bill contains a payment/refund account: '+ledger)
            require(cats.get(ledger)=='Credit'or ledger in profile.get('billwise_ledgers',[])or ledger in mappings.get('parties',{}).values(),'Confirm this XML account is a customer debtor before preparing credit Sales: '+ledger)
            debt[ledger]=-amount
        elif amount>0 and ledger in revenues|taxes:pass
        elif amount<0 and ledger in discounts:pass
        elif ledger==ro and abs(amount)<=Decimal(2):pass
        else:raise ValueError('Confirm the role of the XML account: '+ledger)
    require(len(debt)==1,'Use one existing debtor account for a POS credit bill.')
    party,total=next(iter(debt.items()))
    # XML proves the debtor/settlement and narration, never the Sales/GST split.
    # Different XML presentation is visible, while GSTR supplies every credit.
    warnings=[]
    xml_revenue=sum((a[k]for k in revenues|discounts),ZERO)
    gstr_revenue=sum(rev.values(),ZERO)
    if xml_revenue!=gstr_revenue:
        warnings.append('IDS XML net revenue '+money(xml_revenue)+' differs from GSTR '+money(gstr_revenue)+'. GSTR revenue is retained; XML revenue is not posted.')
    for ledger in sorted(taxes-{None,''}):
        if a[ledger]!=tax.get(ledger,ZERO):
            warnings.append('IDS XML '+ledger+' '+money(a[ledger])+' differs from GSTR '+money(tax.get(ledger,ZERO))+'. GSTR tax is retained; XML tax is not posted.')
    rounding=total-gross
    require(rounding==a[ro]and (not rounding or mappings.get('allow_roundoff')is True and ro in known and abs(rounding)<=Decimal(2)),'The XML must prove any bill rounding within the approved limit.')
    names={_string(r.get('nameofrecipient'))for r in rr}-{''};gstins={_string(r.get('gstinuinofrecipient')).upper()for r in rr}-{''}
    kinds={_key(r.get('counterpartytype'))for r in rr}-{''}
    places={re.sub(r'\s*-\s*[0-9]{2}\s*$','',_string(r.get('placeofsupply'))).strip()for r in rr}-{''}
    require(len(names)<=1 and len(gstins)<=1 and len(places)==1,'Confirm the POS credit buyer registration in IDS before posting.')
    from customer_ledgers import effective_party_gst
    dated=effective_party_gst(profile,party,day)
    party_gstin=profile.get('party_gstins',{}).get(party,'').strip().upper()
    if dated and dated.get('effective_from'):
        if dated.get('registration') in ('Regular','Composition') and not dated.get('gstin'):
            raise ValueError('Confirm the dated GSTIN of the POS settlement ledger.')
        party_gstin=dated.get('gstin','').strip().upper()
    source_registered_match=bool(gstins and kinds and kinds<={'registeredperson','registered','regular','b2b'}and names=={party}and party_gstin and party_gstin==next(iter(gstins)))
    correction=mappings.get('confirmed_buyer_corrections',{}).get(reference)
    correction_used=False
    if correction and not source_registered_match:
        require(isinstance(correction,dict)and correction.get('confirmed_company_invoice')is True,'The buyer correction needs explicit company-invoice confirmation.')
        require(correction.get('company')==profile['company']and correction.get('date')==day,'The buyer correction belongs to another company or invoice date.')
        for kind,role,path,sha in (('gstr','sales',gstr_path,gstr_hash),('xml','native_xml',xml_path,xml_hash)):
            require(_hash_matches(correction.get(kind+'_sha256'),path,sha,role,reference),'The reports changed after buyer confirmation. Review the company buyer correction again: IDS marks the buyer unregistered, but '+party+' has a GSTIN.')
        corrected_gst=correction.get('gstin','').strip().upper()
        require(correction.get('name')==party and corrected_gst and party_gstin==corrected_gst,'Confirmed company buyer must match the existing Tally debtor name and GSTIN.')
        names={party};gstins={corrected_gst};kinds={'registeredperson'};correction_used=True
    if gstins:
        from xml_hotel_sales import registration_state
        gstin=next(iter(gstins));require(kinds and kinds<={'registeredperson','registered','regular','b2b'},'Registered buyer GSTIN and counterparty type conflict in IDS.')
        require(names=={party}and party_gstin==gstin,'Registered POS buyer must match the existing debtor and GSTIN.')
        state=registration_state(gstin);country='India';registration='Regular'
    else:
        require(kinds and kinds<={'unregisteredperson','unregistered','consumer','b2c'},'Confirm the POS credit buyer registration in IDS before posting.')
        confirmed_payers=mappings.get('pos_credit_payers_only',[])
        payer_only=isinstance(confirmed_payers,list)and party in confirmed_payers
        require(not party_gstin or payer_only,'IDS marks the buyer unregistered, but '+party+' has a GSTIN. Confirm whether this is only the paying account or correct IDS buyer details.')
        state=mappings.get('pos_buyer_state','');country=mappings.get('pos_buyer_country','');gstin='';registration='Unregistered/Consumer'
        require(state and country and state.casefold()==next(iter(places)).casefold(),'Confirm local unregistered POS buyer State and Country.')
    place=next(iter(places))
    draft={'kind':'Sales','date':day,'reference_date':day,'reference':reference,'voucher_number':reference,'party':party,'total':money(total),
           'persisted_view':'Accounting Voucher View','verify_gst_after_save':True,'narration':v['narration'],
           'buyer_name':next(iter(names),'Unregistered POS customer'),'party_gstin':gstin,'gst_registration_type':registration,
           'buyer_state':state,'buyer_country':country,'place_of_supply':place,
           'entries':[line(party,-total,True)]+[line(k,n)for k,n in rev.items()if n]+[line(k,n)for k,n in tax.items()if n]}
    if rounding:draft['entries'].append(line(ro,rounding))
    if warnings:draft['source_warnings']=warnings
    if correction_used:draft['buyer_correction_note']='Company buyer confirmed by user; IDS source buyer details still need correction. Revenue and GST amounts unchanged.'
    preparation_profile=profile
    if abs(rounding)>1:
        require(all(a[k]==rev.get(k,ZERO) for k in revenues) and all(a[k]==tax.get(k,ZERO) for k in taxes if k),'IDS and GSTR revenue or GST differs. Review the source amounts before accepting RoundOff.')
        if profile.get('sales_roundoff_policy')=={'ledger':ro,'maximum':'1.00'}:
            preparation_profile={k:v for k,v in profile.items() if k!='sales_roundoff_policy'}
    require(not validate_draft(draft,preparation_profile),'Prepared POS credit accounting is invalid.')
    require(_fingerprint(gstr_path)==gstr_hash and _fingerprint(xml_path)==xml_hash,'The reports changed during credit bill preparation. Check again.')
    if attach_proof:
        draft['xml_credit_proof']={'gstr_path':str(gstr_path),'xml_path':str(xml_path),'gstr_sha256':gstr_hash,
                                   'xml_sha256':xml_hash,'mappings':deepcopy(mappings)}
    return draft

def prepare_pos_credit(items,comparison,profile,mappings,xml_path):
    statuses={(r['invoice'],r['date']):r['status']for r in comparison.get('rows',[])};result=[]
    for original in items:
        item=original;source=item.parsed.get('source',{})
        if item.kind=='Sales'and item.status=='Needs correction'and source.get('module','').upper()=='POS'and statuses.get((item.draft['reference'],item.draft['date']))=='Missing in Tally':
            try:
                draft=credit_draft(item.path,xml_path,item.draft['reference'],profile,mappings)
                item=deepcopy(item);item.draft=draft;item.status='Ready';item.reviewed=False;item._review_signature=''
                item.parsed.update(deepcopy(draft),entries_complete=True,entries_review_required=False,requires_tally_manual=False)
                item.message='Credit Sales: net revenue and GST match GSTR; debtor, exact narration and bill rounding match IDS XML. No Receipt is created. Review before saving.'
                if draft.get('source_warnings'):item.message+='\n'+'\n'.join(draft['source_warnings'])
                if draft.get('buyer_correction_note'):item.message+=' '+draft['buyer_correction_note']+' IRN generation remains pending.'
                item.text=json.dumps(draft,indent=2,ensure_ascii=False)
            except (ValueError,KeyError,TypeError,ArithmeticError)as error:
                if 'credit, transfer or refund treatment needs review.'in(item.message or''):
                    item=deepcopy(item)
                    lines=[ln for ln in(item.message or'').splitlines()if 'credit, transfer or refund treatment needs review.'not in ln]
                    item.message='\n'.join(['POS credit held: '+str(error)]+lines)
        result.append(item)
    return result

def validate_credit_proof(draft,profile):
    try:
        proof=draft['xml_credit_proof']
        for kind in ('gstr','xml'):
            require(hashlib.sha256(Path(proof[kind+'_path']).read_bytes()).hexdigest()==proof[kind+'_sha256'],'The original '+kind.upper()+' changed; check again.')
        target=credit_draft(proof['gstr_path'],proof['xml_path'],draft['reference'],profile,proof['mappings'],False)
        for key in ('kind','party','total','reference','date','reference_date','voucher_number','narration','buyer_name','party_gstin','gst_registration_type','buyer_state','buyer_country','place_of_supply','buyer_correction_note'):
            require(draft.get(key)==target.get(key),'Keep the checked POS credit '+key.replace('_',' ')+'.')
        require(draft.get('source_warnings',[])==target.get('source_warnings',[]),'Keep the XML/GSTR source warnings visible when reviewing this bill.')
        require(accounting_amounts(draft['entries'])==accounting_amounts(target['entries']),'Amounts differ from original GSTR and XML credit accounting.')
        return []
    except (OSError,ValueError,KeyError,TypeError,ArithmeticError)as error:return [str(error)]
