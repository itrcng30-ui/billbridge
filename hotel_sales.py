"""Reviewed hotel Sales with GSTR-controlled revenue and GST.

In the two-file workflow XML supplies settlement, advances applied, room links
and exact narration. Its revenue/GST amounts are warnings, never posting inputs.
The optional three-report workflow retains its stricter independent controls.
No Tally connection or save occurs. SPDX-License-Identifier: MIT
"""
from collections import defaultdict
from copy import deepcopy
from decimal import Decimal
import json
from pathlib import Path
import re
from xml.etree import ElementTree as ET

from bulk_core import BatchItem
from core import _children,_sanitized_xml,_tag,_text,build_xml,validate_draft
from einvoice_details import buyer_for
from excel_import import (_amount,_date,_key,_load,_reconcile_summary,
                          _revenue_keys,_string,_summary_index)
from ids_native_xml import read_ids_xml
from room_postings import POS_ROOM_OUTLETS
from sales_receipts import receipt_reference,validate_receipt

ZERO=Decimal('0')
TAX_FIELDS={'CGST':'cgst','SGST':'sgstutgst','IGST':'igst','CESS':'cessamount','Other Taxes':'othertaxes'}


def _money(value):return format(value.quantize(Decimal('.01')),'.2f')


def _require(condition,message):
    if not condition:raise ValueError(message)


def _short(value):
    match=re.search(r'(\d+)$',str(value or''))
    return str(int(match.group(1)))if match else''


def _line(ledger,value,party=False):
    return {'ledger':ledger,'debit':_money(-value)if value<0 else'','credit':_money(value)if value>0 else'','is_party':party}


def _settlement(description,mappings,known):
    description=str(description or'').strip();mode=description.split(' ',1)[0].upper()
    explicit=mappings.get('hotel_settlement',{}).get(description)
    if explicit:
        category='Credit'if mode=='COM'else'Cash'if mode=='CAS'else'Collection'
        _require(explicit in known,'Map the hotel settlement to an existing ledger: '+description)
        return explicit,category
    if mode=='CAS':return mappings.get('settlement',{}).get('CAS',''),'Cash'
    if mode=='CRD':
        if re.search(r'\bUPI\b',description,re.I):return mappings.get('settlement',{}).get('UPI',''),'Collection'
        card={ledger for code,ledger in mappings.get('settlement',{}).items()if code in('VISA','MASTERCARD','MASTER','RUPAY','AMEX','CARD')and ledger}
        _require(len(card)==1,'Confirm the hotel card account: '+description)
        return next(iter(card)),'Collection'
    if mode=='COM':
        name=description[3:].strip();ledger=mappings.get('parties',{}).get(name)or(name if name in known else'')
        return ledger,'Credit'
    raise ValueError('Unmapped hotel settlement: '+description)


def _buyer(records,profile,mappings,xml_only=False):
    names={_string(r.get('nameofrecipient'))for r in records}-{''}
    gstins={_string(r.get('gstinuinofrecipient')).upper()for r in records}-{''}
    types={_key(r.get('counterpartytype'))for r in records}-{''}
    places={re.sub(r'\s*-\s*[0-9]{2}\s*$','',_string(r.get('placeofsupply'))).strip()for r in records}-{''}
    if not names and len(gstins)==1 and len(places)==1 and len(types)==1 and types <= {'registeredperson','registered','regular','b2b','composition','ecommerceoperator'}:
        raise ValueError('e-Invoice details: Registered buyer name is missing. Check the company name against the issued invoice for this GSTIN.')
    _require(len(names)==1 and len(gstins)<=1 and len(types)<=1 and len(places)==1,'Hotel buyer name, registration and place of supply must be unambiguous in GSTR.')
    name=next(iter(names));gstin=next(iter(gstins),'');place=next(iter(places))
    state=country='';basis=''
    if gstin:
        _require(re.fullmatch(r'[0-9]{2}[A-Z0-9]{13}',gstin),'The hotel buyer GSTIN is invalid.')
        _require(not types or not types<={'unregisteredperson','unregistered','consumer','b2c'},'GSTR marks the hotel buyer unregistered but provides a GSTIN.')
        masters=[ledger for ledger,value in profile.get('party_gstins',{}).items()if str(value).strip().upper()==gstin]
        states={profile.get('party_states',{}).get(ledger,'').strip()for ledger in masters}-{''}
        if xml_only:
            from xml_hotel_sales import registration_state
            expected=registration_state(gstin)
            normalize=lambda s:re.sub(r'[^a-z]','',s.lower().replace('&','and'))
            state=expected;country='India';basis='Registration State from supplied GSTR GSTIN; actual address/PIN pending for IRN'
            if any(normalize(s)!=normalize(expected) for s in states):basis+='; saved profile State differs, review the buyer master separately'
        else:
            _require(len(states)==1,'Confirm the registered hotel buyer State in an existing matching GSTIN master.')
            state=next(iter(states));country='India';basis='Existing Tally buyer master with the same GSTIN'
    else:
        ledger=mappings.get('parties',{}).get(name)or(name if name in profile.get('ledgers',[])else'')
        registration=profile.get('party_registration_types',{}).get(ledger,'')
        _require(types<={'unregisteredperson','unregistered','consumer','b2c'}and bool(types)or registration=='Unregistered/Consumer','Confirm the hotel buyer is unregistered; an absent GSTIN alone is insufficient.')
        state=profile.get('party_states',{}).get(ledger,'').strip()
        country=profile.get('party_countries',{}).get(ledger,'').strip()
        if not state or not country:
            state=mappings.get('hotel_buyer_state','').strip();country=mappings.get('hotel_buyer_country','').strip();basis='Explicit hotel buyer State/Country setting'
        else:basis='Existing buyer master State/Country'
        _require(state and country,'Confirm hotel buyer State and Country. POS defaults are not hotel buyer details.')
    return {'buyer_name':name,'party_gstin':gstin,'buyer_state':state,'buyer_country':country,'place_of_supply':place,'gst_registration_type':'Regular'if gstin else'Unregistered/Consumer'},basis


def prepare_hotel_sales(items,comparison,profile,mappings,revenue_info,native_xml_path,sales_snapshot=None,attach_proof=True):
    """Return a review list, upgrading only uniquely missing, proven hotel bills.

    Recognized options: revenue/revenue_defaults, taxes, roundoff, allow_roundoff,
    use_net_sales, native_ledger_aliases, room_advance_ledgers, hotel_settlement
    (exact bill-wise descriptions), parties, hotel_buyer_state/country and
    sales_clearing_ledger. Pure collected bills produce separate Receipts;
    original advance receipts are never created. Existing bills are untouched.
    """
    mappings=mappings or{};result=[]
    xml_only=revenue_info is None
    if xml_only:
        from xml_hotel_sales import xml_hotel_controls
        revenue_info=xml_hotel_controls(native_xml_path,profile,mappings)
    rows=defaultdict(list)
    for row in comparison.get('rows',[]):rows[(row.get('invoice'),row.get('date'))].append(row)
    eligible=[]
    for item in items:
        source=item.parsed.get('source',{});key=(item.draft.get('reference'),item.draft.get('date'))
        matching=rows.get(key,[])
        if item.kind=='Sales'and item.status not in('Saved','Duplicate')and source.get('module','').upper()=='FOM'and source.get('submodule',source.get('outlet','')).upper()=='BIL'and len(matching)==1 and matching[0].get('status')=='Missing in Tally':eligible.append(item)
    if not eligible:return items
    global_errors=[];native=None;raw_positive_room={};raw_negative_room={};aliases=mappings.get('native_ledger_aliases',{})
    rooms=set(mappings.get('room_advance_ledgers',[]));known=set(profile.get('ledgers',[]))
    if not revenue_info or not revenue_info.get('valid'):global_errors.append('The complete bill-wise revenue report must pass its independent controls.')
    if not native_xml_path:global_errors.append('Attach the exact IDS Sales XML as proof for hotel preparation.')
    if mappings.get('use_net_sales')is not True:global_errors.append('Confirm use of the GSTR net sales amounts in Ledger settings.')
    if not global_errors:
        try:
            native=read_ids_xml(native_xml_path)
            _require(not any(native['repairs'].values()),'The IDS XML contains repaired control characters; check the original file first.')
            with _sanitized_xml(Path(native_xml_path))as(stream,repairs):root=ET.parse(stream).getroot()
            selected={(i.draft.get('reference'),i.draft.get('date','').replace('-',''))for i in eligible}
            for node in root.iter():
                if _tag(node)!='VOUCHER':continue
                ref=_text(node,'VOUCHERNUMBER')or _text(node,'REFERENCE')or _text(node,'NEWREF');day=_text(node,'DATE')
                if(ref,day)not in selected:continue
                positive=False;negative=False
                for e in _children(node,'ALLLEDGERENTRIES.LIST')or _children(node,'LEDGERENTRIES.LIST'):
                    ledger=aliases.get(_text(e,'LEDGERNAME'),_text(e,'LEDGERNAME'))
                    if ledger in rooms and Decimal(_text(e,'AMOUNT'))>0:positive=True
                    if ledger in rooms and Decimal(_text(e,'AMOUNT'))<0:negative=True
                raw_positive_room[(ref,day)]=positive
                raw_negative_room[(ref,day)]=negative
        except (ValueError,TypeError,ArithmeticError,ET.ParseError)as error:global_errors.append(str(error))
    native_index=defaultdict(list)
    if native:
        for n in native['vouchers']:native_index[(n['reference'],n['date'])].append(n)
    hotels=defaultdict(list)
    for b in(revenue_info or{}).get('bills',[]):hotels[(_short(b['short_bill']),b['date'])].append(b)
    fulls=defaultdict(set)
    for key,matching in rows.items():
        for row in matching:
            if row.get('module','').upper()=='FOM'and row.get('outlet','').upper()=='BIL':fulls[(_short(key[0]),key[1])].add(key[0])
    loaded={};extra=[]
    room_links={}
    for original in items:
        if original not in eligible:result.append(original);continue
        item=deepcopy(original);ref=item.draft.get('reference','');day=item.draft.get('date','');key=(ref,day)
        try:
            hold=mappings.get('invoice_holds',{}).get(ref,{})
            if isinstance(hold,dict)and hold.get('date')==day and hold.get('gstr_sha256')==__import__('hashlib').sha256(Path(item.path).read_bytes()).hexdigest():
                raise ValueError('Pending by your choice: '+str(hold.get('reason','Review this invoice before posting.')))
            _require(not global_errors,' '.join(global_errors))
            _require(not comparison.get('company')or comparison['company']==profile.get('company'),'Hotel comparison belongs to another company.')
            existing=[s for s in(sales_snapshot or{}).get('vouchers',[])if not s.get('cancelled')and not s.get('optional')and ref in{s.get('reference'),s.get('voucher_number')}]
            _require(not existing,'This full hotel invoice already exists in Tally; check its existing entry.')
            _require(len(native_index[key])==1,'No unique full invoice/date match exists in the IDS XML.')
            n=native_index[key][0];_require(not n['issues'],'IDS XML needs correction: '+'; '.join(n['issues']))
            if xml_only:_require(sum(v['reference']==ref for v in native['vouchers'])==1,'Repeated XML bill number needs review.')
            if xml_only:
                from card_payment_review import card_hold
                hold_reason=card_hold(n,mappings)
                _require(not hold_reason,hold_reason)
            room_linked=raw_positive_room.get((ref,day.replace('-','')),False)
            _require(not room_linked or xml_only,'This bill includes linked POS room-clearing credits; verify the original POS entries and dates separately.')
            hk=(_short(ref),day);_require(len(hotels[hk])==1 and len(fulls[hk])==1,'The short hotel bill/date does not identify exactly one source invoice.')
            bill=hotels[hk][0];_require(bill.get('valid')and not bill.get('errors'),('XML bill needs correction: '+'; '.join(bill.get('errors',[]))) if xml_only else 'The bill-wise controls for this hotel bill are incomplete.')
            if xml_only:_require(bill['full_reference']==ref,'The full XML hotel invoice does not match GSTR.')
            a={k:Decimal(str(value))for k,value in bill['amounts'].items()}
            _require(not any(a.get(k,ZERO)for k in('paidout','vat','others')),'This bill has a paid-out, VAT or other transfer needing separate accounting review.')
            if item.path not in loaded:
                form,records,sheets=_load(item.path);_require(form=='gstr','Hotel preparation requires the detailed GSTR report.');loaded[item.path]=(records,_summary_index(sheets))
            records,summaries=loaded[item.path]
            rr=[r for r in records if _string(r.get('invoicenumber'))==ref and _date(r.get('invoicedate'))==day and _string(r.get('modulecode')).upper()=='FOM'and _string(r.get('submodule')).upper()=='BIL']
            _require(rr and not any(r['_errors']for r in rr),'The detailed GSTR rows are incomplete or contain invalid values.')
            printed = mappings.get('printed_invoice_reviews', {}).get(ref, {})
            if printed.get('date') == day and (printed.get('buyer_gstin') or printed.get('guest_buyer_confirmed')):
                buyers = {(_string(r.get('nameofrecipient')), _string(r.get('gstinuinofrecipient')).upper()) for r in rr}
                _require(buyers == {(printed['buyer_name'], printed['buyer_gstin'])},
                         'The source buyer differs from the saved invoice buyer review.')
            from source_alerts import room_zero_tax_alert,paisa_offset_note
            tax_alert=room_zero_tax_alert(rr)
            offset_note=''
            if tax_alert:
                if xml_only and room_linked:
                    offset_note=paisa_offset_note(rr,records,summaries,native,mappings,sales_snapshot)
                _require(bool(offset_note),tax_alert)
            errors=_reconcile_summary(('FOM','BIL',ref,day),rr,summaries);_require(not errors,' '.join(errors))
            linked_refs=[];linked_round=ZERO;source_warnings=[];reversals={};rounding_controls={}
            if offset_note:source_warnings.append(offset_note)
            from xml_hotel_sales import reviewed_checkout
            reviewed = reviewed_checkout(mappings, ref, day, __import__('hashlib').sha256(Path(item.path).read_bytes()).hexdigest(), native['sha256']) if xml_only and ref in mappings.get('checkout_reviews', {}) else {}
            reviewed_rounding = ZERO
            if reviewed.get('room_rounding') and room_linked:
                room_parts = [Decimal(e['amount']) for e in n['ledger_lines'] if aliases.get(e['ledger'], e['ledger']) in rooms]
                _require(bool(room_parts) and all(ZERO < x <= Decimal('.50') for x in room_parts)
                         and sum(room_parts, ZERO) == Decimal(reviewed['room_rounding']) <= 1
                         and not any(_string(r.get('outletcode')).upper() in POS_ROOM_OUTLETS for r in rr),
                         'Reviewed room rounding no longer matches the source.')
                reviewed_rounding = sum(room_parts, ZERO)
                room_linked = False
            if room_linked:
                from xml_hotel_sales import room_link_evidence,room_link_index
                _require(xml_only or not raw_negative_room.get((ref,day.replace('-','')),False),'Mixed room clearing and advance application needs review.')
                if item.path not in room_links:
                    room_links[item.path]=room_link_index(records)
                linked_refs,linked_round=room_link_evidence(rr,records,native,mappings,ref,day,sales_snapshot,source_warnings,reversals,rounding_controls,gstr=item.path,link_index=room_links[item.path])
            native_amounts=defaultdict(lambda:ZERO)
            for ledger,value in n['ledger_amounts'].items():
                mapped=aliases.get(ledger,ledger);_require(mapped in known,'Map the IDS XML ledger name to an existing account: '+ledger);native_amounts[mapped]+=Decimal(value)
            _require(sum(native_amounts.values(),ZERO)==0,'IDS XML accounting does not balance.')
            discounts=set(mappings.get('discount_ledgers',[]))
            xml_discounts={k:-native_amounts[k]for k in sorted(discounts)if k in known and native_amounts[k]<0}
            xml_discount_credits={k:native_amounts[k]for k in discounts if native_amounts[k]>0}
            negative_revenue=sum((_amount(r.get('taxablevalueofinvoice'),True)for r in rr if _amount(r.get('taxablevalueofinvoice'),True)<0),ZERO)
            reviewed_adjustment = ZERO
            if negative_revenue<0:
                if reviewed.get('revenue_adjustment') and room_linked and linked_refs:
                    room_debits = sum((min(ZERO, Decimal(e['amount'])) for e in n['ledger_lines']
                                       if aliases.get(e['ledger'], e['ledger']) in rooms), ZERO)
                    _require(negative_revenue == room_debits == -Decimal(reviewed['revenue_adjustment'])
                             and not xml_discounts and not xml_discount_credits,
                             'Reviewed checkout adjustment no longer matches its XML debit.')
                    reviewed_adjustment = -negative_revenue
                else:
                    _require(xml_only and not xml_discount_credits and len(xml_discounts)==1 and sum(xml_discounts.values(),ZERO)==-negative_revenue,'Signed hotel revenue needs individual review.')
            use_net_sales=bool(mappings.get('use_net_sales'))
            discount_debits=({}if use_net_sales else xml_discounts)if negative_revenue<0 else{}
            discount_total=sum(discount_debits.values(),ZERO)
            revenue=defaultdict(lambda:ZERO);taxes=defaultdict(lambda:ZERO)
            for r in rr:
                amount=_amount(r.get('taxablevalueofinvoice'),True);_require(amount>=0 or negative_revenue<0,'Signed hotel revenue needs individual review.')
                if amount:
                    detail,group=_revenue_keys(r);ledger=mappings.get('revenue',{}).get(detail)or mappings.get('revenue_defaults',{}).get(group)
                    _require(ledger in known,'Map the existing revenue ledger for '+detail)
                    if amount>0 or use_net_sales:revenue[ledger]+=amount
                for head,column in TAX_FIELDS.items():
                    value=_amount(r.get(column));_require(value>=0 if amount>=0 else value<=0,'Signed hotel tax needs individual review.');taxes[head]+=value
            _require(all(v>0 for v in revenue.values())and all(v>=0 for v in taxes.values()),'Signed hotel tax needs individual review.')
            _require(taxes['CGST']==taxes['SGST'],'Source CGST and SGST differ; keep this hotel bill for tax review.')
            _require(not any(taxes[h]for h in('IGST','CESS','Other Taxes')),'This bill-wise layout cannot independently prove IGST/CESS/other taxes.')
            net_revenue=sum(revenue.values(),ZERO)-discount_total
            source_total=net_revenue+sum(taxes.values(),ZERO)
            from housekeeping_rounding import limit as housekeeping_limit
            approved_limit=housekeeping_limit(rr,mappings)if xml_only else ZERO
            headers={_amount(r.get('invoicevalue'),True)for r in rr}
            _require(headers=={source_total}or approved_limit and len(headers)==1 and abs(next(iter(headers))-source_total)<=approved_limit,'GSTR invoice headers and net revenue/taxes do not agree.')
            comparison_source=rows[key][0].get('source',{})
            _require(Decimal(str(comparison_source.get('gross')))in headers and Decimal(str(comparison_source.get('taxable')))==net_revenue,'The checked GSTR comparison differs from the current workbook. Check again.')
            advance=-a.get('advances',ZERO)-reviewed_adjustment;_require(advance>=0,'A credit advance adjustment needs individual review.')
            from checkout_allocation import KEY, applied_amount
            clearing_ledger=mappings.get('sales_clearing_ledger','')
            carried=ZERO
            pair=mappings.get(KEY,{}).get(ref) if xml_only else None
            if pair:
                _require(room_linked and linked_refs and not advance and not reversals,'Review the mixed checkout allocation.')
                carried=applied_amount(pair,profile,mappings,n,bill['settlements'],a['net_amount'],native_amounts[clearing_ledger])
            elif xml_only and native_amounts.get(clearing_ledger,ZERO)>0:
                raise ValueError('Guest transfer of ₹'+_money(native_amounts[clearing_ledger])+' at checkout. Confirm the original bill in Guest transfers before posting.')
            net=a['net_amount'];total=net+advance-carried;roundoff=total-source_total
            _require(total>0 and net>=0,'Hotel gross amount must be positive and net settlement cannot be negative.')
            service_only=(set(revenue)<=set(mappings.get('service_charge_ledgers',[]))or
                          all(_key(r.get('itemdescription'))in('servicecharge','staffcontribution','staffcontribution10')for r in rr))
            if room_linked and abs(roundoff)>Decimal('1.00')and not any(taxes.values())and service_only:
                raise ValueError('Checkout settlement needs review: non-taxable service charges '+_money(source_total)+
                                 ' are the GSTR sales amount, while the XML checkout settlement is '+_money(total)+
                                 '. Keep the service-charge tax at zero. The additional restaurant/room-clearing amount '+_money(roundoff)+
                                 ' is not RoundOff. Verify the guest folio and original restaurant/clearing entries before posting the full checkout.')
            native_roundoff=native_amounts.get(mappings.get('roundoff'),ZERO)
            exact_native = xml_only and roundoff == native_roundoff and Decimal('1') < abs(roundoff) <= Decimal('2')
            if abs(native_roundoff)>2 or (abs(roundoff)>2 and len(linked_refs)<2):
                raise ValueError('Pending. Recorded or required RoundOff exceeds the approved limit of Rs 2. Compare the folio and XML.')
            _require(not roundoff or mappings.get('allow_roundoff')is True and mappings.get('roundoff')in known and(exact_native or abs(roundoff)<=max(Decimal('1.00'),approved_limit)or xml_only and (room_linked or reviewed_rounding)),'The source rounding amount requires a checked RoundOff ledger and source-proven bill rounding.')
            proven_roundoff={native_roundoff}
            if room_linked:proven_roundoff.add(native_roundoff+linked_round)
            clearing_rounding = linked_round
            if xml_only and room_linked and not advance and roundoff not in proven_roundoff:
                from xml_hotel_sales import split_room_rounding
                if split_room_rounding(rounding_controls,n,mappings,total,roundoff):
                    proven_roundoff.add(roundoff)
                    clearing_rounding = roundoff - native_roundoff
                    source_warnings.append('The original outlet bills total '+_money(total)+' after recorded round-off of '+_money(roundoff)+'. The checkout payment matches.')
            if reviewed_adjustment or reviewed_rounding:
                _require(all(native_amounts[mappings['taxes'][head]] == taxes[head] for head in ('CGST','SGST')),
                         'Reviewed checkout amounts do not match the XML GST totals.')
            if reviewed_rounding:
                _require(abs(native_roundoff) <= 1 and all(native_amounts[k] == v for k,v in revenue.items()),
                         'Reviewed room rounding requires exact source revenue and GST.')
                proven_roundoff.add(native_roundoff + reviewed_rounding)
                source_warnings.append('Confirmed room rounding '+_money(reviewed_rounding)+' is included once in RoundOff.')
            compound_roundoff=(
                len(linked_refs)>1 and rounding_controls.get('all_linked_source_amounts_match')
                and abs(native_roundoff)<=Decimal('1.00')<abs(roundoff)
                and roundoff==native_roundoff+linked_round+rounding_controls.get('inclusive_tax_rounding_adjustment',ZERO)
            )
            compound_roundoff = compound_roundoff or bool(reviewed_rounding and abs(roundoff)>1 and roundoff==native_roundoff+reviewed_rounding)
            if abs(roundoff)>2 and not compound_roundoff:
                raise ValueError('Required RoundOff exceeds Rs 2 per bill. Review the original folio.')
            folio_review=(mappings.get('folio_roundoff_reviews') or {}).get(ref)
            if folio_review and xml_only and room_linked and not reversals and not advance:
                from pathlib import Path as EvidencePath
                import hashlib as evidence_hash
                expected_review={'date':day,'company':profile['company'],'gstr_sha256':evidence_hash.sha256(EvidencePath(item.path).read_bytes()).hexdigest(),
                                 'xml_sha256':native['sha256'],'folio_sha256':evidence_hash.sha256(EvidencePath(folio_review['path']).read_bytes()).hexdigest(),
                                 'checkout_roundoff':_money(native_roundoff),'outlet_roundoff':_money(linked_round),'settlement':_money(net),'path':folio_review['path']}
                _require(folio_review==expected_review and bool(linked_refs) and roundoff==native_roundoff+linked_round
                         and abs(roundoff)<=2 and all(native_amounts[mappings['taxes'][h]]==taxes[h] for h in ('CGST','SGST')),
                         'Reviewed folio, outlet adjustments, GST or settlement changed. Compare the sources again.')
                compound_roundoff=abs(roundoff)>1
                source_warnings.append('Reviewed folio: outlet adjustments '+_money(linked_round)+', checkout RoundOff '+_money(native_roundoff)+'.')
            if (room_linked and rounding_controls.get('all_linked_source_amounts_match') and
                    1<abs(roundoff)<=2 and roundoff==linked_round+native_roundoff):
                compound_roundoff=True
            if compound_roundoff:proven_roundoff.add(roundoff)
            if approved_limit and room_linked and rounding_controls.get('all_linked_source_amounts_match')and abs(roundoff)<=approved_limit and abs(total-next(iter(headers)))<=approved_limit:
                # User-approved rounding changes neither revenue nor any tax.
                # Every original room component must still match those heads.
                proven_roundoff.add(roundoff)
                source_warnings.append('Approved housekeeping RoundOff '+_money(roundoff)+'; maximum '+_money(approved_limit)+'. GSTR revenue/GST and XML settlement amounts are unchanged.')
            if reversals and rounding_controls.get('all_linked_source_amounts_match'):
                # Every component's revenue/service/tax ledger matches GSTR
                # exactly; its actual recorded rounding can be used once.
                proven_roundoff.add(linked_round)
            if roundoff not in proven_roundoff:
                detail = ('IDS XML does not prove this bill-total RoundOff. Sales before round-off ₹'
                          + _money(source_total) + ', checkout total ₹' + _money(total)
                          + '. Required round-off ₹' + _money(roundoff) + ', recorded at checkout ₹' + _money(native_roundoff) + '.')
                if room_linked:
                    detail += ' The linked outlet bills record ₹' + _money(linked_round) + ' in round-off.'
                raise ValueError(detail + ' Compare the issued bill with its payments.')
            settlement=defaultdict(lambda:ZERO);categories=set()
            for s in bill['settlements']:
                amount=Decimal(str(s['amount']))if s.get('amount')is not None else ZERO
                _require(amount>=0,'Negative settlement needs individual review.')
                if not amount:continue
                ledger,category=(s['xml_ledger'],s['xml_category']) if xml_only else _settlement(s.get('raw_description',''),mappings,known)
                _require(ledger in known,'Confirm the existing account for settlement '+s.get('raw_description',''));settlement[ledger]+=amount;categories.add(category)
            _require(sum(settlement.values(),ZERO)==net,'Bill-wise settlements do not equal the net amount.')
            collected=bool(categories-{'Credit'});credit='Credit'in categories
            collection_accounts={ledger for mode,ledger in mappings.get('settlement',{}).items()if mode in('CAS','UPI','VISA','MASTERCARD','MASTER','RUPAY','AMEX','CARD')and ledger}
            credit_accounts={s['xml_ledger']for s in bill['settlements']if s.get('xml_category')=='Credit'}if xml_only else set(settlement)if credit else set()
            _require(not(credit_accounts&(collection_accounts|rooms|{mappings.get('sales_clearing_ledger')})),'A company-credit settlement is mapped to a collection/advance/clearing account; confirm its debtor ledger.')
            partial_collection=bool(xml_only and collected and (advance or credit))
            credit_total=sum((value for ledger,value in settlement.items() if ledger in credit_accounts),ZERO)
            collected_payments={ledger:value for ledger,value in settlement.items() if ledger not in credit_accounts}
            _require(not(collected and credit) or len(credit_accounts)==1,'Mixed collection requires one confirmed debtor for the unpaid balance.')
            _require(not(collected and(credit or advance))or partial_collection,'A mixed collection/credit/advance bill needs its partial Receipt allocations reviewed separately.')
            _require(not advance or len(rooms)==1 and next(iter(rooms))in known,'Confirm one existing room-advance ledger.')
            advance_ledger=next(iter(rooms),'')
            _require(not advance or advance_ledger not in profile.get('billwise_ledgers',[]),'Bill-wise advance allocations require original receipt references and manual review.')
            for ledger,amount in settlement.items():_require(native_amounts[ledger]==-amount,'IDS XML and bill-wise settlement differ for '+ledger)
            _require(room_linked or sum((native_amounts[k]for k in rooms),ZERO)==-advance+reviewed_rounding,'IDS XML and advance application differ.')
            expected=dict(settlement)
            if advance:expected[advance_ledger]=expected.get(advance_ledger,ZERO)+advance
            posting_tax={}
            for head,amount in taxes.items():
                if not amount:continue
                ledger=mappings.get('taxes',{}).get(head,'');_require(ledger in known,'Map the existing '+head+' ledger.')
                if not xml_only:_require(native_amounts[ledger]==amount==a.get(head.lower(),ZERO),'GSTR, bill-wise and IDS XML '+head+' differ.')
                posting_tax[ledger]=amount
            revenue_ledgers=set(mappings.get('revenue',{}).values())|set(mappings.get('revenue_defaults',{}).values())
            room_revenue=sum((native_amounts[k]for k in rooms),ZERO)-clearing_rounding if room_linked else ZERO
            xml_revenue=sum((native_amounts[k]for k in revenue_ledgers|discounts),ZERO)+room_revenue
            if xml_only:
                for head,amount in taxes.items():
                    ledger=mappings.get('taxes',{}).get(head,'')
                    if ledger and native_amounts[ledger]!=amount:
                        source_warnings.append('XML '+head+' '+_money(native_amounts[ledger])+' differs from GSTR '+_money(amount)+'. GSTR tax is used unchanged.')
                if xml_revenue!=net_revenue:
                    source_warnings.append('XML revenue/room-clearing value differs from GSTR. GSTR net sales are used unchanged; XML revenue is not posted.')
            else:_require(xml_revenue==net_revenue,'Net IDS XML revenue differs from the GSTR revenue; linked POS sales may be present.')
            accounted=set(expected)|set(mappings.get('taxes',{}).values())|revenue_ledgers|discounts|rooms|{mappings.get('roundoff')}
            if pair:
                _require(not credit and collected and abs(roundoff)<=1 and roundoff==linked_round+native_roundoff,
                         'Review the guest transfer and original outlet totals.')
                accounted.add(clearing_ledger)
            _require(not any(amount for ledger,amount in native_amounts.items()if ledger not in accounted),'An additional IDS XML ledger needs classification before this bill can be prepared.')
            buyer,basis=_buyer(rr,profile,mappings,xml_only=xml_only)
            debits=dict(expected)
            if collected:
                clearing=next(iter(credit_accounts)) if credit else mappings.get('sales_clearing_ledger','')
                _require(clearing in known and clearing not in collected_payments,'Choose an existing customer or Sales clearing ledger for the collection.')
                debits={clearing:net if partial_collection else total};party=clearing
                if partial_collection and advance:debits[advance_ledger]=advance
            else:party=next(iter(settlement),advance_ledger)
            entries=[_line(k,-value,True)for k,value in debits.items()if value]+[_line(k,-value,False)for k,value in discount_debits.items()if value]+[_line(k,value)for k,value in revenue.items()if value]+[_line(k,value)for k,value in posting_tax.items()if value]
            if roundoff:entries.append(_line(mappings['roundoff'],roundoff))
            draft={'kind':'Sales','date':day,'reference_date':day,'reference':ref,'voucher_number':ref,'party':party,'total':_money(total),'persisted_view':'Accounting Voucher View','verify_gst_after_save':True,'narration':n['narration'],'entries':entries,**buyer}
            if pair:
                draft['checkout_pair']=deepcopy(pair)
                source_warnings.append('Payment '+_money(net)+' covers this sale '+_money(total)+' and '+_money(carried)+' from '+pair['link']['out']+'.')
            if partial_collection:draft.update(partial_collection=True,advance_applied_ledger=advance_ledger,advance_applied_amount=_money(advance))
            if collected and credit:draft['credit_outstanding_amount']=_money(credit_total)
            if linked_refs:draft['consolidated_pos_references']=linked_refs
            if reversals:draft['pos_reversal_proof']={'company':profile['company'],'mappings':deepcopy(mappings),'reversals':deepcopy(reversals)}
            preparation_profile=profile
            if exact_native:
                _require(xml_revenue==net_revenue and all(native_amounts[mappings['taxes'][h]]==taxes[h] for h in ('CGST','SGST')), 'Source revenue or GST differs. Compare the complete folio before accepting RoundOff.')
                draft['native_roundoff_amount']=_money(native_roundoff)
                if profile.get('sales_roundoff_policy')=={'ledger':mappings['roundoff'],'maximum':'1.00'}:
                    preparation_profile={k:v for k,v in profile.items() if k!='sales_roundoff_policy'}
            if compound_roundoff:
                draft['compound_room_roundoff']={'ledger':mappings['roundoff'],'amount':_money(roundoff)}
                source_warnings.append('Recorded RoundOff totals '+_money(roundoff)+' across the checkout and original POS bills. GSTR revenue and GST are unchanged.')
                # Only these local source targets omit the default single-bill
                # limit. Saving requires full proof and reconstructs the targets.
                if profile.get('sales_roundoff_policy')=={'ledger':mappings['roundoff'],'maximum':'1.00'}:
                    preparation_profile={k:v for k,v in profile.items()if k!='sales_roundoff_policy'}
            errors=validate_draft(draft,preparation_profile);_require(not errors,' '.join(errors));build_xml(draft,preparation_profile)
            needs_address = bool(buyer['party_gstin']) and buyer_for(draft,profile) is None
            proof={'billwise_source':revenue_info.get('source',''),'sheet':bill['sheet'],'rows':bill['source_rows'],'xml_source':str(native_xml_path),'xml_sha256':native['sha256'],'original_advance_receipts_created':False,'advance_applied':_money(advance),'buyer_basis':basis,'source_roundoff':_money(roundoff),'native_narration_exact':True,'buyer_address_IRN_check_required':needs_address}
            source=deepcopy(item.parsed.get('source',{}));source['hotel_preparation']=proof
            item.draft=draft;item.status='Ready';item.reviewed=False;item._review_signature=''
            item.parsed.update(deepcopy(draft));item.parsed.update(source=source,entries_complete=True,entries_review_required=False,requires_tally_manual=False)
            item.message='Hotel Sales checked against GSTR, bill-wise settlement and clean IDS XML. Review before saving.'+(' Advances applied only; original advance receipts were not created or reconciled.'if advance else'')
            if xml_only:
                proof.pop('billwise_source',None);proof['source_kind']='GSTR and IDS XML'
                proof['sales_amount_source']='GSTR';proof['xml_scope']='Payments, advances applied, room links and narration'
                proof['source_warnings']=list(dict.fromkeys(source_warnings))
                item.message='Sales and GST from GSTR. Settlement and narration checked against IDS. Review before saving.'
                item.message = (f'Ready for review. GSTR sales {_money(net_revenue)}, CGST {_money(taxes["CGST"])}, SGST {_money(taxes["SGST"])}. '
                                f'IDS checkout RoundOff {_money(native_roundoff)}, bill RoundOff {_money(roundoff)}, total {_money(total)}, settlement {_money(net)}. Review the source amounts before saving.')
                if source_warnings:item.message+='\n'+'\n'.join(proof['source_warnings'])
            if needs_address:item.message+=' Check the buyer address and PIN before generating the IRN.'
            elif buyer['party_gstin']:item.message+=' Buyer details confirmed. Generate the IRN in Tally after posting.'
            elif buyer.get('gst_registration_type')=='Unregistered/Consumer' and buyer.get('buyer_country')=='India':
                item.message+=' Guest sale. No IRN needed.'
            if 'saved profile State differs' in basis:item.message+=' Buyer State uses the supplied GSTIN; the saved profile State differs. Review the buyer master before IRN.'
            item.text=json.dumps({'source':source,'draft':draft},ensure_ascii=False,indent=2)
            if xml_only and attach_proof:
                from xml_hotel_sales import add_proof
                context=(sales_snapshot or{}).get('_pos_original_snapshot',sales_snapshot or{})if reversals else None
                add_proof(item,item.path,native_xml_path,mappings,context)
            if collected:
                receipt={'kind':'Receipt','date':day,'reference_date':day,'reference':receipt_reference(ref),'party':party,'total':_money(net-credit_total if partial_collection else total),'persisted_view':'Accounting Voucher View','narration':n['narration'],'linked_sales_reference':ref,'linked_sales_date':day,'linked_sales_draft':deepcopy(draft),'receipt_source':{'workbook':revenue_info['source'],'sheet':bill['sheet'],'rows':sorted({x for s in bill['settlements']for x in s['source_rows']})},'receipt_payment_ledgers':list(collected_payments),'entries':[_line(k,-value)for k,value in collected_payments.items()]+[_line(party,net-credit_total if partial_collection else total,True)]}
                if partial_collection:receipt['partial_collection']=True
                if pair:
                    receipt['checkout_pair']=deepcopy(pair)
                    receipt['narration']+=' | Guest transfer from '+pair['link']['out']+' INR '+_money(carried)+' included in checkout. Current sale INR '+_money(total)+'.'
                    receipt['total']=_money(net)
                    receipt['entries'][-1]=_line(party,net,True)
                    # Rebuild the independent XML target without calling its own proof validator recursively.
                    if attach_proof:
                        from xml_hotel_sales import add_proof
                        add_proof(item,item.path,native_xml_path,mappings)
                        receipt['xml_hotel_proof']=deepcopy(item.draft['xml_hotel_proof'])
                if not pair or attach_proof:
                    errors=validate_receipt(receipt,preparation_profile);_require(not errors,' '.join(errors));build_xml(receipt,preparation_profile)
                child=BatchItem(revenue_info['source'],'Receipt',receipt,status='Ready',message='Separate hotel collection Receipt; save only after its exact Sales is confirmed.',parsed={'source':deepcopy(source),'entries_complete':True,'excel_import':True},text=json.dumps({'source':source,'draft':receipt},ensure_ascii=False,indent=2))
                if xml_only and attach_proof:
                    from xml_hotel_sales import add_proof
                    context=(sales_snapshot or{}).get('_pos_original_snapshot',sales_snapshot or{})if reversals else None
                    add_proof(child,item.path,native_xml_path,mappings,context)
                extra.append(child)
            result.append(item)
        except (OSError,ValueError,KeyError,TypeError,ArithmeticError)as error:
            held=deepcopy(original);held.status='Needs correction';held.reviewed=False;held._review_signature=''
            held.message='Hotel bill held: '+str(error);held.parsed['requires_tally_manual']=True;held.parsed['entries_complete']=False
            printed = mappings.get('printed_invoice_reviews', {}).get(ref, {})
            if printed.get('date') == day and printed.get('note'):
                held.message = printed['note'] + '\n' + held.message
            result.append(held)
    return result+extra


def _prepare_saved_hotel_recovery(candidates,comparison,profile,mappings,revenue_info,native_xml_path,sales_snapshot,tax_masters):
    """Reconstruct eligible saved hotel bills together from the current files.

    Source parsing is shared only within this operation. Original POS vouchers
    remain in the snapshot for room-link duplicate checks; candidate hotel
    vouchers are removed only so their source accounting can be reconstructed.
    Every caller still compares each saved Sale with its exact prepared amount.
    """
    if not candidates:return {}
    keys={(i.draft.get('reference'),i.draft.get('date'))for i in candidates}
    references={ref for ref,_ in keys}
    checked=deepcopy(comparison)
    for row in checked.get('rows',[]):
        if(row.get('invoice'),row.get('date'))in keys:row['status']='Missing in Tally'
    others=deepcopy(sales_snapshot)
    others['vouchers']=[v for v in others.get('vouchers',[])if not references&{v.get('reference'),v.get('voucher_number')}]
    sources=deepcopy(candidates)
    for candidate in sources:candidate.status='Needs correction';candidate.reviewed=False;candidate._review_signature=''
    prepared=prepare_hotel_sales(sources,checked,profile,mappings,revenue_info,native_xml_path,others)
    from advance_adjustments import split_advance_adjustments
    prepared=split_advance_adjustments(prepared,profile,mappings)
    if tax_masters is not None:
        from sales_tax_policy import apply_tax_policy
        prepared=apply_tax_policy(prepared,profile,mappings,tax_masters)
    by_bill=defaultdict(list)
    for item in prepared:
        if item.status!='Ready':continue
        d=item.draft;ref=d.get('reference')if item.kind=='Sales'else d.get('linked_sales_reference')
        day=d.get('date')if item.kind=='Sales'else d.get('linked_sales_date')
        by_bill[(ref,day)].append(item)
    return by_bill


def _recovery_with_source_debit(candidates,native_xml_path,mappings,ledgers):
    """Skip reconstruction only when clean unique XML proves no such debit.

    Keep gross ledger lines, including offsetting room credits/debits. Unknown,
    repaired or ambiguous source evidence still goes through full validation.
    This filter never makes an entry ready or substitutes for saved accounting.
    """
    if not candidates:return []
    try:
        native=read_ids_xml(native_xml_path)
        if any(native['repairs'].values()):return candidates
        indexed=defaultdict(list);aliases=mappings.get('native_ledger_aliases',{})
        for row in native['vouchers']:indexed[(row['reference'],row['date'])].append(row)
        result=[]
        for item in candidates:
            matches=indexed[(item.draft.get('reference'),item.draft.get('date'))]
            if len(matches)!=1 or matches[0]['issues'] or 'ledger_lines'not in matches[0]:
                result.append(item);continue
            if any(aliases.get(line['ledger'],line['ledger'])in ledgers and Decimal(line['amount'])<0
                   for line in matches[0]['ledger_lines']):result.append(item)
        return result
    except (OSError,ValueError,KeyError,TypeError,ArithmeticError):return candidates


def recover_hotel_receipts(items,comparison,profile,mappings,native_xml_path,sales_snapshot,receipt_snapshot,revenue_info=None,tax_masters=None):
    """Recover only a missing Receipt against exact, already-saved Sales."""
    from sales_receipts import accounting_amounts
    result=list(items);already={i.draft.get('reference')for i in result if i.kind=='Receipt'}
    clearing=mappings.get('sales_clearing_ledger')
    existing_receipts={v.get(k)for v in receipt_snapshot.get('vouchers',[])if not v.get('cancelled')and not v.get('optional')for k in('reference','voucher_number')}
    candidates=[];saved_by={}
    comparison_by=defaultdict(list)
    for row in comparison.get('rows',[]):comparison_by[(row.get('invoice'),row.get('date'))].append(row)
    for original in items:
        source=original.parsed.get('source',{});ref=original.draft.get('reference');day=original.draft.get('date')
        if original.kind!='Sales'or source.get('module','').upper()!='FOM'or source.get('submodule',source.get('outlet','')).upper()!='BIL':continue
        receipt_ref=receipt_reference(ref)
        if receipt_ref in already|existing_receipts:continue
        saved=[v for v in sales_snapshot.get('vouchers',[])if not v.get('cancelled')and not v.get('optional')and ref in{v.get('reference'),v.get('voucher_number')}]
        if len(saved)!=1 or saved[0].get('date')!=day or saved[0].get('party')!=clearing:continue
        if tax_masters is not None and(saved[0].get('gst_included')is not True or saved[0].get('gst_uncertain')is not False or saved[0].get('gst_excluded')is not False):continue
        matches=comparison_by[(ref,day)]
        if len(matches)!=1:continue
        if(ref,day)in saved_by:continue
        candidates.append(original);saved_by[(ref,day)]=saved[0]
    if revenue_info is None:
        from collection_summary import _ledger_categories,RECEIVED
        payment_ledgers={ledger for ledger,category in _ledger_categories(mappings).items()if category in RECEIVED}
        candidates=_recovery_with_source_debit(candidates,native_xml_path,mappings,payment_ledgers)
    prepared_by=_prepare_saved_hotel_recovery(candidates,comparison,profile,mappings,revenue_info,native_xml_path,sales_snapshot,tax_masters)
    for original in candidates:
        ref=original.draft['reference'];day=original.draft['date'];receipt_ref=receipt_reference(ref)
        prepared=prepared_by.get((ref,day),[])
        sales=[i for i in prepared if i.kind=='Sales'];receipts=[i for i in prepared if i.kind=='Receipt']
        if len(sales)!=1 or len(receipts)!=1 or accounting_amounts(saved_by[(ref,day)]['entries'],True)!=accounting_amounts(sales[0].draft['entries']):continue
        child=receipts[0];child.message='Sales already exists with the exact source-backed accounting. Only its missing collection Receipt is prepared.'
        result.append(child);already.add(receipt_ref)
    return result
