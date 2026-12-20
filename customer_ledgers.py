"""Explicit customer matching and creation; upload/identify never imports masters."""
from collections import defaultdict
from copy import deepcopy
from decimal import Decimal
import re
from datetime import date
from xml.etree import ElementTree as ET

from tally_client import _envelope, _text, TallyError


def party_gst_settings(node):
    """Keep dated common-party settings: one ledger can serve many buyers."""
    def values(n):
        flag=_text(n,'ISCOMMONPARTY').casefold()
        if flag not in ('','yes','no'):raise ValueError('Check the Tally common-party setting.')
        return {'common_party':flag=='yes','registration':_text(n,'GSTREGISTRATIONTYPE'),
                'gstin':_text(n,'GSTIN')or _text(n,'PARTYGSTIN')}
    return {'guid':_text(node,'GUID'),'default':values(node),'periods':[
        dict(values(n),effective_from=_text(n,'APPLICABLEFROM'))
        for n in node.findall('LEDGSTREGDETAILS.LIST')if _text(n,'APPLICABLEFROM')or _text(n,'ISCOMMONPARTY')]}


def effective_party_gst(profile,party,day):
    settings=profile.get('party_gst_settings',{}).get(party)
    if settings is None:return None
    invoice=date.fromisoformat(day);dated=[]
    for record in settings['periods']:
        raw=record['effective_from']
        if not re.fullmatch(r'[0-9]{8}',raw):raise ValueError('Check the dated buyer GST settings for '+party+'.')
        start=date(int(raw[:4]),int(raw[4:6]),int(raw[6:]))
        if start<=invoice:dated.append((start,record))
    if not dated:
        if settings['periods']:raise ValueError('No buyer GST setting is effective on the bill date for '+party+'.')
        return settings['default']
    latest=max(start for start,_ in dated);found=[r for start,r in dated if start==latest]
    if len(found)!=1:raise ValueError('Repeated dated buyer GST settings need review for '+party+'.')
    return found[0]


def validate_party_gst(draft,profile):
    if draft.get('kind')!='Sales'or not draft.get('verify_gst_after_save'):return []
    try:
        settings=effective_party_gst(profile,draft.get('party'),draft.get('date',''))
        if settings is not None and not settings['common_party']:
            if settings['registration']!=draft.get('gst_registration_type','')or settings['gstin'].upper()!=draft.get('party_gstin','').strip().upper():
                return ['The buyer GST details differ from this Tally ledger ('+str(draft.get('party',''))+'). For a dedicated customer, correct its dated registration and GSTIN to the confirmed invoice buyer. Enable Common party only for a shared customer account, then prepare again.']
    except (ValueError,KeyError,TypeError)as error:return ['Check the dated Tally buyer GST settings: '+str(error)]
    return []


def customer_match_errors(customer,master,profile):
    """Use each source bill's dated buyer rule before remembering an alias."""
    bills=customer.get('buyer_bills') or [{'reference':'','date':customer.get('effective_from',''),
        'gstin':customer.get('gstin',''),'registration':customer.get('registration','')}]
    identities=defaultdict(set)
    for bill in bills:
        identities[(bill['reference'],bill['date'])].add((bill['gstin'],bill['registration']))
    if any(len(values)!=1 for values in identities.values()):
        return ['The same source bill has conflicting buyer GST details. Check GSTR before matching this customer.']
    for bill in bills:
        try:
            settings=effective_party_gst(profile,master['name'],bill['date'])
            if settings is None:
                if bill['gstin'] and master.get('gstin','').upper()!=bill['gstin'].upper():
                    return ['The chosen ledger GSTIN differs from this GSTR customer. Check the customer master before matching.']
            else:
                errors=validate_party_gst({'kind':'Sales','party':master['name'],'date':bill['date'],
                    'verify_gst_after_save':True,'party_gstin':bill['gstin'],
                    'gst_registration_type':bill['registration']},profile)
                if errors:return errors
        except (ValueError,KeyError,TypeError)as error:return ['Check the dated buyer GST details: '+str(error)]
    return []


def read_masters(client, company):
    if company not in client.companies():raise TallyError('Open the selected company in Tally: '+company)
    root=client.request(_envelope('BillBridgeCustomerMasters','Ledger','Name,GUID,Parent,PartyGSTIN,StateName,CountryName,IsBillWiseOn,IsCommonParty,GSTRegistrationType,LEDGSTREGDETAILS.*,LEDMAILINGDETAILS.*',company))
    result=[]
    for n in client.read_collection(root).findall('LEDGER'):
        name=_text(n,'NAME') or n.get('NAME','').strip()
        if not name:raise TallyError('Tally returned an unnamed ledger. Refresh the customer list.')
        # Multiple historical registrations must not be silently collapsed.
        gstins={_text(n,'PARTYGSTIN')}|{_text(x,'GSTIN') for x in n.findall('LEDGSTREGDETAILS.LIST')}
        gstins.discard('')
        mail=sorted(n.findall('LEDMAILINGDETAILS.LIST'),key=lambda x:_text(x,'APPLICABLEFROM'),reverse=True)
        reg=sorted(n.findall('LEDGSTREGDETAILS.LIST'),key=lambda x:_text(x,'APPLICABLEFROM'),reverse=True)
        result.append({'name':name,'parent':_text(n,'PARENT'),'gstin':next(iter(gstins)) if len(gstins)==1 else '', 'gstins':sorted(gstins),
                       'state':next((_text(x,'STATE') for x in reg+mail if _text(x,'STATE')),'') or _text(n,'STATENAME') or _text(n,'LEDSTATENAME'),
                       'country':next((_text(x,'COUNTRY') for x in mail if _text(x,'COUNTRY')),'') or _text(n,'COUNTRYNAME'),
                       'billwise':_text(n,'ISBILLWISEON').casefold()=='yes','party_gst_settings':party_gst_settings(n)})
    if len({m['name'].casefold() for m in result})!=len(result):raise TallyError('Repeated Tally ledger names need checking.')
    return result


def refreshed_profile(profile, masters):
    p=deepcopy(profile);names={m['name'] for m in masters}
    p['ledgers']=sorted(names,key=str.casefold)
    p['ledger_parents']={m['name']:m['parent'] for m in masters}
    p['parties']=sorted((set(p.get('parties',[])) & names)|{m['name'] for m in masters if m['parent'] in ('Sundry Debtors','Sundry Creditors','Cash-in-Hand','Bank Accounts','Bank OD A/c')},key=str.casefold)
    p['billwise_ledgers']=[m['name'] for m in masters if m['billwise']]
    p['party_gst_settings']={m['name']:deepcopy(m['party_gst_settings'])for m in masters if 'party_gst_settings'in m}
    for key,field in (('party_gstins','gstin'),('party_states','state')):
        p[key]={m['name']:m[field] for m in masters if m.get(field)}
    return p


def identify_customers(gstr, xml, profile, mappings, masters):
    from excel_import import _load,_string,_date
    from ids_native_xml import read_ids_xml
    from xml_hotel_sales import registration_state
    form,records,_=_load(gstr)
    if form!='gstr':raise ValueError('Choose the GSTR Output Tax Excel.')
    source=defaultdict(list)
    for row in records:source[(_string(row.get('invoicenumber')),_date(row.get('invoicedate')))].append(row)
    aliases=mappings.get('native_ledger_aliases',{})
    excluded=set(mappings.get('room_advance_ledgers',[]))|set(mappings.get('discount_ledgers',[]))|set(mappings.get('revenue',{}).values())|set(mappings.get('revenue_defaults',{}).values())|set(mappings.get('taxes',{}).values())|set(mappings.get('settlement',{}).values())|{mappings.get('roundoff'),mappings.get('sales_clearing_ledger')}
    by_name={m['name'].casefold():m for m in masters};candidates={}
    for v in read_ids_xml(xml)['vouchers']:
        rows=source.get((v['reference'],v['date']),[])
        if not rows:continue
        for name,value in v['ledger_amounts'].items():
            # An unselected mapping is not an account. Otherwise the empty
            # excluded-ledger placeholder hides every missing customer.
            mapped=aliases.get(name) or name
            if Decimal(value)>=0 or mapped in excluded:continue
            found=by_name.get(mapped.casefold())
            if found and (found['parent']!='Sundry Debtors' and found['name'] in profile.get('parties',[])):continue
            c=candidates.setdefault(name,{'name':name,'references':set(),'gstins':set(),'types':set(),'dates':set(),'buyer_bills':set(),'existing':found['name'] if found else ''})
            c['references'].add(v['reference'])
            c['dates'].update(_date(r.get('invoicedate')) for r in rows)
            c['gstins'].update(_string(r.get('gstinuinofrecipient')).upper() for r in rows if _string(r.get('gstinuinofrecipient')))
            c['types'].update(_string(r.get('counterpartytype')) for r in rows)
            for r in rows:
                gstin=_string(r.get('gstinuinofrecipient')).upper()
                registration=('Composition'if 'composition'in _string(r.get('counterpartytype')).casefold()else'Regular')if gstin else'Unregistered/Consumer'
                c['buyer_bills'].add((v['reference'],v['date'],gstin,registration))
    result=[]
    for c in candidates.values():
        gstins=c.pop('gstins');kinds=c.pop('types');c['effective_from']=min(c.pop('dates'));c['references']=sorted(c['references'])
        c['buyer_bills']=[dict(zip(('reference','date','gstin','registration'),values))for values in sorted(c['buyer_bills'])]
        c.update(gstin=next(iter(gstins)) if len(gstins)==1 else '',state='',country='India',error='',registration='Regular' if gstins else 'Unregistered/Consumer')
        if len(gstins)>1:c['error']='Different GSTINs use this XML account. Review the customer before creating it.'
        elif c['gstin']:
            try:c['state']=registration_state(c['gstin'])
            except ValueError as e:c['error']=str(e)
        else:c['state']=mappings.get('hotel_buyer_state','')
        if any('composition' in k.casefold() for k in kinds):c['registration']='Composition'
        c['same_gstin']=[m['name'] for m in masters if c['gstin'] and c['gstin'] in m.get('gstins',[m['gstin']])]
        c['status']='Found in Tally' if c['existing'] else ('Check existing GSTIN' if c['same_gstin'] else 'Missing in Tally')
        result.append(c)
    return sorted(result,key=lambda c:(bool(c['existing']),c['name'].casefold()))


def ledger_xml(company, customer):
    from xml_hotel_sales import registration_state
    name=customer.get('name','').strip();gstin=customer.get('gstin','').strip().upper()
    state=customer.get('state','').strip();country=customer.get('country','').strip()
    shared=customer.get('common_party',False)
    if not isinstance(shared,bool):raise ValueError('Confirm whether this is a shared paying account.')
    effective=date.fromisoformat(customer.get('effective_from','')).strftime('%Y%m%d')
    if not name or any(ord(x)<32 for x in name):raise ValueError('Enter a valid customer ledger name.')
    if (not state and not shared)or country!='India':raise ValueError('Confirm the customer State and India as Country.')
    if shared and gstin:raise ValueError('Keep guest/company GSTINs on their invoices, not on a shared payer master.')
    if gstin and (not re.fullmatch(r'\d{2}[A-Z0-9]{13}',gstin) or registration_state(gstin)!=state):raise ValueError('Check the customer GSTIN and registration State.')
    registration=customer.get('registration','Regular' if gstin else 'Unregistered/Consumer')
    if registration not in ('Regular','Composition','Unregistered/Consumer') or bool(gstin)!=(registration!='Unregistered/Consumer'):raise ValueError('GST registration and GSTIN do not agree.')
    root=ET.Element('ENVELOPE');ET.SubElement(ET.SubElement(root,'HEADER'),'TALLYREQUEST').text='Import Data'
    body=ET.SubElement(ET.SubElement(root,'BODY'),'IMPORTDATA');desc=ET.SubElement(body,'REQUESTDESC')
    ET.SubElement(desc,'REPORTNAME').text='All Masters'
    ET.SubElement(ET.SubElement(desc,'STATICVARIABLES'),'SVCURRENTCOMPANY').text=company
    ledger=ET.SubElement(ET.SubElement(ET.SubElement(body,'REQUESTDATA'),'TALLYMESSAGE'),'LEDGER',NAME=name,ACTION='Create')
    for tag,value in [('NAME',name),('PARENT','Sundry Debtors'),('ISBILLWISEON','Yes'),('OPENINGBALANCE','0'),('COUNTRYNAME',country),('LEDSTATENAME',state),('STATENAME',state),('GSTREGISTRATIONTYPE',registration),('PARTYGSTIN',gstin)]:ET.SubElement(ledger,tag).text=value
    ET.SubElement(ET.SubElement(ledger,'MAILINGNAME.LIST',TYPE='String'),'MAILINGNAME').text=name
    # TallyPrime 3+ uses dated mailing and GST registration aggregates.
    # https://help.tallysolutions.com/what-are-the-changes-in-xml-tags/
    mailing=ET.SubElement(ledger,'LEDMAILINGDETAILS.LIST')
    for tag,value in [('APPLICABLEFROM',effective),('MAILINGNAME',name),('STATE',state),('COUNTRY',country)]:ET.SubElement(mailing,tag).text=value
    reg=ET.SubElement(ledger,'LEDGSTREGDETAILS.LIST')
    for tag,value in [('APPLICABLEFROM',effective),('GSTREGISTRATIONTYPE',registration),('GSTIN',gstin),('STATE',state)]:ET.SubElement(reg,tag).text=value
    if shared:
        ET.SubElement(ledger,'ISCOMMONPARTY').text='Yes';ET.SubElement(reg,'ISCOMMONPARTY').text='Yes'
    return ET.tostring(root,encoding='utf-8',xml_declaration=True)


def create_customer(client, company, customer):
    """One explicit Create, fresh duplicate checks, then read-back. Never retries."""
    payload=ledger_xml(company,customer)
    masters=read_masters(client,company)
    if any(m['name'].casefold()==customer['name'].strip().casefold() for m in masters):raise TallyError('This ledger already exists. Use Select existing ledger.')
    gst=customer.get('gstin','').strip().upper()
    if gst and any(gst in m.get('gstins',[m['gstin']]) for m in masters):raise TallyError('This GSTIN already belongs to a Tally ledger. Select that ledger or review it in Tally.')
    try:
        response=client.request(payload)
        count=lambda tag:int(response.findtext('.//'+tag,'-1'))
        if count('CREATED')!=1 or any(count(k)!=0 for k in ('ALTERED','COMBINED','IGNORED','ERRORS')):raise TallyError('Tally did not confirm exactly one new customer.')
        masters=read_masters(client,company)
        found=[m for m in masters if m['name']==customer['name'].strip()]
        if len(found)!=1 or found[0]['parent']!='Sundry Debtors' or found[0]['gstin']!=gst or found[0]['state']!=customer['state'] or found[0]['country']!=customer['country'] or not found[0]['billwise']:raise TallyError('Customer read-back did not match the requested ledger, GSTIN, State or Country.')
        if customer.get('common_party'):
            setting=effective_party_gst(refreshed_profile({},found),customer['name'].strip(),customer['effective_from'])
            if not setting or not setting['common_party']:raise TallyError('Shared payer setting did not match after creation.')
    except Exception as e:
        raise TallyError('The create request was sent. Refresh customers and check Tally before trying again. '+str(e)) from e
    return masters
