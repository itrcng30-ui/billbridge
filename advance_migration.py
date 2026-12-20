"""Prepare an existing Sales reclassification without contacting Tally.

The paired Sales and Journal retain the original combined ledger movement.
Callers must re-read identity/accounting before applying either request and
verify both saved vouchers afterwards. SPDX-License-Identifier: MIT
"""
from copy import deepcopy
from datetime import datetime
from decimal import Decimal,InvalidOperation
import uuid
from xml.etree import ElementTree as ET


def text(node,tag):
    return (node.findtext(tag)or'').strip()


def _amount(value):
    try:number=Decimal(str(value).strip())
    except (InvalidOperation,ValueError):raise ValueError('Invalid exported accounting amount.')from None
    if not number.is_finite()or number!=number.quantize(Decimal('.01')):
        raise ValueError('Exported accounting amounts must be finite whole paise.')
    return number


def ledger_rows(voucher):
    rows=voucher.findall('ALLLEDGERENTRIES.LIST')
    return rows if rows else voucher.findall('LEDGERENTRIES.LIST')


def accounting(voucher):
    values={}
    for row in ledger_rows(voucher):
        name=text(row,'LEDGERNAME')
        if not name:raise ValueError('An accounting row has no ledger name.')
        values[name]=values.get(name,Decimal(0))+_amount(text(row,'AMOUNT'))
    return {key:format(value,'.2f')for key,value in values.items()if value}


def _set(node,tag,value):
    matches=node.findall(tag)
    if len(matches)>1:raise ValueError('Repeated exported field: '+tag)
    (matches[0]if matches else ET.SubElement(node,tag)).text=str(value)


def _real_allocations(row):
    return [a for a in row.findall('BILLALLOCATIONS.LIST')if text(a,'NAME')or text(a,'AMOUNT')]


def envelope_for(voucher,company):
    if not isinstance(company,str)or not company.strip():raise ValueError('Confirm the Tally company.')
    root=ET.Element('ENVELOPE')
    ET.SubElement(ET.SubElement(root,'HEADER'),'TALLYREQUEST').text='Import Data'
    data=ET.SubElement(ET.SubElement(root,'BODY'),'IMPORTDATA')
    desc=ET.SubElement(data,'REQUESTDESC');ET.SubElement(desc,'REPORTNAME').text='Vouchers'
    ET.SubElement(ET.SubElement(desc,'STATICVARIABLES'),'SVCURRENTCOMPANY').text=company
    ET.SubElement(ET.SubElement(data,'REQUESTDATA'),'TALLYMESSAGE',{'xmlns:UDF':'TallyUDF'}).append(deepcopy(voucher))
    return ET.tostring(root,encoding='utf-8',xml_declaration=True)


def prepare_existing_split(voucher,company,room_advance_ledgers,clearing,known_ledgers,billwise_ledgers):
    """Return the checked full Sales alteration and its advance-only Journal.

    ``sales_node`` and ``journal_node`` are independent ElementTree nodes.
    ``before_accounting``, ``sales_accounting`` and ``journal_accounting`` use
    Tally signs (debits negative). No source revenue or GST is recalculated.
    """
    if voucher.tag!='VOUCHER'or text(voucher,'VOUCHERTYPENAME')!='Sales':
        raise ValueError('Select an existing Sales voucher.')
    for tag in('ISCANCELLED','ISOPTIONAL'):
        if text(voucher,tag).casefold()in('yes','true','1'):raise ValueError('Cancelled/optional Sales cannot be reclassified.')
    if text(voucher,'IRN'):raise ValueError('An invoice with an IRN needs separate review before alteration.')
    master=text(voucher,'MASTERID');guid=text(voucher,'GUID');day=text(voucher,'DATE')
    reference=text(voucher,'REFERENCE')or text(voucher,'VOUCHERNUMBER')
    if not master.isdigit()or not guid or not reference:raise ValueError('Sales identity is incomplete.')
    try:date=datetime.strptime(day,'%Y%m%d')
    except ValueError:raise ValueError('Sales date is incomplete.')from None
    if any(ord(char)<32 for char in reference):raise ValueError('Sales reference contains an invalid character.')
    rooms=set(room_advance_ledgers);known=set(known_ledgers);billwise=set(billwise_ledgers)
    if not rooms or not rooms<=known:raise ValueError('Confirm the existing room-advance ledgers.')
    if rooms&billwise:raise ValueError('Bill-wise advance references require separate review.')
    before=accounting(voucher)
    if not before or sum((Decimal(v)for v in before.values()),Decimal(0)):
        raise ValueError('The exported Sales is not balanced.')
    rows=ledger_rows(voucher);advance=[]
    for row in rows:
        if text(row,'LEDGERNAME')not in rooms:continue
        amount=_amount(text(row,'AMOUNT'))
        if amount>0:raise ValueError('A room-clearing credit is not an advance application.')
        if amount<0:
            if _real_allocations(row):raise ValueError('Advance bill allocations need separate review.')
            advance.append(row)
    if not advance:raise ValueError('No direct advance debit is available to split.')
    applied=-sum((_amount(text(row,'AMOUNT'))for row in advance),Decimal(0))
    old_party=text(voucher,'PARTYLEDGERNAME')
    party_rows=[row for row in rows if text(row,'LEDGERNAME')==old_party and old_party not in rooms]
    other_parties=[row for row in rows if row not in advance and text(row,'ISPARTYLEDGER').casefold()=='yes'and _amount(text(row,'AMOUNT'))<0]
    if old_party in rooms:
        if other_parties:raise ValueError('Confirm the customer of this advance-only Sales.')
        if clearing not in known or clearing in rooms:raise ValueError('Confirm a separate existing Sales clearing/customer ledger.')
        party=clearing;old_debit=Decimal(0)
        # Replace the existing advance settlement row with the new clearing
        # debit, retaining its otherwise unchanged exported row metadata.
        selected=advance[0]
    else:
        if old_party not in known or len(party_rows)!=1 or any(row not in party_rows for row in other_parties):
            raise ValueError('Confirm one existing Sales customer debit.')
        selected=party_rows[0];old_debit=-_amount(text(selected,'AMOUNT'))
        if old_debit<=0:raise ValueError('The Sales customer must have a debit balance in this voucher.')
        party=old_party
    if any(text(row,'LEDGERNAME')==party for row in rows if row is not selected):
        raise ValueError('Repeated customer rows require separate review.')
    total=old_debit+applied
    if party in billwise:
        allocations=_real_allocations(selected)
        if old_party in rooms:
            if allocations:raise ValueError('The replacement customer has unexpected allocations.')
        elif len(allocations)!=1 or text(allocations[0],'NAME')!=reference or text(allocations[0],'BILLTYPE')!='New Ref'or _amount(text(allocations[0],'AMOUNT'))!=-old_debit:
            raise ValueError('The Sales bill allocation is ambiguous; keep its existing references for review.')
    elif _real_allocations(selected):raise ValueError('Unexpected bill allocations on a non-bill-wise customer.')
    sale=deepcopy(voucher);sale_rows=ledger_rows(sale)
    # These collections are export aliases. Sending both imports every leg
    # twice when a voucher was last opened in invoice view.
    unused_alias='LEDGERENTRIES.LIST'if sale.findall('ALLLEDGERENTRIES.LIST')else'ALLLEDGERENTRIES.LIST'
    for duplicate in sale.findall(unused_alias):sale.remove(duplicate)
    positions={id(row):index for index,row in enumerate(rows)}
    chosen=sale_rows[positions[id(selected)]]
    for original in advance:
        if original is selected:continue
        sale.remove(sale_rows[positions[id(original)]])
    _set(chosen,'LEDGERNAME',party);_set(chosen,'AMOUNT',format(-total,'.2f'))
    _set(chosen,'ISDEEMEDPOSITIVE','Yes');_set(chosen,'ISPARTYLEDGER','Yes')
    _set(sale,'PARTYLEDGERNAME',party)
    if old_party in rooms:
        # Changing a liability settlement into a debtor changes the inferred
        # GST transaction nature. Exported derived GST methods are not import
        # overrides: let the existing mapped ledgers classify these entries.
        # Signed revenue/tax amounts are retained and verified independently.
        for row in ledger_rows(sale):
            for node in list(row):
                if node.tag.startswith(('GST','STRDGST','STRDISGST'))or node.tag=='RATEDETAILS.LIST':row.remove(node)
    # Tally exports zero Cess as " Not Applicable", but importing that enum
    # produces a Cess-valuation exception. A value-based zero rate represents
    # the same zero Cess, using an accepted import valuation setting.
    for rate in sale.findall('.//RATEDETAILS.LIST'):
        if text(rate,'GSTRATEDUTYHEAD')=='Cess'and text(rate,'GSTRATEVALUATIONTYPE')in('Not Applicable','NotApplicable')and _amount(text(rate,'GSTRATE')or'0')==0 and _amount(text(rate,'GSTRATEPERUNIT')or'0')==0:
            _set(rate,'GSTRATEVALUATIONTYPE','Based on Value')
    if party in billwise:
        allocations=_real_allocations(chosen)
        if not allocations:
            allocation=ET.SubElement(chosen,'BILLALLOCATIONS.LIST')
            for tag,value in(('NAME',reference),('BILLTYPE','New Ref')):_set(allocation,tag,value)
        else:allocation=allocations[0]
        _set(allocation,'AMOUNT',format(-total,'.2f'))
    # Exported VCHKEY/SENDERID/REMOTEID attributes are synchronization keys.
    # Re-importing them can create a copy even alongside ACTION=Alter. Address
    # the existing local object only by its verified Master ID and date.
    sale.attrib.clear()
    sale.attrib.update(ACTION='Alter',TAGNAME='MASTER ID',TAGVALUE=master,DATE=date.strftime('%d-%b-%Y'),VCHTYPE='Sales',OBJVIEW=text(voucher,'PERSISTEDVIEW'))
    journal_reference='IDS-ADV-APPLY-'+reference
    identifier=str(uuid.uuid5(uuid.NAMESPACE_URL,company+'|'+day+'|'+journal_reference))
    journal=ET.Element('VOUCHER',REMOTEID=identifier,VCHTYPE='Journal',ACTION='Create',OBJVIEW='Accounting Voucher View')
    for tag,value in(('GUID',identifier),('DATE',day),('EFFECTIVEDATE',day),('VOUCHERTYPENAME','Journal'),('REFERENCE',journal_reference),('PERSISTEDVIEW','Accounting Voucher View'),('ISINVOICE','No'),('ISOPTIONAL','No'),('ISCANCELLED','No'),('PARTYLEDGERNAME',party),('NARRATION',(voucher.findtext('NARRATION')or'')+'\nAdvance applied against Sales '+reference+'. Original advance Receipt is unchanged.')):
        _set(journal,tag,value)
    advance_amounts={}
    for row in advance:
        ledger=text(row,'LEDGERNAME');advance_amounts[ledger]=advance_amounts.get(ledger,Decimal(0))-_amount(text(row,'AMOUNT'))
    for ledger,amount in list(sorted(advance_amounts.items()))+[(party,-applied)]:
        row=ET.SubElement(journal,'ALLLEDGERENTRIES.LIST')
        for tag,value in(('LEDGERNAME',ledger),('ISDEEMEDPOSITIVE','Yes'if amount>0 else'No'),('ISPARTYLEDGER','Yes'if ledger==party else'No'),('LEDGERFROMITEM','No'),('AMOUNT',format(-amount,'.2f'))):_set(row,tag,value)
        if ledger==party and party in billwise:
            allocation=ET.SubElement(row,'BILLALLOCATIONS.LIST')
            for tag,value in(('NAME',reference),('BILLTYPE','Agst Ref'),('AMOUNT',format(applied,'.2f'))):_set(allocation,tag,value)
    sales_accounting=accounting(sale);journal_accounting=accounting(journal)
    combined={}
    for account in(sales_accounting,journal_accounting):
        for ledger,value in account.items():combined[ledger]=combined.get(ledger,Decimal(0))+Decimal(value)
    combined={k:format(v,'.2f')for k,v in combined.items()if v}
    if combined!=before:raise ValueError('The paired accounting does not preserve the original Sales movement.')
    return {'company':company,'master_id':master,'guid':guid,'reference':reference,'date':date.date().isoformat(),
            'party':party,'original_party':old_party,'advance_applied':format(applied,'.2f'),'sales_total':format(total,'.2f'),
            'journal_reference':journal_reference,'before_accounting':before,'sales_accounting':sales_accounting,
            'journal_accounting':journal_accounting,'sales_node':sale,'journal_node':journal,
            'sales_xml':envelope_for(sale,company),'journal_xml':envelope_for(journal,company)}
