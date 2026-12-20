"""Read saved Tally buyer details. Portal validation stays in TallyPrime."""
from datetime import date
import re

from customer_ledgers import effective_party_gst, party_gst_settings
from einvoice_details import normal, state_name
from tally_client import TallyError, _envelope, _text
from xml_hotel_sales import registration_state


def _day(raw):
    if re.fullmatch(r'[0-9]{8}', raw):
        return date(int(raw[:4]), int(raw[4:6]), int(raw[6:]))
    return date.fromisoformat(raw)


def candidates(ledgers, gstin, effective_date):
    """Keep only dedicated ledgers with effective, matching GST and mailing records."""
    requested = date.fromisoformat(effective_date)
    state = registration_state(gstin)
    found = {}
    for ledger in ledgers:
        registrations = ledger.findall('LEDGSTREGDETAILS.LIST')
        known_gstins = {_text(ledger, 'PARTYGSTIN'), *(_text(r, 'GSTIN') for r in registrations)}
        if gstin not in {value.upper() for value in known_gstins}:
            continue
        name = _text(ledger, 'NAME') or ledger.get('NAME', '').strip()
        if not name:
            continue
        by_date = []
        try:
            settings = party_gst_settings(ledger)
            current = effective_party_gst({'party_gst_settings': {name:settings}}, name, effective_date)
            if (not current or current['common_party'] or current['gstin'].upper() != gstin
                    or current['registration'] not in ('Regular', 'Composition', 'e-Commerce Operator')):
                continue
            for row in ledger.findall('LEDMAILINGDETAILS.LIST'):
                start = _text(row, 'APPLICABLEFROM')
                by_date.append((_day(start) if start else date.min, row))
        except (ValueError, TypeError, KeyError):
            continue
        active = [(start,row) for start,row in by_date if start <= requested]
        if not active:
            continue
        latest = max(start for start,_ in active)
        mailing = [row for start,row in active if start == latest]
        if len(mailing) != 1:
            continue
        row = mailing[0]
        if state_name(_text(row, 'STATE')) != state_name(state) or normal(_text(row, 'COUNTRY')) != 'india':
            continue
        address = [node.text.strip() for node in row.findall('ADDRESS.LIST/ADDRESS') if (node.text or '').strip()]
        buyer = dict(name=_text(row,'MAILINGNAME') or name, place=_text(row,'CITY'),
                     pincode=_text(row,'PINCODE'), state=state, country='India', address=address,
                     effective_from=effective_date, source='Tally buyer ledger: '+name, confirmed=False)
        if address or buyer['pincode'] or buyer['place']:
            identity = (normal(buyer['name']), normal(buyer['place']), buyer['pincode'], tuple(map(normal,address)))
            found.setdefault(identity,buyer)
    return list(found.values())


def read_buyer_details(client, profile, gstin, effective_date):
    gstin = gstin.strip().upper()
    if not re.fullmatch(r'[0-9]{2}[A-Z0-9]{13}', gstin):
        raise ValueError('Enter the actual 15-character buyer GSTIN.')
    date.fromisoformat(effective_date)
    company = profile['company']
    if company not in client.companies():
        raise TallyError('Open the selected company in Tally before reading buyer details.')
    guid = profile.get('posting_history_scope', {}).get('company_guid')
    if guid and getattr(client, '_company_guids', {}).get(company) != {guid}:
        raise TallyError('The open Tally company differs from the BillBridge company profile.')
    fields = 'Name,GUID,PartyGSTIN,IsCommonParty,GSTRegistrationType,LEDGSTREGDETAILS.*,LEDMAILINGDETAILS.*'
    root = client.request(_envelope('BillBridgeGSTBuyerDetails','Ledger',fields,company))
    return candidates(client.read_collection(root).findall('LEDGER'), gstin, effective_date)
