"""Explicit, company-scoped billing details. No file lookup or tax calculation."""
from copy import deepcopy
from datetime import date
import re

KEY = 'einvoice_details'


def normal(value):
    return ' '.join(str(value or '').split()).casefold()


def state_name(value):
    return re.sub(r'[^a-z]', '', normal(re.sub(r'\s*-\s*[0-9]{2}$', '', str(value or ''))).replace('&', 'and'))


def policy(profile):
    value = profile.get(KEY)
    return value if isinstance(value, dict) else {}


def enabled(profile):
    return policy(profile).get('enabled') is True


def record_errors(gstin, record):
    errors = []
    if not re.fullmatch(r'[0-9]{2}[A-Z0-9]{13}', str(gstin)):
        errors.append('Enter the actual buyer GSTIN (15 letters and digits).')
    if not isinstance(record, dict):
        return errors + ['Add the buyer billing details.']
    for key, label in (('name', 'Buyer name'), ('place', 'Billing locality / city'),
                       ('state', 'Buyer registration State'), ('country', 'Country'), ('source', 'Address evidence / document')):
        value = record.get(key)
        if not isinstance(value, str) or not value.strip():
            errors.append(label + ' is required.')
        elif re.search(r'[\x00-\x1f\ud800-\udfff\ufffe\uffff]', value):
            errors.append(label + ' contains an unsupported character.')
    place = record.get('place', '')
    name = record.get('name', '')
    if isinstance(name, str) and not 3 <= len(name.strip()) <= 100:
        errors.append('Buyer name must contain 3 to 100 characters for e-invoice details.')
    if isinstance(place, str) and not 3 <= len(place.strip()) <= 100:
        errors.append('Billing locality / city must contain 3 to 100 characters; enter the actual locality, not the tax Place of Supply.')
    address = record.get('address')
    if not isinstance(address, list) or not 1 <= len(address) <= 6 or any(
            not isinstance(line, str) or not line.strip() or len(line.strip()) > 100 or
            re.search(r'[\x00-\x1f\ud800-\udfff\ufffe\uffff]', line) for line in address):
        errors.append('Enter 1 to 6 actual billing address lines, each up to 100 characters.')
    if not re.fullmatch(r'[1-9][0-9]{5}', str(record.get('pincode', ''))):
        errors.append('Enter the actual six-digit billing PIN. A PIN is never guessed from a State or GSTIN.')
    if normal(record.get('country')) != 'india':
        errors.append('This registered domestic-buyer setup supports India only; review other cases separately.')
    if re.fullmatch(r'[0-9]{2}[A-Z0-9]{13}', str(gstin)):
        from xml_hotel_sales import registration_state
        try:
            if state_name(registration_state(gstin)) != state_name(record.get('state')):
                errors.append('Buyer registration State does not match the buyer GSTIN. Keep it separate from the hotel State.')
        except ValueError as error:
            errors.append(str(error))
    try:
        date.fromisoformat(record.get('effective_from', ''))
    except (ValueError, TypeError):
        errors.append('Enter Applies from as YYYY-MM-DD. Confirm the date before reusing an address.')
    if record.get('confirmed') is not True:
        errors.append('Confirm the actual buyer billing details against the original document.')
    return errors


def policy_errors(value, company):
    if not isinstance(value, dict) or value.get('version') != 1 or value.get('company') != company:
        return ['e-Invoice details belong to another company or format. Reopen e-Invoice details.']
    if not isinstance(value.get('enabled'), bool):
        return ['Choose whether to check new registered invoices.']
    if not isinstance(value.get('buyers'), dict):
        return ['Review the saved e-Invoice buyer list.']
    hotel = value.get('hotel', {})
    if not isinstance(hotel, dict):
        return ['Review the hotel service rule.']
    if hotel.get('enabled'):
        if hotel.get('enabled') is not True or hotel.get('confirmed') is not True or not str(hotel.get('state', '')).strip() or not str(hotel.get('source', '')).strip():
            return ['Confirm the actual hotel service State and its evidence in e-Invoice details.']
    return []


DISPATCH_FIELDS = {
    'name': 'DISPATCHFROMNAME', 'state': 'DISPATCHFROMSTATENAME',
    'place': 'DISPATCHFROMPLACE', 'pincode': 'DISPATCHFROMPINCODE',
}


def dispatch_errors(record):
    if not isinstance(record, dict):
        return ['Hotel dispatch details are missing. Open e-Invoice details and confirm the supplying property.']
    errors = []
    for key in ('name', 'state', 'place'):
        value = record.get(key)
        if not isinstance(value, str) or not 3 <= len(value.strip()) <= 100 or not value.isprintable():
            errors.append('Check hotel dispatch ' + key + '.')
    if not re.fullmatch(r'[1-9][0-9]{5}', str(record.get('pincode', ''))):
        errors.append('Check the six-digit hotel dispatch PIN.')
    address = record.get('address')
    if not isinstance(address, list) or not 1 <= len(address) <= 6 or any(
            not isinstance(line, str) or not line.strip() or len(line.strip()) > 100 or
            not line.isprintable() for line in address):
        errors.append('Check the hotel dispatch address lines.')
    return errors


def saved_dispatch(sale):
    return {key: sale.get('dispatch_' + key) for key in (*DISPATCH_FIELDS, 'address')}


def buyer_for(draft, profile):
    gstin = str(draft.get('party_gstin') or '').strip().upper()
    value = policy(profile)
    if draft.get('kind') != 'Sales' or not gstin or not enabled(profile):
        return None
    buyers = value.get('buyers', {})
    return buyers.get(gstin) if isinstance(buyers, dict) else None


def agency_room_errors(sale, record):
    ledger = record.get('room_agent_ledger') if isinstance(record, dict) else None
    if not ledger:
        return []
    room = any(normal(entry.get('ledger')).startswith('room sales') for entry in sale.get('entries', []))
    if normal(sale.get('party')) != normal(ledger) or not room:
        return ['This agency pays for rooms. Verify the guest or company on the separate extras bill before using an agency GSTIN.']
    return []


def validate_sale(draft, profile):
    """Hold only opted-in new registered Sales; never change a draft or its tax."""
    if draft.get('kind') != 'Sales' or KEY not in profile:
        return []
    errors = policy_errors(profile.get(KEY), profile.get('company'))
    gstin = str(draft.get('party_gstin') or '').strip().upper()
    if errors:
        return ['e-Invoice details: ' + error for error in errors]
    if not enabled(profile):
        return []
    hotel = policy(profile).get('hotel', {})
    if hotel.get('enabled') and state_name(draft.get('place_of_supply')) != state_name(hotel['state']):
        errors.append('Hotel service Place of Supply differs from the confirmed property State. Check the source bill; the buyer State does not replace the hotel State.')
    if not gstin:
        if draft.get('gst_registration_type') in ('Regular','Composition','e-Commerce Operator'):
            errors.append('The registered buyer GSTIN is missing. Confirm the actual invoice buyer; do not use an OTA paying-account GSTIN.')
        return ['e-Invoice details: ' + error for error in errors]
    if gstin in policy(profile).get('ota_payer_gstins', []):
        errors.append('This GSTIN is an OTA booking or payment account for this property. Check the invoiced guest in the source buyer review.')
        return ['e-Invoice details: ' + error for error in errors]
    if draft.get('gst_registration_type') not in ('Regular','Composition','e-Commerce Operator'):
        errors.append('Confirm the registered buyer type in the source bill; a GSTIN cannot be treated as an unregistered guest.')
    dispatch = policy(profile).get('dispatch')
    errors.extend(dispatch_errors(dispatch))
    if isinstance(dispatch, dict):
        if dispatch.get('confirmed') is not True or not str(dispatch.get('source') or '').strip():
            errors.append('Confirm the hotel dispatch address and its source in e-Invoice details.')
    record = buyer_for(draft, profile)
    if record is None:
        errors.append('Add and confirm billing address, locality and PIN for buyer GSTIN ' + gstin + ' in e-Invoice details. The OTA / paying ledger is not the buyer.')
    else:
        errors.extend(record_errors(gstin, record))
        errors.extend(agency_room_errors(draft, record))
        for field, key, label in (('buyer_name', 'name', 'buyer name'), ('buyer_state', 'state', 'buyer registration State'), ('buyer_country', 'country', 'buyer country')):
            accepted_names = [record.get('room_agent_ledger'), *record.get('source_names', [])]
            if key == 'name' and draft.get(field) and any(normal(draft[field]) == normal(alias) for alias in accepted_names):
                continue
            if draft.get(field) and normal(draft[field]) != normal(record.get(key)):
                errors.append('The source ' + label + ' differs from the confirmed billing details. Review this buyer; do not substitute the paying account.')
        try:
            if date.fromisoformat(draft.get('date', '')) < date.fromisoformat(record.get('effective_from', '')):
                errors.append('This bill predates the confirmed address. Review its actual address and Applies from date.')
        except (ValueError, TypeError):
            errors.append('Check the bill date and confirmed address date.')
    return ['e-Invoice details: ' + error for error in errors]


def add_billing_xml(voucher, draft, profile):
    """Use only a validated reviewed profile; both default address lists agree.

    Dispatch uses the confirmed property. Consignee and tax data are never inferred.
    A different service Place of Supply remains the draft's explicit value.
    """
    from xml.etree import ElementTree as ET
    record = buyer_for(draft, profile)
    if record is None:
        return
    errors = validate_sale(draft, profile)
    if errors:
        raise ValueError('\n'.join(errors))
    for tag, key in (('PARTYNAME', 'name'), ('PARTYMAILINGNAME', 'name'), ('BASICBUYERNAME', 'name'),
                     ('STATENAME', 'state'), ('COUNTRYOFRESIDENCE', 'country'), ('PARTYPINCODE', 'pincode'), ('BILLTOPLACE', 'place')):
        node = voucher.find(tag)
        if node is None:
            node = ET.SubElement(voucher, tag)
        node.text = record[key].strip()
    dispatch = policy(profile)['dispatch']
    ET.SubElement(voucher, 'ISDISPATCHSAMEASCONSIGNOR').text = 'No'
    for key, tag in DISPATCH_FIELDS.items():
        ET.SubElement(voucher, tag).text = dispatch[key].strip()
    group = ET.SubElement(voucher, 'DISPATCHFROMADDRESS.LIST', TYPE='String')
    for line in dispatch['address']:
        ET.SubElement(group, 'DISPATCHFROMADDRESS').text = line.strip()
    for tag in ('ADDRESS', 'BASICBUYERADDRESS'):
        group = ET.SubElement(voucher, tag + '.LIST', TYPE='String')
        for line in record['address']:
            ET.SubElement(group, tag).text = line.strip()


def review_lines(draft, profile):
    if draft.get('kind') != 'Sales':
        return []
    lines = ['Paying account: ' + str(draft.get('party', '')), 'Tax Place of Supply: ' + str(draft.get('place_of_supply', ''))]
    if not draft.get('party_gstin'):
        return lines + ['Unregistered guest / B2C: no e-invoice buyer address is added.']
    lines.append('Actual buyer GSTIN: ' + str(draft.get('party_gstin')))
    record = buyer_for(draft, profile)
    if record:
        lines += ['Bill To: ' + str(record.get('name', '')), ', '.join(record.get('address', [])),
                  'Billing locality / PIN / State: ' + ' / '.join(str(record.get(k, '')) for k in ('place', 'pincode', 'state')),
                  'Address confirmed from: ' + str(record.get('source', ''))]
    else:
        lines.append('Billing details not configured. Open e-Invoice details to review and enable checks for future invoices.')
    lines.extend(validate_sale(draft, profile))
    return lines


def readback_errors(draft, profile, saved):
    record = buyer_for(draft, profile)
    if record is None:
        return []
    errors = []
    for field, key in (('buyer_name', 'name'), ('buyer_state', 'state'), ('buyer_country', 'country'),
                       ('buyer_pincode', 'pincode'), ('bill_to_place', 'place')):
        if normal(saved.get(field)) != normal(record.get(key)):
            errors.append('Saved billing ' + key.replace('_', ' ') + ' differs from the confirmed e-Invoice details.')
    dispatch = policy(profile).get('dispatch') or {}
    for key, value in saved_dispatch(saved).items():
        expected_value = dispatch.get(key)
        if key == 'address':
            differs = [normal(line) for line in (value or [])] != [normal(line) for line in (expected_value or [])]
        else:
            differs = normal(value) != normal(expected_value)
        if differs:
            errors.append('Tally did not retain the confirmed hotel dispatch ' + key + '. Review the saved voucher.')
    expected = [normal(line) for line in record['address']]
    for field in ('billing_address', 'buyer_address'):
        if [normal(line) for line in saved.get(field, [])] != expected:
            errors.append('Tally did not retain the confirmed billing address in ' + field.replace('_', ' ') + '. Review the saved voucher; do not post it again.')
    return errors
