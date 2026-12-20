"""Prepare an explicit buyer decision for one unposted bill."""
from copy import deepcopy
from datetime import date
import re

from einvoice_details import normal, policy, record_errors
from xml_hotel_sales import registration_state


def missing_registered_name(reason):
    return bool(re.search(r'\be-invoice details:\s*registered buyer name is missing\b', normal(reason)))


def buyer_issue(reason):
    reason = normal(reason)
    if 'e-invoice details' not in reason:
        return ''
    if missing_registered_name(reason):
        return 'recipient'
    if any(part in reason for part in (
            'ota booking or payment account', 'separate extras bill', 'source buyer name differs',
            'registered buyer gstin is missing', 'registered buyer type')):
        return 'recipient'
    if any(part in reason for part in (
            'billing address', 'billing locality', 'billing pin', 'actual buyer billing details',
            'predates the confirmed address', 'buyer name must', 'buyer name is required')):
        return 'address'
    return ''


def valid_gstin(value):
    return bool(re.fullmatch(r'[0-9]{2}[A-Z0-9]{13}', value))


def same_company_name(first, second):
    """Use common legal suffix spellings only when suggesting an invoice name."""
    def words(name):
        parts = re.findall(r'[^\W_]+', normal(name))
        if parts and parts[-1] == 'ltd':
            parts[-1] = 'limited'
        if len(parts) > 1 and parts[-2:] == ['pvt', 'limited']:
            parts[-2] = 'private'
        return parts
    return bool(first and second) and words(first) == words(second)


def company_fields(buyer, gstin, proposal):
    name = proposal.get('name', '')
    if gstin == buyer.get('gstin', '').strip().upper():
        if not name or same_company_name(buyer.get('name'), name):
            name = buyer.get('name') or name
    return dict(name=name, place=proposal.get('place', ''), pincode=proposal.get('pincode', ''),
                address=list(proposal.get('address') or []))


def registered_name_suggestion(profile, original, day):
    """Return a verified name only for this registration, company and invoice date."""
    rules = policy(profile)
    if (not profile.get('company') or rules.get('company') != profile['company']
            or rules.get('enabled') is not True or not isinstance(rules.get('buyers'), dict)):
        raise ValueError('Check the company and its e-Invoice details before reviewing this name.')
    gstin = (original.get('gstin') or '').strip().upper()
    kind = re.sub('[^a-z]', '', normal(original.get('registration_type')))
    if (normal(original.get('name')) or not valid_gstin(gstin) or not normal(original.get('place_of_supply'))
            or kind not in ('registeredperson', 'registered', 'regular', 'b2b', 'composition', 'ecommerceoperator')):
        raise ValueError('Check the registered buyer, GSTIN and place of supply in Correct bill data.')
    if gstin in rules.get('ota_payer_gstins', []):
        raise ValueError('This GSTIN belongs to a booking agent. Check the actual buyer in Correct bill data.')
    record = rules['buyers'].get(gstin)
    if not record or record_errors(gstin, record):
        return ''
    if date.fromisoformat(record['effective_from']) > date.fromisoformat(day):
        return ''
    return record['name'].strip()


def buyer_decision(profile, original, reference, day, reason, choice, gstin='', fields=None,
                   evidence='', guest=''):
    """Return only changed source fields and an optional reusable address record."""
    rules = policy(profile)
    if not buyer_issue(reason) or rules.get('company') != profile.get('company') or not rules.get('enabled'):
        raise ValueError('Run the bill check again to open the current buyer warning.')
    if missing_registered_name(reason):
        suggestion = registered_name_suggestion(profile, original, day)
        if choice != 'company' or gstin.strip().upper() != original['gstin'].strip().upper():
            raise ValueError('This correction keeps the registered buyer GSTIN unchanged.')
        name = ((fields or {}).get('name') or '').strip()
        if not name.isprintable() or not 3 <= len(name) <= 100:
            raise ValueError('Enter the registered company name printed on this invoice.')
        if suggestion and name != suggestion:
            raise ValueError('The name differs from the confirmed company. Check the invoice in Correct bill data.')
        # This action fills only the missing name on this bill, even with a manual entry.
        return {'name': name}, None
    if choice == 'guest':
        if not guest.strip():
            raise ValueError('Enter the guest name printed on the invoice.')
        wanted = dict(name=guest.strip(), gstin='', registration_type='Unregistered Person')
        return {k: v for k, v in wanted.items() if (original.get(k) or '') != v}, None
    if choice != 'company':
        raise ValueError('Choose who is named on the issued invoice.')
    gstin = gstin.strip().upper()
    if not valid_gstin(gstin):
        raise ValueError('Enter the company’s full 15-character GSTIN from the invoice.')
    if gstin in rules.get('ota_payer_gstins', []):
        raise ValueError('This GSTIN belongs to the booking agent. Choose the guest or enter the invoiced company’s GSTIN.')
    if 'separate extras bill' in normal(reason) and gstin == original.get('gstin', '').strip().upper():
        raise ValueError('This agency account covers rooms. Check who is named on the extras invoice.')
    previous = rules.get('buyers', {}).get(gstin, {})
    fields = fields or {}
    start = date.fromisoformat(day).isoformat()
    saved = bool(previous) and not record_errors(gstin, previous)
    if saved:
        if any(fields.get(k) != previous.get(k) for k in ('address', 'place', 'pincode')):
            raise ValueError('This GSTIN already has a confirmed address. Review a different billing address in e-Invoice details.')
        if not same_company_name(fields.get('name'), previous.get('name')):
            raise ValueError('Check the GSTIN. The saved billing name belongs to a different company.')
        start = min(start, previous['effective_from'])
    record = deepcopy(previous)
    record.update(fields, state=registration_state(gstin), country='India', effective_from=start, confirmed=True)
    if not saved or start != previous.get('effective_from') or fields.get('name') != previous.get('name'):
        record['source'] = 'Confirmed against issued bill ' + reference + ' dated ' + day
        if evidence:
            record['source'] += '. ' + evidence
        if saved and previous['name'] != fields['name']:
            record['source_names'] = list(dict.fromkeys([*previous.get('source_names', []), previous['name']]))
    errors = record_errors(gstin, record)
    if errors:
        raise ValueError(errors[0])
    name = record['name']
    aliases = [record.get('room_agent_ledger'), *record.get('source_names', [])]
    if gstin == original.get('gstin', '').strip().upper() and any(
            alias and normal(alias) == normal(original.get('name')) for alias in aliases):
        name = original['name']
    wanted = dict(name=name, gstin=gstin)
    if normal(original.get('registration_type')).replace(' ', '') not in ('registeredperson', 'registered', 'regular', 'b2b', 'composition', 'e-commerceoperator'):
        wanted['registration_type'] = 'Registered Person'
    return {k: v for k, v in wanted.items() if (original.get(k) or '') != v}, record if record != previous else None
