"""Prepare reviewed original room-advance Receipts from strict IDS evidence.

IDS's daily room-advance controls are labelled Sales in its native XML. They
become accounting Receipts here only when their complete signed accounting is
known payment debits and one room-advance credit. No revenue, tax, application
of old advances or Tally connection is created by this module.

SPDX-License-Identifier: MIT
"""
from collections import Counter, defaultdict
from copy import deepcopy
from decimal import Decimal
import hashlib
import json
from pathlib import Path
import re

from bulk_core import BatchItem
from collection_summary import RECEIVED, _ledger_categories
from core import _BAD_CHAR, _decimal, _iso_date, _money
from ids_native_xml import read_ids_xml


PURPOSE = 'Room advance'
_REFERENCE = re.compile(r'S-ROOM ADVANCE\(FOM\)([0-9]{6})')
_ZERO = Decimal('0')


def advance_receipt_reference(reference):
    """Keep a stable original IDS identity, separate from bill collections."""
    return 'IDS-RCPT-' + reference


def _require(condition, message):
    if not condition:
        raise ValueError(message)


def _signed(entries):
    totals = defaultdict(lambda: _ZERO)
    for name, value in entries.items():
        _require(isinstance(name, str) and bool(name.strip()) and not _BAD_CHAR.search(name),
                 'Advance ledger names must be valid text.')
        totals[name] += _decimal(value)
    return {name: value for name, value in totals.items() if value}


def _source_accounting(row, aliases, categories, rooms, profile):
    """Validate the whole original voucher, retaining no unexplained line."""
    reference, day = row.get('reference', ''), row.get('date', '')
    matched = _REFERENCE.fullmatch(reference)
    _require(matched is not None, 'Only an original IDS room-advance reference can prepare a Receipt.')
    _require(_iso_date(day).strftime('%d%m%y') == matched.group(1),
             'Advance reference date differs from its voucher date.')
    issues = [issue for issue in row.get('issues', []) if issue != 'The XML narration is blank.']
    _require(not issues and not row.get('cancelled') and not row.get('optional'),
             'Advance XML needs review: ' + '; '.join(issues or ['Cancelled or optional voucher.']))
    original = _signed(row.get('ledger_amounts', {}))
    _require(bool(original) and sum(original.values(), _ZERO) == 0,
             'The complete advance source accounting must balance exactly.')
    mapped = defaultdict(lambda: _ZERO)
    known = set(profile.get('ledgers', []))
    for source, amount in original.items():
        ledger = aliases.get(source, source)
        _require(ledger in known, 'Map the IDS advance ledger to an existing Tally account: ' + source)
        mapped[ledger] += amount
    mapped = {name: amount for name, amount in mapped.items() if amount}
    payments, credits = {}, {}
    for ledger, amount in mapped.items():
        if amount < 0 and categories.get(ledger) in RECEIVED:
            _require(ledger not in rooms, 'A room-advance ledger cannot also be a payment account.')
            if 'parties' in profile:
                _require(ledger in profile['parties'],
                         'A room advance must debit existing bank, cash or settlement accounts.')
            payments[ledger] = amount
        elif amount > 0 and ledger in rooms:
            credits[ledger] = amount
        else:
            raise ValueError('Advance must contain only known Cash/UPI/Card debits and one room-advance credit; revenue, GST, refunds and unknown ledgers need review.')
    _require(bool(payments) and len(credits) == 1,
             'A room-advance Receipt needs payment debits and exactly one advance credit.')
    party = next(iter(credits))
    _require(party not in profile.get('billwise_ledgers', []),
             'Bill-wise room advances need their original guest allocations reviewed in Tally.')
    return mapped, payments, party


def _source_narration(row):
    narration = row.get('narration', '')
    return narration if narration.strip() else 'IDS room advance received on ' + row['date'] + '; source ' + row['reference'] + '.'


def _period(period, sales_snapshot, receipt_snapshot, company):
    period = period or {'from': sales_snapshot.get('date_from'), 'to': sales_snapshot.get('date_to')}
    start, end = period.get('from', ''), period.get('to', '')
    _require(_iso_date(start) <= _iso_date(end), 'The advance period start must not follow its end.')
    for snapshot in (sales_snapshot, receipt_snapshot):
        _require(isinstance(snapshot, dict) and snapshot.get('company') == company,
                 'Use fresh Sales and Receipt checks from the selected Tally company.')
        _require(_iso_date(snapshot.get('date_from', '')) <= _iso_date(start)
                 and _iso_date(snapshot.get('date_to', '')) >= _iso_date(end),
                 'The Sales and Receipt checks must cover the entire selected advance period.')
        _require(isinstance(snapshot.get('vouchers'), list), 'The Tally advance check has no voucher list.')
    return start, end


def check_advance_duplicate(draft, sales_snapshot, receipt_snapshot):
    """Return (status, message) for active original or prefixed references.

    Both Sales and Receipt snapshots are searched. A matching source amount in
    a Sales voucher is already recorded and must never create another Receipt.
    Repeated references, another date or different accounting are held.
    """
    source = draft.get('advance_source', {})
    reference = source.get('reference', '')
    names = {reference.strip().casefold(), advance_receipt_reference(reference).strip().casefold()}
    names.discard('')
    candidates = []
    for snapshot in (sales_snapshot, receipt_snapshot):
        for voucher in snapshot.get('vouchers', []):
            if voucher.get('cancelled') or voucher.get('optional'):
                continue
            actual_refs = {str(voucher.get(key, '')).strip().casefold() for key in ('reference', 'voucher_number')}
            if names & actual_refs:
                candidates.append(voucher)
    if not candidates:
        return 'Ready', 'New room advance Receipt prepared. Check the payment accounts and review before saving.'
    if len(candidates) != 1:
        return 'Needs correction', 'More than one active Sales/Receipt uses this original advance reference. Check Tally; no additional Receipt can be saved.'
    actual = candidates[0]
    try:
        entries = defaultdict(lambda: _ZERO)
        for row in actual['entries']:
            entries[row['ledger']] += _decimal(row['amount'])
        entries = {name: amount for name, amount in entries.items() if amount}
        expected = _signed(source['mapped_ledger_amounts'])
        if actual.get('date') == draft.get('date') and entries == expected:
            return 'Duplicate', 'This original room advance already exists in Tally with the exact date and accounting. It will not be saved again.'
    except (KeyError, TypeError, ValueError, ArithmeticError):
        pass
    return 'Needs correction', 'An active Sales/Receipt has this advance reference with a different date or accounting. Check Tally; no additional Receipt can be saved.'


def prepare_advance_receipts(native_xml_path, profile, mappings, sales_snapshot, receipt_snapshot, period=None):
    """Return unapproved BatchItems; no network request or voucher save occurs.

    Only references matching S-ROOM ADVANCE(FOM)ddmmyy are considered. Strictly
    rejected references remain visible as held rows. Source-only miscellaneous
    payments such as Suspense controls never become advance Receipts.
    """
    _require(bool(str(profile.get('company', '')).strip()), 'Confirm the Tally company before preparing advances.')
    start, end = _period(period, sales_snapshot, receipt_snapshot, profile['company'])
    native_xml_path = str(Path(native_xml_path).resolve())
    report = read_ids_xml(native_xml_path)
    counts = Counter((row['reference'], row['date']) for row in report['vouchers'])
    aliases = mappings.get('native_ledger_aliases', {})
    categories = _ledger_categories(mappings)
    rooms = set(mappings.get('room_advance_ledgers', []))
    items = []
    for row in report['vouchers']:
        reference, day = row['reference'], row['date']
        if not _REFERENCE.fullmatch(reference) or (day and not start <= day <= end):
            continue
        draft = {'kind': 'Receipt', 'receipt_purpose': PURPOSE, 'date': day, 'reference_date': day,
                 'reference': advance_receipt_reference(reference), 'party': '', 'total': '',
                 'persisted_view': 'Accounting Voucher View', 'narration': _source_narration(row), 'entries': []}
        item = BatchItem(native_xml_path, 'Receipt', draft, status='Needs correction',
                         parsed={'source': {'native_xml': {'path': native_xml_path, 'sha256': report['sha256'], 'reference': reference, 'date': day}},
                                 'entries_complete': False, 'requires_tally_manual': True, 'excel_import': True})
        try:
            _require(not any(report['repairs'].values()), 'The IDS XML required character repairs. Export a clean original before posting advances.')
            _require(counts[(reference, day)] == 1, 'Repeated advance reference/date in the XML; no copy can be saved.')
            mapped, payments, party = _source_accounting(row, aliases, categories, rooms, profile)
            total = sum((-amount for amount in payments.values()), _ZERO)
            draft.update(party=party, total=_money(total), receipt_payment_ledgers=sorted(payments, key=str.casefold))
            draft['entries'] = [dict(ledger=ledger, debit=_money(-amount), credit='', is_party=False)
                                for ledger, amount in sorted(payments.items())]
            draft['entries'].append(dict(ledger=party, debit='', credit=_money(total), is_party=True))
            draft['advance_source'] = {
                'schema': 1, 'company': profile['company'], 'xml_path': native_xml_path,
                'xml_sha256': report['sha256'], 'reference': reference, 'date': day,
                'ledger_amounts': {ledger: _money(value) for ledger, value in _signed(row['ledger_amounts']).items()},
                'mapped_ledger_amounts': {ledger: _money(value) for ledger, value in mapped.items()},
                'ledger_aliases': {ledger: aliases.get(ledger, ledger) for ledger in row['ledger_amounts']},
                'payment_categories': {ledger: categories[ledger] for ledger in payments},
                'advance_ledger': party, 'source_narration': row['narration'],
                'period': {'from': start, 'to': end},
            }
            errors = validate_advance_receipt(draft, profile)
            _require(not errors, ' '.join(errors))
            item.status, item.message = check_advance_duplicate(draft, sales_snapshot, receipt_snapshot)
            item.parsed.update(entries_complete=True, requires_tally_manual=item.status == 'Needs correction')
        except (ValueError, KeyError, TypeError, ArithmeticError) as error:
            item.message = 'Room advance held: ' + str(error)
        item.text = json.dumps({'source': item.parsed['source'], 'draft': draft}, ensure_ascii=False, indent=2)
        items.append(item)
    return items


def validate_advance_receipt(draft, profile):
    """Re-read the hashed original and reject changed identity or accounting.

    Invoked during review, XML generation and again at save. The source file
    must remain available; changing the XML requires a fresh comparison/review.
    """
    errors = []
    try:
        _require(isinstance(draft, dict) and draft.get('kind') == 'Receipt' and draft.get('receipt_purpose') == PURPOSE,
                 'Use the original room-advance Receipt preparation.')
        source = draft.get('advance_source')
        _require(isinstance(source, dict) and source.get('schema') == 1,
                 'The Receipt needs complete immutable room-advance source evidence.')
        _require(source.get('company') == profile.get('company') and bool(str(profile.get('company', '')).strip()),
                 'The room-advance source belongs to a different Tally company.')
        for key in ('date', 'reference_date'):
            _require(draft.get(key) == source.get('date'), 'Keep the original room-advance voucher date.')
        _require(draft.get('reference') == advance_receipt_reference(source.get('reference', '')),
                 'Keep the stable original IDS room-advance Receipt reference.')
        _require(draft.get('persisted_view') == 'Accounting Voucher View', 'A room-advance Receipt must use Accounting Voucher View.')
        for key in ('voucher_number', 'party_gstin', 'place_of_supply', 'gst_registration_type', 'linked_sales_reference',
                    'linked_sales_date', 'linked_sales_draft', 'buyer_name', 'buyer_state', 'buyer_country'):
            _require(not draft.get(key), 'A new room-advance Receipt cannot contain ' + key.replace('_', ' ') + '.')
        source_path = source.get('xml_path')
        _require(isinstance(source_path, str) and bool(source_path), 'The original IDS XML path is required.')
        _require(isinstance(source.get('xml_sha256'), str) and re.fullmatch(r'[0-9a-f]{64}', source['xml_sha256']),
                 'The original IDS XML checksum is invalid.')
        _require(hashlib.sha256(Path(source_path).read_bytes()).hexdigest() == source['xml_sha256'],
                 'The IDS XML changed after preparation. Attach it and check the month again.')
        report = read_ids_xml(source_path)
        _require(report['sha256'] == source['xml_sha256'] and not any(report['repairs'].values()),
                 'The original IDS XML no longer matches its clean source proof.')
        matches = [row for row in report['vouchers'] if row['reference'] == source.get('reference') and row['date'] == source.get('date')]
        _require(len(matches) == 1, 'The original XML advance reference/date must be unique.')
        row = matches[0]
        source_period = source.get('period', {})
        _require(_iso_date(source_period.get('from', '')) <= _iso_date(row['date']) <= _iso_date(source_period.get('to', '')),
                 'The original advance is outside the reviewed monthly period.')
        _require(isinstance(source.get('payment_categories'), dict) and bool(source['payment_categories'])
                 and all(value in RECEIVED for value in source['payment_categories'].values()),
                 'Confirm the original Cash, UPI and Card payment classifications.')
        aliases = source.get('ledger_aliases')
        _require(isinstance(aliases, dict) and set(aliases) == set(row['ledger_amounts']),
                 'Keep the complete original XML ledger mapping.')
        mapped, payments, party = _source_accounting(row, aliases, source['payment_categories'], {source.get('advance_ledger')}, profile)
        _require(_signed(source.get('ledger_amounts', {})) == _signed(row['ledger_amounts'])
                 and _signed(source.get('mapped_ledger_amounts', {})) == mapped,
                 'The source proof amounts differ from the complete original XML accounting.')
        _require(draft.get('party') == party, 'The Receipt must credit its source-confirmed room-advance ledger.')
        _require(source.get('source_narration') == row['narration'] and draft.get('narration') == _source_narration(row),
                 'Keep the exact original narration, or the derived original reference/date when it is blank.')
        _require(isinstance(draft.get('narration'), str) and not _BAD_CHAR.search(draft['narration']),
                 'Receipt narration contains invalid text.')
        _require(isinstance(draft.get('receipt_payment_ledgers'), list)
                 and len(draft['receipt_payment_ledgers']) == len(payments)
                 and set(draft['receipt_payment_ledgers']) == set(payments),
                 'Keep the original source-confirmed payment accounts.')
        entries = draft.get('entries')
        _require(isinstance(entries, list) and len(entries) == len(mapped),
                 'The Receipt must contain each source-confirmed ledger exactly once.')
        actual = {}
        for entry in entries:
            _require(isinstance(entry, dict), 'Invalid room-advance accounting line.')
            ledger = entry.get('ledger')
            _require(ledger in mapped and ledger not in actual, 'No extra or repeated room-advance ledger is permitted.')
            debit, credit = _decimal(entry.get('debit', '')), _decimal(entry.get('credit', ''))
            _require(debit >= 0 and credit >= 0 and (debit > 0) != (credit > 0),
                     'Each room-advance line needs one positive debit or credit.')
            _require(entry.get('is_party') is (ledger == party), 'Only the room-advance credit is a party line.')
            actual[ledger] = credit - debit
        _require(actual == mapped, 'The Receipt accounting must equal the original advance exactly; do not add tax, sales, fees or rounding.')
        _require(_decimal(draft.get('total')) == mapped[party] > 0,
                 'The room-advance Receipt total must equal its original payment debits and advance credit.')
    except (ValueError, KeyError, TypeError, AttributeError, ArithmeticError, OSError) as error:
        errors.append(str(error) or 'The original room-advance source cannot be verified.')
    return errors
