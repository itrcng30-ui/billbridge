"""Read IDS's Tally XML as supporting evidence, never as an import instruction.

Only an unambiguous full invoice number and date can supply a narration. All
amounts remain reference controls; GSTR and reviewed payment sources continue
to supply BillBridge's financial entries. No Tally connection occurs here.

SPDX-License-Identifier: MIT
"""
from __future__ import annotations

from collections import Counter, defaultdict
from copy import deepcopy
from datetime import datetime
from decimal import Decimal
from functools import lru_cache
import hashlib
from pathlib import Path
import xml.etree.ElementTree as ET

from core import _children, _decimal, _money, _sanitized_xml, _tag, _text


_ZERO = Decimal('0')
_MAX_BYTES = 32 * 1024 * 1024


def _voucher(element, ordinal):
    issues = []
    for name in ('DATE', 'VOUCHERNUMBER', 'REFERENCE', 'NEWREF'):
        if len(_children(element, name)) > 1:
            issues.append('The XML invoice identity has repeated ' + name + ' fields.')
    reference = _text(element, 'VOUCHERNUMBER') or _text(element, 'REFERENCE') or _text(element, 'NEWREF')
    day = ''
    raw_date = _text(element, 'DATE')
    try:
        if len(raw_date) != 8 or not raw_date.isascii() or not raw_date.isdigit():
            raise ValueError
        day = datetime.strptime(raw_date, '%Y%m%d').date().isoformat()
    except ValueError:
        issues.append('The XML voucher has an invalid date.')
    if not reference:
        issues.append('The XML voucher has no full invoice number.')
    # Different nonblank reference fields are not interchangeable invoice IDs.
    for name in ('REFERENCE', 'NEWREF'):
        if _text(element, name) and _text(element, name) != reference:
            issues.append('The XML invoice number and reference fields disagree.')
    narration_nodes = _children(element, 'NARRATION')
    narration = ''
    if len(narration_nodes) == 1 and not len(narration_nodes[0]):
        narration = narration_nodes[0].text or ''  # Preserve spaces and line breaks.
    elif narration_nodes:
        issues.append('The XML narration is repeated or contains unsupported child markup.')
    if not narration.strip():
        issues.append('The XML narration is blank.')
    entries = _children(element, 'ALLLEDGERENTRIES.LIST')
    aliases = _children(element, 'LEDGERENTRIES.LIST')
    if entries and aliases:
        issues.append('The XML repeats ledger entries using two list formats.')
    elif not entries:
        entries = aliases
    totals = defaultdict(lambda: _ZERO)
    ledger_lines=[]
    for entry in entries:
        ledger, raw_amount = _text(entry, 'LEDGERNAME'), _text(entry, 'AMOUNT')
        try:
            if not ledger or not raw_amount:
                raise ValueError('A ledger name or amount is blank.')
            amount = _decimal(raw_amount)
            positive = _text(entry, 'ISDEEMEDPOSITIVE').upper()
            if positive not in ('YES', 'NO') or (amount < 0 and positive != 'YES') or (amount > 0 and positive != 'NO'):
                issues.append('The XML ledger debit/credit flag disagrees with its signed amount.')
            totals[ledger] += amount
            ledger_lines.append({'ledger':ledger,'amount':_money(amount)})
        except ValueError as error:
            issues.append('Invalid XML ledger entry: ' + str(error))
    if not entries:
        issues.append('The XML voucher has no accounting entries.')
    balance = sum(totals.values(), _ZERO)
    if balance:
        issues.append('The XML accounting does not balance: ' + _money(balance) + '.')
    if _text(element, 'ISCANCELLED').casefold() in ('yes', 'true', '1') or _text(element, 'ISOPTIONAL').casefold() in ('yes', 'true', '1'):
        issues.append('The XML voucher is cancelled or optional.')
    return {'ordinal': ordinal, 'reference': reference, 'date': day, 'raw_date': raw_date,
            'narration': narration, 'ledger_amounts': {name: _money(value) for name, value in totals.items()},'ledger_lines':ledger_lines,
            'debit_total': _money(-sum((value for value in totals.values() if value < 0), _ZERO)),
            'balance': _money(balance), 'issues': list(dict.fromkeys(issues))}


def read_ids_xml(path):
    """Read the current bytes each time. Callers may edit their own parsed result."""
    path = Path(path)
    if path.stat().st_size > _MAX_BYTES:
        raise ValueError('Use an IDS XML file smaller than 32 MB.')
    with path.open('rb') as source:
        data=source.read(_MAX_BYTES+1)
    if len(data)>_MAX_BYTES:
        raise ValueError('Use an IDS XML file smaller than 32 MB.')
    # Keep only small, frequently reused sources in memory. The parse and its
    # fingerprint come from the very same bytes, including after replacement.
    if len(data)<=4*1024*1024:
        result=deepcopy(_cached_ids_xml(data))
    else:
        result=_parse_ids_xml(data)
    result['path']=str(path)
    return result


def _parse_ids_xml(data):
    vouchers, skipped = [], 0
    try:
        with _sanitized_xml(None,data=data) as (stream, repairs):
            for _, element in ET.iterparse(stream, events=('end',)):
                if _tag(element) != 'VOUCHER':
                    continue
                kind = _text(element, 'VOUCHERTYPENAME') or element.get('VCHTYPE', '')
                if kind.strip().casefold() == 'sales':
                    vouchers.append(_voucher(element, len(vouchers) + 1))
                    if len(vouchers) > 100000:
                        raise ValueError('Use an IDS XML file with at most 100,000 Sales vouchers.')
                else:
                    skipped += 1
                element.clear()
    except (ET.ParseError, UnicodeError, LookupError) as error:
        raise ValueError('Cannot read the IDS XML. Export it again from IDS; malformed markup is not repaired. ' + str(error)) from None
    if not vouchers:
        raise ValueError('The selected XML has no Sales vouchers to use as references.')
    keys = Counter((row['reference'], row['date']) for row in vouchers)
    observed_dates=sorted(row['date'] for row in vouchers if row['date'])
    return {'sha256': hashlib.sha256(data).hexdigest(),
            'vouchers': vouchers, 'repairs': dict(repairs),
            'observed_period': {'from':observed_dates[0],'to':observed_dates[-1]} if observed_dates else {},
            'summary': {'sales_vouchers': len(vouchers), 'other_vouchers_skipped': skipped,
                        'duplicate_invoice_dates': sum(count > 1 for count in keys.values()),
                        'vouchers_with_issues': sum(bool(row['issues']) for row in vouchers)}}


_cached_ids_xml=lru_cache(maxsize=2)(_parse_ids_xml)


def inspect_ids_xml(path):
    report = read_ids_xml(path)
    result={key: value for key, value in report.items() if key != 'vouchers'}
    result['ledger_keys']=sorted({k for v in report['vouchers']for k in v['ledger_amounts']},key=str.casefold)
    return result


def match_ids_reference(report, reference, day, total=None, taxes=None, tax_ledgers=None):
    """Return exact identity match and financial warnings, with no posting lines."""
    result = {'path': report['path'], 'sha256': report['sha256'], 'status': 'No match',
              'narration_applied': False, 'notes': [], 'repairs': dict(report['repairs'])}
    same_number = [row for row in report['vouchers'] if row['reference'] == reference]
    matches = [row for row in same_number if row['date'] == day]
    if len(matches) > 1:
        result['status'] = 'Ambiguous'
        result['notes'].append('IDS XML has repeated vouchers for this full invoice number and date; its narration was not used.')
    elif not matches:
        result['status'] = 'Date mismatch' if same_number else 'No match'
        result['matching_dates'] = sorted({row['date'] or row['raw_date'] for row in same_number})
        result['notes'].append('IDS XML has no unique match for this full invoice number and date; its narration was not used.' +
                               (' Dates found: ' + ', '.join(result['matching_dates']) + '.' if same_number else ''))
    else:
        voucher = matches[0]
        result.update({'status': 'Matched', 'ordinal': voucher['ordinal'], 'narration': voucher['narration'],
                       'debit_total': voucher['debit_total'], 'ledger_amounts': dict(voucher['ledger_amounts']),
                       'balance': voucher['balance'], 'issues': list(voucher['issues'])})
        identity_issues = [issue for issue in voucher['issues'] if any(word in issue for word in ('invoice identity', 'reference fields', 'narration', 'cancelled or optional'))]
        result['narration_applied'] = not identity_issues
        result['notes'].append('Exact IDS XML narration retained.' if result['narration_applied'] else 'IDS XML narration was not used because its identity or narration needs checking.')
        result['notes'].extend(voucher['issues'])
        if total is not None:
            result['gstr_invoice_total'] = _money(total)
            result['debit_difference'] = _money(Decimal(voucher['debit_total']) - total)
            if Decimal(result['debit_difference']):
                result['notes'].append('IDS XML total debits ' + voucher['debit_total'] + ' differ from GSTR invoice value ' + _money(total) + '. Advances, discounts or room clearing need checking; XML amounts were not used.')
        comparisons = {}
        for head, amount in (taxes or {}).items():
            ledger = (tax_ledgers or {}).get(head)
            if not ledger:
                continue
            native_amount = Decimal(voucher['ledger_amounts'].get(ledger, '0'))
            comparisons[head] = {'ledger': ledger, 'gstr': _money(amount), 'xml': _money(native_amount), 'difference': _money(native_amount - amount)}
            if native_amount != amount:
                result['notes'].append('IDS XML ' + head + ' ' + _money(native_amount) + ' differs from GSTR ' + _money(amount) + '; GSTR tax is retained.')
        result['tax_comparisons'] = comparisons
    if any(report['repairs'].values()):
        result['notes'].append('Forbidden XML control characters were removed while reading this reference file; check the original narration.')
    result['notes'].append('IDS XML is reference only. Revenue, taxes, buyer details and payment entries are not imported from it.')
    return result


def reference_notes(item):
    reference = item.parsed.get('source', {}).get('native_xml', {})
    return '\n'.join(reference.get('notes', []))
