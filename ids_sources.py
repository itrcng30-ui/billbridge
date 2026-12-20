"""Identify and check IDS Excel attachments without posting or changing data.

Supporting reports are controls, not extra sales. Identifiers and signed amounts
are retained; missing room-transfer tax detail or advance history is never
manufactured from a settlement total.

SPDX-License-Identifier: MIT
"""
from __future__ import annotations

from collections import Counter, defaultdict
from copy import deepcopy
from decimal import Decimal
from pathlib import Path
import re

from excel_import import (_date, _find_header, _key, _load, _settlements,
                          _sheet_rows, _string, inspect_workbook)
from ids_revenue import _amount, inspect_revenue


_ZERO = Decimal('0')
_HEADERS = {
    'gstr': {'modulecode', 'submodule', 'invoicenumber', 'invoicedate',
             'itemdescription', 'taxablevalueofinvoice', 'invoicevalue'},
    'simple': {'invoicenumber', 'partyledger', 'salesledger', 'taxableamount', 'total'},
    'settlements': {'billdate', 'bill', 'mode', 'amount'},
    'ids_billwise_revenue': {'room', 'fol', 'reg', 'bill', 'name', 'paxplan',
                            'netamount', 'roomrev', 'fnbrev', 'planrev', 'miscrev',
                            'advances', 'paidout', 'cgst', 'sgst', 'scn', 'vat', 'others'},
    'fo_settlements': {'bill', 'room', 'folio', 'reg', 'guestname', 'billamount',
                       'mode', 'settledamt', 'excessshort'},
}
_POS_OUTLETS = {'HOUSEKEEPING': 'HSK', 'IN ROOM DINING': 'IRD', 'SAFFRON': 'SAF'}


def _has_header(rows, required):
    return any(required <= {_key(cell) for cell in row} for row in rows[:30])


def _pos_header(rows):
    for index, row in enumerate(rows[:30]):
        names = [_key(cell) for cell in row]
        if not {'bill', 'date', 'pax'} <= set(names) or index + 1 >= len(rows):
            continue
        below = [_key(cell) for cell in rows[index + 1]]
        groups = ' '.join(_string(value).upper() for value in row)
        if below.count('turnover') >= 3 and below.count('taxamount') >= 3 and ('CGT' in groups or 'SGT' in groups):
            return index, names, below
    return None


def classify_report(path):
    """Recognize columns, never the filename. Reject ambiguous source roles."""
    sheets = _sheet_rows(path)
    found = set()
    for _, rows, _ in sheets:
        for kind, required in _HEADERS.items():
            if _has_header(rows, required):
                if kind == 'settlements' and not (_has_header(rows, required | {'nettamount'}) or _has_header(rows, required | {'netamount'})):
                    continue
                if kind != 'simple' or _has_header(rows, required | {'date'}) or _has_header(rows, required | {'invoicedate'}):
                    found.add(kind)
        if _pos_header(rows):
            found.add('pos_tax')
    if len(found) > 1:
        raise ValueError('This workbook mixes different report layouts. Export each IDS report to a separate Excel file.')
    if not found:
        raise ValueError('The Excel columns are not a supported IDS report. Use GSTR with Tax Detailed, POS payments, Bill Wise Revenue, FO Settlement Summary, POS Tax, or the simple sales format.')
    return found.pop()


def _periods(sheets):
    periods = set()
    pattern = re.compile(r'\bFrom\s+(\d{1,2}[-/][A-Za-z0-9]{1,3}[-/]\d{4})\s+To\s+(\d{1,2}[-/][A-Za-z0-9]{1,3}[-/]\d{4})\b', re.I)
    for _, rows, _ in sheets:
        for row in rows[:30]:
            for cell in row:
                match = pattern.search(_string(cell))
                if match:
                    start, end = _date(match.group(1)), _date(match.group(2))
                    if start > end:
                        raise ValueError('The report From date is later than its To date.')
                    periods.add((start, end))
    if len(periods) > 1:
        raise ValueError('This workbook contains conflicting report date ranges.')
    return {'from': next(iter(periods))[0], 'to': next(iter(periods))[1]} if periods else None


def _base(path, kind, sheets):
    return {'format': kind, 'path': str(Path(path)), 'counts': {},
            'period': _periods(sheets), 'notes': [], 'rows': [], 'errors': [], 'valid': False}


def _separator(row):
    return all(not _string(value) or re.fullmatch(r'[_=\- ]+', _string(value)) for value in row)


def _number(value):
    text = _string(value)
    return str(int(text)) if re.fullmatch(r'[0-9]+', text) else text


def _inspect_fo(path, sheets):
    result = _base(path, 'fo_settlements', sheets)
    controls, summary_seen = [], False
    for title, rows, missing in sheets:
        found = _find_header(rows, _HEADERS['fo_settlements'])
        if found is None:
            if any(any(_string(value) for value in row) for row in rows):
                result['errors'].append(f'{title}: nonempty worksheet has no FO settlement header.')
            continue
        index, names = found
        allowed = _HEADERS['fo_settlements'] | {'cur', 'user', 'companyname', 'cancelledbillsremark'}
        if any(name and name not in allowed for name in names):
            result['errors'].append(f'{title}: unsupported FO settlement columns require review.')
        current, in_summary = None, False
        for row_number, values in enumerate(rows[index + 1:], index + 2):
            if _separator(values):
                current = None
                continue
            row = dict(zip(names, values))
            get = lambda key: _string(row.get(key))
            if _HEADERS['fo_settlements'] <= {_key(value) for value in values}:
                current = None
                continue
            if _key(get('billamount')) == 'summary':
                in_summary, summary_seen, current = True, True, None
                continue
            formula_errors = [f'{title} row {row_number}: formula has no cached value; recalculate and save in Excel.'
                              for row_id, _ in missing if row_id == row_number]
            if any(_string(value) and (column >= len(names) or names[column] not in allowed)
                   for column, value in enumerate(values)):
                formula_errors.append(f'{title} row {row_number}: populated unsupported column requires review.')
            if in_summary:
                result['errors'].extend(formula_errors)
                if _key(get('guestname')) == 'total':
                    try:
                        controls.append(_amount(row.get('billamount')))
                    except ValueError as error:
                        result['errors'].append(f'{title} row {row_number}: {error}')
                continue
            short = get('bill')
            if re.fullmatch(r'[0-9]+', short):
                cancelled = _key(get('mode')) in {'cr', 'cancelled', 'canceled'}
                current = {'short_bill': short, 'room': get('room'), 'folio': get('folio'),
                           'reg': get('reg'), 'guest': get('guestname'), 'bill_amount': None,
                           'payments': [], 'settled_amount': None, 'cancelled': cancelled,
                           'source_rows': [row_number], 'sheet': title, 'errors': list(formula_errors), 'valid': False}
                result['rows'].append(current)
                for field in ('room', 'folio', 'reg'):
                    if not current[field]:
                        current['errors'].append(f'{title} row {row_number}: missing {field} identifier.')
                try:
                    current['bill_amount'] = _amount(row.get('billamount'))
                except ValueError as error:
                    current['errors'].append(f'{title} row {row_number}: bill amount: {error}')
            elif not any(get(field) for field in ('bill', 'room', 'folio', 'reg', 'guestname', 'billamount')) and get('mode'):
                if current is None:
                    result['errors'].append(f'{title} row {row_number}: settlement continuation has no preceding bill.')
                    continue
                current['source_rows'].append(row_number)
                current['errors'].extend(formula_errors)
            else:
                result['errors'].append(f'{title} row {row_number}: unrecognized settlement row; no payment was attached by guesswork.')
                current = None
                continue
            payment = {'mode': get('mode'), 'amount': None, 'excess_short': None,
                       'description': get('companyname'), 'source_rows': [row_number]}
            if not payment['mode']:
                current['errors'].append(f'{title} row {row_number}: missing settlement mode.')
            for field, column in (('amount', 'settledamt'), ('excess_short', 'excessshort')):
                try:
                    payment[field] = _amount(row.get(column))
                except ValueError as error:
                    current['errors'].append(f'{title} row {row_number}: {field}: {error}')
            if get('cur') and get('cur').upper() != 'INR':
                current['errors'].append(f'{title} row {row_number}: currency needs manual review.')
            if get('cancelledbillsremark') and not current['cancelled']:
                current['errors'].append(f'{title} row {row_number}: cancellation remark requires review.')
            current['payments'].append(payment)
    identities = Counter(tuple(_number(row[field]) for field in ('short_bill', 'room', 'folio', 'reg')) for row in result['rows'])
    for row in result['rows']:
        key = tuple(_number(row[field]) for field in ('short_bill', 'room', 'folio', 'reg'))
        if identities[key] > 1:
            row['errors'].append('Duplicated FO bill identifiers; this bill cannot be uniquely joined.')
        if row['payments'] and all(payment['amount'] is not None for payment in row['payments']):
            total = sum((Decimal(payment['amount']) for payment in row['payments']), _ZERO)
            row['settled_amount'] = format(total, '.2f')
            expected = _ZERO if row['cancelled'] else -Decimal(row['bill_amount']) if row['bill_amount'] is not None else None
            if expected is not None and total != expected:
                row['errors'].append('Signed settlements do not offset the bill amount; check payment details.')
        if any(payment['excess_short'] is not None and Decimal(payment['excess_short']) for payment in row['payments']):
            row['errors'].append('Non-zero Excess/Short requires manual review; no adjustment was assumed.')
        row['valid'] = not row['errors']
        result['errors'].extend(row['errors'])
    active = [row for row in result['rows'] if not row['cancelled']]
    total = sum((Decimal(row['settled_amount']) for row in active if row['settled_amount'] is not None), _ZERO)
    if len(controls) > 1:
        result['errors'].append('More than one FO settlement Total control was found.')
    elif controls and (any(row['settled_amount'] is None for row in active) or total != Decimal(controls[0])):
        result['errors'].append('FO signed settlement details disagree with the independent Total control.')
    if summary_seen and not controls:
        result['errors'].append('FO settlement summary has no numeric Total control.')
    result['counts'] = {'bills': len(result['rows']), 'active_bills': len(active),
                        'cancelled_bills': len(result['rows']) - len(active),
                        'payment_lines': sum(len(row['payments']) for row in active),
                        'invalid_bills': sum(not row['valid'] for row in result['rows'])}
    result['signed_settlement_total'] = format(total, '.2f') if all(row['settled_amount'] is not None for row in active) else None
    result['notes'].append('Cancelled C / R bill amounts are excluded. Payment signs are retained; this report creates no receipts or sales.')
    if not result['period']:
        result['notes'].append('FO settlement rows have no explicit report dates; confirm the export period before entry.')
    if not result['rows']:
        result['errors'].append('No FO settlement bill rows were found.')
    result['valid'] = not result['errors']
    return result


def _inspect_pos(path, sheets):
    result = _base(path, 'pos_tax', sheets)
    for title, rows, missing in sheets:
        header = _pos_header(rows)
        if header is None:
            if any(any(_string(value) for value in row) for row in rows):
                result['errors'].append(f'{title}: nonempty worksheet has no POS tax header.')
            continue
        index, names, below = header
        bill_col, date_col = names.index('bill'), names.index('date')
        turnover_cols = [column for column, name in enumerate(below) if name == 'turnover']
        tax_cols = [column for column, name in enumerate(below) if name == 'taxamount']
        outlet = ''
        for row_number, values in enumerate(rows[index + 2:], index + 3):
            get = lambda column: _string(values[column]) if column < len(values) else ''
            short, raw_date = get(bill_col), get(date_col)
            if _separator(values) or not any(_string(value) for value in values):
                continue
            if short and not raw_date and sum(bool(_string(value)) for value in values) == 1:
                outlet = _POS_OUTLETS.get(short.upper(), short)
                continue
            if 'total' in raw_date.casefold():
                continue
            if not re.fullmatch(r'[0-9]+(?:/V)?', short, re.I):
                result['errors'].append(f'{title} row {row_number}: unrecognized POS tax row; it was not counted as a bill.')
                continue
            row = {'outlet': outlet, 'short_bill': re.sub(r'/V$', '', short, flags=re.I),
                   'void': short.upper().endswith('/V'), 'date': '', 'turnover': None, 'tax': None,
                   'sheet': title, 'source_rows': [row_number], 'errors': []}
            try:
                row['date'] = _date(values[date_col])
                for key, column in (('turnover', turnover_cols[-1]), ('tax', tax_cols[-1])):
                    row[key] = _amount(get(column))
            except ValueError as error:
                row['errors'].append(f'{title} row {row_number}: {error}')
            if not outlet:
                row['errors'].append(f'{title} row {row_number}: missing outlet section.')
            if any(row_id == row_number for row_id, _ in missing):
                row['errors'].append(f'{title} row {row_number}: formula has no cached value.')
            if result['period'] and row['date'] and not result['period']['from'] <= row['date'] <= result['period']['to']:
                row['errors'].append(f'{title} row {row_number}: bill date is outside the printed report period.')
            row['valid'] = not row['errors']
            result['rows'].append(row)
    keys = Counter((row['outlet'], _number(row['short_bill']), row['date']) for row in result['rows'])
    for row in result['rows']:
        if keys[row['outlet'], _number(row['short_bill']), row['date']] > 1:
            row['errors'].append('Duplicated POS outlet, bill and date; tax detail is ambiguous.')
            row['valid'] = False
        result['errors'].extend(row['errors'])
    result['counts'] = {'bills': len(result['rows']), 'active_bills': sum(not row['void'] for row in result['rows']),
                        'void_bills': sum(row['void'] for row in result['rows']),
                        'invalid_bills': sum(not row['valid'] for row in result['rows'])}
    result['notes'].append('POS Tax is a supporting control. Turnover repeated under CGT and SGT is not added twice; no posting is prepared.')
    result['notes'].append('This attachment check verifies bill identifiers and displayed totals are readable. It does not reconcile every tax band or certify tax postings.')
    if not result['rows']:
        result['errors'].append('No POS tax bill rows were found.')
    result['valid'] = not result['errors']
    return result


def inspect_support(path, kind=None):
    """Read a report and return traceable rows, counts and source limitations."""
    actual = classify_report(path)
    if kind is not None and kind != actual:
        raise ValueError(f'The selected file contains {actual}, not {kind}. Choose the matching IDS report.')
    sheets = _sheet_rows(path)
    if actual == 'fo_settlements':
        return _inspect_fo(path, sheets)
    if actual == 'pos_tax':
        return _inspect_pos(path, sheets)
    result = _base(path, actual, sheets)
    if actual == 'ids_billwise_revenue':
        parsed = inspect_revenue(path)
        result.update(rows=parsed['bills'], counts=parsed['summary'], errors=parsed['errors'], valid=parsed['valid'])
        result['period'] = {'from': parsed['period']['date_from'], 'to': parsed['period']['date_to']}
        result['notes'].append('Hotel bill-wise charges and advance deductions support the GSTR comparison; they are not additional sales.')
        return result
    info = inspect_workbook(path)
    result['counts'] = info['summary']
    if actual == 'settlements':
        bills, cancelled = _settlements(sheets)
        for bill in bills:
            row = deepcopy(bill)
            row['net'] = format(row['net'], '.2f') if row['net'] is not None else None
            for payment in row['payments']:
                payment['amount'] = format(payment['amount'], '.2f')
            result['rows'].append(row)
            result['errors'].extend(bill['errors'])
        result['counts']['cancelled_reprints'] = len(cancelled)
        days = [bill['date'] for bill in bills if bill['date']]
        result['notes'].append('GST payment mode means guest/room transfer, not a GST tax amount.')
    else:
        _, records, _ = _load(path)
        days = []
        for record in records:
            try:
                days.append(_date(record.get('invoicedate', record.get('date'))))
            except ValueError as error:
                result['errors'].append(str(error))
            result['errors'].extend(record.get('_errors', []))
        if actual == 'gstr':
            sections = {_key(title): sum(any(_string(value) for value in row) for row in rows[1:])
                        for title, rows, _ in sheets if _key(title) in {'advancereceived', 'advanceadjustment'}}
            result['counts']['advance_section_rows'] = sections
    if not result['period'] and days:
        result['period'] = {'from': min(days), 'to': max(days)}
        result['notes'].append('Date range comes from bill rows; it does not prove that every IDS bill was exported.')
    result['valid'] = not result['errors']
    return result


def attach_source_checks(report, paths_dict):
    """Enrich a copy with attachment checks; never upgrade match or save status."""
    result, sources, notes = deepcopy(report), {}, []
    for kind, path in (paths_dict or {}).items():
        if path:
            sources[kind] = inspect_support(path, kind)
    primary_period = report.get('period') or (sources.get('gstr') or {}).get('period') or {}
    for kind, source in sources.items():
        if source['errors']:
            notes.append(f'{kind}: {len(source["errors"])} source error(s). ' + source['errors'][0])
        period = source.get('period')
        if period and primary_period and period != primary_period:
            notes.append(f'{kind}: report dates {period["from"]} to {period["to"]} differ from the sales period {primary_period["from"]} to {primary_period["to"]}. Export all reports for the same dates.')
    pos, payments = sources.get('pos_tax'), sources.get('settlements')
    room = [row for row in (payments or {}).get('rows', []) if row['classification'] == 'room_transfer']
    if room:
        counts = Counter((row['outlet'], _number(row['short_bill']), row['date']) for row in (pos or {}).get('rows', []) if not row['void'] and row['valid'])
        missing = [row for row in room if counts[row['outlet'], _number(row['short_bill']), row['date']] != 1]
        notes.append(f'Room-transfer bills: {len(room)} in POS payments; {len(missing)} lack unique matching POS tax detail by outlet, bill and date. Obtain the original bill tax/revenue detail including room transfers before entry.')
    elif not payments:
        notes.append('Attach the POS payment report to check cash, UPI, card and room-transfer allocations.')
    revenue, fo = sources.get('ids_billwise_revenue'), sources.get('fo_settlements')
    if revenue and fo:
        index = defaultdict(list)
        for row in fo['rows']:
            index[tuple(_number(row[field]) for field in ('short_bill', 'room', 'folio', 'reg'))].append(row)
        matched, differences, ambiguous = 0, 0, 0
        seen_keys = set()
        for bill in revenue['rows']:
            key = tuple(_number(bill[field]) for field in ('short_bill', 'room', 'folio', 'reg'))
            seen_keys.add(key)
            candidates = index.get(key, [])
            if len(candidates) != 1 or not candidates[0]['valid'] or not bill['valid']:
                ambiguous += 1
                continue
            other = candidates[0]
            expected = Decimal(bill['amounts']['net_amount'])
            actual = _ZERO if other['cancelled'] else Decimal(other['bill_amount'])
            if actual == expected and Decimal(other['settled_amount']) == -expected:
                matched += 1
            else:
                differences += 1
        notes.append(f'FO settlement check by bill, room, folio and registration: {matched} signed amounts matched, {differences} differences, {ambiguous} missing or ambiguous. This does not verify tax recognition or advance receipts.')
        extra = sum(len(rows) for key, rows in index.items() if key not in seen_keys)
        if extra:
            notes.append(f'{extra} FO settlement bill(s) have no matching hotel revenue identifiers. Check report coverage before entry.')
        if not fo['period']:
            notes.append('FO Settlement Summary has no explicit dates. Matching bill identifiers does not prove complete date coverage.')
    if revenue:
        advance_rows = [row for row in revenue['rows'] if row['amounts'].get('advances') is not None and Decimal(row['amounts']['advances'])]
        if advance_rows:
            notes.append(f'{len(advance_rows)} hotel bills contain advance adjustments. Separate advance receipt/refund history, allocation IDs and opening balances are required; receipt dates and payment modes cannot be inferred from deductions.')
    notes.append('Source checks prepare no entries. GSTR net sales/tax, full hotel charges and payment totals are separate controls; do not add their reports together as sales.')
    result['support_checks'] = notes
    result['support_sources'] = sources
    return result
