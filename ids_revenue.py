"""Read an IDS bill-wise revenue report and independently check its controls.

This module never changes a workbook or connects to Tally. Bill numbers remain
the short identifiers printed in the report; no invoice prefix is inferred.
All financial outputs are signed decimal strings, with no rate calculations.

SPDX-License-Identifier: MIT
"""
from __future__ import annotations

from collections import defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re


AMOUNT_FIELDS = ('net_amount', 'room_rev', 'fnb_rev', 'plan_rev', 'misc_rev', 'advances', 'paidout', 'cgst', 'sgst', 'scn', 'vat', 'others')
_HEADERS = {'room': 'room', 'fol': 'folio', 'reg': 'reg', 'bill': 'short_bill', 'name': 'guest', 'paxplan': 'pax_plan',
            'netamount': 'net_amount', 'roomrev': 'room_rev', 'fnbrev': 'fnb_rev', 'planrev': 'plan_rev', 'miscrev': 'misc_rev',
            'advances': 'advances', 'paidout': 'paidout', 'cgst': 'cgst', 'sgst': 'sgst', 'scn': 'scn', 'vat': 'vat', 'others': 'others'}
_ZERO = Decimal('0')
_CENT = Decimal('0.01')


def _string(value):
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _header(value):
    return re.sub(r'[^a-z0-9]', '', _string(value).casefold())


def _amount(value):
    raw = _string(value).replace('−', '-')
    if ',' in raw:
        unsigned = raw.lstrip('+-')
        integer = unsigned.split('.', 1)[0]
        western = re.fullmatch(r'[0-9]{1,3}(?:,[0-9]{3})+', integer)
        indian = re.fullmatch(r'[0-9]{1,2}(?:,[0-9]{2})*,[0-9]{3}', integer)
        if not (western or indian) or ',' in unsigned.partition('.')[2]:
            raise ValueError('Invalid digit grouping in financial amount.')
        raw = raw.replace(',', '')
    # Leading decimals are common in IDS rounding fields: .04 and -.04.
    if len(raw) > 100 or not re.fullmatch(r'[+-]?(?:[0-9]+(?:\.[0-9]{1,2})?|\.[0-9]{1,2})', raw):
        raise ValueError('Missing or invalid signed amount; use an explicit amount with at most two decimals.')
    try:
        amount = Decimal(raw)
    except InvalidOperation:
        raise ValueError('Invalid financial amount.') from None
    if not amount.is_finite() or abs(amount) > Decimal('999999999999999.99'):
        raise ValueError('Financial amount is outside the supported range.')
    return format(amount.quantize(_CENT), '.2f')


def _date(value):
    text = _string(value)
    match = re.fullmatch(r'Date\s*:\s*([0-9]{2}/[0-9]{2}/[0-9]{4})', text, re.I)
    if not match:
        raise ValueError('Date section must use Date : DD/MM/YYYY with a four-digit year.')
    try:
        return datetime.strptime(match.group(1), '%d/%m/%Y').date().isoformat()
    except ValueError:
        raise ValueError('Date section contains an invalid calendar date.') from None


def _read_workbook(path):
    from openpyxl import load_workbook
    values = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    formulas = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        sheets = []
        for sheet in values.worksheets:
            if sheet.max_row > 200000 or sheet.max_column > 100:
                raise ValueError('The report exceeds 200,000 rows or 100 columns on one sheet.')
            rows = list(sheet.values)
            missing = set()
            for index, formula_row in enumerate(formulas[sheet.title].values):
                for column, value in enumerate(formula_row):
                    cached = rows[index][column] if index < len(rows) and column < len(rows[index]) else None
                    if isinstance(value, str) and value.startswith('=') and cached is None:
                        missing.add((index + 1, column))
            sheets.append((sheet.title, rows, missing))
        return sheets
    finally:
        values.close()
        formulas.close()


def _find_header(rows):
    required = set(_HEADERS)
    for index, row in enumerate(rows[:30]):
        normalized = [_header(value) for value in row]
        if required <= set(normalized):
            if len([key for key in normalized if key in required]) != len(required):
                raise ValueError('The revenue report contains duplicated required column headers.')
            mapping = {_HEADERS[key]: column for column, key in enumerate(normalized) if key in required}
            extra = {column: _string(value) for column, value in enumerate(row) if _string(value) and normalized[column] not in required}
            return index, mapping, extra
    return None


def _control(amounts, source_rows, day=''):
    return {'date': day, 'amounts': amounts, 'calculated': {}, 'differences': {}, 'source_rows': source_rows, 'errors': [], 'valid': False}


def _check_control(control, bills, label, errors):
    complete = True
    for field in AMOUNT_FIELDS:
        amounts = [bill['amounts'].get(field) for bill in bills]
        expected = control['amounts'].get(field)
        if expected is None or any(value is None for value in amounts):
            control['calculated'][field] = None
            control['differences'][field] = None
            control['errors'].append(f'{label}: cannot reconcile {field} because a source amount is missing or invalid.')
            complete = False
            continue
        calculated = sum((Decimal(value) for value in amounts), _ZERO)
        difference = calculated - Decimal(expected)
        control['calculated'][field] = format(calculated, '.2f')
        control['differences'][field] = format(difference, '.2f')
        if difference:
            control['errors'].append(f'{label}: detailed {field} differs from its independent control by {difference:.2f}.')
            complete = False
    control['valid'] = complete and not control['errors']
    errors.extend(control['errors'])


def inspect_revenue(path):
    """Return bills, settlements and independent controls from a read-only file.

    ``valid=False`` and explicit ``errors`` fail the report closed. Invalid cells
    remain ``None`` rather than becoming zero. Duplicate short bill identifiers
    are retained and marked ambiguous, including repetition on different dates.
    ``source_rows`` lists use one-based Excel rows and every bill carries its
    source sheet. Daily and grand control amounts are never added as bill rows.
    """
    path = str(Path(path))
    result = {'format': 'ids_billwise_revenue', 'source': path, 'period': {'date_from': '', 'date_to': ''}, 'bills': [],
              'daily_controls': [], 'grand_control': None, 'errors': [], 'valid': False}
    sheets = _read_workbook(path)
    recognized = 0
    section_dates = []
    for title, rows, missing in sheets:
        header = _find_header(rows)
        if header is None:
            if any(any(_string(value) for value in row) for row in rows):
                result['errors'].append(f'{title}: nonempty worksheet has no complete IDS bill-wise revenue header.')
            continue
        recognized += 1
        header_index, columns, extra_headers = header
        if extra_headers:
            result['errors'].append(f'{title}: unsupported nonempty columns: ' + ', '.join(extra_headers.values()) + '.')
        current_date, current_bill = '', None
        seen_daily_control = False
        for row_number, values in enumerate(rows[header_index + 1:], header_index + 2):
            uncached_columns = [column + 1 for row, column in missing if row == row_number]
            if uncached_columns:
                result['errors'].append(f'{title} row {row_number}: formulas in columns ' + ', '.join(map(str, sorted(uncached_columns))) + ' have no cached value; recalculate and save the workbook in Excel.')
            nonempty = {column: _string(value) for column, value in enumerate(values) if _string(value)}
            if not nonempty:
                # Blank rows separate bills; a subsequent settlement must have
                # an explicit Settlement Details heading before attachment.
                current_bill = None
                continue

            def cell(field):
                column = columns[field]
                return values[column] if column < len(values) else None

            def record_error(message, target=None):
                text = f'{title} row {row_number}: {message}'
                result['errors'].append(text)
                if target is not None:
                    target['errors'].append(text)

            def financial(target=None):
                output = {}
                for field in AMOUNT_FIELDS:
                    if (row_number, columns[field]) in missing:
                        record_error(f'{field} formula has no cached value; recalculate and save the workbook in Excel.', target)
                    try:
                        output[field] = _amount(cell(field))
                    except ValueError as error:
                        output[field] = None
                        record_error(f'{field}: {error}', target)
                return output

            if any((row_number, column) in missing for column in nonempty if column not in columns.values()):
                record_error('A formula in an unsupported column has no cached value.')
            extra_cells = [column + 1 for column in nonempty if column not in columns.values()]
            if extra_cells:
                record_error('Unexpected populated columns ' + ', '.join(map(str, extra_cells)) + '; no extra financial values are ignored.')

            first = _string(values[0]) if values else ''
            if first and re.fullmatch(r'[_\-= ]+', first):
                current_bill = None
                continue
            if first.lower().startswith('report#'):
                current_bill = None
                continue
            if _header(cell('room')) == 'room' and _header(cell('short_bill')) == 'bill':
                current_bill = None
                continue
            if re.match(r'^Date\s*:', first, re.I):
                if current_date and not seen_daily_control:
                    record_error(f'Date section {current_date} has no independent daily Total row.')
                try:
                    current_date = _date(first)
                    section_dates.append(current_date)
                except ValueError as error:
                    current_date = ''
                    record_error(str(error))
                current_bill, seen_daily_control = None, False
                continue
            label = _string(cell('guest')).casefold()
            if label in {'total', 'grand total'}:
                current_bill = None
                control = _control(financial(), [row_number], current_date if label == 'total' else '')
                control['sheet'] = title
                if label == 'grand total':
                    if result['grand_control'] is not None:
                        record_error('More than one Grand Total row exists; the report is ambiguous.')
                    else:
                        result['grand_control'] = control
                else:
                    if not current_date:
                        record_error('Daily Total row has no valid date section.')
                    if seen_daily_control:
                        record_error('Repeated daily Total row for one date section.')
                    result['daily_controls'].append(control)
                    seen_daily_control = True
                continue
            explicit_settlement = bool(re.match(r'^Settlement\s*Details\s*:', first, re.I))
            description = _string(cell('short_bill'))
            continuation = not first and description and not _string(cell('guest')) and not _string(cell('folio')) and not _string(cell('reg'))
            if explicit_settlement or continuation:
                if current_bill is None:
                    record_error('Settlement has no immediately preceding bill; it cannot be attached by guesswork.')
                    continue
                current_bill['source_rows'].append(row_number)
                if not description:
                    record_error('Settlement description is missing.', current_bill)
                raw_amount = cell('net_amount')
                amount = None
                if (row_number, columns['net_amount']) in missing:
                    record_error('Settlement amount formula has no cached value; recalculate and save the workbook.', current_bill)
                elif raw_amount is None or not _string(raw_amount):
                    # IDS prints Guest Status with no payment for a zero bill.
                    if description.casefold() != 'guest status' or current_bill['amounts'].get('net_amount') != '0.00':
                        record_error('Settlement amount is missing.', current_bill)
                else:
                    try:
                        amount = _amount(raw_amount)
                    except ValueError as error:
                        record_error(f'Settlement: {error}', current_bill)
                mode_match = re.match(r'^([A-Za-z]+)\b', description)
                current_bill['settlements'].append({'mode': mode_match.group(1).upper() if mode_match else '',
                                                     'raw_description': description, 'amount': amount, 'source_rows': [row_number]})
                # Settlement rows must not contain a second unclassified amount.
                if any(_string(cell(field)) for field in AMOUNT_FIELDS[1:]):
                    record_error('Settlement contains unexpected revenue/tax amounts; classification is required.', current_bill)
                continue
            short_bill = _string(cell('short_bill'))
            if short_bill and re.fullmatch(r'[0-9]+', short_bill):
                bill = {'short_bill': short_bill, 'date': current_date, 'room': _string(cell('room')), 'folio': _string(cell('folio')), 'reg': _string(cell('reg')),
                        'guest': _string(cell('guest')), 'pax_plan': _string(cell('pax_plan')), 'amounts': {}, 'settlements': [], 'source_rows': [row_number],
                        'sheet': title, 'errors': [], 'valid': False}
                for field in ('room', 'folio', 'reg', 'guest', 'pax_plan'):
                    if not bill[field]:
                        record_error(f'Bill {short_bill} is missing {field}.', bill)
                if not current_date:
                    record_error(f'Bill {short_bill} has no valid date section.', bill)
                if seen_daily_control:
                    record_error('Bill appears after the daily control without a new date section.', bill)
                for field in ('folio', 'reg'):
                    if bill[field] and not re.fullmatch(r'[0-9]+', bill[field]):
                        record_error(f'Bill {short_bill} has a nonnumeric {field} identifier.', bill)
                bill['amounts'] = financial(bill)
                for column in columns.values():
                    if (row_number, column) in missing and column not in [columns[field] for field in AMOUNT_FIELDS]:
                        record_error('An identifying formula has no cached value.', bill)
                result['bills'].append(bill)
                current_bill = bill
                continue
            current_bill = None
            record_error('Unrecognized nonempty report row; its data cannot be silently ignored.')
        if current_date and not seen_daily_control:
            result['errors'].append(f'{title}: last date section {current_date} has no daily Total control.')
    if not recognized:
        result['errors'].append('No complete IDS Bill Wise Revenue Report header was found.')
    if not result['bills']:
        result['errors'].append('No bill detail rows were found.')
    if section_dates:
        result['period'] = {'date_from': min(section_dates), 'date_to': max(section_dates)}
    if len(section_dates) != len(set(section_dates)):
        result['errors'].append('A date section is repeated; duplicated report pages or sections require review.')
    identities = defaultdict(list)
    for bill in result['bills']:
        identities[str(int(bill['short_bill']))].append(bill)
        if all(value is not None for value in bill['amounts'].values()):
            calculated = sum((Decimal(bill['amounts'][field]) for field in AMOUNT_FIELDS[1:]), _ZERO)
            bill['component_total'] = format(calculated, '.2f')
            bill['component_difference'] = format(calculated - Decimal(bill['amounts']['net_amount']), '.2f')
            if calculated != Decimal(bill['amounts']['net_amount']):
                bill['errors'].append(f"Bill {bill['short_bill']}: signed revenue, tax, advance and other components do not equal its Net Amount.")
        else:
            bill['component_total'], bill['component_difference'] = None, None
        payment_values = [settlement['amount'] for settlement in bill['settlements']]
        if not bill['settlements']:
            bill['errors'].append(f"Bill {bill['short_bill']}: no settlement details were found.")
        elif any(amount is None for amount in payment_values):
            guest_only = len(bill['settlements']) == 1 and bill['settlements'][0]['raw_description'].casefold() == 'guest status' and bill['amounts']['net_amount'] == '0.00'
            if not guest_only:
                bill['errors'].append(f"Bill {bill['short_bill']}: settlement totals cannot be reconciled because a payment amount is missing.")
        elif bill['amounts']['net_amount'] is not None:
            payment_total = sum((Decimal(value) for value in payment_values), _ZERO)
            bill['settlement_total'] = format(payment_total, '.2f')
            bill['settlement_difference'] = format(payment_total - Decimal(bill['amounts']['net_amount']), '.2f')
            if payment_total != Decimal(bill['amounts']['net_amount']):
                bill['errors'].append(f"Bill {bill['short_bill']}: settlement amounts do not equal its Net Amount.")
    for short_bill, matches in identities.items():
        if len(matches) > 1:
            dates = ', '.join(sorted({bill['date'] or 'unknown date' for bill in matches}))
            message = f'Short bill {short_bill} occurs more than once ({dates}); the identifier is ambiguous and no full invoice number is inferred.'
            for bill in matches:
                bill['errors'].append(message)
    for bill in result['bills']:
        bill['valid'] = not bill['errors']
        result['errors'].extend(bill['errors'])
    for control in result['daily_controls']:
        bills = [bill for bill in result['bills'] if bill['date'] == control['date'] and bill['sheet'] == control['sheet']]
        _check_control(control, bills, f"Daily control {control['date']}", result['errors'])
    daily_dates = {control['date'] for control in result['daily_controls']}
    for day in {bill['date'] for bill in result['bills']} - daily_dates:
        result['errors'].append(f'Bill date {day or "unknown"} has no independent daily control.')
    if result['grand_control'] is None:
        result['errors'].append('The independent Grand Total control is missing.')
    else:
        _check_control(result['grand_control'], result['bills'], 'Grand control', result['errors'])
    result['errors'] = list(dict.fromkeys(result['errors']))
    result['valid'] = not result['errors']
    result['summary'] = {'bills': len(result['bills']), 'dates': len(set(section_dates)), 'settlement_lines': sum(len(bill['settlements']) for bill in result['bills']),
                         'invalid_bills': sum(not bill['valid'] for bill in result['bills']), 'all_daily_controls_match': bool(result['daily_controls']) and all(control['valid'] for control in result['daily_controls']),
                         'grand_control_matches': bool(result['grand_control'] and result['grand_control']['valid'])}
    return result
