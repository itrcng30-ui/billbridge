"""Inspect an IDS monthly item-consumption export without creating entries.

Only the printed month is known. A month heading never supplies an issue date
or proves that the month is complete. All quantities and values are decimal
strings; repeated Summary columns and printed controls are never added as items.

SPDX-License-Identifier: MIT
"""
from __future__ import annotations

from collections import Counter
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re


_ZERO = Decimal('0')
_CENT = Decimal('0.01')
_MONTHS = {name.casefold(): number for number, name in enumerate(
    ('Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'), 1)}
_NOTES = [
    'This is a monthly item summary. The report does not provide an exact cutoff date.',
    'Summary quantity and value repeat the monthly columns and are checked, not added again.',
    'No issue numbers, issue dates, departments, stores or ledger allocations are supplied. This report does not create Tally entries.',
]


def _text(value):
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _normal(value):
    return re.sub(r'[^a-z0-9]', '', _text(value).casefold())


def _month(value):
    text = _text(value)
    match = re.fullmatch(r'([A-Za-z]+)\s*[-/]\s*([0-9]{4})', text)
    if not match:
        return None
    name, year = match.groups()
    try:
        # strptime accepts the full English month name while the explicit map
        # keeps the common abbreviated export independent of machine locale.
        number = _MONTHS.get(name.casefold())
        if number is None:
            full = ('january', 'february', 'march', 'april', 'may', 'june', 'july',
                    'august', 'september', 'october', 'november', 'december')
            number = full.index(name.casefold()) + 1
        datetime(int(year), number, 1)
        return f'{int(year):04d}-{number:02d}'
    except (ValueError, OverflowError):
        return None


def _header(rows):
    found = []
    for index, row in enumerate(rows[:30]):
        cells = list(row) + [None] * max(0, 7 - len(row))
        if [_normal(v) for v in cells[:3]] != ['itemcode', 'description', 'uom']:
            continue
        # Keep malformed period/header candidates recognizable so the complete
        # inspection can explain their error instead of silently ignoring them.
        found.append(index)
    return found


def is_consumption_workbook(path):
    """Fast schema probe; a True result does not mean the report is valid."""
    from openpyxl import load_workbook
    try:
        book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
        try:
            return any(_header(list(sheet.iter_rows(max_row=30, values_only=True)))
                       for sheet in book.worksheets)
        finally:
            book.close()
    except (OSError, ValueError, KeyError):
        return False


def _decimal(value, quantity=False):
    raw = _text(value).replace('−', '-')
    if isinstance(value, bool) or not raw or len(raw) > 100:
        raise ValueError('missing or invalid numeric value')
    if ',' in raw:
        unsigned = raw.lstrip('+-')
        integer, _, fraction = unsigned.partition('.')
        western = re.fullmatch(r'[0-9]{1,3}(?:,[0-9]{3})+', integer)
        indian = re.fullmatch(r'[0-9]{1,2}(?:,[0-9]{2})*,[0-9]{3}', integer)
        if not (western or indian) or ',' in fraction:
            raise ValueError('invalid digit grouping')
        raw = raw.replace(',', '')
    places = 6 if quantity else 2
    if not re.fullmatch(r'[+-]?(?:[0-9]+(?:\.[0-9]{1,' + str(places) + r'})?|\.[0-9]{1,' + str(places) + r'})', raw):
        raise ValueError(f'numeric value must have at most {places} decimal places')
    try:
        result = Decimal(raw)
    except InvalidOperation:
        raise ValueError('invalid numeric value') from None
    if not result.is_finite() or abs(result) > Decimal('999999999999999.99'):
        raise ValueError('numeric value is outside the supported range')
    return format(result, 'f') if quantity else format(result.quantize(_CENT), '.2f')


def _read(path):
    from openpyxl import load_workbook
    values = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    formulas = None
    try:
        formulas = load_workbook(path, read_only=True, data_only=False, keep_links=False)
        sheets = []
        for sheet in values.worksheets:
            if sheet.max_row > 200000 or sheet.max_column > 100:
                raise ValueError('The consumption report exceeds 200,000 rows or 100 columns on one sheet.')
            rows = list(sheet.values)
            missing = []
            for rn, row in enumerate(formulas[sheet.title].values, 1):
                for cn, value in enumerate(row, 1):
                    cached = rows[rn - 1][cn - 1] if rn <= len(rows) and cn <= len(rows[rn - 1]) else None
                    if isinstance(value, str) and value.startswith('=') and cached is None:
                        missing.append((rn, cn))
            sheets.append((sheet.title, rows, missing))
        return sheets
    finally:
        values.close()
        if formulas is not None:
            formulas.close()


def inspect_consumption(path):
    """Return an item summary and independently reconciled printed controls.

    Unsupported schemas and incomplete/ambiguous exports return ``valid=False``
    with specific errors. A missing amount remains None and prevents a total
    from being represented as a complete amount. No workbook is modified.
    """
    result = {'format': 'ids_consumption', 'source': str(Path(path)), 'month': None,
              'period': {'from': None, 'to': None}, 'rows': [], 'groups': [],
              'grand_control': None, 'total': None, 'valid': False, 'errors': [],
              'notes': list(_NOTES)}
    sheets = _read(path)
    candidates = [(title, rows, missing, header) for title, rows, missing in sheets
                  for header in _header(rows)]
    if len(candidates) != 1:
        result['errors'].append('Expected exactly one IDS monthly consumption header (Item Code, Description, UOM, month, Qty/Value and Summary Qty/Value).')
        return result
    title, rows, missing, header = candidates[0]
    result['sheet'] = title
    result['source_rows'] = [header + 1, header + 2]

    def error(message, rn=None):
        result['errors'].append(f'{title}' + (f' row {rn}' if rn is not None else '') + ': ' + message)

    for other_title, other_rows, other_missing in sheets:
        if other_title != title and (other_missing or any(any(_text(v) for v in row) for row in other_rows)):
            result['errors'].append(f'{other_title}: nonempty extra worksheet has no supported consumption data.')
    for rn, cn in missing:
        error(f'formula in column {cn} has no cached value; recalculate and save the workbook in Excel.', rn)
    for rn, row in enumerate(rows, 1):
        if any(_text(value) for value in row[7:]):
            error('unsupported nonempty columns after Summary Value.', rn)

    headings = list(rows[header]) + [None] * max(0, 7 - len(rows[header]))
    subheadings = list(rows[header + 1]) + [None] * max(0, 7 - len(rows[header + 1])) if header + 1 < len(rows) else []
    month = _month(headings[3])
    if not month or _text(headings[4]) or _normal(headings[5]) != 'summary' or _text(headings[6]):
        error('expected exactly one month in column D and Summary in column F.', header + 1)
    if len(subheadings) < 7 or [_normal(v) for v in subheadings[:7]] != ['', '', '', 'qty', 'value', 'qty', 'value']:
        error('expected Qty/Value pairs in D:E and F:G directly below the month header.', header + 2)
    result['month'] = month
    result['period']['from'] = f'{month}-01' if month else None

    def separator(row):
        return len([v for v in row if _text(v)]) == 1 and bool(re.fullmatch(r'[_\-=\s]+', _text(row[0])))

    for rn, row in enumerate(rows[:header], 1):
        if any(_text(v) for v in row) and not separator(row):
            error('unrecognized content before the consumption header.', rn)

    current = None
    pending = None
    seen_grand = False
    item_codes = Counter()
    group_names = Counter()

    def number(value, rn, label, quantity=False):
        try:
            return _decimal(value, quantity)
        except ValueError as exc:
            error(f'{label}: {exc}.', rn)
            return None

    def control(declared, source_rows, summary, values):
        complete = declared is not None and all(v is not None for v in values)
        calculated = sum((Decimal(v) for v in values), _ZERO) if complete else None
        return {'declared_total': declared,
                'calculated_total': format(calculated, '.2f') if calculated is not None else None,
                'valid': complete and calculated == Decimal(declared) and summary is not None and Decimal(summary) == Decimal(declared),
                'source_rows': source_rows}

    def finish_group():
        if current is not None and current['declared_total'] is None:
            error(f'{current["group"]}: missing independent Group Total control.')

    for rn, raw in enumerate(rows[header + 2:], header + 3):
        row = list(raw) + [None] * max(0, 7 - len(raw))
        if not any(_text(v) for v in row):
            continue
        nonempty = {cn for cn, value in enumerate(row) if _text(value)}
        label = _normal(row[1])
        is_label = not _text(row[0]) and label in ('grouptotal', 'grandtotal') and nonempty == {1}
        if pending is not None and not is_label:
            error('unlabelled totals row is not followed by Group Total or Grand Total.', pending['row'])
            pending = None
        if separator(row):
            continue
        if seen_grand:
            error('unexpected data after the Grand Total control.', rn)
            continue
        if is_label:
            if pending is None:
                error('total label has no preceding independent value row.', rn)
                continue
            source_rows = [pending['row'], rn]
            if label == 'grouptotal':
                if current is None:
                    error('Group Total has no item group.', rn)
                elif current['declared_total'] is not None:
                    error('duplicate Group Total control.', rn)
                else:
                    values = [entry['value'] for entry in result['rows'] if entry['group'] == current['group']]
                    check = control(pending['value'], source_rows, pending['summary'], values)
                    current.update(check)
                    if not values or not check['valid']:
                        error(f'{current["group"]}: item values do not reconcile to its independent Group Total.', rn)
            else:
                finish_group()
                if current is None:
                    error('Grand Total has no item groups.', rn)
                values = [entry['value'] for entry in result['rows']]
                check = control(pending['value'], source_rows, pending['summary'], values)
                result['grand_control'] = check
                if not values or not check['valid']:
                    error('item values do not reconcile to the independent Grand Total.', rn)
                seen_grand = True
            pending = None
            continue
        code = _text(row[0])
        if re.fullmatch(r'[0-9]{3}\s*-.*', code) and nonempty == {0}:
            finish_group()
            group_names[code] += 1
            current = {'group': code, 'declared_total': None, 'calculated_total': None,
                       'valid': False, 'source_rows': [rn]}
            result['groups'].append(current)
            if group_names[code] > 1:
                error(f'duplicate or conflicting item group {code}.', rn)
            continue
        if code.isdigit() and _text(row[1]) and _text(row[2]):
            if current is None:
                error('item has no preceding category group.', rn)
            elif current['declared_total'] is not None:
                error('item appears after its Group Total.', rn)
            quantity = number(row[3], rn, 'quantity', True)
            value = number(row[4], rn, 'value')
            summary_quantity = number(row[5], rn, 'Summary quantity', True)
            summary_value = number(row[6], rn, 'Summary value')
            if quantity is not None and summary_quantity is not None and Decimal(quantity) != Decimal(summary_quantity):
                error('Summary quantity differs from monthly quantity.', rn)
            if value is not None and summary_value is not None and Decimal(value) != Decimal(summary_value):
                error('Summary value differs from monthly value.', rn)
            item_codes[code] += 1
            if item_codes[code] > 1:
                error(f'duplicate or conflicting item code {code}.', rn)
            entry = {'item_code': code, 'description': _text(row[1]), 'uom': _text(row[2]),
                     'quantity': quantity, 'value': value, 'group': current['group'] if current else None,
                     'source_rows': [rn]}
            result['rows'].append(entry)
            if quantity is not None and Decimal(quantity) < 0 or value is not None and Decimal(value) < 0:
                result['notes'].append(f'{title} row {rn}: signed consumption is retained; the report provides no return or cancellation status.')
            continue
        if nonempty and nonempty <= {4, 6}:
            pending = {'row': rn, 'value': number(row[4], rn, 'control value'),
                       'summary': number(row[6], rn, 'Summary control value')}
            if pending['value'] is not None and pending['summary'] is not None and Decimal(pending['value']) != Decimal(pending['summary']):
                error('Summary control value differs from monthly control value.', rn)
            continue
        error('unrecognized consumption row; it has not been silently skipped.', rn)

    if pending is not None:
        error('unlabelled totals row at the end of the report.', pending['row'])
    if not seen_grand:
        finish_group()
        error('missing independent Grand Total control.')
    if not result['rows']:
        error('no item consumption rows were found.')
    if all(entry['value'] is not None for entry in result['rows']) and result['rows']:
        result['total'] = format(sum((Decimal(entry['value']) for entry in result['rows']), _ZERO), '.2f')
    result['valid'] = not result['errors']
    return result
