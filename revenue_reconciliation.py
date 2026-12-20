"""Separate read-only bill-wise controls for IDS front-office revenue reports.

Full folio charges may clear earlier POS postings. They are not added to GSTR
net sales or substituted for the original GSTR comparison.
SPDX-License-Identifier: MIT
"""
from __future__ import annotations

from collections import Counter, defaultdict
from copy import deepcopy
from decimal import Decimal
import re

from ids_revenue import inspect_revenue
from reconciliation import (_Classifier, _configuration, _fmt, _snapshot_date,
                            _tally_values, TOLERANCE, ZERO)


CONTROL_FIELDS = ('net_amount', 'gross', 'revenue', 'service_charges', 'cgst',
                  'sgst', 'advances', 'paidout', 'vat', 'others')


def _short(value):
    match = re.search(r'(\d+)$', str(value or '').strip())
    return str(int(match.group(1))) if match else ''


def _verified_tally_fom_id(value):
    # Read an existing identifier only. No prefix or identifier is constructed.
    return bool(re.fullmatch(r'[^\s]*FMBIL\d+', str(value or '').strip(), re.I))


def _source_values(bill):
    amounts = {key: Decimal(value) for key, value in bill['amounts'].items()}
    values = dict(amounts)
    values['gross'] = amounts['net_amount'] - amounts['advances']
    values['revenue'] = sum((amounts[key] for key in ('room_rev', 'fnb_rev', 'plan_rev', 'misc_rev')), ZERO)
    values['service_charges'] = amounts['scn']
    return values


def _voucher_values(voucher, classifier, config):
    original, reasons, unknown, other = _tally_values(voucher, classifier)
    room_ledgers = set(config.get('room_advance_ledgers', []))
    credit, debit = ZERO, ZERO
    tax_parts = {head + '_' + side: ZERO for head in ('cgst', 'sgst') for side in ('credit', 'debit')}
    for entry in voucher.get('entries', []):
        amount = Decimal(entry['amount'])
        if entry.get('ledger') in room_ledgers:
            credit += max(amount, ZERO)
            debit += -min(amount, ZERO)
        for head in classifier.tax_ledgers.get(entry.get('ledger'), set()):
            if head in ('cgst', 'sgst'):
                tax_parts[head + '_credit'] += max(amount, ZERO)
                tax_parts[head + '_debit'] += -min(amount, ZERO)
    revenue, gross = original.get('revenue'), original.get('gross')
    values = {'net_amount': None if gross is None else gross - debit,
              'gross': gross,
              'revenue': None if revenue is None or original.get('roundoff') is None else revenue + credit + original['roundoff'],
              'recognized_revenue': revenue,
              'service_charges': original.get('service_charges'),
              'cgst': original.get('cgst'), 'sgst': original.get('sgst'),
              'advances': -debit, 'paidout': ZERO, 'vat': ZERO, 'others': ZERO,
              'room_advance_credit': credit, 'room_advance_debit': debit,
              'roundoff': original.get('roundoff'), 'posting_balance': original.get('posting_balance'), **tax_parts}
    if original.get('igst') or original.get('cess') or original.get('other_taxes'):
        reasons.append('This front-office layout has no separate IGST/CESS/other-tax columns; check the original tax report.')
    if other:
        reasons.append('Additional Tally posting lines need an explicit bill-wise classification.')
    return values, reasons, unknown, other


def _totals(rows, side):
    result = {}
    for key in CONTROL_FIELDS:
        values = [(row.get(side) or {}).get(key) for row in rows]
        result[key] = _fmt(sum((Decimal(value) for value in values if value is not None), ZERO)) if all(value is not None for value in values) else None
    return result


def attach_revenue_check(report, path, profile, snapshot, mappings=None):
    """Return an enriched copy; never replace primary GSTR statuses or totals.

    Configure ``room_advance_ledgers`` explicitly to recognize both debit
    advances and credit room clearing. Discounts and service charges use the
    same explicit configuration as the primary comparison. A matching charge
    control includes clearing credits and does not assert recognized revenue
    equals the full front-office bill charges.
    """
    result = deepcopy(report)
    profile, snapshot = profile or {}, snapshot or {}
    if profile.get('company') and snapshot.get('company') and profile['company'] != snapshot['company']:
        raise ValueError('The selected Tally company differs from the bill-wise comparison profile.')
    parsed = inspect_revenue(path)
    config = _configuration(profile, mappings)
    classifier = _Classifier(snapshot, config)
    source_period = parsed.get('period', {})
    primary_period = result.get('period', {})
    period = {'from': primary_period.get('from', source_period.get('date_from', '')),
              'to': primary_period.get('to', source_period.get('date_to', ''))}
    if not period['from'] or not period['to']:
        raise ValueError('A valid comparison period is required.')
    bill_by_short = defaultdict(set)
    primary_by_id = defaultdict(list)
    for row in result.get('rows', []):
        if row.get('module', '').upper() == 'FOM' and row.get('outlet', '').upper() == 'BIL':
            identifier = row.get('invoice', '')
            if identifier and _short(identifier):
                bill_by_short[(_short(identifier), row['date'])].add(identifier)
                primary_by_id[identifier].append(row)
    vouchers, tally_by_id = [], defaultdict(list)
    for index, original in enumerate(snapshot.get('vouchers', [])):
        if str(original.get('kind', 'Sales')).casefold() != 'sales' or original.get('cancelled') or original.get('optional'):
            continue
        v = dict(original)
        v['_date'], v['_index'] = _snapshot_date(v.get('date')), index
        if not period['from'] <= v['_date'] <= period['to']:
            continue
        vouchers.append(v)
        for identifier in {str(v.get('voucher_number') or '').strip(), str(v.get('reference') or '').strip()} - {''}:
            tally_by_id[identifier].append(v)
            if _verified_tally_fom_id(identifier):
                bill_by_short[(_short(identifier), v['_date'])].add(identifier)
    coverage_complete = True
    if snapshot.get('date_from') and snapshot.get('date_to'):
        coverage_complete = (_snapshot_date(snapshot['date_from']) <= period['from'] and
                             _snapshot_date(snapshot['date_to']) >= period['to'])
    rows, outside, used_tally, used_primary = [], [], set(), set()
    duplicate_keys = Counter((x['short_bill'], x['date']) for x in parsed.get('bills', []))
    for bill in parsed.get('bills', []):
        if not period['from'] <= bill['date'] <= period['to']:
            outside.append(bill)
            continue
        source = _source_values(bill)
        identifiers = sorted(bill_by_short.get((_short(bill['short_bill']), bill['date']), set()))
        row = {'invoice': identifiers[0] if len(identifiers) == 1 else 'Bill ' + bill['short_bill'],
               'short_bill': bill['short_bill'], 'date': bill['date'],
               'status': '', 'source': {k: _fmt(v) for k, v in source.items()},
               'tally': None, 'differences': {k: None for k in CONTROL_FIELDS},
               'reasons': list(bill.get('errors', [])), 'source_rows': bill.get('source_rows', []),
               'sheet': bill.get('sheet', ''), 'verified_full_ids': identifiers,
               'room_advance_credit': None, 'room_advance_debit': None,
               'settlements': deepcopy(bill.get('settlements', [])),
               'revenue_basis': 'Full front-office charges include room-clearing credits and round-off. Recognized sales are displayed separately.',
               'gstr_present': bool(len(identifiers) == 1 and primary_by_id.get(identifiers[0]))}
        reasons = row['reasons']
        if duplicate_keys[(bill['short_bill'], bill['date'])] > 1:
            row['status'] = 'Duplicate in bill-wise report'
            reasons.append('The short bill number and date appear more than once.')
        elif len(identifiers) != 1:
            row['status'] = 'Cannot link'
            reasons.append('No unique verified full FOM/BIL invoice ID was found in GSTR or Tally. No invoice prefix has been assumed.')
        else:
            identifier = identifiers[0]
            candidates = tally_by_id.get(identifier, [])
            if not candidates:
                row['status'] = 'Missing in Tally' if coverage_complete else 'Cannot compare'
                reasons.append('No matching Sales voucher in the selected Tally period.' if coverage_complete else 'The Tally snapshot does not cover the full comparison period.')
            elif len(candidates) != 1:
                row['status'] = 'Duplicate in Tally'
                reasons.append('Multiple Tally Sales vouchers contain this full invoice ID.')
            else:
                voucher = candidates[0]
                used_tally.add(voucher['_index'])
                values, tally_reasons, unknown, other = _voucher_values(voucher, classifier, config)
                reasons.extend(tally_reasons)
                row.update({'tally': {k: _fmt(v) for k, v in values.items()},
                            'party': voucher.get('party', ''), 'unclassified_ledgers': unknown,
                            'other_tally_lines': other,
                            'room_advance_credit': _fmt(values['room_advance_credit']),
                            'room_advance_debit': _fmt(values['room_advance_debit'])})
                differences = {k: values[k] - source[k] if values.get(k) is not None else None for k in CONTROL_FIELDS}
                row['differences'] = {k: _fmt(v) for k, v in differences.items()}
                missing_room_config = not config.get('room_advance_ledgers') and (source['fnb_rev'] or source['advances'] or (values.get('gross') is not None and values.get('revenue') is not None and values['gross'] - values['revenue'] - (values.get('service_charges') or ZERO) - (values.get('cgst') or ZERO) - (values.get('sgst') or ZERO) > TOLERANCE))
                if voucher['_date'] != bill['date']:
                    row['status'] = 'Date differs'
                    reasons.append('Tally and bill-wise dates differ.')
                elif not parsed.get('valid', False) or not bill.get('valid', False) or tally_reasons or any(v is None for v in differences.values()):
                    row['status'] = 'Cannot compare'
                    if not parsed.get('valid', False):
                        reasons.append('The bill-wise report has invalid source controls; check its errors before comparison.')
                elif missing_room_config:
                    row['status'] = 'Cannot compare'
                    reasons.append('Confirm the existing room-advance/room-clearing ledger in private mappings.')
                elif source['others'] or source['paidout'] or source['vat']:
                    row['status'] = 'Needs settlement review'
                    reasons.append('Non-zero Others, Paidout or VAT requires its explicit accounting breakdown; no offset has been assumed.')
                elif any(abs(v) > TOLERANCE for v in differences.values()):
                    row['status'] = 'Differences'
                else:
                    row['status'] = 'Bill-wise controls matched'
                    reasons.append('Full bill charges, taxes, advances and settlement totals agree within 0.01. Room-clearing credits are not counted as new recognized revenue.')
            for primary in primary_by_id.get(identifier, []):
                if primary.get('date') == bill['date']:
                    used_primary.add((identifier, primary['date']))
                    gs = primary.get('source') or {}
                    row['gstr_tax_comparison'] = {
                        'cgst': gs.get('cgst'), 'sgst': gs.get('sgst'),
                        'status': 'Cannot compare',
                        'note': 'The full front-office tax control is separate from GSTR residual tax. Check all tax-ledger adjustments before concluding tax agrees.'}
                    if row['tally'] and all(gs.get(h) is not None and row['tally'].get(h) is not None for h in ('cgst', 'sgst')):
                        tax_diffs = {h: Decimal(row['tally'][h]) - Decimal(gs[h]) for h in ('cgst', 'sgst')}
                        row['gstr_tax_comparison'].update({h + '_difference': _fmt(v) for h, v in tax_diffs.items()})
                        row['gstr_tax_comparison']['status'] = 'GSTR tax agrees' if all(abs(v) <= TOLERANCE for v in tax_diffs.values()) else 'Needs tax-ledger adjustments check'
                    primary['billwise'] = row
                    if row['status'] == 'Bill-wise controls matched':
                        primary['status_explanation'] = ('Full bill controls match; GSTR tax difference still needs checking.'
                            if row['gstr_tax_comparison']['status'] == 'Needs tax-ledger adjustments check'
                            else 'Bill-wise controls matched. The original GSTR comparison and net-tax differences remain separate.')
        rows.append(row)
    counts = Counter(row['status'] for row in rows)
    linked = [r for r in rows if r['tally'] is not None]
    matched = [r for r in rows if r['status'] == 'Bill-wise controls matched']
    summary = {'bills': len(rows), 'matched': len(matched),
               'missing': counts['Missing in Tally'], 'unlinked': counts['Cannot link'],
               'needs_review': sum(v for k, v in counts.items() if k not in {'Bill-wise controls matched', 'Missing in Tally', 'Cannot link'}),
               'differences': counts['Differences'], 'status_counts': dict(counts),
               'source_totals': _totals(rows, 'source'),
               'linked_source_totals': _totals(linked, 'source'),
               'linked_tally_totals': _totals(linked, 'tally'),
               'matched_source_totals': _totals(matched, 'source'),
               'matched_tally_totals': _totals(matched, 'tally'),
               'linked_bills': len(linked), 'gstr_present': sum(r['gstr_present'] for r in rows),
               'not_in_gstr': sum(not r['gstr_present'] for r in rows),
               'outside_period_excluded': len(outside),
               'snapshot_covers_period': coverage_complete,
               'primary_gstr_rows_enriched': len(used_primary)}
    summary['gstr_tax_adjustment_checks'] = sum(r.get('gstr_tax_comparison', {}).get('status') == 'Needs tax-ledger adjustments check' for r in rows)
    result['billwise'] = {'period': period, 'source_period': source_period,
                         'rows': rows, 'summary': summary,
                         'controls': {'valid': parsed.get('valid', False),
                                      'daily_controls': parsed.get('daily_controls', []),
                                      'grand_control': parsed.get('grand_control'),
                                      'errors': parsed.get('errors', [])},
                         'source': str(path), 'tolerance': _fmt(TOLERANCE),
                         'notes': ['This is a separate full front-office bill control, not another population of recognized sales to add to GSTR.',
                                   'Verified full invoice identifiers come only from GSTR or Tally with matching short number and date.',
                                   'Charge control = recognized net sales + configured room-clearing credits + round-off. SCN/service charges and tax heads are separate.',
                                   'Full bill tax is compared to the signed Tally tax net; Tally tax credits and debits are also displayed separately. This does not verify GSTR residual tax or missing journal offsets.',
                                   'Gross before advance = Net Amount minus signed Advances. Net settlement = Tally party debits minus configured advance debits.',
                                   'Bill-wise matching leaves original GSTR statuses, differences and summary totals unchanged.']}
    return result
