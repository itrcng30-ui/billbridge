"""Read-only comparison of IDS GSTR sales and a Tally sales snapshot.

Signed Tally amounts use debit negative and credit positive. No source files,
Tally settings, masters or vouchers are changed by this module.
SPDX-License-Identifier: MIT
"""
from __future__ import annotations

from collections import Counter, defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation
import re

from excel_import import (_amount, _date, _key, _records, _revenue_keys,
                          _sheet_rows, _short_bill, _string, _settlements,
                          settlement_key)


ZERO = Decimal('0')
TOLERANCE = Decimal('0.01')
FIELDS = ('gross', 'taxable', 'revenue', 'service_charges', 'cgst', 'sgst',
          'igst', 'cess', 'other_taxes')
HEADS = {'cgst': 'CGST', 'sgst': 'SGST', 'igst': 'IGST', 'cess': 'CESS',
         'other_taxes': 'Other Taxes'}
DETAIL_FIELDS = {'cgst': 'cgst', 'sgst': 'sgstutgst', 'igst': 'igst',
                 'cess': 'cessamount', 'other_taxes': 'othertaxes'}
SUMMARY_FIELDS = {'cgst': 'centraltax', 'sgst': 'stateuttax',
                  'igst': 'integratedtax', 'cess': 'cess',
                  'other_taxes': 'othertaxes'}


def _fmt(value):
    return None if value is None else format(value.quantize(Decimal('.01')), '.2f')


def _inside(value, period):
    return period['from'] <= value <= period['to']


def _snapshot_date(value):
    text = _string(value)
    if re.fullmatch(r'\d{8}', text):
        return datetime.strptime(text, '%Y%m%d').date().isoformat()
    return _date(value)


def _source_tables(path):
    sheets = _sheet_rows(path)
    details, summaries = [], []
    for sheet in sheets:
        details.extend(_records(sheet, {'modulecode', 'submodule', 'invoicenumber',
                       'invoicedate', 'taxablevalueofinvoice', 'invoicevalue'}))
        summaries.extend(r for r in _records(sheet, {'modulecode', 'submodule',
                         'billdate', 'invoice', 'invoicevalue', 'taxableamount'})
                         if _string(r.get('invoice')))
    if not details and not summaries:
        raise ValueError('Choose an IDS GSTR report with Tax Detailed or Tax Summary columns.')
    for r in details:
        if not _string(r.get('invoicenumber')):
            raise ValueError(f"{r['_sheet']} row {r['_row']}: invoice number is blank.")
        try:
            r['_date'] = _date(r.get('invoicedate'))
        except ValueError as error:
            raise ValueError(f"{r['_sheet']} row {r['_row']}: {error}") from error
    for r in summaries:
        try:
            r['_date'] = _date(r.get('billdate'))
        except ValueError as error:
            raise ValueError(f"{r['_sheet']} row {r['_row']}: {error}") from error
    return details, summaries


def source_period(path):
    """Return inclusive ISO source dates; reject missing/invalid invoice dates."""
    details, summaries = _source_tables(path)
    days = [r['_date'] for r in details + summaries]
    if not days:
        raise ValueError('The source contains no dated invoices.')
    return {'from': min(days), 'to': max(days)}


def _is_service(record):
    return _key(record.get('itemdescription')) in {'staffcontribution', 'servicecharge', 'servicecharges'}


def _source_invoices(path):
    details, summaries = _source_tables(path)
    dg, sg = defaultdict(list), defaultdict(list)
    for r in details:
        dg[(_string(r['invoicenumber']), r['_date'], _string(r.get('modulecode')),
            _string(r.get('submodule')))].append(r)
    for r in summaries:
        sg[(_string(r['invoice']), r['_date'], _string(r.get('modulecode')),
            _string(r.get('submodule')))].append(r)
    invoices = []
    for key in sorted(set(dg) | set(sg), key=lambda k: (k[1], k[0])):
        invoice, day, module, outlet = key
        dr, sr = dg[key], sg[key]
        reasons = [e for r in dr + sr for e in r.get('_errors', [])]
        values = {k: None for k in FIELDS}
        if len(sr) != 1:
            reasons.append('A single Tax Summary control row is required for this invoice.')
        if not dr:
            reasons.append('Detailed revenue/tax rows are missing for this invoice.')
        try:
            if dr:
                headers = {_amount(r.get('invoicevalue'), True) for r in dr}
                if len(headers) != 1:
                    reasons.append('Repeated invoice values disagree; they cannot be summed.')
                values['gross'] = next(iter(headers)) if len(headers) == 1 else None
                values['taxable'] = sum((_amount(r.get('taxablevalueofinvoice'), True) for r in dr), ZERO)
                values['service_charges'] = sum((_amount(r.get('taxablevalueofinvoice'), True) for r in dr if _is_service(r)), ZERO)
                for field, column in DETAIL_FIELDS.items():
                    values[field] = sum((_amount(r.get(column)) for r in dr), ZERO)
            elif len(sr) == 1:
                values['gross'] = _amount(sr[0].get('invoicevalue'), True)
                values['taxable'] = _amount(sr[0].get('taxableamount'), True)
                for field, column in SUMMARY_FIELDS.items():
                    values[field] = _amount(sr[0].get(column))
            if values['taxable'] is not None and values['service_charges'] is not None:
                values['revenue'] = values['taxable'] - values['service_charges']
            if len(sr) == 1:
                controls = {'gross': _amount(sr[0].get('invoicevalue'), True),
                            'taxable': _amount(sr[0].get('taxableamount'), True)}
                controls.update({k: _amount(sr[0].get(c)) for k, c in SUMMARY_FIELDS.items()})
                for field, expected in controls.items():
                    if values[field] is not None and abs(values[field] - expected) > TOLERANCE:
                        reasons.append(f'Detailed {field} differs from Tax Summary.')
            if all(values[k] is not None for k in ('gross', 'taxable') + tuple(HEADS)):
                calculated = values['taxable'] + sum((values[k] for k in HEADS), ZERO)
                if abs(calculated - values['gross']) > TOLERANCE:
                    reasons.append('Taxable value plus taxes does not equal the invoice value.')
        except (ValueError, InvalidOperation) as error:
            reasons.append(f'Invalid source amount: {error}')
        invoices.append({'invoice': invoice, 'date': day, 'module': module,
                         'outlet': outlet, '_detail': dr, '_values': values,
                         'source_rows': [{'sheet': r['_sheet'], 'row': r['_row']} for r in dr],
                         'summary_rows': [{'sheet': r['_sheet'], 'row': r['_row']} for r in sr],
                         'reasons': reasons})
    duplicates = Counter(x['invoice'] for x in invoices)
    for x in invoices:
        x['source_duplicate'] = duplicates[x['invoice']] > 1
    return invoices


def _configuration(profile, mappings):
    cfg = dict(profile.get('reconciliation', {}))
    cfg.update(mappings or {})
    known = {_string(x.get('name')) if isinstance(x, dict) else _string(x)
             for x in profile.get('ledgers', [])}
    services = set(cfg.get('service_charge_ledgers', []))
    for key, ledger in profile.get('sales_description_map', {}).items():
        if _key(key) in {'staffcontribution', 'servicecharge', 'servicecharges'}:
            services.add(ledger)
    for key, ledger in cfg.get('revenue', {}).items():
        parts = key.split(' / ')
        if len(parts) == 4 and _key(parts[2]) in {'staffcontribution', 'servicecharge', 'servicecharges'}:
            services.add(ledger)
    cfg['_services'] = services
    cfg['_discounts'] = set(cfg.get('discount_ledgers', []))
    taxes = dict(cfg.get('taxes', {}))
    for field, head in HEADS.items():
        if head not in taxes:
            exact = [x for x in known if _key(x) == _key(head)]
            if len(exact) == 1:
                taxes[head] = exact[0]
    cfg['taxes'] = taxes
    if not cfg.get('roundoff'):
        exact = [x for x in known if _key(x) == 'roundoff']
        if len(exact) == 1:
            cfg['roundoff'] = exact[0]
    return cfg


class _Classifier:
    def __init__(self, snapshot, config):
        self.ledgers = {_string(x.get('name')): x for x in snapshot.get('ledgers', []) if isinstance(x, dict)}
        self.groups = {_key(x.get('name')): _string(x.get('parent')) for x in snapshot.get('groups', []) if isinstance(x, dict)}
        self.config = config
        self.tax_ledgers = defaultdict(set)
        for field, head in HEADS.items():
            name = config.get('taxes', {}).get(head)
            if name:
                self.tax_ledgers[name].add(field)
        aliases = {'sgstutgst': 'sgst', 'statetax': 'sgst', 'centraltax': 'cgst',
                   'integratedtax': 'igst', 'cess': 'cess', 'cgst': 'cgst',
                   'sgst': 'sgst', 'igst': 'igst'}
        for name, record in self.ledgers.items():
            head = aliases.get(_key(record.get('duty_head')))
            if head:
                self.tax_ledgers[name].add(head)

    def ancestry(self, ledger):
        record = self.ledgers.get(ledger)
        if record is None or not _string(record.get('parent')):
            return set(), False
        current, seen = _string(record['parent']), set()
        while current:
            key = _key(current)
            if key in seen:
                return seen, False
            seen.add(key)
            if key in {'salesaccounts', 'sundrydebtors', 'cashinhand', 'bankaccounts',
                       'bankodac', 'bankod', 'indirectexpenses', 'directexpenses',
                       'indirectincomes', 'directincomes', 'dutiesandtaxes',
                       'currentassets', 'currentliabilities', 'sundrycreditors',
                       'loansliability', 'securedloans', 'unsecuredloans',
                       'capitalaccount', 'fixedassets', 'branchdivisions', 'reservesandsurplus'}:
                return seen, True
            if key in {'primary', 'profitlossac'}:
                return seen, True
            if key not in self.groups:
                return seen, False
            current = self.groups[key]
        return seen, True

    def classify(self, ledger, party):
        roles = []
        if ledger in self.tax_ledgers:
            roles += list(self.tax_ledgers[ledger])
        if ledger in self.config['_discounts']:
            roles.append('discount')
        if ledger == self.config.get('roundoff'):
            roles.append('roundoff')
        if ledger in self.config['_services']:
            roles.append('service')
        ancestry, valid = self.ancestry(ledger)
        if not roles and 'salesaccounts' in ancestry:
            roles.append('revenue')
        settlements = set(self.config.get('settlement', {}).values())
        if not roles and (ledger == party or ledger in settlements or ancestry & {'sundrydebtors', 'cashinhand', 'bankaccounts', 'bankodac', 'bankod'}):
            roles.append('party')
        if len(set(roles)) > 1:
            return 'unknown', 'Conflicting ledger mappings: ' + ledger
        if roles:
            return roles[0], ''
        if valid:
            return 'other', ''
        return 'unknown', 'Ledger group is unknown: ' + ledger


def _tally_values(voucher, classifier):
    totals = defaultdict(lambda: ZERO)
    roles_seen, party_debits, party_credits, posting_balance = set(), ZERO, ZERO, ZERO
    reasons, unknown, other = [], [], []
    for entry in voucher.get('entries', []):
        ledger = _string(entry.get('ledger'))
        try:
            amount = _amount(entry.get('amount'), True)
        except (ValueError, InvalidOperation) as error:
            reasons.append(f'Invalid Tally amount for {ledger}: {error}')
            continue
        role, reason = classifier.classify(ledger, _string(voucher.get('party')))
        posting_balance += amount
        totals[role] += amount
        roles_seen.add(role)
        if role == 'party':
            party_debits += -min(amount, ZERO)
            party_credits += max(amount, ZERO)
        if role == 'unknown' and amount:
            unknown.append(ledger)
            reasons.append(reason)
        elif role == 'other' and amount:
            other.append({'ledger': ledger, 'amount': _fmt(amount)})
    taxable = totals['revenue'] + totals['service'] + totals['discount']
    values = {'gross': party_debits, 'taxable': taxable,
              'revenue': totals['revenue'] + totals['discount'],
              'service_charges': totals['service'],
              **{k: totals[k] for k in HEADS},
              'gross_revenue': totals['revenue'], 'discount': -totals['discount'],
              'roundoff': totals['roundoff'], 'party_credits': party_credits,
              'posting_balance': posting_balance}
    if abs(posting_balance) > TOLERANCE:
        reasons.append('Tally voucher posting lines do not balance: ' + _fmt(posting_balance))
    if 'party' not in roles_seen:
        reasons.append('No identified party or settlement posting line is available to compare the bill total.')
        values['gross'] = None
    if unknown or any('Invalid Tally amount' in reason for reason in reasons):
        for field in FIELDS:
            values[field] = None
    if not voucher.get('entries'):
        reasons.append('Tally voucher has no posting lines to compare.')
        values = {field: None for field in values}
    return values, list(dict.fromkeys(reasons)), unknown, other


def _payment_index(path):
    if not path:
        return {}, [], []
    bills, cancelled = _settlements(_sheet_rows(path))
    result = defaultdict(list)
    for bill in bills:
        if bill['classification'] == 'direct':
            result[(bill['outlet'], _short_bill(bill['short_bill']), bill['date'])].append(bill)
    return result, bills, cancelled


def reconcile_sales(gstr_path, profile, snapshot, payment_path='', mappings=None, native_xml_path=''):
    """Return JSON-safe source rows, Tally-only rows and separate money differences.

    ``snapshot`` is a read-only sales_snapshot result. ``mappings`` accepts
    revenue, taxes, settlement, roundoff, service_charge_ledgers and an explicit
    discount_ledgers list. Only that list reduces Tally net revenue. GSTR has
    net taxable sales; discounts are displayed separately, never invented.
    """
    profile, snapshot = profile or {}, snapshot or {}
    if profile.get('company') and snapshot.get('company') and profile['company'] != snapshot['company']:
        raise ValueError('The selected Tally company differs from the comparison profile.')
    invoices = _source_invoices(gstr_path)
    if not invoices:
        raise ValueError('The source contains no invoices.')
    period = {'from': min(x['date'] for x in invoices), 'to': max(x['date'] for x in invoices)}
    cfg = _configuration(profile or {}, mappings)
    native = None
    if native_xml_path:
        from ids_native_xml import read_ids_xml
        native = read_ids_xml(native_xml_path)
    classifier = _Classifier(snapshot or {}, cfg)
    payment_index, bills, cancelled = _payment_index(payment_path)
    vouchers, outside, ignored = [], [], []
    for index, original in enumerate((snapshot or {}).get('vouchers', [])):
        v = dict(original)
        if _string(v.get('kind', 'Sales')).casefold() != 'sales':
            ignored.append({'reason': 'Not a Sales voucher', 'voucher_number': v.get('voucher_number', '')})
            continue
        try:
            v['_date'] = _snapshot_date(v.get('date'))
        except ValueError as error:
            raise ValueError(f"Tally voucher {_string(v.get('voucher_number'))}: invalid date.") from error
        v['_index'] = index
        if not _inside(v['_date'], period):
            outside.append(v)
        elif v.get('cancelled') or v.get('optional'):
            ignored.append({'reason': 'Cancelled or optional', 'voucher_number': v.get('voucher_number', '')})
        else:
            vouchers.append(v)
    index = defaultdict(list)
    for v in vouchers:
        for identifier in {_string(v.get('voucher_number')), _string(v.get('reference'))} - {''}:
            index[identifier].append(v)
    used, used_payments, rows = set(), set(), []
    coverage_complete = True
    if snapshot.get('date_from') and snapshot.get('date_to'):
        coverage_complete = (_snapshot_date(snapshot['date_from']) <= period['from'] and
                             _snapshot_date(snapshot['date_to']) >= period['to'])
    for source in invoices:
        public = {k: v for k, v in source.items() if not k.startswith('_')}
        values, candidates = source['_values'], index.get(source['invoice'], [])
        public.update({'source': {k: _fmt(v) for k, v in values.items()},
                       'source_issues': list(source.get('reasons',[])),
                       'tally': None, 'differences': {k: None for k in FIELDS},
                       'tally_candidates': [{'voucher_number': x.get('voucher_number', ''),
                                             'reference': x.get('reference', ''), 'date': x['_date'],
                                             'party': x.get('party', '')} for x in candidates],
                       'payment': None, 'unclassified_ledgers': [], 'other_tally_lines': []})
        reasons = public['reasons']
        payment_matches = []
        if source['module'].upper() == 'POS':
            payment_matches = payment_index.get((source['outlet'].upper(), _short_bill(source['invoice']), source['date']), [])
            if not payment_path and native is not None:
                from xml_pos_payments import xml_pos_payment
                bill=xml_pos_payment(native,source['invoice'],source['date'],values.get('gross'),mappings or{},profile)
                if bill.get('xml_proof'):payment_matches=[bill]
                else:reasons.extend(bill['errors'])
        if len(payment_matches) == 1:
            p = payment_matches[0]
            used_payments.add(id(p))
            public['payment'] = {'net': _fmt(p['net']), 'rows': p['rows'], 'sheet': p['sheet'],
                                 'payments': [{**x, 'amount': _fmt(x['amount']), 'ledger': x.get('ledger','')if p.get('xml_proof')else cfg.get('settlement', {}).get(settlement_key(x), '')} for x in p['payments']],
                                 'errors': p['errors'],'source_kind':'IDS XML'if p.get('xml_proof')else'Payment report'}
        elif len(payment_matches) > 1:
            reasons.append('More than one settlement bill has this outlet, bill number and date.')
        if source['source_duplicate']:
            public['status'] = 'Duplicate in source'
            reasons.append('The full invoice ID appears with multiple source dates or modules.')
            used.update(x['_index'] for x in candidates)
        elif not candidates:
            public['status'] = 'Missing in Tally' if coverage_complete else 'Cannot compare'
            reasons.append('No matching full invoice ID in the selected Tally period.' if coverage_complete else 'The Tally snapshot does not cover the complete source period.')
        elif len(candidates) > 1:
            public['status'] = 'Duplicate in Tally'
            reasons.append('Multiple Tally Sales vouchers contain this full invoice ID.')
            used.update(x['_index'] for x in candidates)
        else:
            v = candidates[0]
            used.add(v['_index'])
            tv, tr, unknown, other = _tally_values(v, classifier)
            if v.get('gst_uncertain') is True or v.get('gst_excluded') is True:
                tr.append('Tally marks this Sales voucher GST uncertain or excluded. Balanced accounting does not establish a complete GST entry.')
            reasons.extend(tr)
            public['tally'] = {k: _fmt(amount) for k, amount in tv.items()}
            public['party'] = v.get('party', '')
            public['unclassified_ledgers'], public['other_tally_lines'] = unknown, other
            diffs = {k: tv[k] - values[k] if tv.get(k) is not None and values.get(k) is not None else None for k in FIELDS}
            public['differences'] = {k: _fmt(amount) for k, amount in diffs.items()}
            meaningful = {k: d for k, d in diffs.items() if d is not None and abs(d) > TOLERANCE}
            source_errors = bool(source['reasons'])
            payment_errors = len(payment_matches) > 1 or bool(public['payment'] and public['payment']['errors'])
            if v['_date'] != source['date']:
                public['status'] = 'Date differs'
                reasons.append(f"Tally date {v['_date']} differs from source date {source['date']}.")
            elif source_errors or payment_errors or tr or any(diffs[k] is None for k in FIELDS):
                public['status'] = 'Cannot compare'
            elif meaningful and (source['module'].upper() == 'FOM' or
                                 source['module'].upper() == 'POS' and abs(diffs['gross'])>1):
                public['status'] = 'Needs full folio' if source['module'].upper()=='FOM' else 'Differences'
                # A small gross difference alone is not evidence of rounding.
                # Require the exact IDS bill/date and its own balanced amounts.
                native_rounding = False
                if (native is not None and set(meaningful) == {'gross'} and
                        all(diffs[k] == ZERO for k in FIELDS if k != 'gross') and
                        abs(diffs['gross']) <= Decimal('2.00') and
                        all(payment['net'] is not None and payment['net']==tv['gross'] for payment in payment_matches) and
                        diffs['gross'] == tv['roundoff'] and not other and
                        not tv['party_credits'] and not tv['discount']):
                    from ids_native_xml import match_ids_reference
                    evidence = match_ids_reference(native, source['invoice'], source['date'],
                                                   values['gross'],
                                                   {head: values[field] for field, head in HEADS.items()},
                                                   cfg['taxes'])
                    native_rounding = bool(evidence.get('status') == 'Matched' and
                        evidence.get('narration_applied') and not evidence.get('issues') and
                        not any(evidence.get('repairs', {}).values()) and
                        Decimal(evidence['debit_total']) + min(ZERO, Decimal(evidence['ledger_amounts'].get(cfg.get('roundoff'), '0'))) == tv['gross'] and
                        Decimal(evidence['ledger_amounts'].get(cfg.get('roundoff'), '0')) == tv['roundoff'] and
                        all(Decimal(x['difference']) == ZERO for x in evidence['tax_comparisons'].values()))
                    if native_rounding:
                        public['roundoff_source'] = {'path': native['path'], 'sha256': native['sha256'],
                                                    'reference': source['invoice'], 'date': source['date']}
                if native_rounding:
                    public['status'] = 'Matched with round-off'
                    reasons.append(f'IDS XML confirms the final bill total and round-off {_fmt(diffs["gross"])}. GSTR revenue and every tax amount match Tally exactly.')
                elif source['module'].upper()=='FOM':
                    reasons.append('Front-office GSTR values may be residual after room transfers or advances. Check the complete folio and clearing entries.')
            elif not meaningful:
                public['status'] = 'Matched'
            elif set(meaningful) == {'gross'} and source['module'].upper() == 'POS':
                delta = diffs['gross']
                payment = payment_matches[0] if len(payment_matches) == 1 else None
                accounted = abs(delta - tv['roundoff']) <= TOLERANCE
                payment_agrees = payment is None or (payment['net'] is not None and abs(payment['net'] - tv['gross']) <= TOLERANCE)
                if abs(delta) <= Decimal('1.00') and accounted and payment_agrees:
                    public['status'] = 'Matched with round-off'
                    reasons.append(f'Invoice/payment rounding difference {_fmt(delta)} is recorded in Tally round-off.')
                else:
                    public['status'] = 'Differences'
            else:
                public['status'] = 'Differences'
            if tv.get('discount'):
                reasons.append('Tally shows a separate discount. IDS GSTR provides net taxable sales; the gross/discount presentation cannot be independently checked here.')
            if other:
                reasons.append('Additional Tally posting lines are shown separately and have not been treated as sales or discounts.')
        rows.append(public)
    tally_only = []
    for v in vouchers:
        if v['_index'] in used:
            continue
        tv, reasons, unknown, other = _tally_values(v, classifier)
        tally_only.append({'invoice': _string(v.get('voucher_number')) or _string(v.get('reference')),
                           'date': v['_date'], 'reference': v.get('reference', ''),
                           'party': v.get('party', ''), 'status': 'Tally only',
                           'tally': {k: _fmt(value) for k, value in tv.items()},
                           'reasons': reasons, 'unclassified_ledgers': unknown,
                           'other_tally_lines': other})
    counts = Counter(r['status'] for r in rows)
    source_totals = {k: _fmt(sum((x['_values'][k] for x in invoices if x['_values'][k] is not None), ZERO)) if all(x['_values'][k] is not None for x in invoices) else None for k in FIELDS}
    summary = {'source_invoices': len(rows), 'tally_sales_in_period': len(vouchers),
               'matched': counts['Matched'], 'matched_with_roundoff': counts['Matched with round-off'],
               'differences': counts['Differences'], 'needs_full_folio': counts['Needs full folio'],
               'missing_in_tally': counts['Missing in Tally'], 'cannot_compare': counts['Cannot compare'],
               'duplicate_in_tally': counts['Duplicate in Tally'], 'duplicate_in_source': counts['Duplicate in source'],
               'date_conflicts': counts['Date differs'], 'tally_only': len(tally_only),
               'outside_period_excluded': len(outside), 'cancelled_optional_excluded': len(ignored),
               'status_counts': dict(counts), 'source_totals': source_totals,
               'tally_total_sales_net': None, 'snapshot_covers_source_period': coverage_complete,
               'source_payment_matches': len(used_payments), 'cancelled_reprints': len(cancelled)}
    # This total covers every active Sales voucher in period, not only source matches.
    all_values = [_tally_values(v, classifier)[0] for v in vouchers]
    summary['tally_totals'] = {k: _fmt(sum((v[k] for v in all_values if v[k] is not None), ZERO)) if all(v[k] is not None for v in all_values) else None for k in FIELDS}
    summary['tally_total_sales_net'] = summary['tally_totals']['taxable']
    def scope_totals(selected, side):
        result = {}
        for field in FIELDS:
            values = [(row.get(side) or {}).get(field) for row in selected]
            result[field] = _fmt(sum((Decimal(value) for value in values if value is not None), ZERO)) if all(value is not None for value in values) else None
        return result
    linked = [row for row in rows if row['tally'] is not None]
    matched = [row for row in rows if row['status'] in {'Matched', 'Matched with round-off'}]
    summary.update({'linked_invoices': len(linked), 'matched_invoices': len(matched),
                    'linked_source_totals': scope_totals(linked, 'source'),
                    'linked_tally_totals': scope_totals(linked, 'tally'),
                    'matched_source_totals': scope_totals(matched, 'source'),
                    'matched_tally_totals': scope_totals(matched, 'tally'),
                    'net_sales_basis': True,
                    'configured_discount_ledgers': sorted(cfg['_discounts']),
                    'configured_service_charge_ledgers': sorted(cfg['_services'])})
    missing_groups = defaultdict(list)
    for row in rows:
        if row['status'] == 'Missing in Tally':
            missing_groups[row['date']].append(row)
    summary['missing_by_date'] = {day: {'count': len(selected), 'source_totals': scope_totals(selected, 'source')}
                                  for day, selected in sorted(missing_groups.items())}
    unmatched_payments = [{'date': x['date'], 'outlet': x['outlet'], 'short_bill': x['short_bill'],
                           'net': _fmt(x['net']), 'classification': x['classification'],
                           'rows': x['rows'], 'sheet': x['sheet']} for x in bills if id(x) not in used_payments]
    return {'period': period, 'tolerance': _fmt(TOLERANCE), 'summary': summary,
            'rows': rows, 'tally_only': tally_only, 'unmatched_payments': unmatched_payments,
            'notes': ['All amounts are compared within 0.01 per head; differences are Tally minus IDS.',
                      'Repeated GSTR invoice values are headers and are counted once per invoice.',
                      'Tally taxable sales include classified sales and configured service charges, adjusted only by configured discount ledgers.',
                      'All Tally sales and all GSTR bills are different populations. Linked and matched totals use only their explicitly stated invoice scopes.',
                      'Tally-only vouchers and room-transfer settlements are reported separately; no entries are created.']}
