"""Explain one bill's current checks without editing reports or accounting.

SPDX-License-Identifier: MIT
"""
from decimal import Decimal, InvalidOperation
import re


AMOUNT_FIELDS = (
    ('revenue', 'Net sales'), ('service_charges', 'Service charge'),
    ('taxable', 'Taxable value'), ('cgst', 'CGST'), ('sgst', 'SGST'),
    ('igst', 'IGST'), ('cess', 'Cess'), ('other_taxes', 'Other taxes'),
    ('gross', 'Full bill total'),
)
TAX_FIELDS = {'cgst', 'sgst', 'igst', 'cess', 'other_taxes'}
CLEAN = {'Saved and matched', 'Matched', 'Matched with RoundOff',
         'Matched with round-off', 'Saved — approved adjustment','Saved — Tally tax retained'}


def _number(value):
    if value is None or value == '':
        return None
    try:
        value = Decimal(str(value))
        return value if value.is_finite() else None
    except (InvalidOperation, ValueError, TypeError):
        return None


def _money(value):
    amount = _number(value)
    return format(amount, '.2f') if amount is not None else None


def _texts(value):
    if isinstance(value, (list, tuple)):
        return [str(x).strip() for x in value if x is not None and str(x).strip()]
    return [str(value).strip()] if value else []


def _same_bill(row, reference, day):
    return (row.get('invoice', row.get('reference')) == reference
            and (not row.get('date') or row['date'] == day))


def _detail_source(details):
    """Current inspected source values are usable even before a Tally check."""
    details = details or {}
    rows = details.get('gstr_rows') or []
    summary = details.get('summary') or {}
    output = {key: None for key, _ in AMOUNT_FIELDS}
    controls = {'taxable': 'taxableamount', 'cgst': 'centraltax',
                'sgst': 'stateuttax', 'igst': 'integratedtax',
                'cess': 'cess', 'other_taxes': 'othertaxes', 'gross': 'invoicevalue'}
    fields = {'taxable': 'taxablevalueofinvoice', 'cgst': 'cgst',
              'sgst': 'sgstutgst', 'igst': 'igst', 'cess': 'cessamount',
              'other_taxes': 'othertaxes'}
    for key, control in controls.items():
        value = _number(summary.get(control))
        if value is None and rows:
            if key == 'gross':
                totals = {_number(row.get('values', {}).get('invoicevalue')) for row in rows}
                if len(totals) == 1:
                    value = next(iter(totals))
            elif key in fields:
                amounts = [_number(row.get('values', {}).get(fields[key])) for row in rows]
                if all(x is not None for x in amounts):
                    value = sum(amounts, Decimal(0))
        output[key] = _money(value)
    return output


def build_bill_guidance(result, reports, reference, day, details=None, mappings=None):
    """Return the reason, evidence and next steps for one full bill/date.

    This function performs no file reads, network requests or accounting writes.
    A saved result is trusted only when it is bound to the attached report hashes.
    Whole-bill differences never instruct a user to change an arbitrary item.
    """
    result = result or {}
    reports = reports or {}
    mappings = mappings or {}
    output = {'status': 'Check needed', 'needs_review': True,
              'headline': 'Check this month with Tally before deciding what to correct.',
              'issues': [], 'amounts': [], 'checked_at': result.get('checked_at', '')}
    seen = set()

    def issue(title, detail, next_step, review=True):
        identity = (title, detail)
        if identity in seen:
            return
        seen.add(identity)
        output['issues'].append({'title': title, 'detail': detail,
                                 'next_step': next_step, 'needs_review': review})

    source = _detail_source(details)
    actual = {}
    current_hashes = {role: report.get('sha256') for role, report in reports.items()
                      if isinstance(report, dict) and report.get('path')}
    proof = result.get('report_fingerprints')
    fresh = bool(result.get('checked_at') and current_hashes
                 and all(current_hashes.values()) and proof == current_hashes)
    matches = [row for row in (result.get('comparison') or {}).get('rows', [])
               if row.get('invoice') == reference and row.get('date') == day]
    states = [row for row in result.get('rows', [])
              if row.get('kind', 'Sales') == 'Sales'
              and row.get('invoice', row.get('reference')) == reference
              and row.get('date') == day]

    def amounts():
        for key, label in AMOUNT_FIELDS:
            a, b = _number(source.get(key)), _number(actual.get(key))
            output['amounts'].append({'field': key, 'label': label,
                                      'source': _money(a), 'tally': _money(b),
                                      'difference': _money(b-a) if a is not None and b is not None else None})
        output['amounts'].append({'field': 'roundoff', 'label': 'RoundOff in Tally',
                                  'source': None, 'tally': _money(actual.get('roundoff')),
                                  'difference': None})

    inspection_error = (details or {}).get('inspection_error')
    if inspection_error:
        issue('Report cannot open for editing', str(inspection_error),
              'Review the report-control problem shown here. Existing checked amounts remain available for reference; do not change an unrelated item to bypass this problem.')

    if not fresh:
        issue('Fresh Tally check needed',
              'There is no current Tally check for these attached reports. Previously saved amounts may belong to older files.',
              'Close this screen, choose Check with Tally, then reopen Correct bill data. Do not change amounts merely to match an old check.')
        amounts()
        return output
    if len(matches) != 1 or len(states) > 1:
        issue('Bill identity needs checking',
              'The last check has no unique comparison for this full bill number and date.',
              'Check the invoice number, date and duplicate source rows, then check the month again. No amount correction is suggested yet.')
        amounts()
        return output

    comp = matches[0]
    state = states[0] if states else {}
    source = {key: _money((comp.get('source') or {}).get(key)) for key, _ in AMOUNT_FIELDS}
    actual = comp.get('tally') or {}
    status = state.get('status') or comp.get('monthly_status') or comp.get('status', '')
    approved = status == 'Saved — approved adjustment'
    retained = status == 'Saved — Tally tax retained' and bool(comp.get('tally_tax_retained'))
    clean = status in CLEAN
    all_source = [_number(source.get(key)) for key, _ in AMOUNT_FIELDS]
    zero = bool(all_source) and all(x == 0 for x in all_source)
    saved = bool(actual or state.get('entries'))
    if not saved:
        saved = any(not v.get('cancelled') and not v.get('optional')
                    and v.get('date') == day
                    and reference in {v.get('reference'), v.get('voucher_number')}
                    for v in (result.get('sales_snapshot') or {}).get('vouchers', []))

    output['needs_review'] = False
    if zero and not saved:
        output.update(status='Zero-value bill', headline='All source amounts are zero. No financial entry is needed.')
        issue('Zero-value source bill', 'The GSTR bill contains no sales, tax or bill value.',
              'Keep it as a zero-value source record. Do not create a Sales or payment entry for zero.', False)
    elif retained:
        output.update(status='Tally tax retained',headline='Tally tax is confirmed; the bill total and RoundOff remain within the selected rule.')
        issue('Tally tax retained', ' '.join(_texts(state.get('notes'))),
              'Keep Tally tax and the original reports. Tax differences remain visible for checking; no source correction is requested for this verified treatment.', False)
    elif approved:
        output.update(status='Approved adjustment', headline='An approved adjustment is already recorded. No new amount correction is requested.')
        issue('Approved adjustment retained', ' '.join(_texts(state.get('notes'))) or 'The saved Tally accounting matches the previously approved adjustment.',
              'Keep the approved treatment. Do not change a bill only to remove an approved rounding difference.', False)
    elif not saved:
        output.update(status='Not posted', headline='This bill is not saved in the current Tally check.')
        issue('Sales not saved', 'No uniquely linked saved Sales entry was found for this bill and date.',
              'Check the source issues below. When ready, use Post to Tally to review the missing bill; saving a report correction does not post it.')
    else:
        output.update(status='No amount correction needed', headline='No amount correction is needed in the current checked bill.')

    differences = []
    for key, label in AMOUNT_FIELDS:
        a, b = _number(source.get(key)), _number(actual.get(key))
        if a is not None and b is not None and a != b:
            differences.append((key, label, a, b))
    roundoff = _number(actual.get('roundoff')) or Decimal(0)
    only_roundoff = (bool(differences) and all(key == 'gross' for key, *_ in differences)
                    and differences[0][3] - differences[0][2] == roundoff
                    and (clean or abs(roundoff) <= 1 or comp.get('gross_control_verified'))
                    and not comp.get('source_issues') and not comp.get('source_duplicate'))
    if only_roundoff and not approved and not retained:
        issue('Bill rounding already recorded',
              'The full bill total differs by ₹'+format(roundoff, '.2f')+' and the same amount is recorded in Tally RoundOff. Sales and tax heads agree.',
              'Keep the existing RoundOff. This difference does not require changing sales, tax or payment amounts.', False)
    elif differences and not approved and not retained:
        for key, label, a, b in differences:
            step = ('Check this whole-bill tax against the invoice. Correct only verified item tax lines. Do not enter the whole-bill tax into one item row.'
                    if key in TAX_FIELDS else
                    'Verify the invoice total and the existing RoundOff before editing Full bill total.'
                    if key == 'gross' else
                    'Check the relevant GSTR item amounts against the invoice. Keep amounts that are already correct.')
            issue(label+' differs',
                  'GSTR: ₹'+format(a, '.2f')+'. Tally: ₹'+format(b, '.2f')+'. Tally minus GSTR: ₹'+format(b-a, '.2f')+'.', step)
        output.update(status='Amount difference', headline=str(len(differences))+' checked amount field(s) differ between GSTR and Tally.')
    elif saved and not approved and not retained and not zero:
        missing = [label for key, label in AMOUNT_FIELDS if _number(source.get(key)) is None or _number(actual.get(key)) is None]
        if missing:
            issue('Amounts cannot be fully compared', 'The check has no confirmed amount for: '+', '.join(missing)+'.',
                  'Check the source report and linked Tally entry. A missing value is not confirmed as zero.')

    source_issues = _texts(comp.get('source_issues'))
    if not clean and not differences and not zero and(saved or comp.get('status')!='Missing in Tally'):
        source_issues += _texts(comp.get('reasons'))
    if source_issues and not approved and not retained:
        issue('GSTR source needs checking', '\n'.join(dict.fromkeys(source_issues)),
              'Check the identified source rows and controls before editing. Keep the original IDS export; record only verified corrections in BillBridge.')
    if comp.get('source_duplicate'):
        issue('Repeated source bill', 'This full bill number/date is repeated in the source report.',
              'Check which source rows belong to the invoice. Do not create duplicate Sales.')
    for alert in result.get('source_alerts', []):
        if _same_bill(alert, reference, day):
            issue('Source alert for this bill', ' '.join(_texts(alert.get('message'))),
                  'Confirm the invoice tax treatment before editing its item rate or amounts. A source alert is not a calculation instruction.')
    records = result.get('correction_review') or []
    if isinstance(records, dict):
        records = [dict(value, reference=key) for key, value in records.items() if isinstance(value, dict)]
    for record in records:
        if isinstance(record,dict) and record.get('status')=='Zero-value bill' and zero and not saved:
            continue
        if isinstance(record, dict) and _same_bill(record, reference, day) and record.get('status') not in {'Ready', 'Saved', 'Duplicate'}:
            issue('Preparation issue', ' '.join(_texts(record.get('message', record.get('reason')))),
                  record.get('next_step') or 'Check the source and ledger mapping before preparing this bill.')

    hold = mappings.get('invoice_holds', {}).get(reference, {})
    if (not saved and isinstance(hold, dict) and hold.get('date') == day
            and hold.get('gstr_sha256') == reports.get('sales', {}).get('sha256')):
        issue('Kept pending by your choice', str(hold.get('reason') or 'This bill was held for review.'),
              'Resolve the issue, then release this bill in Corrections / pending bills and check again. Release does not post it.')

    support = state.get('bill_support') or {}
    collection_rows = [row for row in (result.get('collections') or {}).get('rows', [])
                       if _same_bill(row, reference, day) and row.get('collection_type') != 'New advance']
    for payment in list(support.get('settlements') or []) + collection_rows:
        category = str(payment.get('category') or 'Payment')
        a, b = _number(payment.get('source_amount')), _number(payment.get('tally_amount'))
        if a is not None and b is not None and a != b:
            step = ('Check the separate advance Journal linking Room Advance to this bill customer. Applied advances are not new collections.'
                    if category == 'Advance applied' else
                    'Check the existing debtor amount. Credit is not money received; do not create a Receipt without actual collection.'
                    if category == 'Credit' else
                    'Check the linked Receipt and payment account against the actual collection. Keep cash, UPI and card amounts as received.')
            issue(category+' settlement differs', 'IDS: ₹'+format(a, '.2f')+'. Tally: ₹'+format(b, '.2f')+'. '+str(payment.get('status') or ''), step)
    for warning in (result.get('collections') or {}).get('attention', []):
        for text in _texts(warning):
            if re.search(r'(?<![A-Za-z0-9])'+re.escape(reference)+r'(?![A-Za-z0-9])', text):
                issue('Collection source needs checking', text,
                      'Check this bill payment/advance evidence. Do not create or increase a payment just to make totals match.')
    if details and not inspection_error and not details.get('can_edit_xml') and not zero:
        issue('XML payment / narration unavailable', details.get('xml_error') or 'There is no unique matching XML voucher for this bill.',
              'Sales/GST data can still be reviewed. Payment and narration edits need matching valid XML evidence.')
    elif support and support.get('narration_status') not in {'Matched', None, ''} and not zero:
        issue('Narration needs checking', 'The XML narration is '+str(support.get('narration_status')).lower()+'.',
              'Check the matching XML bill and its narration before editing payment or narration details.')
    if state.get('gst_pending'):
        issue('Saved Tally GST check pending', 'The existing Sales entry still has a Tally GST classification check.',
              'Review the existing Tally voucher. Changing a BillBridge report copy does not alter that saved voucher.')
    if state.get('address_pending'):
        issue('Buyer details pending in Tally', 'Buyer address/PIN details are pending for IRN completion in the saved Tally entry.',
              'Verify the buyer details before completing IRN work. This alone does not mean the GSTR amounts need changing.', False)
    if state.get('irn_pending'):
        issue('IRN generation pending', 'IRN generation is left pending for you.',
              'Complete IRN work separately in Tally. Do not change GSTR amounts solely because IRN is pending.', False)

    output['needs_review'] = any(item['needs_review'] for item in output['issues'])
    if output['needs_review'] and output['status'] not in {'Amount difference', 'Not posted'}:
        output.update(status='Needs review', headline='This bill has a specific source or saved-entry issue to review.')
    if not output['issues']:
        issue('Amounts agree', 'Sales and each checked tax amount agree between GSTR and Tally.',
              'No correction is needed. Choose another bill if you have no new evidence to change this one.', False)
    amounts()
    return output
