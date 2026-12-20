"""Compare both complete IDS registers with BillBridge history and live Tally."""
from collections import defaultdict
from decimal import Decimal

from stock_backdated import _history, compare_full_report, full_report
from stock_workflow import fiscal_year, freight_reviews, reviewed_freight, verify_sources
from stock_workflow_tally import possible_purchase, reference_key


def compare_registers(adapter, batch, suppliers):
    full = full_report(batch)
    if (full['company'], full['guid']) != (adapter.company, adapter.guid):
        raise ValueError('Choose the company that owns the attached reports.')
    adapter.identity()
    phases, coverage = _history(adapter)
    audit = compare_full_report(adapter, full)
    bills, issues = full['bills'], full['issues']
    result = dict(period=full['period'], receipts=len(bills), issues=len(issues),
                  purchases=[], consumption=[], review=list(audit['changed']) + list(audit['uncompared']))
    result['full'] = full
    result['posted'] = []
    result['source_actions'] = dict(audit.get('source_actions',{}))
    result['through'] = audit['through']
    if audit['uncertain']:
        result['review'].append('A posting was interrupted. Reconcile its saved entries before sending another voucher.')
    freight = freight_reviews(adapter.path.parent.parent, full)
    docs = audit['base_documents']
    archived = {doc['id'] for doc in docs}
    new_bills = [b for b in bills if 'P' + b['id'] not in archived]
    references = defaultdict(list)
    receipt_notes = set()
    years = {int(b['invoice_date'][:4]) - (b['invoice_date'][5:7] < '04') for b in new_bills}
    years.update(int(b['date'][:4]) - (b['date'][5:7] < '04') for b in new_bills)
    for year in sorted(years):
        start, end = f'{year}-04-01', f'{year+1}-03-31'
        for node in adapter.identities('Purchase', start, end):
            references[(year,reference_key(node.findtext('REFERENCE')))].append(node)
        for node in adapter.identities('Receipt Note', start, end):
            if node.findtext('ISCANCELLED') != 'Yes':
                receipt_notes.update((year,reference_key(node.findtext(tag))) for tag in ('REFERENCE','VOUCHERNUMBER'))
    held = {b['id'] for b in audit.get('held_bills', [])}
    for bill in new_bills:
        amount = bill['total']
        label = f"{bill['date']}  |  {bill['supplier']}  |  Bill {bill['invoice']}  |  GRR {bill['grr']}"
        reason = []
        record = freight.get(bill['id'])
        if record:
            try:
                amount = reviewed_freight(bill, record)['payable']
            except ValueError as error:
                reason.append(str(error))
        elif any(n['label']=='FRC' and Decimal(n['amount']) for n in bill.get('charge_notes', [])):
            reason.append('GRR value shown. Confirm the invoice total including freight.')
        party = suppliers.get(bill['supplier'], '')
        ref=bill.get('posting_reference',bill['invoice'])
        bill_years={fiscal_year(bill['date']),fiscal_year(bill['invoice_date'])}
        matching=any(possible_purchase(n,ref,party) for year in bill_years for n in references[(year,reference_key(ref))])
        receipt_match=any((year,reference_key(bill['grr'])) in receipt_notes for year in bill_years)
        partial = any(adapter.phase_key({'id':'P'+bill['id']}, i) in phases for i in (0,1))
        if matching or receipt_match or partial:
            result['review'].append(f'{label}  |  ₹{amount}  |  Existing voucher, receipt note or partial posting needs verification.')
        else:
            if bill['id'] in held:
                reason.append('Held for a change on this date.')
            result['purchases'].append('  |  '.join([label, '₹'+amount, *reason]))
        section = 'review' if matching or receipt_match or partial else 'purchases'
        action='held' if section=='purchases' and bill['id'] in held else section
        result['source_actions'][result[section][-1]] = (bill['date'],bill['id'],action)
    pending = {row['id']: 'Held for source review' for row in audit.get('held_issues', [])}
    pending.update({row['id']: 'Pending' for row in audit['issues']})
    for row in issues:
        status = pending.get(row['id'])
        if not status and (not audit['through'] or row['date'] > audit['through']):
            status = 'Pending'
        if status:
            reference = row['reference'] or 'No issue reference'
            result['consumption'].append(
                f"{row['date']}  |  {row['store']} / {row['department']}  |  {reference}  |  "
                f"{row['code']} {row['description']}  |  {row['quantity']} {row['unit']}  |  ₹{row['value']}  |  "
                + ('Return / ' if row.get('issue_return') else '') + status)
            action='held' if status=='Held for source review' else 'consumption'
            result['source_actions'][result['consumption'][-1]] = (row['date'],row['id'],action)
    # Some verified history can outlive its source archive. Never show a clean
    # result when a relevant posting cannot be compared with its original plan.
    expected = {adapter.phase_key(d,i) for d in docs for i in range(len(d['steps']))}
    start, end = full['period']['from'], full['period']['to']
    for key, phase in phases.items():
        proof = phase.get('proof') or {}
        if key not in expected and start <= proof.get('date','') <= end:
            result['review'].append(f"{proof['date']}  |  {proof['reference']}  |  Saved posting has no verified source plan in this comparison.")
    snapshots = {}
    for doc in docs:
        for index, step in enumerate(doc['steps']):
            kind = adapter.kind(step)
            if kind not in snapshots:
                all_days = [d['date'] for d in docs]
                by_id = defaultdict(list)
                for voucher in adapter.vouchers(kind, min(all_days), max(all_days)):
                    by_id[(voucher.findtext('MASTERID') or '').strip()].append(voucher)
                snapshots[kind] = by_id
            proof = phases[adapter.phase_key(doc,index)]['proof']
            matches = snapshots[kind].get(proof['master_id'], [])
            result['posted'].append(dict(doc=doc,index=index,proof=proof,number=(matches[0].findtext('VOUCHERNUMBER') if len(matches)==1 else ''),
                                         bill=next((b for b in bills if doc['id']=='P'+b['id']),None)))
            try:
                if len(matches) != 1 or matches[0].findtext('REFERENCE') != step['reference'] or adapter.verify(matches[0],doc,index) != proof:
                    raise ValueError('Saved voucher identity or reference differs.')
            except ValueError as error:
                result['review'].append(f"{step['date']}  |  {doc['label']}  |  {step['kind']}  |  {error}")
                result['posted'][-1]['difference'] = result['review'][-1]
    from stock_increases import include_in_pending
    include_in_pending(result, audit)
    verify_sources(full)
    if (phases, coverage) != _history(adapter):
        raise ValueError('Posting history changed during this check. Run Pending bills & consumption again.')
    return result


def report_text(result):
    sections = [('Pending supplier bills', 'purchases'), ('Pending consumption / return rows', 'consumption'),
                ('Differences and entries to verify', 'review')]
    lines = [f"Full reports   {result['period']['from']} to {result['period']['to']}",
             f"Compared {result['receipts']} supplier bills and {result['issues']} issue / return rows."]
    for title, key in sections:
        rows = result[key]
        lines += ['', f'{title} ({len(rows)})', *(sorted(rows) or ['None'])]
    return '\n'.join(lines)
