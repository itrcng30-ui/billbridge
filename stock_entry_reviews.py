"""Retain user-confirmed expense ledger changes on exact existing vouchers."""
from collections import Counter
from decimal import Decimal
import json
from stock_workflow import digest, company_key


def review_path(adapter, doc, index):
    return (adapter.path.parent.parent / 'stock_entry_reviews'
            / company_key(adapter.company, adapter.guid) / adapter.scope
            / (adapter.phase_key(doc, index) + '.json'))


def reviewed_entries(adapter, doc, index, native, original):
    return _review_entries(adapter, doc, index, native.findtext('MASTERID','').strip(),
                           native.findtext('GUID'), original)[0]


def _review_entries(adapter, doc, index, master_id, voucher_guid, original):
    path = review_path(adapter, doc, index)
    if not path.is_file():
        return original, {}
    saved = json.loads(path.read_text(encoding='utf-8'))
    record = saved['review']
    step = doc['steps'][index]
    if (saved['hash'] != digest(record) or record['scope'] != adapter.scope
            or record['company'] != adapter.company or record['guid'] != adapter.guid
            or record['step_hash'] != digest(step)
            or record['phase'] != adapter.phase_key(doc, index)
            or record['master_id'] != master_id
            or record['voucher_guid'] != voucher_guid):
        raise ValueError('The saved expense account review differs from this voucher.')
    entries = record['entries']
    if step['kind'] != 'Journal' or step['stock'] or not record['reason'].strip():
        raise ValueError('An expense account review requires an existing consumption journal.')
    credits = lambda rows: [row for row in rows if Decimal(row['amount']) >= 0]
    allocations = lambda rows: Counter(
        (row['amount'], digest(row.get('cost_allocations', [])))
        for row in rows if Decimal(row['amount']) < 0)
    if (credits(original) != credits(entries) or allocations(original) != allocations(entries)
            or any(not row['ledger'].strip() for row in entries)):
        raise ValueError('Expense account review changed amounts or department allocations.')
    return entries, record


def expense_names(adapter, doc, index, proof):
    """Get the item-level ledger changes supported by the confirmed journal review."""
    original = doc['steps'][index]['entries']
    entries, record = _review_entries(adapter, doc, index, proof.get('master_id'), proof.get('guid'), original)
    if not record:
        return {}
    changes = record.get('ledger_changes')
    if changes is not None:
        expected = [dict(row, ledger=changes.get(row['ledger'], row['ledger'])) for row in original]
        if expected != entries:
            raise ValueError('The approved expense ledger names do not match the reviewed journal.')
        return changes
    # Older reviews saved the full entries. Match amounts and cost allocations
    # before attributing an expense name to any historical item.
    def signature(row):
        return (row['amount'], digest(row.get('cost_allocations', [])))
    assignments = {}
    for row in original:
        if Decimal(row['amount']) >= 0:
            continue
        names = {entry['ledger'] for entry in entries if signature(entry) == signature(row)}
        assignments.setdefault(row['ledger'], set()).update(names)
    changes = {}
    for old, names in assignments.items():
        if len(names) != 1:
            raise ValueError('The reviewed journal needs an item-to-ledger allocation.')
        new, = names
        if new != old:
            changes[old] = new
    return changes
