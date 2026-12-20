"""Source-bound readback of a separately reconciled cumulative stock report."""
from contextlib import closing
from decimal import Decimal, InvalidOperation
import json
from pathlib import Path

import stock_roundoff
from stock_workflow import company_key, digest, issue_key, money, verify_sources


def source_identity(batch):
    return dict(company=batch["company"], guid=batch["guid"], period=batch["period"],
                sources=sorted((s["role"], s["sha256"]) for s in batch["sources"]),
                bills=digest(batch["bills"]),
                issues=sorted(issue_key(row) for row in batch["issues"]))


def matching(adapter, batch):
    path = adapter.path.parent.parent / "stock_workflow_completed" / (
        company_key(batch["company"], batch["guid"]) + ".json")
    if not path.is_file():
        return None
    record = json.loads(path.read_text(encoding="utf-8"))
    # JSON serialises the source role/hash tuples as lists.
    identity = json.loads(json.dumps(source_identity(batch)))
    if record.get("source_identity") != identity or record.get("scope") != adapter.scope:
        return None
    verify_sources(batch)
    if record.get("plan_hash") != digest(record["plan"]):
        raise ValueError("The completed stock review changed. Review its saved entries.")
    return record


def check(adapter, batch):
    record = matching(adapter, batch)
    if record is None:
        raise ValueError("No completed correction matches these exact reports.")
    plan = record["plan"]
    if (plan["company"], plan["guid"], plan["period"]) != (batch["company"], batch["guid"], batch["period"]):
        raise ValueError("The completed correction belongs to a different period or company.")
    expected = {adapter.phase_key(doc, i): digest(step)
                for doc in plan["documents"] for i, step in enumerate(doc["steps"])}
    if len(expected) != record["verified_phases"] or not expected:
        raise ValueError("The completed correction has repeated or missing phases.")
    with closing(adapter.history(read_only=True)) as db:
        saved = dict(db.execute("SELECT key,hash FROM phase WHERE state='verified' AND proof IS NOT NULL"))
    if any(saved.get(key) != value for key, value in expected.items()):
        raise ValueError("The completed correction differs from saved posting history.")
    result = adapter.check(plan, posted_only=True)
    if result["pending"] or result["shortages"]:
        raise ValueError("The completed correction needs read-back review.")
    verify_sources(batch)
    result.update(posted_phases=len(expected),
                  changed_review="Earlier additions were separately saved and verified")
    return plan, result


def _amount(value):
    """Do not silently round, drop or display invalid saved amounts."""
    try:
        amount = Decimal(value)
        if amount.is_finite() and amount == amount.quantize(Decimal('0.01')):
            return amount
    except (InvalidOperation, TypeError, ValueError):
        pass
    raise ValueError('The saved stock review has an invalid amount. Check its vouchers.')


def _posted_totals(adapter, documents, source_issues):
    """Use the same supplier credits and consumption journals as live readback."""
    purchases = receipts = capital = freight = rounding = expenses = Decimal(0)
    for doc in documents:
        steps = doc['steps']
        if doc['kind'] == 'Consumption':
            journal, = (step for step in steps if step['kind'] == 'Journal')
            values = [_amount(row['amount']) for row in journal['entries']]
            if not values or sum(values):
                raise ValueError(doc['label'] + ': check the saved consumption journal balance.')
            debit = -sum(value for value in values if value < 0)
            expenses += -debit if journal.get('issue_return') else debit
            continue

        # Approved post-save corrections retain the original step for identity
        # checks. Newer adjustments are already in the verified purchase itself.
        purchase, = (step for step in steps if step['kind'] == 'Purchase')
        review = stock_roundoff.read_record(adapter, doc)
        entries = (stock_roundoff.corrected_entries(doc, review)
                   if review else purchase['entries'])
        lines = [(row['ledger'], _amount(row['amount'])) for row in entries]
        credits = [amount for name, amount in lines if name == purchase['party']]
        if len(credits) != 1 or credits[0] <= 0 or sum(amount for _, amount in lines):
            raise ValueError(doc['label'] + ': check the saved supplier credit and purchase balance.')
        charges = _amount(doc.get('freight', '0'))
        asset = _amount(doc.get('capex', '0'))
        # An issue return is also a Stock In, but is never a supplier receipt.
        goods = [_amount(row['value']) for step in steps if step['kind'] == 'Stock In'
                 for row in step['stock']]
        inward = sum(goods, Decimal(0))
        delta = (_amount(review['difference']) if review else
                 -sum(amount for name, amount in lines if name != purchase['party']
                      and ''.join(name.casefold().split()) == 'roundoff'))
        if (asset < 0 or charges < 0 or any(value <= 0 for value in goods)
                or credits[0] != inward + asset + charges + delta):
            raise ValueError(doc['label'] + ': saved stock, CAPEX, freight and RoundOff do not reconcile.')
        purchases += credits[0]
        receipts += inward
        capital += asset
        freight += charges
        rounding += delta

    result = dict(purchases=money(purchases), source_issues=money(_amount(source_issues)),
                  capex=money(capital), inventory_receipts=money(receipts), expenses=money(expenses))
    if freight:
        result['freight'] = money(freight)
    if rounding:
        result['roundoff'] = money(rounding)
    return result


def cumulative_plan(adapter, batch, proposed):
    """Recover an entirely covered full report using its original posted steps."""
    from copy import deepcopy
    from stock_backdated import full_report, compare_full_report, _history, _verified
    if {s['role'] for s in batch['sources']} != {'receipts', 'issues'}:
        return None
    full = full_report(batch)
    if source_identity(batch) != source_identity(full):
        return None
    audit = compare_full_report(adapter, full)
    if (audit['uncertain']
            or any(audit[key] for key in ('bills', 'issues', 'changed', 'uncompared',
                                         'held_bills', 'held_issues', 'later_bills', 'later_issues'))):
        return None
    documents = audit['base_documents']
    if not documents:
        return None
    purchases = {doc['id'] for doc in documents if doc['kind'] == 'Purchase'}
    if purchases != {'P' + bill['id'] for bill in full['bills']}:
        return None
    phases, coverage = _history(adapter)
    plan = deepcopy(proposed)
    plan['documents'] = deepcopy(documents)
    if not _verified(adapter, plan, phases):
        return None
    groups = {(row['date'], row['store']) for row in full['issues']}
    if groups != set(audit['groups']):
        return None
    plan['issue_coverage'] = []
    for day, store in sorted(groups):
        row = dict(date=day, store=store)
        saved = audit['groups'][day, store]['pairs']
        saved_hash = coverage.get(adapter.coverage_key(row))
        if not saved_hash or saved_hash.startswith('backdated-pending:'):
            return None
        if saved is not None and digest(saved) != saved_hash:
            return None
        plan['issue_coverage'].append(dict(row, hash=saved_hash))
    plan.pop('coverage_updates', None)
    plan['errors'] = []
    plan['missing_items'] = []
    plan['totals'] = _posted_totals(adapter, documents, full['issue_total'])
    plan['verified_cumulative_review'] = True
    plan['signature'] = digest([proposed['signature'], documents, plan['issue_coverage']])
    return plan
