"""Read-only recovery of posted adjustments in a split backdated review."""
from copy import deepcopy
from decimal import Decimal as D, InvalidOperation
import json

from stock_workflow import company_key, digest, money, verify_sources
from stock_roundoff import corrected_entries


def _require(ok):
    if not ok:
        raise ValueError("The source and verified adjustments no longer agree.")


def _single(rows):
    result, = rows
    return result


def _linked_issue(bill, issues, plan, docs):
    item = _single(bill["items"])
    issue = issues[plan["direct_links"][item["id"]]]
    _require(all(issue[k] == item[k] for k in ("code", "unit", "quantity", "value")))
    _require(issue["date"] == bill["date"] and not issue.get("issue_return"))
    receipt, inward = docs["P" + bill["id"]]["steps"]
    _require(receipt["kind"] == "Purchase" and inward["kind"] == "Stock In")
    goods = _single(inward["stock"])
    _require(goods["store"] == issue["store"])
    expected = dict(goods, value=issue["value"])
    doc = _single(doc for doc in docs.values() if doc["kind"] == "Consumption"
                  and doc["date"] == issue["date"] and expected in doc["steps"][0]["stock"])
    out, journal = doc["steps"]
    _require(out["kind"] == "Stock Out" and journal["kind"] == "Journal")
    _require(out["stock"].count(expected) == 1)
    return issue, goods, out, journal


def _roundoff(bill, record, issues, plan, docs, masters):
    doc = docs["P" + bill["id"]]
    ledger = record["ledger"]
    _require("".join(ledger.casefold().split()) == "roundoff")
    entries = corrected_entries(doc, record)
    _require(D(record["total"]) == D(bill["total"]) + D(record["difference"]))
    if masters["ledgers"][ledger].get("cost_centres"):
        _, _, _, journal = _linked_issue(bill, issues, plan, docs)
        expense = _single(e for e in journal["entries"] if D(e["amount"]) < 0)
        centre = _single(expense["cost_allocations"])
        _require(centre["amount"] == expense["amount"])
        _require(masters["cost_centres"][centre["name"]]["category"] == centre["category"])
        entries[-1]["cost_allocations"] = [dict(centre, amount=entries[-1]["amount"])]
    doc["steps"][0]["entries"] = entries
    return D(record["difference"])


def _net_issue(key, record, bills, issues, plan, docs):
    bill = bills[record["bill"]]
    freight = plan["freight_reviews"][bill["id"]]
    gross, charge, net = (D(record[k]) for k in ("gross", "freight", "net"))
    _require(freight.get("included") is True and D(freight["amount"]) == charge)
    _require(gross == D(freight["payable"]) == D(bill["total"]) == net + charge)
    _require(charge > 0 and net > 0)
    issue, inward, out, journal = _linked_issue(bill, issues, plan, docs)
    _require(issue["id"] == key and D(inward["value"]) == net and D(issue["value"]) == gross)
    row = _single(out["stock"])
    _require(sorted(D(x["amount"]) for x in journal["entries"]) == [-gross, gross])
    row["value"] = money(net)
    for entry in journal["entries"]:
        amount = money(-net if D(entry["amount"]) < 0 else net)
        if entry.get("cost_allocations"):
            alloc = _single(entry["cost_allocations"])
            _require(alloc["amount"] == entry["amount"])
            alloc["amount"] = amount
        entry["amount"] = amount
    return charge


def restore_adjustments(batch, proposed, saved, masters):
    """Accept only the exact approved differences. Never substitute unrelated edits."""
    try:
        changes = saved["reviewed_adjustments"]
        _require(changes and not proposed.get("missing_items"))
        plan = deepcopy(proposed)
        docs = {doc["id"]: doc for doc in plan["documents"]}
        _require(len(docs) == len(plan["documents"]) == len(saved["documents"]))
        _require(set(docs) == {doc["id"] for doc in saved["documents"]})
        _require(all(doc["steps"] and not doc.get("errors") for doc in docs.values()))
        bills = {b["id"]: b for b in batch["bills"]}
        issues = {x["id"]: x for x in batch["issues"]}
        delta = charge = D(0)
        notes = []
        for key, record in changes.items():
            if key in bills and set(record) == {"ledger", "difference", "total"}:
                delta += _roundoff(bills[key], record, issues, plan, docs, masters)
                notes.append(f"Bill {bills[key]['invoice']} includes ₹{record['difference']} RoundOff. Payable ₹{record['total']}.")
            elif key in issues and set(record) == {"bill", "gross", "freight", "net"}:
                charge += _net_issue(key, record, bills, issues, plan, docs)
                notes.append(f"Bill {bills[record['bill']]['invoice']} includes ₹{record['freight']} freight. Goods issued ₹{record['net']}.")
            else:
                return None
        for old in saved["documents"]:
            now = docs[old["id"]]
            _require(now["kind"] == old["kind"] and now["date"] == old["date"])
            _require(now["steps"] == old["steps"] and not old.get("errors"))
        totals = plan["totals"]
        totals["purchases"] = money(D(totals["purchases"]) + delta)
        totals["expenses"] = money(D(totals["expenses"]) - charge)
        if delta:
            totals["roundoff"] = money(delta)
        plan.update(documents=deepcopy(saved["documents"]), reviewed_adjustments=deepcopy(changes),
                    verified_cumulative_review=True, errors=[], adjustment_notes=notes)
        plan["signature"] = digest([proposed["signature"], changes, plan["documents"]])
        return plan
    except (KeyError, ValueError, TypeError, IndexError, InvalidOperation, AttributeError):
        return None


def _reports(obj):
    return sorted((x["role"], x["sha256"]) for x in obj["sources"])


def _combined(adapter, batch, plan):
    """Join only immutable, mutually disjoint portions of this source selection."""
    key = company_key(batch["company"], batch["guid"])
    folder = adapter.path.parent.parent / "stock_source_baselines" / key / batch["month"]
    role_hashes = _reports(batch)
    _require([role for role, _ in role_hashes] == ["issues", "receipts"])
    identity = (adapter.company, adapter.guid, adapter.scope, batch["month"])
    _require((batch["company"], batch["guid"]) == identity[:2])
    _require(_reports(plan) == role_hashes)
    selected = {(k, row["id"]): row for k in ("bills", "issues") for row in batch[k]}
    _require(len(selected) == len(batch["bills"]) + len(batch["issues"]))
    covered, documents, changes, updates = set(), {}, {}, {}
    for path in sorted(folder.glob("*.json")):
        obj = json.loads(path.read_bytes())
        src, posted = obj["batch"], obj["plan"]
        if obj["scope"] != adapter.scope or not src.get("backdated_review") or _reports(src) != role_hashes:
            continue
        subset = {(k, x["id"]): x for k in ("bills", "issues") for x in src[k]}
        if not subset.keys() & selected.keys():
            continue
        _require(len(subset) == len(src["bills"]) + len(src["issues"]))
        _require(obj["hash"] == digest([src, posted, obj["decisions"]]))
        _require((src["company"], src["guid"], src["month"]) == (identity[0], identity[1], identity[3]))
        _require(tuple(posted[k] for k in ("company", "guid", "scope", "month")) == identity)
        _require(_reports(posted) == role_hashes)
        _require(not covered.intersection(subset) and all(selected[k] == v for k, v in subset.items()))
        covered.update(subset)
        for doc in posted["documents"]:
            _require(doc["id"] not in documents)
            documents[doc["id"]] = doc
        for name, value in posted.get("reviewed_adjustments", {}).items():
            _require(name not in changes and any((k, name) in subset for k in ("issues", "bills")))
            changes[name] = value
        for update in posted.get("coverage_updates", []):
            pair = (update["date"], update["store"])
            _require(pair not in updates)
            updates[pair] = update
    _require(covered == selected.keys() and changes)
    current = {(x["date"], x["store"]): x for x in plan.get("coverage_updates", [])}
    _require(len(current) == len(plan.get("coverage_updates", [])) and digest(updates_list(current)) == digest(updates_list(updates)))
    return dict(documents=[documents[d["id"]] for d in plan["documents"]] if len(documents) == len(plan["documents"]) else [],
                reviewed_adjustments=changes)


def updates_list(updates):
    return [updates[k] for k in sorted(updates)]


def backdated_plan(adapter, batch, proposed, masters):
    """A candidate for live readback only. It must never go to save()."""
    if not batch.get("backdated_review") or not adapter.path.is_file():
        return None
    from stock_backdated import _history, _verified
    try:
        saved = _combined(adapter, batch, proposed)
    except (KeyError, TypeError, ValueError, AttributeError, OSError):
        return None
    plan = restore_adjustments(batch, proposed, saved, masters)
    if plan is None:
        return None
    verify_sources(batch)
    phases, coverage = _history(adapter)
    if not _verified(adapter, plan, phases):
        raise ValueError("A reviewed entry is missing or differs from posting history. Check the saved vouchers before continuing.")
    for update in plan.get("coverage_updates", []):
        if not update["after_hash"] or coverage.get(adapter.coverage_key(update)) != update["after_hash"]:
            raise ValueError("The posted issues have changed. Check pending bills and consumption before continuing.")
    return plan
