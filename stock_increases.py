"""Review positive revisions of previously issued quantities without repeating old rows."""
from collections import Counter
from decimal import Decimal, InvalidOperation

from stock_workflow import digest, issue_key, money, verify_sources
from stock_backdated import (compare_full_report, related_documents, restore, select_missing,
                             split_confirmed_issue, verify_originals)


def _require(ok):
    if not ok:
        raise ValueError('The register or posting history changed. Check pending bills and consumption again.')


def _identity(row):
    return tuple(row[k] for k in ('date', 'store', 'department', 'reference', 'code', 'unit'))


def _value(rows, field='value'):
    return sum((Decimal(row[field]) for row in rows), Decimal(0))


def _one_day(audit, day):
    full = audit['full']
    _require(day not in audit.get('blocked_dates', []) and not audit['uncertain'])
    _require(day <= audit['through'])
    additions = [r for r in audit['held_issues'] if r['date'] == day]
    splits = []
    for revised in audit['revised_groups'][day]:
        key = day, revised['store']
        before = audit['groups'][key]
        old = before['rows']
        current = [r for r in full['issues'] if (r['date'], r['store']) == key]
        _require(before['pairs'] and not before.get('splits'))
        _require(related_documents(full, audit['base_documents'], key))
        missing = [r for r in old if revised['remaining'].get(issue_key(r))]
        _require(missing and Counter(map(issue_key, missing)) == Counter(revised['remaining']))
        left = list(revised['additions'])
        for original in missing:
            match = _identity(original)
            _require(sum(_identity(x) == match for x in old) == 1)
            _require(sum(_identity(x) == match for x in current) == 1)
            _require([v for k, v in before['pairs'] if k == issue_key(original)] == ['Consumption'])
            updated, = [r for r in left if _identity(r) == match]
            _require(original['description'] == updated['description'])
            delta = split_confirmed_issue(updated, original)
            _require(Decimal(delta['value']) > 0)
            splits.append(dict(original=original, current=updated, delta=delta))
            left.remove(updated)
        additions.extend(left)
    _require(splits)
    bills = [b for b in audit['held_bills'] if b['date'] == day]
    items = additions + [s['current'] for s in splits]
    _require(len({row['id'] for row in items}) == len(items))
    _require(len({b['id'] for b in bills}) == len(bills))
    for store in {r['store'] for r in items}:
        prior = audit['groups'].get((day, store))
        if prior:
            _require(prior['pairs'] is not None and not prior.get('splits'))
            _require(related_documents(full, audit['base_documents'], (day, store)))
            _require(Counter(k for k, v in prior['pairs']) == Counter(map(issue_key, prior['rows'])))
        expected = Counter(issue_key(r) for r in full['issues'] if (r['date'], r['store']) == (day, store))
        previous = Counter(issue_key(r) for r in (prior or {}).get('rows', []))
        previous.subtract(issue_key(s['original']) for s in splits if s['original']['store'] == store)
        _require(not -previous and previous + Counter(issue_key(r) for r in items if r['store'] == store) == expected)
    sources = sorted((s['role'], s['sha256']) for s in full['sources'])
    token = digest([full['company'], full['guid'], sources, day, bills, additions, splits,
                    [audit['groups'].get((day, store)) for store in sorted({x['store'] for x in items})]])
    extra = _value(s['delta'] for s in splits)
    total = _value(additions)
    return dict(splits=splits, additions=additions, bills=bills, token=token, bill_count=len(bills),
                bill_total=money(_value(bills, 'total')), new_count=len(additions), new_total=money(total),
                extra_total=money(extra), issue_total=money(total + extra))


def proposals(audit):
    """No new row becomes postable merely by appearing in this list."""
    result = {}
    for day in audit.get('revised_groups', {}):
        try:
            result[day] = _one_day(audit, day)
        except (ValueError, KeyError, TypeError, InvalidOperation):
            continue
    return result


def include_in_pending(report, audit):
    """Expose same-day additions and increases as held, never as the full cumulative figures."""
    report['increase_reviews'] = {}
    for day, draft in proposals(audit).items():
        blocking = [m for m in report['review'] if report['source_actions'].get(m, ('', '', ''))[2] != 'changed issues'
                    and (day in m or not m[:10].count('-') == 2)]
        held = {r['id'] for r in audit['held_issues']}
        extra_rows = [(row, 'held', 'Held for quantity review') for row in draft['additions'] if row['id'] not in held]
        for split in draft['splits']:
            old, new = split['original'], split['current']
            extra_rows.append((split['delta'], 'increase',
                               f"Increase only · {old['quantity']} to {new['quantity']} {new['unit']} · review required"))
        for row, action, why in extra_rows:
            ref = row['reference'] or 'No issue reference'
            line = (f"{day}  |  {row['store']} / {row['department']}  |  {ref}  |  {row['code']} {row['description']}  |  "
                    f"{row['quantity']} {row['unit']}  |  ₹{row['value']}  |  {why}")
            report['consumption'].append(line)
            report['source_actions'][line] = (day, row['id'], action if not blocking else 'held')
        if not blocking:
            report['increase_reviews'][day] = draft
            for message in list(report['review']):
                action = report['source_actions'].get(message)
                if not action or action[0] != day or action[2] != 'changed issues':
                    continue
                title = (f"{day} / {action[1]} · Review increases before posting. "
                         f"All stores on this date have {draft['new_count']} additional rows and "
                         f"{len(draft['splits'])} increases totalling ₹{draft['extra_total']}.")
                label = title + '\n' + message
                report['review'][report['review'].index(message)] = label
                report['source_actions'][label] = report['source_actions'].pop(message)


def select_review(audit, day, token):
    draft = proposals(audit).get(day)
    _require(draft and draft['token'] == token)
    items = draft['additions'] + [x['current'] for x in draft['splits']]
    selected = select_missing(dict(audit, bills=draft['bills'], issues=items))
    review = selected['backdated_review']
    for group in review['groups']:
        parts = [dict(original=s['original'], current=s['current'], delta_key=issue_key(s['delta']))
                 for s in draft['splits'] if s['original']['store'] == group['store']]
        if parts:
            group['confirmed_splits'] = parts
    batch = restore(audit['full'], review)
    _require(batch['issue_total'] == draft['issue_total'] and batch['supplier_total'] == draft['bill_total'])
    return batch


def prepare_review(adapter, batch, day, token):
    """Called after confirmation. Recheck the source, original vouchers and duplicate references."""
    from stock_pending import compare_registers
    report = compare_registers(adapter, batch, {})
    _require(report.get('increase_reviews', {}).get(day, {}).get('token') == token)
    full = report['full']
    audit = compare_full_report(adapter, full)
    prepared = select_review(audit, day, token)
    if prepared['bills']:
        _, found = adapter.check_earlier_bills(full)
        for bill in prepared['bills']:
            matches = [r for r in found if r['id'] == bill['id']]
            if len(matches) != 1 or matches[0]['purchase_matches'] or matches[0]['receipt_matches']:
                raise ValueError('Check the existing purchase or receipt note for ' + bill['supplier'] + ' / ' + bill['invoice'])
    verify_originals(adapter, dict(coverage_updates=prepared['backdated_review']['groups']))
    verify_sources(full)
    _require(proposals(compare_full_report(adapter, full)).get(day, {}).get('token') == token)
    return prepared
