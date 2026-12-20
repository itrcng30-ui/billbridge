"""Read-only room-to-room transfer matching. Never create or alter a payment.

SPDX-License-Identifier: MIT
"""
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal
from hashlib import sha256
from pathlib import Path
import json
import re

BILL = re.compile(r'([A-Z0-9]+)FMBIL([0-9]+)')
TOKEN = re.compile(r'(?<![A-Z0-9])([A-Z0-9]+FMBIL[0-9]+)(?![A-Z0-9])')
MONTHS = 'JAN FEB MAR APR MAY JUN JUL AUG SEP OCT NOV DEC'.split()


def _hash(value):
    return sha256(json.dumps(value, sort_keys=True, default=str).encode()).hexdigest()


def _stay(text, field):
    m = re.search(field + r'\.DATE\s+(\d{1,2})-([A-Z]{3})-(\d{4})', text)
    if m:
        try:
            return date(int(m[3]), MONTHS.index(m[2]) + 1, int(m[1])).isoformat()
        except ValueError:
            pass
    return ''


def _name(text):
    name = re.sub(r'^(?:MR|MS|MRS|DR|MISS)\.?\s+', '', text.strip().upper())
    name = ' '.join(re.findall(r'[^\W\d_]+', name))
    if len(name.split()) < 2 or len(name) < 5 or set(name.split()) & {
            'GUEST', 'WALK', 'CASH', 'UNKNOWN', 'HOUSE', 'GROUP', 'TEST', 'ROOM', 'DUMMY'}:
        return ''
    return name


def _facts(result, native, mappings, ledger):
    aliases = mappings.get('native_ledger_aliases', {})
    index = defaultdict(list)
    for row in result.get('comparison', {}).get('rows', []):
        index[row['invoice']].append(row)
    counts = Counter(v['reference'] for v in native['vouchers'])
    facts = []
    for v in native['vouchers']:
        ref, day = v['reference'], v['date']
        invoice = BILL.fullmatch(ref)
        if not invoice or not result['period']['from'] <= day <= result['period']['to']:
            continue
        legs = [Decimal(e['amount']) for e in v['ledger_lines']
                if aliases.get(e['ledger'], e['ledger']) == ledger and Decimal(e['amount'])]
        if not legs:
            continue
        text = v['narration'].strip().upper()
        guest = re.match(re.escape(ref) + r'/([^/]+?)-(\d+[A-Z]?)/', text)
        gstr = index[ref]
        issues = list(v['issues'])
        if any(native.get('repairs', {}).values()) or Decimal(v['balance']):
            issues.append('Verify the unmodified, balanced XML export.')
        if counts[ref] != 1 or len(legs) != 1:
            issues.append('Repeated, mixed or split Guest Control lines. Check the folios together.')
        if (len(gstr) != 1 or gstr[0].get('date') != day or not gstr[0].get('source')
                or gstr[0].get('source_duplicate') or gstr[0].get('source_issues')):
            issues.append('Check this bill against one clean GSTR record for the same date.')
        signature = _hash([ref, day, text, v['ledger_lines'], [r.get('source') for r in gstr], ledger])
        for leg in legs:
            facts.append(dict(ref=ref, day=day, hotel=invoice[1], guest=guest[1].strip() if guest else '',
                              room=guest[2] if guest else '', arrival=_stay(text, 'ARR'),
                              departure=_stay(text, 'DEP'), other=sorted(set(TOKEN.findall(text)) - {ref}),
                              side='out' if leg < 0 else 'in', amount=format(abs(leg), '.2f'),
                              key=signature, issue=' '.join(issues)))
    return facts


def _identity(a, b):
    if a['other'] or b['other']:
        if (not a['other'] or a['other'] == [b['ref']]) and (not b['other'] or b['other'] == [a['ref']]):
            return 'Full IDS bill reference'
        return ''
    name = _name(a['guest'])
    if (name and name == _name(b['guest']) and a['arrival'] and b['arrival']
            and a['arrival'] <= a['day'] == a['departure']
            and b['arrival'] <= a['day'] <= b['day'] == b['departure']):
        return 'Same guest and overlapping stay'
    return ''


def _entries(v, ledger):
    return [Decimal(e['amount']) for e in v.get('entries', []) if e['ledger'] == ledger and Decimal(e['amount'])]


def _evidence(snapshots, ledger, cutoff):
    sales, credits = defaultdict(list), defaultdict(list)
    for kind, vouchers in snapshots.items():
        for v in vouchers:
            if v.get('cancelled') or v.get('optional') or not v.get('date') or v['date'] > cutoff:
                continue
            ref = v.get('reference', '').strip().upper()
            if kind == 'sales':
                sales[ref].append(v)
                continue
            amounts = _entries(v, ledger)
            if not any(x > 0 for x in amounts):
                continue
            # The receipt reference takes precedence over secondary folio mentions.
            direct = re.fullmatch(r'(?:IDS-RCPT-)?([A-Z0-9]+FMBIL[0-9]+)', ref)
            refs = {direct[1]} if direct else set(TOKEN.findall(ref + ' ' + v.get('narration', '').upper()))
            for key in refs:
                credits[key].append(dict(day=v['date'], amounts=amounts, unique=len(refs) == 1,
                                         label=kind.title() + ' ' + str(v.get('voucher_number', '')),
                                         transfer_from=(v.get('narration','').partition('Guest transfer from ')[2].split(' ')[0]
                                                        if kind=='receipt' else '')))
    return sales, credits


def _match(facts, snapshots, ledger, period, links):
    sales, credits = _evidence(snapshots, ledger, period['to'])
    outs = [f for f in facts if f['side'] == 'out']
    ins = [f for f in facts if f['side'] == 'in']
    counts = Counter(f['ref'] for f in facts)
    issues = {}
    paid = {}
    for f in facts:
        ref, amt = f['ref'], Decimal(f['amount'])
        if f['issue'] or counts[ref] != 1:
            issues[ref] = f['issue'] or 'Repeated bill number. Review both documents.'
        elif len(sales[ref]) > 1 or any(v['date'] != f['day'] for v in sales[ref]):
            issues[ref] = 'Duplicate or differently dated Tally sale.'
        elif f['side'] == 'out':
            if not sales[ref] or _entries(sales[ref][0], ledger) != [-amt]:
                issues[ref] = 'Verify the original Guest Control debit in Tally.'
            elif credits[ref]:
                c = credits[ref][0]
                if len(credits[ref]) == 1 and c['unique'] and c['amounts'] == [amt] and c['day'] >= f['day']:
                    paid[ref] = c
                else:
                    issues[ref] = 'Multiple, partial or unclear Tally credits. Review before allocating.'
    pairs = defaultdict(list)
    reverse = Counter()
    for a in outs:
        for b in ins:
            if (a['hotel'] == b['hotel'] and a['ref'] != b['ref'] and a['day'] <= b['day']
                    and a['amount'] == b['amount']):
                pairs[a['ref']].append(b)
                reverse[b['ref']] += 1
    rows, used = [], set()
    pinned = {x['out']: x for x in links}
    reserved = {x['in']: x for x in links}
    for a in outs:
        ref = a['ref']
        choices = pairs[ref]
        status, note = 'Waiting for checkout', 'Await an equal Guest Control credit on the receiving room bill.'
        origin = pinned.get(ref)
        credit = paid.get(ref)
        target = None
        eligible = []
        if ref in issues:
            status, note = 'Review', issues[ref]
        elif choices or origin:
            status, note = 'Review', 'Confirm the receiving bill from the guest folio. An equal amount alone cannot identify the room.'
            for b in choices:
                hold = reserved.get(b['ref'])
                if b['ref'] in issues or (hold and hold != origin):
                    continue
                if (a['other'] or b['other']) and not _identity(a, b):
                    note = 'The full bill references conflict. Verify the IDS folios.'
                    continue
                if credit and credit['day'] != b['day']:
                    note = 'The Tally credit date differs from checkout. Review the allocation.'
                    continue
                eligible.append(b)
            if origin:
                target = next((b for b in eligible if b['ref'] == origin['in']
                               and [a['key'], b['key']] == origin['keys']), None)
                note = 'Confirmed from folio' if target else 'Saved link changed. Remove the link and recheck both bills.'
            elif len(choices) == len(eligible) == 1 and reverse[eligible[0]['ref']] == 1:
                reason = _identity(a, eligible[0])
                if reason:
                    note, target = reason, eligible[0]
            if target and sales[target['ref']]:
                checkout = sales[target['ref']][0]
                positive = [x for x in _entries(checkout, ledger) if x > 0]
                if positive:
                    if credit or positive != [Decimal(a['amount'])] or sum(
                            Decimal(e['amount']) for e in checkout['entries']):
                        target = None
                        eligible = []
                        note = 'Check for duplicate or conflicting Guest Control credits in Tally.'
                    else:
                        credit = dict(label='Sales ' + str(checkout.get('voucher_number', '')), day=checkout['date'])
            if target and not credit and credits[target['ref']]:
                saved = credits[target['ref']]
                exact = [s for s in sales[target['ref']] if s['date']==target['day']]
                incoming = _entries(exact[0],ledger) if len(exact)==1 else []
                if (origin and len(saved)==1 and saved[0]['unique'] and saved[0]['day']==target['day']
                    and len(incoming)==1 and incoming[0]<0
                    and saved[0]['amounts']==[Decimal(a['amount'])-incoming[0]]
                    and saved[0].get('transfer_from')==ref):
                    credit=saved[0]
                else:
                    note='A checkout credit already exists. Verify the allocation before collecting again.'
                    target=None
                    eligible=[]
            if target:
                used.add(target['ref'])
                status = 'Matched in IDS'
                note += '. Verify the checkout allocation in Tally before treating the transfer as settled.'
                if credit:
                    status, note = 'Matched + credited', note.split('.')[0] + '. Exact Tally credit linked to the original bill.'
        elif credit:
            status, note = 'Tally credit found', 'Check the missing IDS checkout reference. Avoid a second receipt.'
        if credit:
            note += ' ' + credit['label'] + ' dated ' + credit['day'] + '.'
        rows.append(dict(bill=a, checkout=target, status=status, note=note, reviewed=bool(origin),
                         candidates=eligible if status == 'Review' and not origin else [],
                         possible=[b['ref'] for b in choices] if not target else []))
    for b in ins:
        if b['ref'] not in used:
            rows.append(dict(bill=b, checkout=None, status='Review', reviewed=False, candidates=[], possible=[],
                             note=issues.get(b['ref'], 'Unallocated checkout credit. Verify the original bill, amount and date.')))
    return rows


def _review_path(base, scope, month):
    return Path(base) / 'guest_transfer_links' / scope / (month + '.json')


def _reviews(path):
    raw = path.read_bytes() if path and path.is_file() else None
    data = json.loads(raw) if raw is not None else {'links': [], 'history': []}
    if not (isinstance(data, dict) and isinstance(data.get('links'), list)
            and isinstance(data.get('history'), list) and all(
                isinstance(x, dict) and all(isinstance(x.get(k), str) for k in ('out', 'in'))
                and isinstance(x.get('keys'), list) for x in data['links'])):
        raise ValueError('Invalid saved transfer confirmations.')
    return data, raw


def review_link(base, register, row, checkout=None):
    """Bind the decision to both source records, without modifying either export."""
    if not register['scope'] or row not in register['rows'] or row['bill']['side'] != 'out':
        raise ValueError('Recheck this month in the selected company.')
    path = _review_path(base, register['scope'], register['month'])
    data, raw = _reviews(path)
    if _hash(data) != register['review_hash']:
        raise ValueError('The links changed. Check with Tally again.')
    a = row['bill']
    if checkout:
        if checkout not in row['candidates'] or any(
                x['in'] == checkout['ref'] or x['out'] == a['ref'] for x in data['links']):
            raise ValueError('Review a unique, available checkout bill first.')
        link = {'out': a['ref'], 'in': checkout['ref'], 'keys': [a['key'], checkout['key']]}
        data['links'].append(link)
    else:
        link = next((x for x in data['links'] if x['out'] == a['ref']), None)
        if not link:
            raise ValueError('No saved confirmation for this bill.')
        data['links'].remove(link)
    data['history'].append(dict(at=datetime.now(timezone.utc).isoformat(),
                                action='confirm' if checkout else 'unlink', link=link))
    from einvoice_ui import save_profile_if_current
    save_profile_if_current(path, raw, data)


def _prior(base, company, scope, month, ledger, warnings):
    from monthly_workflow import _month_path, load_month, _file_hash
    pending, linked = {}, {}
    for path in sorted(_month_path(base, company, month).parent.glob('????-??.json')):
        if path.stem >= month:
            continue
        try:
            saved = load_month(base, company, path.stem)
            result = saved.get('result', {})
            reg = result.get('guest_transfers', {})
            if reg.get('scope') != scope or reg.get('ledger') != ledger:
                continue
            if not reg.get('facts') and not reg.get('rows'):
                continue
            if any(_file_hash(saved['reports'][role]['path']) != result['report_fingerprints'][role]
                   for role in ('native_xml', 'sales')):
                raise ValueError('Changed source')
            if _hash(_reviews(_review_path(base, scope, path.stem))[0]) != reg['review_hash']:
                raise ValueError('Changed links')
            for row in reg['rows']:
                f = row['bill']
                if f['side'] != 'out':
                    continue
                if row['status'] in ('Matched + credited', 'Tally credit found'):
                    pending.pop(f['key'], None)
                    linked.pop(f['key'], None)
                elif f['day'][:7] == path.stem:
                    pending[f['key']] = f
                if (f['key'] in pending and row['status'] == 'Matched in IDS'
                        and row['checkout']['day'][:7] == path.stem):
                    linked[f['key']] = row['checkout']
        except (OSError, KeyError, TypeError, ValueError):
            warnings.append('Recheck ' + path.stem + ' before relying on earlier transfers.')
    # A matched IDS credit with no Tally evidence stays visible in later months.
    # Reserve both references so a second checkout cannot reuse that debit.
    pins = [{'out': pending[k]['ref'], 'in': b['ref'], 'keys': [k,b['key']]}
            for k,b in linked.items()]
    return list(pending.values()) + list(linked.values()), pins


def attach_transfers(result, native, mappings, profile, base=None, client=None):
    ledger = mappings.get('sales_clearing_ledger')
    period = result['period']
    month = period['from'][:7]
    company = result['company']
    history = profile.get('posting_history_scope', {})
    scope = (_hash([company, history['id'], history['company_guid']])
             if history.get('id') and history.get('company_guid') and history.get('company') == company else '')
    warnings = []
    reg = result['guest_transfers'] = dict(month=month, scope=scope, ledger=ledger,
                                            facts=[], rows=[], warnings=warnings)
    if not native or not ledger:
        warnings.append('Attach the IDS XML and select the sales clearing ledger, then check with Tally.')
        return
    current = _facts(result, native, mappings, ledger)
    if base and scope:
        from checkout_allocation import archive_debits
        current += archive_debits(base,result,native,mappings,ledger,current)
    reg['facts'] = current
    prior, pins, reviews = [], [], {'links': [], 'history': []}
    if base and scope:
        prior, pins = _prior(base, company, scope, month, ledger, warnings)
        try:
            reviews, _ = _reviews(_review_path(base, scope, month))
        except (ValueError, OSError):
            warnings.append('Saved transfer confirmations are unavailable. Check the review file.')
    elif base:
        warnings.append('Check the company profile to include prior months and save folio confirmations.')
    reg['review_hash'] = _hash(reviews)
    snapshots = {k: list(result.get(k + '_snapshot', {}).get('vouchers', []))
                 for k in ('sales', 'receipt', 'journal', 'credit')}
    if prior:
        start = min(f['day'] for f in prior)
        end = (date.fromisoformat(period['from']) - timedelta(days=1)).isoformat()
        try:
            if not client:
                raise ValueError('Live check needed')
            for k, kind in [('sales', 'Sales'), ('receipt', 'Receipt'), ('journal', 'Journal'), ('credit', 'Credit Note')]:
                snapshots[k].extend(client.voucher_snapshot(company, start, end, kind)['vouchers'])
        except Exception:
            warnings.append('Earlier Tally vouchers could not be verified. Recheck before matching.')
    facts = prior + current
    if warnings:
        facts = [dict(f, issue=f['issue'] or 'Resolve the transfer check warning first.') for f in facts]
    rows = _match(facts, snapshots, ledger, period, reviews['links'] + pins)
    earlier = {x['out'] for x in pins}
    for row in rows:
        if row['bill']['ref'] in earlier:
            row['reviewed'] = False
            row['note'] = row['note'].replace('Confirmed from folio', 'Linked in earlier checkout month')
    reg['rows'] = rows
    index = {}
    for row in rows:
        for f in (row['bill'], row['checkout']):
            if f:
                index[f['ref']] = row
    for item in result.get('collections', {}).get('rows', []):
        row = index.get(item.get('invoice'))
        if row:
            note = 'Guest transfers • ' + row['status'] + '. ' + row['note']
            if isinstance(item.get('notes'), str):
                item['notes'] += ' ' + note
            else:
                item.setdefault('notes', []).append(note)
