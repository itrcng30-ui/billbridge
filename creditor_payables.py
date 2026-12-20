"""Read-only supplier balances and native bill outstandings, with reconciliation.

Never infer payment allocations from purchase totals or subtract one supplier's
advance from another supplier's payable. All amounts use Tally's credit-positive
sign convention. Native Bills Payable may omit unapplied payments/credits.
SPDX-License-Identifier: MIT
"""
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal
import re
from xml.etree import ElementTree as ET

from hotel_accounts import _objects, ancestry, number
from company_checks import check_company, key, tally_date
from tally_client import TallyError, _envelope, _text

ZERO = Decimal('0')
CENT = Decimal('.01')
ON_ACCOUNT = {'on account', 'on-account', 'on a/c'}


def parse_payable_bills(root, asof):
    if root.tag != 'ENVELOPE':
        raise TallyError('Tally returned an unreadable Bills Payable report.')
    rows, fields, identities = [], None, set()

    def finish():
        if fields is None:
            return
        supplier, ref = fields.get('BILLPARTY', ''), fields.get('BILLREF', '')
        raw = fields.get('BILLCL', '').replace(',', '').strip()
        match = re.fullmatch(r'([+-]?\d+(?:\.\d+)?)\s*(Dr|Cr)?', raw, re.I)
        if not supplier or not ref or not match:
            raise TallyError('A payable is missing its supplier, reference or balance. Refresh in Tally.')
        balance = Decimal(match[1])
        suffix = (match[2] or '').lower()
        if suffix:
            balance = abs(balance) * (-1 if suffix == 'dr' else 1)
        on_account = key(ref) in ON_ACCOUNT
        issued = tally_date(fields['BILLDATE']) if fields.get('BILLDATE') else None
        if issued is None and not on_account:
            raise TallyError('A supplier bill is missing its date. Check Bills Payable in Tally.')
        if issued and issued > asof:
            raise TallyError('Tally returned a bill after the selected balance date.')
        due = tally_date(fields['BILLDUE']) if fields.get('BILLDUE') else None
        identity = (key(supplier), key(ref), issued)
        if identity in identities:
            raise TallyError('Tally returned repeated supplier bill identities. Review Bills Payable in Tally.')
        identities.add(identity)
        if not balance:
            return
        days = (asof - due).days if due and not on_account and balance > 0 else None
        rows.append(dict(supplier=supplier, reference=ref, date=issued, due=due,
                         balance=balance, on_account=on_account, days=days))

    for node in root:
        if node.tag == 'BILLFIXED':
            finish()
            fields = {}
            for child in node:
                if child.tag in fields:
                    raise TallyError('Tally returned repeated bill fields.')
                fields[child.tag] = (child.text or '').strip()
        elif fields is not None and node.tag in ('BILLCL', 'BILLDUE', 'BILLOVERDUE', 'BILLFINAL', 'BILLOP'):
            if node.tag in fields:
                raise TallyError('Tally returned repeated bill fields.')
            fields[node.tag] = (node.text or '').strip()
        else:
            raise TallyError('Unexpected Bills Payable layout. A partial report cannot be used.')
    finish()
    return rows


def reconcile(company, guid, asof, groups, ledgers, bills, billwise):
    group_map = {g['name']: g for g in groups}
    roots = [g for g in groups if (g['reserved'] or g['name']) == 'Sundry Creditors']
    if len(roots) != 1:
        raise TallyError('Could not identify the Sundry Creditors control group in Tally.')
    creditor_root = roots[0]
    creditors = [l for l in ledgers if creditor_root['name'] in ancestry(l['parent'], group_map)]
    by_name = {key(l['name']): l for l in creditors}
    if len(by_name) != len(creditors):
        raise TallyError('Ambiguous supplier ledger names in Tally. Review before using this report.')
    net = sum((number(l['closing']) for l in creditors), ZERO)
    control = number(creditor_root['closing'])
    if net != control:
        raise TallyError('Supplier balances do not match the Sundry Creditors group. Refresh Tally and try again.')
    by_supplier = defaultdict(list)
    excluded = []
    for bill in bills:
        if key(bill['supplier']) not in by_name:
            excluded.append(bill)
            continue
        by_supplier[key(bill['supplier'])].append(dict(bill))
    suppliers, details = [], []
    for ledger in sorted(creditors, key=lambda l: key(l['name'])):
        items = by_supplier[key(ledger['name'])]
        closing = number(ledger['closing'])
        if not closing and not items:
            continue
        bill_balance = sum((r['balance'] for r in items), ZERO)
        difference = closing - bill_balance
        review = difference != ZERO or (billwise != 'yes' and bool(closing or items))
        if not items and closing:
            status = 'Bill details unavailable'
        elif review:
            status = 'Review allocations'
        elif closing < 0:
            status = 'Supplier advance / debit balance'
        elif any(r['on_account'] for r in items):
            status = 'On-account amount — review'
            review = True
        else:
            status = 'Reconciled to supplier balance'
        positive = [r for r in items if r['balance'] > 0 and not r['on_account']]
        overdue = sum((r['balance'] for r in positive if r['days'] is not None and r['days'] > 0), ZERO)
        due_soon = sum((r['balance'] for r in positive if r['days'] is not None and -7 <= r['days'] <= 0), ZERO)
        missing_due = sum((r['balance'] for r in positive if r['due'] is None), ZERO)
        suppliers.append(dict(supplier=ledger['name'], payable=max(closing, ZERO),
                              advance=max(-closing, ZERO), net=closing, bills=len(positive),
                              bill_balance=bill_balance, difference=difference, overdue=overdue,
                              due_soon=due_soon, missing_due=missing_due, review=review,
                              status=status))
        for row in items:
            row.update(supplier=ledger['name'], review=review, status=status)
            row['kind'] = ('On account' if row['on_account'] else 'Credit / advance' if row['balance'] < 0 else 'Bill / opening reference')
            row['due_status'] = ('Not applicable' if row['on_account'] or row['balance'] < 0 else
                                 'Due date missing' if row['days'] is None else
                                 'Overdue' if row['days'] > 0 else 'Due today' if row['days'] == 0 else 'Not yet due')
            details.append(row)
    totals = {field: sum((r[field] for r in suppliers), ZERO)
              for field in ('payable', 'advance', 'net', 'bill_balance', 'difference', 'overdue', 'due_soon', 'missing_due')}
    totals['review_suppliers'] = sum(r['review'] for r in suppliers)
    totals['payable_suppliers'] = sum(r['payable'] > 0 for r in suppliers)
    return dict(company=company, guid=guid, asof=asof, billwise=billwise,
                suppliers=suppliers, bills=sorted(details, key=lambda r: (key(r['supplier']), r['date'] or date.min, r['reference'])),
                totals=totals, control=control, excluded_bills=len(excluded),
                checked=datetime.now().astimezone().isoformat(timespec='seconds'))


def read_payables(client, company, guid, asof):
    if not isinstance(asof, date):
        raise ValueError('Choose a balance date in YYYY-MM-DD format.')
    if asof > date.today():
        raise ValueError('Choose today or an earlier balance date.')
    check_company(client, company, guid)
    result = client.request(_envelope('BBCreditorCompany', 'Company', 'Name,GUID,IsBillWiseOn,StartingFrom', company))
    selected = [n for n in client.read_collection(result).findall('COMPANY') if _text(n, 'GUID') == guid]
    if len(selected) != 1:
        raise TallyError('Could not confirm the selected company for supplier payables.')
    start = tally_date(_text(selected[0], 'STARTINGFROM'))
    if asof < start:
        raise ValueError('The balance date is before this Tally company starts.')
    enabled = _text(selected[0], 'ISBILLWISEON').lower()
    groups = _objects(client, 'Group', company, start.isoformat(), asof.isoformat())
    ledgers = _objects(client, 'Ledger', company, start.isoformat(), asof.isoformat())
    query = ET.fromstring('<ENVELOPE><HEADER><TALLYREQUEST>Export Data</TALLYREQUEST></HEADER><BODY><EXPORTDATA><REQUESTDESC><REPORTNAME>Bills Payable</REPORTNAME><STATICVARIABLES/></REQUESTDESC></EXPORTDATA></BODY></ENVELOPE>')
    variables = query.find('.//STATICVARIABLES')
    ET.SubElement(variables, 'SVCURRENTCOMPANY').text = company
    ET.SubElement(variables, 'SVEXPORTFORMAT').text = '$$SysName:XML'
    for tag, day in [('SVFROMDATE', start), ('SVTODATE', asof)]:
        ET.SubElement(variables, tag, TYPE='Date').text = day.strftime('%Y%m%d')
    bills = parse_payable_bills(client.request(ET.tostring(query, encoding='utf-8')), asof)
    report = reconcile(company, guid, asof, groups, ledgers, bills, enabled)
    check_company(client, company, guid)
    return report


def filtered(report, search='', mode='All suppliers', supplier=''):
    term = key(search)
    def accept(row):
        if supplier and key(row['supplier']) != key(supplier):
            return False
        if mode == 'Payable suppliers' and not row['payable']:
            return False
        if mode == 'Needs allocation review' and not row['review']:
            return False
        if mode == 'Overdue bills' and not row['overdue']:
            return False
        if mode == 'Due within 7 days' and not row['due_soon']:
            return False
        if mode == 'Missing due dates' and not row['missing_due']:
            return False
        if mode == 'Supplier advances' and not row['advance']:
            return False
        return True
    matched_bills = {key(r['supplier']) for r in report['bills'] if term in key(r['reference'])}
    suppliers = [r for r in report['suppliers'] if accept(r) and
                 (not term or term in key(r['supplier']) or key(r['supplier']) in matched_bills)]
    names = {key(r['supplier']) for r in suppliers}
    bills = [r for r in report['bills'] if key(r['supplier']) in names and
             (not term or term in key(r['supplier']) or term in key(r['reference']))]
    if mode == 'Overdue bills':
        bills = [r for r in bills if r['days'] is not None and r['days'] > 0]
    elif mode == 'Due within 7 days':
        bills = [r for r in bills if r['days'] is not None and -7 <= r['days'] <= 0]
    elif mode == 'Missing due dates':
        bills = [r for r in bills if r['balance'] > 0 and not r['on_account'] and r['due'] is None]
    return suppliers, bills
