"""Exact, verified RoundOff corrections to existing stock purchase vouchers."""
from collections import Counter
from decimal import Decimal
import json

from stock_workflow import bill_source_hash, company_key, digest, money


def invoice_difference(original, revised):
    """Validate a paise-only change on a previously received supplier bill."""
    def header(bill):
        return {k: v for k, v in bill.items() if k not in ('total', 'items')}

    def items(bill):
        return {row['id']: {k: v for k, v in row.items() if k not in ('value', 'source_rows')}
                for row in bill['items']}

    old_rows, new_rows = items(original), items(revised)
    if (header(original) != header(revised) or old_rows != new_rows
            or len(old_rows) != len(original['items']) or len(new_rows) != len(revised['items'])
            or original.get('charge_notes')):
        raise ValueError('RoundOff needs the same invoice, quantities, items and charges.')
    for bill in (original, revised):
        values = [Decimal(row['value']) for row in bill['items']]
        if any(not value.is_finite() or value != value.quantize(Decimal('0.01')) for value in values):
            raise ValueError('The invoice item values need exact paise amounts.')
        if sum(values) != Decimal(bill['total']):
            raise ValueError('The supplier invoice and item amounts do not reconcile.')
    delta = Decimal(revised['total']) - Decimal(original['total'])
    old_values = {row['id']: Decimal(row['value']) for row in original['items']}
    absolute_change = sum(abs(Decimal(row['value']) - old_values[row['id']]) for row in revised['items'])
    if not Decimal('0') < abs(delta) <= absolute_change < Decimal('1'):
        raise ValueError('The confirmed RoundOff difference must be a nonzero paise amount.')
    return delta


def corrected_entries(doc, record):
    """Keep the saved stock cost and add the signed RoundOff and payable difference."""
    purchase, inward = doc['steps']
    if purchase['kind'] != 'Purchase' or inward['kind'] != 'Stock In' or purchase['stock']:
        raise ValueError('RoundOff requires a purchase with a separate stock inward entry.')
    entries = purchase['entries']
    total, delta = Decimal(record['total']), Decimal(record['difference'])
    if not total.is_finite() or not delta.is_finite() or not Decimal('0') < abs(delta) < Decimal('1') or delta != Decimal(money(delta)):
        raise ValueError('Invalid approved RoundOff amount.')
    party_rows = [row for row in entries if row['ledger'] == purchase['party']]
    if (len(party_rows) != 1 or Decimal(party_rows[0]['amount']) + delta != total
            or sum(Decimal(row['amount']) for row in entries) != 0
            or sum(Decimal(row['value']) for row in inward['stock']) != total - delta
            or not record['ledger'] or any(row['ledger'].casefold() == record['ledger'].casefold() for row in entries)):
        raise ValueError('The approved RoundOff conflicts with the saved purchase or stock value.')
    return [dict(row, amount=money(total)) if row is party_rows[0] else row for row in entries] + [
        dict(ledger=record['ledger'], amount=money(-delta))
    ]


def build_record(adapter, doc, original, revised, ledger, proofs):
    if doc['id'] != 'P' + original['id']:
        raise ValueError('RoundOff review belongs to another purchase.')
    record = dict(scope=adapter.scope, company=adapter.company, guid=adapter.guid,
                  document=doc['id'], steps=[digest(step) for step in doc['steps']],
                  original=bill_source_hash(original), revised=bill_source_hash(revised),
                  total=money(revised['total']), difference=money(invoice_difference(original, revised)),
                  ledger=ledger, proofs=proofs)
    corrected_entries(doc, record)
    return record


def path_for(adapter, doc_id):
    company = company_key(adapter.company, adapter.guid)
    return adapter.path.parent.parent / 'stock_receipt_roundoffs' / company / adapter.scope / (digest(doc_id) + '.json')


def read_record(adapter, doc):
    path = path_for(adapter, doc['id'])
    if not path.is_file():
        return None
    saved = json.loads(path.read_text(encoding='utf-8'))
    record = saved['review']
    if (saved['hash'] != digest(record) or record['scope'] != adapter.scope
            or (record['company'], record['guid'], record['document']) != (adapter.company, adapter.guid, doc['id'])):
        raise ValueError('The saved RoundOff review changed.')
    # A proposed review of different account entries cannot use this correction.
    if record['steps'] != [digest(step) for step in doc['steps']]:
        return None
    corrected_entries(doc, record)
    return record


def accepts_revision(record, original, revised):
    return (record['original'] == bill_source_hash(original)
            and record['revised'] == bill_source_hash(revised)
            and record['total'] == money(revised['total'])
            and record['difference'] == money(invoice_difference(original, revised)))


def verify_live(adapter, documents):
    if not documents:
        return
    adapter.identity()
    cache = {}
    for doc in documents:
        record = read_record(adapter, doc)
        if record is None:
            raise ValueError('The approved RoundOff review changed.')
        for index, step in enumerate(doc['steps']):
            kind = adapter.kind(step)
            key = (kind, step['date'])
            if key not in cache:
                cache[key] = adapter.vouchers(kind, step['date'], step['date'])
            matches = [node for node in cache[key] if adapter.matches(node, step)]
            if len(matches) != 1:
                raise ValueError(doc['label'] + ': expected one existing Tally voucher for the RoundOff review.')
            if adapter.verify(matches[0], doc, index) != record['proofs'][index]:
                raise ValueError(doc['label'] + ': the approved RoundOff voucher identity changed.')
