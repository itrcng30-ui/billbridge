"""Review and amend the same verified Tally voucher, addressed by its saved identity."""
from contextlib import closing
from copy import deepcopy
from decimal import Decimal
import json
from pathlib import Path
import sqlite3
from tempfile import NamedTemporaryFile
from xml.etree import ElementTree as ET

from stock_backdated import _history, _verified
from stock_narration import alter_payload, financial_snapshot, purchase, text
from stock_workflow import (company_key, digest, freight_reviews, money, reviewed_freight,
                            verify_sources, _write_bill_review)
from stock_workflow_tally import FIELDS


def _atomic(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(mode='w', dir=path.parent, encoding='utf-8', delete=False) as f:
        json.dump(value, f, ensure_ascii=False)
    Path(f.name).replace(path)


def _native(adapter, doc, index, proof):
    step = doc['steps'][index]
    fields = FIELDS + ',AlterID,AllLedgerEntries.BillAllocations.*'
    day = step['date']
    rows = adapter.export('RectifyVoucher', 'Indexed:' + adapter.kind(step), fields, day, day)
    matches = [node for node in rows if (node.findtext('MASTERID') or '').strip() == proof['master_id']]
    if len(matches) != 1 or matches[0].findtext('GUID') != proof['guid'] or not adapter.matches(matches[0], step):
        raise ValueError('The original Tally voucher could not be identified. Refresh the pending list.')
    return matches[0]


def _alter(adapter, payload):
    adapter.identity()
    response = adapter.client.request(payload)
    counts = [int(response.findtext('.//' + t) or 0)
              for t in ('ALTERED', 'CREATED', 'DELETED', 'ERRORS', 'EXCEPTIONS')]
    if counts != [1, 0, 0, 0, 0]:
        raise ValueError('Tally did not confirm exactly one alteration. Refresh and check the voucher.')


def _lock(adapter):
    db = sqlite3.connect(adapter.path.with_suffix('.lock.sqlite3'), timeout=2)
    try:
        db.execute('BEGIN EXCLUSIVE')
    except Exception:
        db.close()
        raise
    return db


def read_entry(adapter, doc, index, proof):
    adapter.identity()
    node = _native(adapter, doc, index, proof)
    if adapter.verify(node, doc, index) != proof:
        raise ValueError('This voucher differs from its verified posting.')
    return node


def modify_narration(adapter, doc, index, proof, before, body):
    marker = adapter.marker(doc, index)
    if not body.strip() or 'BillBridge stock [' in body:
        raise ValueError('Enter the narration without the BillBridge tracking reference.')
    narration = ' '.join(body.split()) + ' | ' + marker
    with closing(_lock(adapter)):
        node = read_entry(adapter, doc, index, proof)
        if ET.tostring(node) != ET.tostring(before):
            raise ValueError('This voucher changed since the preview. Reopen it.')
        if node.findtext('NARRATION') != narration:
            _alter(adapter, alter_payload(adapter.company, node, narration))
        after = read_entry(adapter, doc, index, proof)
        if after.findtext('NARRATION') != narration or financial_snapshot(after) != financial_snapshot(node):
            raise ValueError('Check the voucher in Tally. Its read-back differs from the approved edit.')
        return after.findtext('VOUCHERNUMBER')


def included_document(adapter, bill, doc, prior):
    reviewed_freight(bill, prior)
    if doc.get('freight_included') or prior.get('included'):
        raise ValueError('This bill already includes freight.')
    corrected = deepcopy(doc)
    if ([s['kind'] for s in doc['steps']] != ['Purchase','Stock In'] or len(bill['items']) != 1
            or Decimal(doc['capex']) or len(doc['steps'][1]['stock']) != 1):
        raise ValueError('This correction requires one inventory item with a separate inward voucher.')
    pay, inward = corrected['steps']
    movement, = inward['stock']
    charges = Decimal(prior['amount'])
    total = Decimal(bill['total'])
    entries = {e['ledger']:e for e in pay['entries']}
    if (len(entries) != 3 or len(pay['entries']) != 3 or prior['ledger'] not in entries
            or Decimal(entries[prior['ledger']]['amount']) != -charges
            or Decimal(entries[pay['party']]['amount']) != total + charges
            or Decimal(movement['value']) != total or Decimal(doc['freight']) != charges):
        raise ValueError('The recorded goods, freight and supplier totals differ from this receipt.')
    inventory, = [e for e in entries.values() if e['ledger'] not in (pay['party'], prior['ledger'])]
    if Decimal(inventory['amount']) != -total or inventory.get('cost_allocations'):
        raise ValueError('The inventory debit requires a separate allocation review.')
    record = dict(prior, included=True, payable=money(total))
    reviewed_freight(bill, record)
    inventory['amount'] = money(charges-total)
    movement['value'] = money(total-charges)
    entries[pay['party']]['amount'] = money(total)
    corrected['freight_included'] = True
    line, = bill['items']
    choices = {'lines':{line['id']:{'treatment':'Inventory','store':movement['store']}}}
    corrected['narrations'] = purchase(dict(bill, invoice_date=pay['invoice_date']), choices, corrected['steps'], record)
    corrected['hash'] = digest([adapter.scope, adapter.company, adapter.guid, corrected['id'], corrected['steps']])
    return corrected, record


def _archives(adapter, batch, bill, old, new, review, phases):
    root = adapter.path.parent.parent / 'stock_source_baselines' / company_key(adapter.company,adapter.guid) / batch['month']
    copies = []
    for path in root.glob('*.json'):
        saved = json.loads(path.read_text(encoding='utf-8'))
        plan = saved['plan']
        if not any(d == old for d in plan['documents']) or saved['scope'] != adapter.scope or not _verified(adapter,plan,phases):
            continue
        if saved['hash'] != digest([saved['batch'],plan,saved['decisions']]):
            raise ValueError('The original source archive changed.')
        source = next((b for b in saved['batch']['bills'] if b['id'] == bill['id']), None)
        if not source or any(source[k] != bill[k] for k in ('total','items','grr','invoice','charge_notes')):
            raise ValueError('The attached receipt differs from its original source archive.')
        plan['documents'] = [new if d == old else d for d in plan['documents']]
        plan.setdefault('freight_reviews', {})[bill['id']] = review
        for k in ('purchases','inventory_receipts'):
            plan['totals'][k] = money(Decimal(plan['totals'][k])-Decimal(review['amount']))
        plan['signature'] = digest([plan['signature'], new['hash'], review])
        saved['hash'] = digest([saved['batch'],plan,saved['decisions']])
        copies.append((root/(saved['hash']+'.json'),saved))
    if not copies:
        raise ValueError('No verified source archive is available for this receipt.')
    return copies


def _bill_allocations(node, party):
    return [(r.findtext('NAME'), r.findtext('BILLTYPE'), Decimal(r.findtext('AMOUNT') or 0))
            for entry in node.findall('ALLLEDGERENTRIES.LIST') if (entry.findtext('LEDGERNAME') or '').strip()==party
            for r in entry.findall('BILLALLOCATIONS.LIST') if r.findtext('NAME')]


def rectify_included(adapter, batch, bill, doc):
    if (batch['company'],batch['guid']) != (adapter.company,adapter.guid) or doc['id'] != 'P'+bill['id'] or bill not in batch['bills']:
        raise ValueError('The selected receipt belongs to a different review.')
    with closing(_lock(adapter)):
        adapter.identity()
        verify_sources(batch)
        data = adapter.path.parent.parent
        current = freight_reviews(data, dict(batch,bills=[bill])).get(bill['id'])
        if not current:
            raise ValueError('The saved freight review is missing.')
        # After interruption the reviewed amount may already have been written.
        original = dict(current, payable=money(Decimal(bill['total'])+Decimal(current['amount'])))
        original.pop('included',None)
        new, review = included_document(adapter, bill, doc, original)
        phases, _ = _history(adapter)
        copies = _archives(adapter,batch,bill,doc,new,review,phases)
        masters = adapter.masters()
        directory = data/'stock_rectifications'/adapter.scope/doc['id']/new['hash']
        work = []
        for i,step in enumerate(doc['steps']):
            phase = phases[adapter.phase_key(doc,i)]
            if phase['state']!='verified' or phase['hash']!=digest(step):
                raise ValueError('Posting history changed. Refresh the pending list.')
            proof = phase['proof']
            node = _native(adapter,doc,i,proof)
            try:
                done = adapter.verify(node,new,i)==proof
            except ValueError:
                done = False
            if not done and adapter.verify(node,doc,i)!=proof:
                raise ValueError('Original voucher differs from its saved posting.')
            pay = new['steps'][0]
            if i==0:
                allocations = _bill_allocations(node,pay['party'])
                expected = Decimal(review['payable'] if done else original['payable'])
                if allocations and allocations!=[(pay['reference'],'New Ref',expected)]:
                    raise ValueError('Supplier bill allocations require a separate review.')
            if done:
                if not (directory/(str(i)+'-before.json')).is_file():
                    raise ValueError('The current voucher has no matching rectification record.')
                work.append((proof,node,None))
                continue
            template = ET.fromstring(adapter.payload(new,i,masters)).find('.//VOUCHER')
            request = ET.fromstring(alter_payload(adapter.company,node,template.findtext('NARRATION')))
            for row in template:
                if row.tag in ('ALLLEDGERENTRIES.LIST','INVENTORYENTRIESIN.LIST'):
                    allocation = row.find('BILLALLOCATIONS.LIST')
                    if allocation is not None and not allocations:
                        row.remove(allocation)
                    request.find('.//VOUCHER').append(row)
            work.append((proof,node,ET.tostring(request,encoding='utf-8')))
        for i,(proof,node,request) in enumerate(work):
            if request:
                if ET.tostring(_native(adapter,doc,i,proof))!=ET.tostring(node):
                    raise ValueError('Voucher changed during review. Open it again.')
                _atomic(directory/(str(i)+'-before.json'),dict(proof=proof,xml=ET.tostring(node,encoding='unicode')))
                _alter(adapter,request)
            after = _native(adapter,new,i,proof)
            if adapter.verify(after,new,i)!=proof or after.findtext('VOUCHERNUMBER')!=node.findtext('VOUCHERNUMBER'):
                raise ValueError('Read-back differs. Recheck the existing voucher before continuing.')
            if i==0 and _bill_allocations(after,pay['party']) != ([(pay['reference'],'New Ref',Decimal(review['payable']))] if allocations else []):
                raise ValueError('Read-back of the supplier bill allocation differs.')
        for path, record in copies:
            _atomic(path,record)
        _write_bill_review(data,batch,bill,'stock_workflow_freight',review)
        with closing(adapter.history()) as db, db:
            for i,step in enumerate(doc['steps']):
                updated = db.execute("UPDATE phase SET hash=? WHERE key=? AND hash=? AND state='verified'",
                                     (digest(new['steps'][i]),adapter.phase_key(doc,i),digest(step)))
                if updated.rowcount!=1:
                    raise ValueError('Posting history changed during the correction.')
        return new

