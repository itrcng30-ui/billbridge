"""Compare store closing reports with live godown balances and prepare review proposals."""
from collections import defaultdict
from datetime import date
from decimal import Decimal
import json
from pathlib import Path
from tempfile import NamedTemporaryFile

from opening_stock import inspect_store
from stock_workflow_tally import name


def product(text):
    return ''.join(c for c in text.casefold() if c.isalnum())


def comparison(files, balances, units):
    stores = {f['store'] for f in files}
    if len(stores) != len(files):
        raise ValueError('Choose one closing report per store.')
    rows = []
    totals = []
    for report in files:
        store = report['store']
        available = {item: balance for (item, location), balance in balances.items()
                     if location == store and (balance['quantity'] or balance['value'])}
        used = set()
        codes = defaultdict(list)
        for item in units:
            code, sep, description = item.partition(' - ')
            if sep:
                codes[code].append(item)
        for line in report['rows']:
            code = line['code']
            base = code.removesuffix('-1')
            candidates = list(codes[code])
            if base != code:
                candidates.extend(item for item in codes[base]
                                  if product(item.partition(' - ')[2]) == product(line['description']))
            active = [item for item in candidates if item in available]
            choices = active or [i for i in candidates if any(n == i and b['quantity'] for (n, _), b in balances.items())] or candidates
            item = choices[0] if len(choices) == 1 else ''
            if len(choices) > 1 or (item and item in used):
                raise ValueError(f'{store} / {code}: multiple stock records match this item. Review the item mapping.')
            if item:
                used.add(item)
            balance = available.get(item, {})
            q, v = Decimal(line['quantity']), Decimal(line['value'])
            tq, tv = balance.get('quantity', Decimal(0)), balance.get('value', Decimal(0))
            delta = q - tq
            other = [location for (n, location), b in balances.items()
                     if item and n == item and location != store and delta > 0 and b['quantity'] >= delta]
            if not item:
                action = 'Confirm item mapping'
            elif units[item].strip().casefold() != line['unit'].casefold():
                action = 'Confirm stock unit'
            elif delta and other:
                action = 'Review store transfer'
            elif delta:
                action = 'Review count increase' if delta > 0 else 'Review count decrease'
            elif v != tv:
                action = 'Review valuation'
            else:
                action = 'Matched'
            rows.append(dict(store=store, code=code, description=line['description'], unit=line['unit'],
                             item=item, tally_unit=units.get(item,''), excel_qty=str(q), tally_qty=str(tq), excel_value=str(v),
                             tally_value=str(tv), qty_change=str(delta), value_change=str(v-tv), action=action,
                             other_stores=other, source=f"{Path(report['path']).name} / {line['sheet']} row {line['source_row']}"))
        for item in sorted(available.keys() - used):
            bal = available[item]
            rows.append(dict(store=store, code=item.partition(' - ')[0], description=item, unit=units.get(item,''),
                             item=item,tally_unit=units.get(item,''), excel_qty='0', tally_qty=str(bal['quantity']), excel_value='0',
                             tally_value=str(bal['value']), qty_change=str(-bal['quantity']), value_change=str(-bal['value']),
                             action='Check item absent from Excel',other_stores=[], source='Absent from supplied store sheet'))
        excel = Decimal(report['total'])
        tally = sum((b['value'] for b in available.values()), Decimal(0))
        if sum((Decimal(r['value_change']) for r in rows if r['store']==store),Decimal(0)) != excel-tally:
            raise ValueError(f'{store}: comparison does not reconcile to the store totals.')
        totals.append(dict(store=store, excel=str(excel), tally=str(tally), change=str(excel-tally)))
    return totals, rows


def prepare(adapter, paths, day):
    date.fromisoformat(day)
    files = [inspect_store(path) for path in paths]
    if not files:
        raise ValueError('Choose at least one store report.')
    for f in files:
        if not f['valid']:
            raise ValueError(Path(f['path']).name+' — '+'\n'.join(f['errors']))
    adapter.identity()
    units = {name(n):n.findtext('BASEUNITS') or '' for n in adapter.export('ClosingItems','StockItem','Name,BaseUnits')}
    locations = {name(n) for n in adapter.export('ClosingStores','Godown','Name')}
    missing = {f['store'] for f in files} - locations
    if missing:
        raise ValueError('Confirm the Tally godown for '+', '.join(sorted(missing)))
    totals, rows = comparison(files,adapter.balance(day),units)
    adapter.identity()
    return dict(company=adapter.company,guid=adapter.guid,date=day,totals=totals,rows=rows,
                sources=[{k:f[k] for k in ('path','sha256','store')} for f in files])


def review_path(workspace):
    return workspace.data()/'stock_closing_reviews'/workspace.context()[2]/'latest.json'


def save_review(path, review):
    path.parent.mkdir(parents=True,exist_ok=True)
    with NamedTemporaryFile('w',encoding='utf-8',dir=path.parent,delete=False) as out:
        json.dump(review,out,ensure_ascii=False,indent=2)
        temp = Path(out.name)
    try:
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)
