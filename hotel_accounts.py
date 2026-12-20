"""Read period expense and revenue balances from the verified Tally company.
Balance and ancestry checks are shared with the hotel MIS schedule export.
SPDX-License-Identifier: MIT
"""
from collections import defaultdict
from datetime import datetime
from decimal import Decimal
from tally_client import TallyError, _envelope, _text

CENT = Decimal('0.01')
PL_ROOTS = {'Sales Accounts','Purchase Accounts','Direct Incomes','Indirect Incomes','Direct Expenses','Indirect Expenses'}
INCOME_ROOTS = {'Sales Accounts','Direct Incomes','Indirect Incomes'}

def number(value):
    result = Decimal(str(value).replace(',','').strip())
    if not result.is_finite():
        raise ValueError('Tally returned an invalid ledger balance.')
    return result


def _objects(client, kind, company, start='', end=''):
    fields='Name,GUID,Parent,ReservedName,IsRevenue,IsDeemedPositive'
    if start:fields+=',OpeningBalance,ClosingBalance,DebitTotals,CreditTotals'
    root=client.request(_envelope('BillBridgeMIS'+kind,kind,fields,company,
                                from_date=start.replace('-',''),to_date=end.replace('-','')))
    nodes=client.read_collection(root).findall(kind.upper());result=[];names=set();guids=set()
    if not nodes:raise TallyError('Tally returned no '+kind.lower()+'s. MIS export stopped.')
    for node in nodes:
        name=_text(node,'NAME') or node.get('NAME','').strip()
        guid=_text(node,'GUID')
        if not name or name.casefold() in names or (guid and guid in guids):
            raise TallyError('Tally returned a missing or duplicate '+kind.lower()+' identity.')
        names.add(name.casefold());guids.add(guid)
        item={'name':name,'guid':guid,'parent':_text(node,'PARENT'),
              'reserved':node.get('RESERVEDNAME','') or _text(node,'RESERVEDNAME')}
        if start:
            for tag,key in [('OPENINGBALANCE','opening'),('CLOSINGBALANCE','closing'),('DEBITTOTALS','debit'),('CREDITTOTALS','credit')]:
                if node.find(tag) is None:raise TallyError('Tally omitted '+tag+' for '+name+'. Refresh before exporting.')
                # Tally exports an existing empty Amount element for an actual zero.
                item[key]=str(number(_text(node,tag) or '0'))
            if number(item['debit'])>0 or number(item['credit'])<0:
                raise TallyError('Unexpected debit/credit sign from Tally for '+name)
            # Tally's reserved accumulated P&L ledger has a computed closing
            # profit and is not a posted transaction roll-forward.
            computed_pl=(item['reserved'] or name)=='Profit & Loss A/c'
            if not computed_pl and abs(number(item['closing'])-number(item['opening'])-number(item['debit'])-number(item['credit']))>CENT:
                raise TallyError('Opening + transactions does not equal closing for '+name)
        result.append(item)
    return result


def ancestry(parent, groups):
    chain=[];seen=set()
    while parent and parent.casefold() not in ('primary','\x04 primary'):
        if parent in seen:raise ValueError('Circular Tally group hierarchy: '+parent)
        seen.add(parent);chain.append(parent)
        if parent not in groups:
            if parent in PL_ROOTS:break
            raise ValueError('Missing parent group: '+parent)
        parent=groups[parent]['parent']
    return chain


def root_category(ledger, groups):
    for name in ancestry(ledger['parent'],groups):
        canonical=groups.get(name,{}).get('reserved') or name
        if canonical in PL_ROOTS:return canonical
    return ''


def booked_category(name, parents, root):
    ledger = ' '.join(name.casefold().split())
    group_names = {p.casefold() for p in parents}
    if root in INCOME_ROOTS:
        return root
    if 'heat, light and power' in group_names:
        return 'HLP'
    if ledger in ('garbage removal charges','waste collection','waste removal'):
        return 'Waste'
    if ledger in ('mini bar cost','minibar cost'):
        return 'Minibar'
    if ledger in ('guest supplies','house keeping supplies','printing & stationery -guest',
                  'laundry charges','linen purchase','internet charges -guest','cable charges'):
        return 'Room-related supplies and services'
    if ledger=='management fee':
        return 'Management fees'
    if ledger in ('software charges','telephone & mobile charges'):
        return 'Information and telecommunications'
    if ledger in ('beverage consumption','beverages','beverage cost'):
        return 'Beverage'
    if ledger in ('liquor consumption','liquor cost'):
        return 'Liquor'
    if 'food cost' in group_names:
        return 'Food'
    known = {'employee expenses':'Employee expenses','repairs and maintenance':'Repairs and maintenance',
             'sales & marketing':'Sales and marketing','administrative expenses':'Administration',
             'other operating expenses':'Other operating expenses'}
    return next((known[p.casefold()] for p in parents if p.casefold() in known),parents[0])


def period_accounts(client, company, guid, start, end):
    from consumption_reports import period
    period(start,end)
    def identity():
        if company not in client.companies() or client._company_guids.get(company)!={guid}:
            raise ValueError('Open the same hotel company in Tally and refresh the costs.')
    identity()
    groups = {g['name']:g for g in _objects(client,'Group',company,start,end)}
    ledgers = _objects(client,'Ledger',company,start,end)
    records = []
    by_root = defaultdict(Decimal)
    trial = Decimal(0)
    for ledger in ledgers:
        movement = number(ledger['credit']) + number(ledger['debit'])
        trial += movement
        root = root_category(ledger,groups)
        if not root:
            continue
        by_root[root] += movement
        name = ledger['name']
        parents = ancestry(ledger['parent'],groups)
        category = booked_category(name,parents,root)
        side = 'Income' if root in INCOME_ROOTS else 'Expense'
        records.append(dict(ledger=name,parent=ledger['parent'],root=root,category=category,side=side,
                            debit=-number(ledger['debit']),credit=number(ledger['credit']),
                            amount=movement if side=='Income' else -movement))
    controls={g['reserved'] or g['name']:number(g['debit'])+number(g['credit']) for g in groups.values()
              if (g['reserved'] or g['name']) in PL_ROOTS}
    if trial or set(controls)!=PL_ROOTS or any(by_root[k]!=v for k,v in controls.items()):
        raise ValueError('The Tally ledger totals do not reconcile to its period group totals. Refresh this report.')
    identity()
    return dict(company=company,guid=guid,start=start,end=end,records=records,
                checked=datetime.now().astimezone().isoformat(timespec='seconds'))


