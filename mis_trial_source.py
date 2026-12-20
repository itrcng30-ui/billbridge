"""Read-only monthly Tally balances and company-bound MIS mappings.

Tally amounts use debit negative / credit positive. No posting API is called.
SPDX-License-Identifier: MIT
"""
from __future__ import annotations
import calendar
from copy import deepcopy
from datetime import date, datetime, timezone
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import hashlib
import json
from pathlib import Path
import re
from tally_client import TallyClient, TallyError, _envelope, _text

ZERO = Decimal('0')
CENT = Decimal('.01')
PL_ROOTS = {'Sales Accounts', 'Purchase Accounts', 'Direct Incomes',
            'Indirect Incomes', 'Direct Expenses', 'Indirect Expenses'}
INCOME_ROOTS = {'Sales Accounts', 'Direct Incomes', 'Indirect Incomes'}
HEAD_RANGES = ((8,17),(21,23),(32,54),(59,62),(67,80),(85,99),(104,120),(125,131))
HEAD_ROWS = tuple(r for a,b in HEAD_RANGES for r in range(a,b+1))


def number(value):
    raw = str(value).strip().replace(',', '')
    if len(raw)>100 or not re.fullmatch(r'[+-]?(?:\d+(?:\.\d*)?|\.\d+)',raw):
        raise ValueError('Missing or invalid accounting amount: '+raw[:40])
    result=Decimal(raw)
    if not result.is_finite():raise ValueError('Accounting amounts must be finite.')
    return result


def money(value):
    return format(number(value).quantize(CENT,rounding=ROUND_HALF_UP),'.2f')


def month_periods(first, last):
    if not re.fullmatch(r'\d{4}-\d{2}',first) or not re.fullmatch(r'\d{4}-\d{2}',last):
        raise ValueError('Use months in YYYY-MM format.')
    start=date.fromisoformat(first+'-01');end=date.fromisoformat(last+'-01')
    fy=lambda d:d.year if d.month>=4 else d.year-1
    if start>end or fy(start)!=fy(end):raise ValueError('Choose chronological months within one April–March financial year.')
    result=[]
    while start<=end:
        result.append((start.isoformat(),date(start.year,start.month,calendar.monthrange(start.year,start.month)[1]).isoformat()))
        start=date(start.year+start.month//12,start.month%12+1,1)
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


def fetch_months(client, company, first, last, progress=lambda _:None):
    periods=month_periods(first,last)
    if not isinstance(company,str) or not company.strip():raise ValueError('Choose the exact open Tally company.')
    if company not in client.companies():raise ValueError('Open the selected company in Tally: '+company)
    ids=getattr(client,'_company_guids',{}).get(company,set())
    if len(ids)!=1 or not next(iter(ids)):raise ValueError('The selected Tally company does not have a unique GUID.')
    guid=next(iter(ids));groups=_objects(client,'Group',company)
    by_group={x['name']:x for x in groups}
    for item in groups:ancestry(item['name'],by_group)
    snapshots=[];roster=None
    for start,end in periods:
        progress('Reading MIS balances for '+start[:7])
        ledgers=_objects(client,'Ledger',company,start,end)
        current={(x['name'],x['guid'],x['parent']) for x in ledgers}
        if roster is not None and current!=roster:raise ValueError('Tally ledger masters changed during the read. Refresh the complete period.')
        roster=current
        controls=_objects(client,'Group',company,start,end)
        if {(x['name'],x['guid'],x['parent'])for x in groups}!={(x['name'],x['guid'],x['parent'])for x in controls}:
            raise ValueError('Tally groups changed during the read. Refresh the complete period.')
        for ledger in ledgers:ledger['pl_root']=root_category(ledger,by_group)
        checks=[]
        for control in controls:
            canonical=control['reserved'] or control['name']
            if canonical not in PL_ROOTS:continue
            actual=sum((number(x['credit'])+number(x['debit']) for x in ledgers if x['pl_root']==canonical),ZERO)
            expected=number(control['credit'])+number(control['debit'])
            checks.append({'check':canonical,'source':str(expected),'ledgers':str(actual),'difference':str(actual-expected)})
        if {c['check']for c in checks} != PL_ROOTS:
            raise ValueError('Tally did not return all six standard P&L group controls.')
        trial=sum((number(x['credit'])+number(x['debit'])for x in ledgers),ZERO)
        checks.append({'check':'All-ledger transaction balance','source':'0','ledgers':str(trial),'difference':str(trial)})
        snapshots.append({'month':start[:7],'ledgers':ledgers,'checks':checks})
    if company not in client.companies() or getattr(client,'_company_guids',{}).get(company)!=ids:
        raise ValueError('The selected Tally company changed during the read. Refresh.')
    return {'version':1,'company':company,'company_guid':guid,'first':first,'last':last,
            'fetched_at':datetime.now(timezone.utc).isoformat(),'groups':groups,'months':snapshots}

