"""Monthly supplier account roll-forward for the user's existing summary format.

This report reads posted vouchers; it does not infer bill ages, calculate taxes,
or allocate unmatched payments. Only Sundry Creditors and subgroups are included.
"""
import calendar
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal
import re
from xml.etree import ElementTree as ET

from hotel_accounts import _objects, ancestry, number
from company_checks import check_company
from tally_client import _envelope, _text, TallyError

ZERO=Decimal(0)
FIELDS=('Date,GUID,MasterID,VoucherTypeName,VoucherNumber,Reference,Narration,IsCancelled,IsOptional,'
        'AllLedgerEntries.LedgerName,AllLedgerEntries.Amount')

def month_dates(month):
    if not re.fullmatch(r'\d{4}-\d{2}',month):raise ValueError('Enter the reporting month as YYYY-MM.')
    start=date.fromisoformat(month+'-01')
    return start,date(start.year,start.month,calendar.monthrange(start.year,start.month)[1])

def normal_name(value):
    value=re.sub(r'\([^)]*\)','',value.casefold())
    value=re.sub(r'^m\s*/\s*s\.?\s*','',value)
    for old,new in [('private','pvt'),('limited','ltd'),('&','and')]:value=value.replace(old,new)
    return re.sub(r'[^a-z0-9]','',value)

def name_variant(value):
    value=re.sub(r'\([^)]*\)','',value.casefold())
    value=re.sub(r'^m\s*/\s*s\.?\s*','',value).replace('&',' and ')
    words=re.findall(r'[a-z0-9]+',value)
    spellings={'distributers':'distributors','electrcials':'electricals','enetrprises':'enterprises',
               'entreprises':'enterprises','services':'service','farms':'farm','foods':'food',
               'paints':'paint','solutions':'solution','technologes':'technologies'}
    return ''.join(spellings.get(w,w) for w in words if w not in {'private','pvt','limited','ltd','llp','company'})

def build_month(company,guid,month,groups,ledgers,vouchers):
    start,end=month_dates(month)
    gm={g['name']:g for g in groups}
    root=[g for g in groups if (g['reserved'] or g['name'])=='Sundry Creditors']
    if len(root)!=1:raise ValueError('Cannot identify the Sundry Creditors control group.')
    root=root[0]
    parents={l['name']:ancestry(l['parent'],gm) for l in ledgers}
    creditors={l['name']:l for l in ledgers if root['name'] in parents[l['name']]}
    cash={l['name'] for l in ledgers if any((gm.get(g,{}).get('reserved') or g).casefold() in
          {'bank accounts','cash-in-hand','bank od a/c'} for g in parents[l['name']])}
    # Read actual withholding postings only, never rates in the template.
    tds={l['name'] for l in ledgers if normal_name(l['name'])=='tdspayable'}
    totals={n:{k:ZERO for k in ('additions','tds','debits','paid','credit','debit')} for n in creditors}
    notes=defaultdict(set);proof=[];seen=set()
    for v in vouchers:
        day=v['date'];identity=v['guid']
        if not identity or identity in seen:raise ValueError('Missing or repeated voucher identity in Tally.')
        seen.add(identity)
        if not start.strftime('%Y%m%d')<=day<=end.strftime('%Y%m%d'):
            raise ValueError('Tally returned a voucher outside the reporting month.')
        flags=[v['iscancelled'].lower(),v['isoptional'].lower()]
        if any(f not in ('yes','no','true','false') for f in flags):raise ValueError('Unknown voucher status in Tally.')
        if any(f in ('yes','true') for f in flags):continue
        entries=defaultdict(Decimal)
        for e in v['entries']:entries[e['ledger']]+=number(e['amount'] or '0')
        parties={n:a for n,a in entries.items() if n in creditors and a}
        if not parties:continue
        withholding=sum((a for n,a in entries.items() if n in tds),ZERO)
        money=sum((a for n,a in entries.items() if n in cash),ZERO)
        if withholding and len(parties)!=1:
            raise ValueError(f"Voucher {v['vouchertypename']} {v['vouchernumber']} has TDS for multiple suppliers. Review its supplier split first.")
        negative={n:a for n,a in parties.items() if a<0}
        if money>0 and len(parties)>1 and (len(negative)!=len(parties) or money!=-sum(parties.values(),ZERO)):
            raise ValueError(f"Voucher {v['vouchertypename']} {v['vouchernumber']} needs a supplier payment split.")
        for n,a in parties.items():
            row=totals[n];allocated={k:ZERO for k in ('additions','tds','debits','paid')}
            if a>0:
                row['credit']+=a
                if withholding<0:raise ValueError('A supplier credit with reversed TDS needs review.')
                allocated['additions']=a+withholding;allocated['tds']=withholding
                if v['vouchertypename'] not in ('Purchase','Journal'):
                    notes[n].add('Monthly credits include '+v['vouchertypename'])
            else:
                row['debit']+=a
                if withholding<0 or withholding>-a:raise ValueError('Supplier TDS split needs review before export.')
                allocated['tds']=withholding
                remaining=-a-withholding
                allocated['paid']=min(remaining,money) if money>0 else ZERO
                allocated['debits']=remaining-allocated['paid']
                if allocated['debits']:
                    notes[n].add('Non-cash debit adjustments included')
            assert allocated['additions']-allocated['tds']-allocated['debits']-allocated['paid']==a
            for k,val in allocated.items():row[k]+=val
            proof.append(dict(supplier=n,date=day,voucher_type=v['vouchertypename'],voucher_number=v['vouchernumber'],
                              guid=identity,reference=v.get('reference',''),amount=a,**allocated))
    records=[]
    for n,l in creditors.items():
        row=totals[n]
        if row['credit']!=number(l['credit']) or row['debit']!=number(l['debit']):
            raise ValueError('Voucher totals do not match the monthly supplier ledger: '+n)
        opening=number(l['opening']);closing=number(l['closing'])
        computed=opening+row['additions']-row['tds']-row['debits']-row['paid']
        if computed!=closing:raise ValueError('Monthly closing balance does not reconcile for '+n)
        records.append(dict(supplier=n,guid=l.get('guid',''),opening=opening,closing=closing,
                            **{k:row[k] for k in ('additions','tds','debits','paid')},notes='; '.join(sorted(notes[n]))))
    control={k:sum((number(l[k]) for l in creditors.values()),ZERO) for k in ('opening','closing','debit','credit')}
    if any(control[k]!=number(root[k]) for k in control):raise ValueError('Supplier monthly totals do not match the Sundry Creditors group.')
    sums={k:sum((r[k] for r in records),ZERO) for k in ('opening','additions','tds','debits','paid','closing')}
    return dict(company=company,guid=guid,month=month,start=start.isoformat(),end=end.isoformat(),
                checked=datetime.now().astimezone().isoformat(timespec='seconds'),records=records,totals=sums,proof=proof)

def read_month(client,company,guid,month):
    start,end=month_dates(month)
    if end>=date.today():raise ValueError('Choose a completed month for the month-end supplier summary.')
    check_company(client,company,guid)
    co=client.read_collection(client.request(_envelope('BBMonthlyCreditorCompany','Company','Name,GUID,StartingFrom',company)))
    selected=[n for n in co.findall('COMPANY') if _text(n,'GUID')==guid]
    if len(selected)!=1 or start.strftime('%Y%m%d')<_text(selected[0],'STARTINGFROM'):
        raise ValueError('The reporting month is before this company starts or its identity could not be verified.')
    groups=_objects(client,'Group',company,start.isoformat(),end.isoformat())
    ledgers=_objects(client,'Ledger',company,start.isoformat(),end.isoformat())
    root=client.request(_envelope('BBMonthlyCreditorVouchers','Voucher',FIELDS,company,from_date=start.strftime('%Y%m%d'),to_date=end.strftime('%Y%m%d')))
    vouchers=[]
    for v in client.read_collection(root).findall('VOUCHER'):
        row={tag.lower():_text(v,tag) for tag in ('DATE','GUID','VOUCHERTYPENAME','VOUCHERNUMBER','REFERENCE','ISCANCELLED','ISOPTIONAL')}
        row['entries']=[dict(ledger=_text(e,'LEDGERNAME'),amount=_text(e,'AMOUNT')) for e in
                        (v.findall('ALLLEDGERENTRIES.LIST') or v.findall('LEDGERENTRIES.LIST'))]
        vouchers.append(row)
    result=build_month(company,guid,month,groups,ledgers,vouchers)
    check_company(client,company,guid)
    return result
