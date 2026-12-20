"""Compare register issues with dated stock releases. Never create balancing entries."""
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal as D, ROUND_DOWN, ROUND_HALF_UP
from pathlib import Path
from uuid import uuid4
import json
from stock_workflow import digest, money

HISTORY=('Date,MasterID,VoucherNumber,IsCancelled,IsOptional,InventoryEntriesIn.*,'
         'InventoryEntriesIn.BatchAllocations.*,InventoryEntriesOut.*,InventoryEntriesOut.BatchAllocations.*')

def average(amount,units):
    return (amount/units).quantize(D('.00001'),rounding=ROUND_DOWN)

def closing(units,rate):
    return (units*rate).quantize(D('.01'),rounding=ROUND_HALF_UP)

def key(line):return line['item'],line['store']

def balance_at(snapshot,k):
    record=snapshot.get(k,{})
    return D(record.get('quantity',0)),D(record.get('value',0))

def read_evidence(adapter,start,end,items):
    from stock_workflow_tally import name,qty
    methods=adapter.export('IssueCostMethods','StockItem','Name,CostingMethod,OpeningBalance,OpeningValue,BaseUnits',start,end)
    valid=set()
    for n in methods:
        item=name(n)
        if item in items and n.findtext('COSTINGMETHOD') in ('Average Cost','Default') and not qty(n.findtext('OPENINGBALANCE')) and not D(n.findtext('OPENINGVALUE') or '0'):
            valid.add((item,n.findtext('BASEUNITS')))
    history=defaultdict(list)
    vouchers=adapter.export('IssueCostHistory','Indexed:Stock Journal',HISTORY,start,end)
    for v in vouchers:
        if v.findtext('ISCANCELLED')!='No' or v.findtext('ISOPTIONAL')!='No':continue
        day=v.findtext('DATE') or ''
        for side in ('IN','OUT'):
            for line in v.findall('INVENTORYENTRIES'+side+'.LIST'):
                item=line.findtext('STOCKITEMNAME')
                if item not in items:continue
                stores=line.findall('.//GODOWNNAME')
                store=stores[0].text if len(stores)==1 else None
                units=qty(line.findtext('ACTUALQTY'))
                amount=abs(D(line.findtext('AMOUNT') or '0'))
                if not day or units<=0 or not amount:store=None
                history[item].append((day,store,side,units,amount))
    return valid,history

def preview(adapter,plan,pending):
    """Price only evidence-backed issue rows. No master or voucher changes."""
    active=set(map(tuple,pending))
    steps=[(doc,step) for doc in sorted(plan['documents'],key=lambda d:(d['date'],d['kind']!='Purchase'))
           for i,step in enumerate(doc['steps']) if (doc['id'],i) in active and step['stock']]
    days=sorted({s['date'] for _,s in steps if s['kind']=='Stock Out'})
    if not days:return []
    items={x['item'] for _,s in steps if s['kind']=='Stock Out' for x in s['stock']}
    first=date.fromisoformat(days[0])
    start=str(first.year-int(first.month<4))+'-04-01'
    adapter.identity()
    valid,history=read_evidence(adapter,start,days[-1],items)
    balances={day:adapter.balance(day) for day in days}
    adapter.identity()
    return forecast(steps,valid,history,balances,set(plan.get('direct_links',{}).values()))

def forecast(steps,valid,history,balances,direct=()):
    """Use the change between rounded closing values, not a displayed two-decimal rate."""
    added=defaultdict(list)
    result=[]
    for doc,s in steps:
        day=s['date']
        if s['kind']=='Stock In':
            for x in s['stock']:
                added[x['item']].append((x['store'],'IN',D(x['quantity']),D(x['value']),doc['kind']=='Purchase',day))
            continue
        ids=doc.get('issue_ids',[])
        if len(ids)!=len(s['stock']):raise ValueError('Missing original issue references. Reopen the report before checking stock costs.')
        for row_id,x in zip(ids,s['stock']):
            item,store=key(x)
            units=D(x['quantity'])
            source=doc.get('issue_costs',{}).get(row_id,{}).get('source',x['value'])
            row=dict(day=day,document=doc['id'],issue=row_id,item=item,store=store,quantity=x['quantity'],
                     unit=x['unit'],source=source,booked=x['value'],release='',difference='',note='')
            result.append(row)
            moves=[r for r in history.get(item,[]) if r[0]<=day.replace('-','')]
            incoming=sum((r[3] for r in moves if r[2]=='IN'),D(0))
            value=sum((r[4] for r in moves if r[2]=='IN'),D(0))
            issued=sum((r[3] for r in moves if r[2]=='OUT'),D(0))
            q,v=balance_at(balances[day],(item,store))
            prior=added[item]
            problem=''
            if (item,x['unit']) not in valid:problem='Check costing method, base unit or master opening stock.'
            elif any(r[1]!=store for r in moves) or any(r[0]!=store or not r[4] for r in prior):
                problem='Review multiple stores, returns or incomplete movements.'
            elif q<0 or incoming-issued!=q or (incoming==0 and v!=0) or (incoming and closing(q,average(value,incoming))!=v):
                problem='Stock history does not reproduce the dated Tally balance.'
            else:
                for _,side,qty,amount,_,_day in prior:
                    if side=='IN':
                        incoming+=qty
                        value+=amount
                        q+=qty
                    else:q-=qty
                if q<units or not incoming:problem='Insufficient verified stock.'
                else:
                    rate=average(value,incoming)
                    before=closing(q,rate)
                    after=closing(q-units,rate)
                    cost=before-after
                    today=[r for r in prior if r[5]==day]
                    if any(r[1]=='IN' for r in today):
                        if row_id in direct and len(today)==1 and q==units==today[0][2]:
                            cost=today[0][3]
                            row['basis']='Matched receipt issued in full at its inventory value'
                        else:problem='Review the mixed receipt and issue costs before posting.'
                    if not problem and cost<=0:problem='Zero or negative release requires review.'
                    if not problem:
                        row.update(rate=str(rate),before_qty=str(q),after_qty=str(q-units),before=money(before),after=money(after),
                                   release=money(cost),difference=money(D(source)-cost))
            row['note']=problem
            added[item].append((store,'OUT',units,D(x['value']),not problem,day))
    return result

def choices(rows):
    return {r['issue']:r['release'] for r in rows if r.get('issue') and r['release'] and D(r['difference']) and not r.get('note')}

def summary(rows):
    priced=[r for r in rows if r.get('release')]
    gaps=[r for r in priced if D(r['difference'])]
    total=sum((D(r['difference']) for r in priced),D(0))
    unknown=len(rows)-len(priced)
    label=f'{len(gaps)} differing rows   |   Register less stock release ₹{total:,.2f}'
    if unknown:label+=f'   |   {unknown} unpriced rows excluded'
    return label

def scope_folder(adapter):
    return adapter.path.parent.parent/'stock_valuations'/adapter.scope

def store_file(path,data):
    path.parent.mkdir(parents=True,exist_ok=True)
    temp=path.with_suffix('.'+uuid4().hex+'.tmp')
    temp.write_text(json.dumps(dict(record=data,checksum=digest(data)),ensure_ascii=False),encoding='utf8')
    temp.replace(path)

def read_file(path,adapter):
    payload=json.loads(path.read_text(encoding='utf8'))
    data=payload['record']
    if digest(data)!=payload['checksum'] or (data['company'],data['guid'],data['scope'])!=(adapter.company,adapter.guid,adapter.scope):
        raise ValueError('Stock cost review belongs to a different company or was changed.')
    return data

def record(adapter,period,rows,label):
    stamp=datetime.now().strftime('%Y%m%d-%H%M%S-%f')
    data=dict(company=adapter.company,guid=adapter.guid,scope=adapter.scope,period=period,rows=rows,label=label)
    path=scope_folder(adapter)/(stamp+'.json')
    store_file(path,data)
    return path

def base_key(plan):
    return digest([plan['company'],plan['guid'],plan['scope'],plan['period'],plan['sources'],
                   [[doc['id'],doc['hash']] for doc in plan['documents']]])

def costed(plan,rows,build):
    values=choices(rows)
    if not values:return plan
    priced=build(values)
    if priced['errors'] or any(d['errors'] for d in priced['documents']) or priced['missing_items']:
        raise ValueError('Review the item and expense accounts before applying a stock cost.')
    if priced['issue_coverage']!=plan['issue_coverage'] or priced.get('coverage_updates')!=plan.get('coverage_updates'):
        raise ValueError('Source coverage changed during valuation. Check the original reports again.')
    for d in priced['documents']:
        for i in d.get('issue_costs',{}):
            row=next(r for r in rows if r.get('issue')==i)
            if row['document']!=d['id'] or D(row['source'])!=D(d['issue_costs'][i]['source']):
                raise ValueError('The source issue changed. Check with Tally again.')
    priced['valuation']=dict(key=base_key(plan),rows=rows,original=plan['signature'])
    return priced

def recheck(adapter,plan,pending):
    rows=preview(adapter,plan,pending)
    previous={r['issue']:r for r in plan['valuation']['rows']}
    for row in rows:
        old=previous.get(row['issue'])
        # A verified direct receipt may already be in Tally on an interrupted save.
        # Preserve its net purchase value only if the exact balances still agree.
        if old and old.get('basis') and not row.get('basis') and row['issue'] in plan['direct_links'].values():
            if (row.get('after_qty') and D(row['after_qty'])==0 and
                any(s['kind']=='Stock In' and s['date']==row['day'] and key(x)==key(row)
                    and D(x['quantity'])==D(row['quantity']) and D(x['value'])==D(old['release'])
                    for d in plan['documents'] if d['kind']=='Purchase' for s in d['steps'] for x in s['stock'])):
                row['release']=old['release']
        if not old or any(row.get(field)!=old.get(field) for field in
            ('document','day','item','store','quantity','unit','source','before','after','release','before_qty','after_qty')):
            raise ValueError(row['item']+' stock valuation changed. Check with Tally again before saving.')
        if row['issue'] in choices([old]) and row['booked']!=old['release']:
            raise ValueError('Reviewed cost and proposed posting differ. Check again.')

def remember_costs(adapter,plan):
    if not plan.get('valuation'):return
    v=plan['valuation']
    path=scope_folder(adapter)/'approved'/(v['key']+'.json')
    data=dict(company=adapter.company,guid=adapter.guid,scope=adapter.scope,rows=v['rows'],key=v['key'],
              booked=[d['hash'] for d in plan['documents']])
    store_file(path,data)

def restore(adapter,plan,build):
    from contextlib import closing as close
    path=scope_folder(adapter)/'approved'/(base_key(plan)+'.json')
    if not path.exists() or not adapter.path.exists():return plan
    saved=read_file(path,adapter)
    if saved['key']!=base_key(plan):raise ValueError('Review the source and saved cost selection.')
    with close(adapter.history(read_only=True)) as db:
        if not any(db.execute('SELECT 1 FROM phase WHERE key=?',(adapter.phase_key(d,0),)).fetchone()
                   for d in plan['documents'] if d['kind']=='Consumption' and any(i in choices(saved['rows']) for i in d.get('issue_ids',[]))):
            return plan
    result=costed(plan,saved['rows'],build)
    if [d['hash'] for d in result['documents']]!=saved['booked']:
        raise ValueError('Saved stock costs differ from the current review. Check posting history.')
    return result

def guard_release(plan,doc,snapshot,when):
    if not doc.get('issue_costs'):return
    proof={}
    rows=[r for r in plan.get('valuation',{}).get('rows',[]) if r['document']==doc['id']]
    changed={key(r) for r in rows if r['issue'] in doc['issue_costs']}
    if choices(rows)!={i:v['booked'] for i,v in doc['issue_costs'].items()}:
        raise ValueError('The reviewed stock cost changed. Check with Tally again.')
    for row in rows:
        if key(row) not in changed:continue
        if when=='before' and key(row) in proof:continue
        proof[key(row)]=row
    if not proof or any(not row.get(when) for row in proof.values()):
        raise ValueError('Missing stock cost verification. Recheck before saving.')
    for k,row in proof.items():
        if balance_at(snapshot,k)!=(D(row[when+'_qty']),D(row[when])):
            raise ValueError(k[0]+' / '+k[1]+'. Stock differs from the reviewed '+when+' balance. Posting paused. Check saved entries before continuing.')

def reconcile(before,after,moves,period):
    """Separate receipts from the net release. Retain both the register and ledger values."""
    rows=[]
    for k,parts in moves.items():
        bq,bv=balance_at(before,k)
        aq,av=balance_at(after,k)
        receipts=sum((D(x['value']) for kind,x,src in parts if kind=='Stock In'),D(0))
        outs=[(x,src) for kind,x,src in parts if kind=='Stock Out']
        source=sum((D(src) for x,src in outs),D(0))
        booked=sum((D(x['value']) for x,src in outs),D(0))
        qty=sum((D(x['quantity']) for x,src in outs),D(0))
        release=bv+receipts-av
        if not outs and not release:continue
        note=''
        if not outs:note='Receipt valuation changed. Check the stock basis separately.'
        elif receipts:note='Net change includes receipts. Check the dated values.'
        elif period['from']!=period['to']:note='Net stock change over the batch date range.'
        rows.append(dict(item=k[0],store=k[1],day=period['to'],quantity=str(qty),unit=parts[0][1]['unit'],
                         source=money(source),booked=money(booked),release=money(release),difference=money(source-release),
                         before=money(bv),after=money(av),before_qty=str(bq),after_qty=str(aq),receipts=money(receipts),note=note))
    return rows
