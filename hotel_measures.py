"""Cost, revenue and operating measures for a single hotel and reporting period."""
from collections import defaultdict
from decimal import Decimal

ROOMS = 'Room-related supplies and services'
INPUTS = ('Food revenue','Beverage revenue','Liquor revenue','Minibar revenue','Room revenue','Total hotel revenue',
          'Occupied room nights','Food covers','Rooms sold','Available room nights',
          'Electricity used (kWh)','Water used (m³)','Waste generated (kg)','Operating expenses for GOP')
COUNTS = {'Occupied room nights','Food covers','Rooms sold','Available room nights'}
BASES = {'Food':'Food revenue','Beverage':'Beverage revenue','Liquor':'Liquor revenue',
         'Minibar':'Minibar revenue',ROOMS:'Room revenue','Rooms':'Room revenue'}


def measure(title,category,value,base_label,base,kind,numerator,note=''):
    missing=[]
    if value is None:missing.append(numerator)
    if base is None:missing.append(base_label)
    reason = 'Needed: '+', '.join(missing) if missing else (base_label+' is zero' if base==0 else '')
    return dict(metric=title,category=category,cost=value,input=base_label,base=base,
                result=None if reason else value/base,kind=kind,reason=reason or note,numerator=numerator)


def hotel_measures(report,inputs,rules):
    from hotel_costing import key
    values={k:Decimal(str(v)) for k,v in inputs.items() if str(v).strip() and k in INPUTS}
    revenue=report.get('night_revenue')
    if revenue:
        if (revenue['start'],revenue['end'])!=(report['period']['start'],report['period']['end']):
            raise ValueError('The night report belongs to another costing period.')
        values['Room revenue']=Decimal(revenue['room_revenue'])
        values['Total hotel revenue']=Decimal(revenue['total'])
    accounts=report.get('accounts')
    records=[]; costs=defaultdict(Decimal); income=defaultdict(Decimal)
    if accounts:
        if (accounts['company'],accounts['guid'],accounts['start'],accounts['end'])!=(
                report['company'],report['guid'],report['period']['start'],report['period']['end']):
            raise ValueError('The Tally totals belong to another company or reporting period.')
        for entry in accounts['records']:
            row=entry.copy()
            if row['side']=='Income':
                income[row['root']]+=row['amount']
            else:
                row['category']=rules.get(key('Tally ledger',row['ledger']),row['category'])
                costs[row['category']]+=row['amount']
            records.append(row)
    nights=values.get('Occupied room nights')
    hotel_revenue=values.get('Total hotel revenue')
    comparable_sales=income.get('Sales Accounts')
    booked_room_lines=[r['amount'] for r in records if r['side']=='Income' and
                       r['root']=='Sales Accounts' and r['ledger'].casefold().startswith('room sales')]
    booked_rooms=sum(booked_room_lines) if booked_room_lines else None
    totals=[]
    all_costs=sum(costs.values(),Decimal(0)) if accounts else None
    def ratio(a,b):return a/b if a is not None and b is not None and b!=0 else None
    ordered=[k for k in ('Food','Beverage','Liquor',ROOMS,'Minibar','HLP','Waste') if k in costs]
    for cat in ordered+sorted(set(costs)-set(ordered))+(['Total booked expenses'] if accounts else []):
        cost=all_costs if cat=='Total booked expenses' else costs[cat]
        base=BASES.get(cat,'Total hotel revenue')
        den=values.get(base)
        note=('Enter '+base.lower()+' in Period figures') if den is None else (base+' is zero' if den==0 else '')
        totals.append(dict(category=cat,total=cost,share=ratio(cost,all_costs),base_label=base,base=den,
                           ratio=ratio(cost,den),booked_pct=ratio(cost,comparable_sales),per_room=ratio(cost,nights),note=note))
    metrics=[]
    def add(title,category,num,den,kind='money',label=None):
        metrics.append(measure(title,category,num,den,values.get(den),kind,label or category+' cost'))
    for cat,den in BASES.items():
        if cat=='Rooms' or cat not in costs:continue
        add(cat+' cost %',cat,costs[cat],den,'percent')
    add('Food cost per cover','Food',costs.get('Food'),'Food covers')
    if accounts and 'Food' in costs and 'Beverage' in costs:
        combined=values['Food revenue']+values['Beverage revenue'] if {'Food revenue','Beverage revenue'} <= values.keys() else None
        metrics.append(measure('Food and beverage product cost %','Food and beverage',costs['Food']+costs['Beverage'],
                       'Food + beverage revenue',combined,'percent','Food + beverage cost'))
    add('Room-related ledger cost per occupied night',ROOMS,costs.get(ROOMS),'Occupied room nights')
    add('HLP cost per occupied night','HLP',costs.get('HLP'),'Occupied room nights')
    add('HLP cost % of hotel revenue','HLP',costs.get('HLP'),'Total hotel revenue','percent')
    if accounts:
        utilities=sum((costs[k] for k in ('HLP','Waste') if k in costs),Decimal(0)) if {'HLP','Waste'} & costs.keys() else None
        add('Energy, water and waste cost per occupied night','Energy, water and waste',utilities,'Occupied room nights')
        add('Employee expense % of hotel revenue','Employee expenses',costs.get('Employee expenses'),'Total hotel revenue','percent')
    add('All booked expenses per available room','Hotel',all_costs,'Available room nights')
    add('Average daily rate (ADR)','Rooms',values.get('Room revenue'),'Rooms sold',label='Room revenue')
    add('Room revenue per available room (RevPAR)','Rooms',values.get('Room revenue'),'Available room nights',label='Room revenue')
    add('Rooms sold as % of available nights','Rooms',values.get('Rooms sold'),'Available room nights','percent','Rooms sold')
    for label,unit in [('Electricity used (kWh)','kWh'),('Water used (m³)','m³'),('Waste generated (kg)','kg')]:
        name=label.split(' (')[0]
        add(name+' per occupied room ('+unit+')','Energy, water and waste',values.get(label),'Occupied room nights','quantity',label)
    by_name={row['metric']:row for row in metrics}
    advanced=[by_name[name] for name in (
        'Rooms sold as % of available nights','Average daily rate (ADR)','Room revenue per available room (RevPAR)')]
    operating_cost=values.get('Operating expenses for GOP')
    gop=hotel_revenue-operating_cost if hotel_revenue is not None and operating_cost is not None else None
    for title,num,den,kind,label in (
        ('Total revenue per available room (TRevPAR)',hotel_revenue,'Available room nights','money','Total hotel revenue'),
        ('Total revenue per room sold (TRevPOR)',hotel_revenue,'Rooms sold','money','Total hotel revenue'),
        ('Gross operating profit margin',gop,'Total hotel revenue','percent','Gross operating profit'),
        ('Gross operating profit per available room (GOPPAR)',gop,'Available room nights','money','Gross operating profit'),
        ('Employee expense per available room',costs.get('Employee expenses'),'Available room nights','money','Employee expenses cost')):
        advanced.append(measure(title,'Hotel',num,den,values.get(den),kind,label))
    advanced.extend(row for row in metrics if row['metric'] in (
        'Employee expense % of hotel revenue','HLP cost % of hotel revenue','HLP cost per occupied night',
        'Energy, water and waste cost per occupied night','Food and beverage product cost %'))
    return dict(totals=totals,metrics=metrics,advanced=advanced,revenue=revenue,records=records,inputs=values,
                cost=all_costs,booked_sales=comparable_sales,
                booked_rooms=booked_rooms,hotel_revenue=hotel_revenue,checked=accounts['checked'] if accounts else '')
