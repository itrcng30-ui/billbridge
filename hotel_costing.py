"""Hotel management costing from eligible consumption and separately entered costs."""
from collections import defaultdict
from contextlib import closing
from decimal import Decimal, InvalidOperation
from pathlib import Path
import json
import sqlite3

from stock_workflow import company_key, digest
from issue_cost_policy import company_policy, department_key, item_group
from hotel_measures import INPUTS, COUNTS, BASES, measure, hotel_measures

CATEGORIES = ('Food', 'Rooms', 'Beverage', 'Minibar', 'Staff meals', 'Kitchen operations',
              'Engineering', 'Administration', 'Other')
UNASSIGNED = 'Unassigned'
FOOD_LEDGERS = {'groceries', 'vegetables and fruits', 'milk & milk products', 'sea foods',
                'bakery items', 'poultry', 'meat', 'eggs', 'food cost', 'ice cream'}
ZERO = Decimal(0)


def suggested(expense, department):
    ledger = ' '.join(expense.casefold().split())
    dept = department.casefold().strip()
    if dept == 'staff kitchen' and ledger in FOOD_LEDGERS | {'staff welfare expenses'}:
        return 'Staff meals'
    if ledger in FOOD_LEDGERS:
        return 'Food'
    if ledger in {'mini bar cost','minibar cost'}:
        return 'Minibar'
    if ledger in {'beverage consumption','beverage cost'}:
        return 'Beverage'
    if ledger in {'guest supplies','house keeping supplies','printing & stationery -guest'} and dept in {'housekeeping','front office','rooms'}:
        return 'Rooms'
    if ledger in {'kitchen fuel','kitchen steward cleaning supplies','f&b operating supplies'} or (
            ledger=='crockery, cutlery, glassware & kitchen utencils' and dept in {'saffron','main kitchen'}):
        return 'Kitchen operations'
    if dept == 'maintenance':
        return 'Engineering'
    if ledger == 'printing & stationery -admin':
        return 'Administration'
    return UNASSIGNED


def key(*values):
    return json.dumps(values, ensure_ascii=False)


def category_name(value):
    clean=' '.join(value.split())
    return next((c for c in (*CATEGORIES,UNASSIGNED) if c.casefold()==clean.casefold()),clean)


def number(value, whole=False):
    try:
        n = Decimal(str(value).strip())
    except (InvalidOperation,ValueError):
        raise ValueError('Enter a valid number.') from None
    if not n.is_finite() or abs(n) >= 10**15 or (whole and n != n.to_integral_value()) or n != n.quantize(Decimal('0.01')):
        raise ValueError('Use a whole count or an amount with up to two decimal places.')
    return n


class CostSettings:
    def __init__(self, data, report):
        self.path = Path(data)/'hotel_costing.sqlite3'
        self.name = report['company']
        self.guid = report['guid']
        self.company = company_key(report['company'],report['guid'])
        self.revenue_scope = 'night revenue'+key(report['period']['start'],report['period']['end'])
        self.revenue_period = (report['period']['start'],report['period']['end'])
        scope = [report['mode'],report['period']['start'],report['period']['end']]
        if report['mode'] == 'Current review':
            scope.append(digest(sorted((r['date'],r['code'],r.get('source',''),str(r.get('source_row')),str(r.get('source_value')),r['department'],r['store']) for r in report['rows'])))
        self.period = key(*scope)

    def read(self):
        rules = {}
        mappings = self.path.with_name('excel_mappings.json')
        if mappings.exists():
            hotels = json.loads(mappings.read_text(encoding='utf-8-sig'))
            policy = company_policy(hotels.get(self.name, {}), self.guid)
            for dept, groups in policy.get('departments', {}).items():
                for group, rule in groups.items():
                    rules[key('IDS group', dept, group)] = rule['category']
        if not self.path.exists():
            return rules, {}, {}
        with closing(sqlite3.connect(self.path.resolve().as_uri()+'?mode=ro',uri=True)) as db:
            def values(scope):
                return dict(db.execute('SELECT label,value FROM settings WHERE company=? AND scope=?',(self.company,scope)))
            rules.update(values('policy'))
            return rules, values('inputs'+self.period), values('extra'+self.period)

    def set(self, scope, changes):
        with closing(sqlite3.connect(self.path)) as db, db:
            db.execute('CREATE TABLE IF NOT EXISTS settings(company TEXT,scope TEXT,label TEXT,value TEXT,PRIMARY KEY(company,scope,label))')
            for label,value in changes.items():
                params=(self.company,scope,label)
                if value:
                    db.execute('INSERT OR REPLACE INTO settings VALUES(?,?,?,?)',(*params,value))
                else:
                    db.execute('DELETE FROM settings WHERE company=? AND scope=? AND label=?',params)

    def revenue(self):
        if not self.path.exists():return None
        with closing(sqlite3.connect(self.path.resolve().as_uri()+'?mode=ro',uri=True)) as db:
            record=db.execute('SELECT value FROM settings WHERE company=? AND scope=? AND label=?',
                              (self.company,self.revenue_scope,'source')).fetchone()
        return json.loads(record[0]) if record else None

    def save_revenue(self, snapshot):
        if (snapshot['start'],snapshot['end'])!=self.revenue_period:
            raise ValueError('The night revenue belongs to another costing period.')
        self.set(self.revenue_scope,{'source':json.dumps(snapshot,ensure_ascii=False)})

    def assign(self, expense, department, category, group=''):
        target = key('IDS group', department_key(department), group) if group else key(expense, department)
        self.set('policy',{target:category_name(category)})

    def inputs(self, revenue, nights, covers):
        self.save_inputs({'Food revenue':revenue,'Occupied room nights':nights,'Food covers':covers})

    def save_inputs(self, fields):
        values={}
        for label,value in fields.items():
            if label not in INPUTS:raise ValueError('Unknown period figure.')
            if str(value).strip():
                n=number(value,whole=label in COUNTS)
                if n<0:raise ValueError(label+' must be zero or greater.')
                values[label]=str(n)
            else:values[label]=''
        self.set('inputs'+self.period,values)

    def extra(self, category, description, amount):
        if not category.strip() or not description.strip():
            raise ValueError('Enter a cost category and an expense description or reference.')
        self.set('extra'+self.period,{key(category_name(category),description.strip()):str(number(amount)) if str(amount).strip() else ''})


def costing(report, rules, inputs, extras):
    totals=defaultdict(lambda:dict(issued=ZERO,returned=ZERO,extra=ZERO,net=ZERO,total=ZERO))
    details=[]; mappings={}; excluded=0; held=0
    for row in report['rows']:
        expense,dept=row['expense'],row['department']
        pair=key(expense,dept)
        code_group = item_group(row['code'])
        group_rule = key('IDS group', department_key(dept), code_group)
        if group_rule in rules:
            pair = group_rule
        else:
            code_group = ''
        category=rules.get(pair,suggested(expense,dept))
        if row['treatment'].startswith('CAPEX'):
            category='CAPEX (excluded)';excluded+=1
        else:
            mapping=mappings.setdefault((expense,dept,code_group),dict(expense=expense,department=dept,item_group=code_group,category=category,
                                        basis='Hotel policy' if pair in rules else 'Suggested' if category!=UNASSIGNED else 'Choose category',net=ZERO))
            if row['eligible']:
                group=totals[category]
                group['issued']+=row['issued_value'];group['returned']+=row['returned_value']
                group['net']+=row['net_value'];mapping['net']+=row['net_value']
            else:held+=1
        details.append(dict(row,category=category,included='Yes' if row['eligible'] and not row['treatment'].startswith('CAPEX') else 'No'))
    overhead=[]
    for identity,value in sorted(extras.items()):
        category,description=json.loads(identity)
        amount=number(value);totals[category]['extra']+=amount
        overhead.append(dict(category=category,description=description,amount=amount))
    for group in totals.values():group['total']=group['net']+group['extra']
    total=sum((g['total'] for g in totals.values()),ZERO)
    incomplete=held or UNASSIGNED in totals
    hotel=hotel_measures(report,inputs,rules)
    values=hotel['inputs']
    metrics=[]
    for name,category,label,kind in [('Food cost %','Food','Food revenue','percent'),('Food cost per cover','Food','Food covers','money'),('Room cost per occupied night','Rooms','Occupied room nights','money')]:
        base=values.get(label)
        group=totals.get(category)
        cost=group['total'] if group else None
        metrics.append(measure(name,category,cost,label,base,kind,category+' assigned cost',
                               'Based on assigned costs; other items need review' if incomplete else ''))
    for category in ('Beverage','Minibar','Rooms'):
        if category in totals:
            label=BASES[category]
            metrics.append(measure(category+' cost %',category,totals[category]['total'],label,
                           values.get(label),'percent',category+' assigned cost',
                           'Based on assigned costs; other items need review' if incomplete else ''))
    for group in totals.values():group['share']=group['total']/total if total else None
    return dict(categories=[dict(category=k,**v) for k,v in sorted(totals.items())],details=details,
                mappings=[mappings[k] for k in sorted(mappings)],extras=overhead,metrics=metrics,
                held=held,excluded=excluded,unassigned=sum(d['included']=='Yes' and d['category']==UNASSIGNED for d in details),
                total=total,hotel=hotel)
