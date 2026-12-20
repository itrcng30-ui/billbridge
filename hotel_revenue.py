"""Verified IDS net sales for the dates selected in hotel costing."""
from datetime import date
from decimal import Decimal
from hashlib import sha256
from io import BytesIO
from pathlib import Path

from mis_trial import read_night_sections

REVENUE_COLUMNS = (('label','Revenue line','text'),('amount','Net revenue ₹','money'),
                   ('source','Source','text'))
SECTION_LABELS = {'Rate':'Rooms / Rate','Food & Beverage':'Food & Beverage',
                  'Other Sales':'Other Revenue'}
SOURCE_FIELDS = ('Room revenue','Total hotel revenue')


def read_costing_revenue(path, period, business_day):
    start,end = (date.fromisoformat(period[key]) for key in ('start','end'))
    day = date.fromisoformat(business_day)
    if day != end:
        raise ValueError('The night report business date must match the last day of the costing period.')
    daily = start == end and start.day != 1
    if not daily and start != day.replace(day=1):
        raise ValueError('For month-to-date revenue, start the costing report on the first of that month. For one day, select the business date at both ends.')
    path = Path(path).resolve()
    content = path.read_bytes()
    amounts,_,sections = read_night_sections(BytesIO(content),daily=daily)
    total = sum(section['total'] for section in sections.values())
    saved = {name:dict(total=str(section['total']),details=[
        dict(label=line['label'],amount=str(line['amount'])) for line in section['details']])
        for name,section in sections.items()}
    return dict(source=path.name,path=str(path),sha256=sha256(content).hexdigest(),
                start=start.isoformat(),end=end.isoformat(),
                basis='For The Day / NET' if daily else 'For The Month / NET',
                total=str(total),room_revenue=str(amounts[2]),sections=saved)


def revenue_rows(snapshot, booked_sales=None):
    if not snapshot:
        return []
    sections=snapshot['sections']
    total=Decimal(snapshot['total'])
    rows=[dict(label=label,amount=Decimal(sections[name]['total']),source='IDS · '+name)
          for name,label in SECTION_LABELS.items()]
    rows.append(dict(label='Total hotel revenue',amount=total,source='IDS net sales'))
    if booked_sales is not None:
        rows.extend((dict(label='Tally sales accounts',amount=booked_sales,source='Tally period balances'),
                     dict(label='Night report less Tally',amount=total-booked_sales,source='Revenue comparison')))
    rooms=Decimal(snapshot['room_revenue'])
    if rooms!=rows[0]['amount']:
        rows.append(dict(label='Room revenue for ADR and RevPAR',amount=rooms,
                         source='IDS Rate excluding banquet retention'))
    for name,section in sections.items():
        rows.extend(dict(label=line['label'],amount=Decimal(line['amount']),source='IDS detail · '+name)
                    for line in section['details'])
    return rows
