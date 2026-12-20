"""Make editable period figures drive Excel ratios, including saved results for read-only viewers."""
from pathlib import Path
from tempfile import NamedTemporaryFile
import re
from xml.sax.saxutils import escape
from zipfile import ZipFile
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation
from hotel_measures import COUNTS, INPUTS
from hotel_cost_summary import summary_links


def formulas(book, metrics, hotel, advanced=()):
    cache={}
    def formula(sheet,address,expression):
        cell=sheet[address]
        cache.setdefault('xl/worksheets/sheet'+str(book.index(sheet)+1)+'.xml',{})[address]=cell.value
        cell.value='='+expression
    def divide(a,b):
        return f'IF(AND(ISNUMBER({a}),ISNUMBER({b}),{b}<>0),{a}/{b},"")'
    refs={name:f"'Period figures'!$B${row}" for row,name in enumerate(INPUTS,6)}
    tally_sales=f"'Period figures'!$B${6+len(INPUTS)}"
    def link(ref):
        return f'IF(ISNUMBER({ref}),{ref},"")'
    figures=book['Period figures']
    figures.column_dimensions['A'].width=35
    imported={}
    if 'Hotel revenue' in book:
        revenue=book['Hotel revenue']
        room_row=next((i for i in range(10,revenue.max_row+1)
                       if revenue[f'A{i}'].value=='Room revenue for ADR and RevPAR'),6)
        imported={'Room revenue':f"'Hotel revenue'!$B${room_row}",
                  'Total hotel revenue':"'Hotel revenue'!$B$9"}
        formula(revenue,'B9','ROUND(SUM(B6:B8),2)')
        if hotel['booked_sales'] is not None:
            formula(revenue,'B10',link(tally_sales))
            formula(revenue,'B11','IF(COUNT(B9:B10)=2,ROUND(B9-B10,2),"")')
        figures['A4']='Edit the blue cells. Room and total hotel revenue come from the night report.'
    else:
        figures['A4']='Enter net revenue, counts and meter readings in blue cells. Excel recalculates the related measures.'
    for i,name in enumerate(INPUTS,6):
        if name in imported:
            formula(figures,f'B{i}',link(imported[name]))
            figures[f'C{i}']='Linked IDS night report'
            continue
        cell=figures[f'B{i}'];cell.font=Font(name='Arial',color='185A9D',bold=True)
        check=DataValidation(type='whole' if name in COUNTS else 'decimal',operator='greaterThanOrEqual',
                             formula1='0',allow_blank=True,showErrorMessage=True,error='Enter zero or a positive value.')
        figures.add_data_validation(check);check.add(cell)
        figures[f'C{i}']='Hotel input'
    if 'Whole hotel' in book:
        ws=book['Whole hotel']
        total_row=len(hotel['totals'])+5
        for i,row in enumerate(hotel['totals'],6):
            b=f'B{i}';g=f'G{i}'
            formula(ws,'C'+str(i),divide(b,f'$B${total_row}'))
            formula(ws,'D'+str(i),divide(b,refs['Occupied room nights']))
            formula(ws,'E'+str(i),divide(b,tally_sales))
            formula(ws,g,link(refs[row['base_label']]))
            formula(ws,'H'+str(i),divide(b,g))
            formula(ws,'I'+str(i),f'IF(ISNUMBER({g}),IF({g}=0,"Revenue is zero",""),"Enter "&F{i})')
    for title,rows in (('Cost measures',metrics),('Advanced costing',advanced)):
        if title not in book:continue
        ws=book[title]
        for i,row in enumerate(rows,6):
            basis=row['input'];b=f'B{i}';d=f'D{i}'
            if basis in refs:
                formula(ws,d,link(refs[basis]))
            elif basis=='Food + beverage revenue':
                food,beverage=refs['Food revenue'],refs['Beverage revenue']
                formula(ws,d,f'IF(COUNT({food},{beverage})=2,{food}+{beverage},"")')
            numerator=row['numerator']
            if numerator in refs:
                formula(ws,b,link(refs[numerator]))
            elif numerator=='Gross operating profit':
                sales,cost=refs['Total hotel revenue'],refs['Operating expenses for GOP']
                formula(ws,b,f'IF(COUNT({sales},{cost})=2,ROUND({sales}-{cost},2),"")')
            column={'money':'F','percent':'E','quantity':'H'}[row['kind']]
            formula(ws,f'{column}{i}',divide(b,d))
            note=row['reason'] if row['reason'].startswith('Based on assigned') else ''
            name=numerator.replace('"','""')
            formula(ws,'G'+str(i),f'IF(ISNUMBER({b}),IF(ISNUMBER({d}),IF({d}=0,C{i}&" is zero","{note}"),"Enter "&C{i}),"Needed: {name}")')
    if 'Summary' in book:summary_links(book,formula,metrics,advanced)
    return cache


def save_with_cache(book,path,cache):
    """openpyxl writes formulas. Supply their already-calculated numeric/text results in the saved xlsx."""
    with NamedTemporaryFile(dir=path.parent,suffix='.xlsx',delete=False) as stream:
        intermediate=Path(stream.name)
    try:
        book.save(intermediate)
        with ZipFile(intermediate) as src, ZipFile(path,'w') as dest:
            for info in src.infolist():
                content=src.read(info)
                if info.filename in cache:
                    # Retain the worksheet's original namespace declarations and extension attributes.
                    def cached(match):
                        cell=match.group(0)
                        address=match.group(1).decode()
                        values=cache[info.filename]
                        if address not in values:return cell
                        value=values[address]
                        if isinstance(value,str) or value is None:
                            head,rest=cell.split(b'>',1)
                            head=re.sub(rb' t="[^"]*"',b'',head)
                            cell=head+b' t="str">'+rest
                        encoded=escape(str(value) if value is not None else '').encode('utf8')
                        return re.sub(rb'<v\s*/>|<v></v>',lambda _:b'<v>'+encoded+b'</v>',cell,count=1)
                    content=re.sub(rb'<c r="([A-Z]+[0-9]+)"[^>]*><f>[^<]*</f><v\s*(?:/>|></v>)</c>',cached,content)
                dest.writestr(info,content)
    finally:intermediate.unlink(missing_ok=True)
