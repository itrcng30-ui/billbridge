"""A one-page hotel costing summary backed by the detailed workbook schedules."""
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.page import PageMargins

from hotel_measures import INPUTS
from hotel_revenue import revenue_rows

DEPARTMENTS = (
    ('Food','Food cost %'),
    ('Beverage','Beverage cost %'),
    ('Food & beverage combined','Food and beverage product cost %'),
    ('Minibar','Minibar cost %'),
)
MONEY = '#,##0.00;[Red](#,##0.00);0.00'
PERCENT = '0.00%;[Red](0.00%);0.00%'
BOOKED_RATIO_SOURCE = 'Booked Tally and period figures'
INK = '152938'
MUTED = '506375'
GREEN = '205749'
PALE = 'E8F3EE'
RULE = Side(style='thin',color='C5D4DD')


def booked_measures(hotel):
    return {row['metric']:row for row in hotel['metrics']}


def create_summary(book, report, result):
    hotel=result['hotel']
    booked=booked_measures(hotel)
    advanced={row['metric']:row for row in hotel['advanced']}
    stock=next((row['total'] for row in result['categories'] if row['category']=='Food'),None)
    food=booked.get('Food cost %',{}).get('cost')
    sheet=book.create_sheet('Summary',0)
    book.active=sheet
    sheet.sheet_view.showGridLines=False
    sheet.sheet_view.zoomScale=100
    for column,width in (('A',3),('B',43),('C',20),('D',20),('E',14),('F',3)):
        sheet.column_dimensions[column].width=width

    def banner(row,text,*,title=False,note=False):
        sheet.merge_cells(start_row=row,start_column=2,end_row=row,end_column=5)
        cell=sheet.cell(row,2,text)
        cell.font=Font(name='Arial',size=20 if title else 10,bold=not note,
                       color=INK if title else MUTED if note else 'FFFFFF')
        if not (title or note):cell.fill=PatternFill('solid',fgColor=GREEN)
        cell.alignment=Alignment(vertical='center',indent=0 if title or note else 1,wrap_text=note)
        sheet.row_dimensions[row].height=30 if title or note else 22

    def line(row,label,cost=None,sales=None,rate=None,*,total=False,key=False):
        for column,value in enumerate((label,cost,sales,rate),2):
            cell=sheet.cell(row,column,value)
            cell.font=Font(name='Arial',size=12 if key else 10,bold=key or total,color=INK)
            cell.alignment=Alignment(vertical='center',horizontal='left' if column==2 else 'right')
            if column>2:cell.number_format=PERCENT if column==5 else MONEY
            if key:cell.fill=PatternFill('solid',fgColor=PALE)
            if total:cell.border=Border(top=RULE)
        sheet.row_dimensions[row].height=24 if key else 17

    banner(2,'Hotel Costing',title=True)
    banner(3,f"{report['period']['start']} to {report['period']['end']}  |  {report['company']}",note=True)
    banner(5,'Net revenue (₹)')
    source=revenue_rows(hotel['revenue'])
    for row,label,value in (
        (6,'Rooms',source[0]['amount'] if source else hotel['inputs'].get('Room revenue')),
        (7,'Food & Beverage',source[1]['amount'] if source else None),
        (8,'Other Revenue',source[2]['amount'] if source else None),
        (9,'Total hotel revenue',hotel['hotel_revenue'])):
        line(row,label,sales=value,total=row==9)

    banner(11,'Cost as a percentage of department sales')
    for column,label in enumerate(('Department','Booked cost (₹)','Net sales (₹)','Cost %'),2):
        cell=sheet.cell(12,column,label)
        cell.font=Font(name='Arial',size=10,bold=True,color=MUTED)
        cell.alignment=Alignment(vertical='center',horizontal='left' if column==2 else 'right')
        cell.border=Border(bottom=RULE)
    for row,(label,metric) in enumerate(DEPARTMENTS,13):
        data=booked.get(metric,{})
        line(row,label,data.get('cost'),data.get('base'),data.get('result'),key=row==13)
    banner(17,'Booked ratios use net Tally expenses. Edit period sales in Period figures.'
           if hotel['checked'] else 'Booked ratios need Posted history and a successful Tally read.',note=True)

    banner(19,'Hotel performance')
    gop=advanced['Gross operating profit margin']
    line(20,'Operating expenses for GOP',hotel['inputs'].get('Operating expenses for GOP'))
    line(21,'Gross operating profit',gop['cost'],rate=gop['result'],total=True)
    line(22,'Total revenue per available room (TRevPAR)',advanced['Total revenue per available room (TRevPAR)']['result'])
    line(23,'Gross operating profit per available room',advanced['Gross operating profit per available room (GOPPAR)']['result'])

    banner(25,'Food stock check')
    line(26,'Food stock issues and entered costs',stock)
    line(27,'Booked food cost',food)
    line(28,'Stock basis less booked cost',None if stock is None or food is None else stock-food,total=True)
    target='Food cost bridge' if report.get('food_bridge') else 'Stock costs'
    banner(30,'Open '+target,note=True)
    link=sheet['B30']
    link.hyperlink=Hyperlink(ref=link.coordinate,location=f"'{target}'!A2",display=link.value)
    link.font=Font(name='Arial',size=10,color=GREEN,underline='single')
    sheet.print_options.horizontalCentered=True
    sheet.print_area='B2:E30'
    sheet.page_setup.orientation='portrait'
    sheet.page_setup.paperSize=sheet.PAPERSIZE_A4
    sheet.sheet_properties.pageSetUpPr.fitToPage=True
    sheet.page_setup.fitToWidth=1
    sheet.page_setup.fitToHeight=1
    sheet.page_margins=PageMargins(left=.35,right=.35,top=.4,bottom=.4,header=0,footer=0)


def summary_links(book, formula, metrics, advanced):
    sheet=book['Summary']

    def link(cell,source):
        formula(sheet,cell,f'IF(ISNUMBER({source}),{source},"")')

    if 'Hotel revenue' in book:
        for row in range(6,10):link(f'D{row}',f"'Hotel revenue'!B{row}")
    else:
        refs={name:row for row,name in enumerate(INPUTS,6)}
        link('D6',f"'Period figures'!B{refs['Room revenue']}")
        link('D9',f"'Period figures'!B{refs['Total hotel revenue']}")
    rows={row['metric']:i for i,row in enumerate(metrics,6)
          if row['basis']==BOOKED_RATIO_SOURCE}
    for to,(_,name) in enumerate(DEPARTMENTS,13):
        if name in rows:
            for source,target in (('B','C'),('D','D'),('E','E')):
                link(f'{target}{to}',f"'Cost measures'!{source}{rows[name]}")
    gop_row=6+INPUTS.index('Operating expenses for GOP')
    link('C20',f"'Period figures'!B{gop_row}")
    advanced_rows={row['metric']:i for i,row in enumerate(advanced,6)}
    for address,column,name in (
        ('C21','B','Gross operating profit margin'),('E21','E','Gross operating profit margin'),
        ('C22','F','Total revenue per available room (TRevPAR)'),
        ('C23','F','Gross operating profit per available room (GOPPAR)')):
        link(address,f"'Advanced costing'!{column}{advanced_rows[name]}")
    stock=book['Stock costs']
    food_row=next((row for row in range(6,stock.max_row+1) if stock.cell(row,1).value=='Food'),None)
    if food_row:
        link('C26',f"'Stock costs'!F{food_row}")
    link('C27','C13')
    formula(sheet,'C28','IF(COUNT(C26:C27)=2,ROUND(C26-C27,2),"")')

    if 'Food cost bridge' in book:
        bridge=book['Food cost bridge']
        booked=bridge.max_row-1
        total=booked-1
        formula(bridge,f'B{total}',f'ROUND(SUM(B6:B{total-1}),2)')
        formula(bridge,f'B{booked}',"IF(ISNUMBER(Summary!C13),Summary!C13,\"\")")
        formula(bridge,f'B{booked+1}',f'IF(COUNT(B{total}:B{booked})=2,ROUND(B{total}-B{booked},2),"")')
