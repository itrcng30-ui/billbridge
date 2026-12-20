"""Export the same period, policy and item allocations shown on the costing screen."""
from pathlib import Path
from tempfile import NamedTemporaryFile
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.page import PageMargins
from consumption_report_export import DETAILS, _safe_target, _scope, _sheet
from final_gstr_export import MONEY
from hotel_measures import COUNTS, INPUTS
from hotel_revenue import REVENUE_COLUMNS, revenue_rows
from hotel_cost_summary import BOOKED_RATIO_SOURCE, booked_measures, create_summary

TOTALS=(('category','Cost category','text'),('issued','Stock issues ₹','money'),('returned','Returns ₹','money'),
        ('net','Net stock cost ₹','money'),('extra','Additional costs ₹','money'),('total','Total cost ₹','money'),('share','Share of stock and extras','percent'))
BOOKED=(('category','Expense category','text'),('total','Booked cost ₹','money'),('share','Share of booked costs','percent'),
        ('per_room','₹ per occupied night','money'),('booked_pct','% of Tally sales','percent'),('base_label','Hotel revenue basis','text'),
        ('base','Hotel revenue ₹','money'),('ratio','% of hotel revenue basis','percent'),('note','Input needed','text'))
ACCOUNTS=(('side','Account type','text'),('category','Report category','text'),('ledger','Tally ledger','text'),
          ('parent','Tally group','text'),('debit','Period debit ₹','money'),('credit','Period credit ₹','money'),('amount','Net amount ₹','money'))
MEASURES=(('metric','Measure','text'),('cost','Numerator','number'),('input','Divide by','text'),
          ('base','Denominator','number'),('percentage','Percentage','percent'),('amount','₹ per unit','money'),
          ('reason','Calculation note','text'),('quantity','Physical units per room','number'),('basis','Source','text'))
POLICY=(('expense','Expense ledger','text'),('department','Department','text'),('category','Cost category','text'),
        ('basis','Policy source','text'),('net','Included stock cost ₹','money'),('item_group','IDS group','text'))
EXTRAS=(('category','Cost category','text'),('description','Expense / reference','text'),('amount','Amount ₹','money'))


def measure_rows(rows, basis):
    return [dict(row,basis=basis,percentage=row['result'] if row['kind']=='percent' else None,
                 amount=row['result'] if row['kind']=='money' else None,
                 quantity=row['result'] if row['kind']=='quantity' else None) for row in rows]


def format_advanced(sheet, rows):
    """Keep the calculation columns available and print the operating measures on one page."""
    sheet.auto_filter.ref=None
    for column,width in (('A',51),('B',19),('C',24),('D',19),('E',12),('F',16),('G',30),('H',18),('I',33)):
        sheet.column_dimensions[column].width=width
    for column in ('B','D','I'):
        sheet.column_dimensions[column].hidden=True
    sheet.column_dimensions['H'].hidden=all(row['kind']!='quantity' for row in rows)
    for address,label in (('C5','Basis'),('E5','Percent'),('F5','Amount (₹)'),('G5','Input needed')):
        sheet[address]=label
    sheet.merge_cells('A2:G2')
    sheet.merge_cells('A3:G3')
    sheet['A3'].alignment=Alignment(vertical='center',wrap_text=True)
    sheet.row_dimensions[2].height=25
    sheet.row_dimensions[3].height=29
    sheet.row_dimensions[5].height=24
    alternate=PatternFill('solid',fgColor='F1F5F7')
    for index,row in enumerate(rows,6):
        # Leave room for input messages that may appear after editing period figures.
        sheet.row_dimensions[index].height=30
        for cell in sheet[index]:
            numeric=cell.column in (2,4,5,6,8)
            cell.alignment=Alignment(vertical='center',horizontal='right' if numeric else 'left',
                                     wrap_text=not numeric)
            if index%2==0:cell.fill=alternate
        sheet[f'B{index}'].number_format=('#,##0' if row['numerator'] in COUNTS else
                                         '#,##0.00' if row['kind']=='quantity' else MONEY)
        sheet[f'D{index}'].number_format='#,##0' if row['input'] in COUNTS else MONEY
        sheet[f'H{index}'].number_format='#,##0.00'
        output={'money':'F','percent':'E','quantity':'H'}[row['kind']]
        sheet[f'{output}{index}'].font=Font(name='Arial',size=10,bold=True,color='152938')
    end='G' if sheet.column_dimensions['H'].hidden else 'H'
    sheet.print_area=f'A2:{end}{sheet.max_row}'
    sheet.page_setup.paperSize=sheet.PAPERSIZE_A4
    sheet.page_setup.fitToHeight=1
    sheet.page_margins=PageMargins(left=.25,right=.25,top=.35,bottom=.35,header=0,footer=0)


def export_costing(report, result, destination):
    hotel=result['hotel']
    revenue=hotel.get('revenue')
    source=revenue.get('path') if revenue else None
    protected=[*report.get('protected_paths',[]),source] if source else report.get('protected_paths',[])
    path=_safe_target(dict(report,protected_paths=protected),destination)
    book=Workbook();book.remove(book.active)
    scope=_scope(report)
    if hotel['checked']:
        whole=_sheet(book,'Whole hotel','Hotel expenses booked in Tally',BOOKED,hotel['totals'],scope)
        whole['A4']=f"Tally sales ₹{hotel['booked_sales'] or 0:,.2f}   |   Checked {hotel['checked']}   |   Period debits less credits"
        whole.column_dimensions['A'].width=40;whole.column_dimensions['F'].width=26;whole.column_dimensions['I'].width=45
        whole.column_dimensions['H'].width=26
    if revenue:
        sales=_sheet(book,'Hotel revenue','Net operating revenue from IDS night report',
                     REVENUE_COLUMNS,revenue_rows(revenue,hotel['booked_sales']),scope)
        sales['A4']=f"{revenue['basis']} | {revenue['source']}"
        sales.column_dimensions['A'].width=45;sales.column_dimensions['B'].width=20;sales.column_dimensions['C'].width=55
        sales.auto_filter.ref=None
    summary=_sheet(book,'Stock costs','Stock costs and separately entered expenses',TOTALS,result['categories'],scope)
    summary['A4']=f"Total ₹{result['total']:,.2f}   |   {result['held']} held rows   |   {result['unassigned']} unassigned rows   |   {result['excluded']} CAPEX rows excluded"
    summary.freeze_panes='B6'
    stock_measures=[dict(row,metric='Stock basis · '+row['metric']) for row in result['metrics']]
    basis=BOOKED_RATIO_SOURCE
    metrics=measure_rows(stock_measures,'Stock and entered costs')+measure_rows(hotel['metrics'],basis)
    advanced=measure_rows(hotel.get('advanced',[]),basis)
    measures=[('Cost measures','Cost percentages and operating measures',metrics)]
    if advanced:measures.append(('Advanced costing','Hotel profitability and operating measures',advanced))
    for name,title,rows in measures:
        kpis=_sheet(book,name,title,MEASURES,rows,scope)
        if name=='Advanced costing':
            format_advanced(kpis,rows)
        else:
            for col,width in [('A',46),('C',28),('G',55),('H',24),('I',38)]:kpis.column_dimensions[col].width=width
    figures=[dict(label=k,value=hotel['inputs'].get(k),source='Hotel period figure' if k in hotel['inputs'] else 'Awaiting hotel figure') for k in INPUTS]
    if hotel['checked'] or hotel['booked_sales'] is not None:
        figures += [dict(label='Tally sales accounts',value=hotel['booked_sales'],source='Tally period balances'),
                    dict(label='Tally room sales ledgers',value=hotel['booked_rooms'],source='Tally period balances')]
    if hotel['checked']:
        ls=_sheet(book,'Tally ledgers','Booked income and expenses by ledger',ACCOUNTS,hotel['records'],scope)
        ls.column_dimensions['B'].width=39;ls.column_dimensions['C'].width=52;ls.column_dimensions['D'].width=35
    _sheet(book,'Period figures','Figures used for the selected period',(('label','Period figure','text'),('value','Value','number'),('source','Source','text')),figures,scope)
    _sheet(book,'Item details','Stock issues and returns',(('category','Cost category','text'),('included','Included','text'))+DETAILS,result['details'],scope)
    _sheet(book,'Hotel policy','Category assignments in this report',POLICY,result['mappings'],scope)
    _sheet(book,'Additional costs','Separate expenses entered for this period',EXTRAS,result['extras'],scope)
    if report.get('food_bridge'):
        inputs=report['food_bridge']
        bridge_total=sum(line['amount'] for line in inputs)
        booked_food=booked_measures(hotel)['Food cost %']['cost']
        bridge=_sheet(book,'Food cost bridge','Reconciliation to booked food cost',REVENUE_COLUMNS,
                      [*inputs,dict(label='Reconciled food cost',amount=bridge_total),
                       dict(label='Food cost booked in Tally',amount=booked_food),
                       dict(label='Unreconciled difference',amount=bridge_total-booked_food)],scope)
        bridge['A5']='Food cost adjustment'
        bridge['B5']='Amount (₹)'
        bridge.column_dimensions['A'].width=46
        bridge.column_dimensions['C'].width=72
        bridge.auto_filter.ref=None
        for row in range(6,bridge.max_row+1):
            bridge.row_dimensions[row].height=19
            for cell in bridge[row]:
                cell.alignment=Alignment(vertical='center',horizontal='right' if cell.column==2 else 'left')
                if row>=bridge.max_row-2:cell.font=Font(name='Arial',size=10,bold=True,color='152938')
    notes=[('Report source',report['mode']),('Verification',report.get('verified_at') or 'Source figures only'),
           ('Cost calculation','Stock issues less returns plus the additional costs entered for this period.'),
           ('Policy','An IDS group assignment covers that item group in the selected department across its expense ledgers. Other rows use the ledger and department assignment. Item details show the recorded expense ledger.'),
           ('Scope','Only costs included in the selected source and period are represented. Include other expenses once in Additional costs.')]
    notes.extend(('Source note',n) for n in report.get('notes',[]))
    notes.extend([('Whole hotel','Includes Tally Purchase Accounts, Direct Expenses and Indirect Expenses, net of credits. Each ledger is counted once. The stock and additional-cost view is shown separately.'),
                  ('Rooms','Room-related costs follow the report category assigned to each booked Tally ledger. Review the assignments in Tally ledgers. Item details shows stock issues by department.'),
                  ('Revenue bases','The booked-sales column uses Tally Sales Accounts. Department percentages use the separate revenues entered for this period. Mixed F&B sales are not split automatically.'),
                  ('Utilities','HLP covers heat, light and power as grouped in Tally. Waste is shown separately when a waste ledger is identified. Physical measures require actual usage quantities.'),
                  ('Hotel reporting','The hotel ledger categories follow the local chart of accounts. See HFTP’s USALI 12th Edition resources at https://academy.hftp.org/browse/non-cert/usali.'),
                  ('KPI definitions','Occupancy, ADR, RevPAR, TRevPAR and GOPPAR use the STR definitions. See https://www.costar.com/en-gb/gbr/products/str-benchmark/resources/glossary.')])
    if revenue:
        notes.append(('Night report','Hotel revenue uses the net Room, Food & Beverage and Other Sales totals for the selected period. Enter any department revenue splits in Period figures. They are already included in the night report total.'))
    if advanced:
        notes.append(('Gross operating profit','Enter the operating expenses before management fees, non-operating charges and any FF&E replacement reserve. GOP is total hotel revenue less those operating expenses.'))
    _sheet(book,'Report notes','Report coverage',(('topic','Topic','text'),('notes','Details','text')),
           [dict(topic=t,notes=n) for t,n in notes],scope)
    sheet=book['Report notes'];sheet.column_dimensions['B'].width=90
    for i in range(6,6+len(notes)):
        sheet.cell(i,2).alignment=Alignment(wrap_text=True,vertical='top');sheet.row_dimensions[i].height=44
    for sheet in book:
        if sheet.title!='Item details':sheet.freeze_panes='B6'
    create_summary(book,report,result)
    for name in ('Whole hotel','Cost measures','Tally ledgers','Hotel policy','Additional costs','Report notes','Item details'):
        if name in book:book[name].sheet_state='hidden'
    with NamedTemporaryFile(dir=path.parent,suffix='.xlsx',delete=False) as file:
        tmp=Path(file.name)
    try:
        from hotel_cost_formulas import formulas, save_with_cache
        cache=formulas(book,metrics,hotel,advanced)
        save_with_cache(book,tmp,cache);tmp.replace(path)
    finally:
        book.close();tmp.unlink(missing_ok=True)
