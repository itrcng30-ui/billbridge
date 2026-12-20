"""Excel/CSV report downloads. No Tally or source-file mutations."""
import csv
from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment
from final_gstr_export import _put,_new_sheet,_table_finish,MONEY,INK,WARNING
from consumption_reports import tables

DETAILS=(('date','Date','date'),('store','Source store','text'),('department','Department','text'),('cost_centre','Cost centre','text'),
         ('code','Item code','text'),('description','Item','text'),('item','Tally stock item','text'),('unit','Unit','text'),
         ('issued_qty','Issued quantity','qty'),('returned_qty','Returned quantity','qty'),('net_qty','Net quantity','qty'),
         ('issued_value','Issue value','money'),('returned_value','Return value','money'),('net_value','Net expense','money'),
         ('source_value','Original source value','money'),
         ('expense','Expense ledger','text'),('inventory','Inventory ledger','text'),('treatment','Treatment','text'),
         ('posting','Posting status','text'),('verification','Verification','text'),('journal_ref','Journal reference','text'),
         ('journal_number','Tally Journal no.','text'),('stock_ref','Stock Journal reference','text'),('stock_number','Tally Stock Journal no.','text'),
         ('source','Source report','text'),('sheet','Sheet','text'),('source_row','Source row','number'),('notes','Notes','text'))
ABC=(('rank','Rank','number'),('class','ABC class','text'),('code','Item code','text'),('item','Item','text'),('unit','Unit','text'),
     ('issued_qty','Issued quantity','qty'),('returned_qty','Returned quantity','qty'),('net_qty','Net quantity','qty'),
     ('issued','Issue value','money'),('returned','Return value','money'),('net','Net consumption','money'),
     ('share','Value share','percent'),('cumulative','Cumulative share','percent'),('ledgers','Expense ledgers','text'))
LEDGERS=(('expense','Expense ledger','text'),('department','Department','text'),('cost_centre','Cost centre','text'),
         ('issued','Issue value','money'),('returned','Return value','money'),('net','Included net consumption','money'),
         ('held','Held original value','money'),('unknown','Rows with unknown value','number'))
CONFIG={'details':('Item details',DETAILS),'abc':('ABC analysis',ABC),'ledger':('Expense ledgers',LEDGERS)}


def _safe_target(report,path):
    path=Path(path).resolve()
    if path in {Path(value).resolve()for value in report.get('protected_paths',[])}:raise ValueError('Choose a different report filename. Original source workbooks cannot be overwritten.')
    return path


def _scope(report):
    return f"{report['company']} | {report['period']['start']} to {report['period']['end']} | {report['mode']}"


def _value(value,kind):
    if value is None:return None
    if kind=='date':return date.fromisoformat(value)
    if kind in('money','qty','percent','number'):return float(value)
    return str(value)


def _sheet(book,name,title,fields,rows,scope):
    sheet=_new_sheet(book,name,title,[x[1]for x in fields],scope)
    for row_number,row in enumerate(rows,6):
        for col,(key,label,kind)in enumerate(fields,1):
            cell=_put(sheet,row_number,col,_value(row.get(key),kind),money=kind=='money')
            if kind=='qty':cell.number_format='#,##0.000;[Red](#,##0.000);0.000'
            elif kind=='percent':cell.number_format='0.00%'
            if key=='class':cell.fill=PatternFill('solid',fgColor={'A':'DDEBF7','B':'E2F0D9','C':'F2F2F2'}.get(str(row.get(key)),'FFFFFF'))
        if row.get('verification')in('Needs Tally review','Not verified')or row.get('eligible')is False:
            for cell in sheet[row_number]:cell.fill=PatternFill('solid',fgColor=WARNING)
    widths={}
    for col,(key,label,kind)in enumerate(fields,1):
        from openpyxl.utils import get_column_letter
        widths[get_column_letter(col)]=(14 if kind in('qty','percent','number') else 18 if kind=='money'
                                       else 34 if key in('item','expense','inventory','ledgers') else 42 if key=='notes' else 24)
    _table_finish(sheet,widths)
    sheet.freeze_panes='F6'if name=='Item details'else'D6'
    return sheet


def export_excel(report,path,a=70,b=90):
    path=_safe_target(report,path);result=tables(report,a,b);book=Workbook();book.remove(book.active)
    summary=book.create_sheet('Summary');summary.sheet_view.showGridLines=False
    _put(summary,2,1,'Item consumption and ABC report').font=Font(name='Arial',size=16,bold=True,color=INK)
    facts=[('Company',report['company']),('From',date.fromisoformat(report['period']['start'])),('To',date.fromisoformat(report['period']['end'])),
           ('Report source',report['mode']),('Generated',report['generated']),('Live verification',report['verified_at']or'Not run — source/history figures only'),
           ('Expense filter',report.get('filters',{}).get('expense','All')),('Department filter',report.get('filters',{}).get('department','All')),
           ('Item search',report.get('filters',{}).get('search','')or'All'),('Included item rows',result['included_rows']),
           ('Issue value',result['issued']),('Return value',result['returned']),('Included net consumption',result['net']),
           ('Held rows — excluded from ABC',result['held_rows']),('Held original value',result['held_value']),('Held rows with unknown value',result['unknown_value_rows']),
           ('ABC positive-value base',result['abc_base']),('A cumulative target',result['a']/100),('B cumulative target',result['b']/100)]
    for row_number,(label,value)in enumerate(facts,5):
        _put(summary,row_number,1,label).font=Font(name='Arial',size=10,bold=True,color=INK)
        cell=_put(summary,row_number,2,float(value)if isinstance(value,Decimal)else value,money=label in('Issue value','Return value','Included net consumption','Held original value','ABC positive-value base'))
        if label.endswith('cumulative target'):cell.number_format='0%'
    notes=[('Scope','Current review is a proposed mapping. Posted history is the saved posting record and can be checked read-only against Tally.'),
           ('Held rows','Held, changed, unmatched or unavailable item allocations are excluded from included totals and ABC. Details retain their reason and original value where known. Unknown values make the report incomplete.'),
           ('CAPEX','Direct asset use/CAPEX is excluded from consumption and ABC. Current-review CAPEX rows remain visible in Item details.'),
           ('ABC method',f"Items are ranked by positive net consumption after returns. Class A includes the item crossing {result['a']}%; B includes the item crossing {result['b']}%; C is the remainder. Negative balances and zero net values are listed separately."),
           ('Quantities','Quantities are grouped by item and unit. Different units are never added together.'),
           ('Snapshot','This workbook is a report snapshot. Regenerate it after changing dates, filters, mappings or Tally data.')]
    notes += [('Report note',text)for text in report.get('notes',[])]
    for row_number,(label,text)in enumerate(notes,len(facts)+7):
        _put(summary,row_number,1,label).font=Font(name='Arial',size=10,bold=True,color=INK)
        cell=_put(summary,row_number,2,text);cell.alignment=Alignment(wrap_text=True,vertical='top')
        summary.row_dimensions[row_number].height=60
    summary.column_dimensions['A'].width=34;summary.column_dimensions['B'].width=110
    summary.freeze_panes='B5';summary.sheet_properties.pageSetUpPr.fitToPage=True
    if result['held_rows']:
        _put(summary,3,1,'Review required: held rows are excluded; see Item details.').fill=PatternFill('solid',fgColor=WARNING)
    for key in('ledger','abc','details'):
        name,fields=CONFIG[key];_sheet(book,name,name,fields,result[key],_scope(report))
    with NamedTemporaryFile(suffix='.xlsx',dir=path.parent,delete=False)as stream:temporary=Path(stream.name)
    try:book.save(temporary);temporary.replace(path)
    finally:book.close();temporary.unlink(missing_ok=True)


def _csv_value(value,kind):
    if value is None:return''
    if kind=='percent':return format(Decimal(value)*100,'.2f')+'%'
    if kind in('money','qty','number'):return str(value)
    value=str(value)
    if value.startswith(('=','+','-','@','\t','\r')):value="'"+value
    return value


def export_csv(report,path,table='details',a=70,b=90):
    path=_safe_target(report,path)
    if table not in CONFIG:raise ValueError('Choose Item details, ABC analysis or Expense ledgers.')
    data=tables(report,a,b);name,fields=CONFIG[table]
    with NamedTemporaryFile(mode='w',suffix='.csv',encoding='utf-8-sig',newline='',dir=path.parent,delete=False)as stream:
        temporary=Path(stream.name);writer=csv.writer(stream)
        writer.writerow(['Company','Report source','From','To','Live verification']+[x[1]for x in fields])
        for row in data[table]:writer.writerow([_csv_value(report['company'],'text'),report['mode'],report['period']['start'],report['period']['end'],report['verified_at']or'Not run']+[_csv_value(row.get(key),kind)for key,label,kind in fields])
    try:temporary.replace(path)
    finally:temporary.unlink(missing_ok=True)
