"""Monthly MIS input and native trial balance. All Tally calls are exports."""
import calendar
from contextlib import closing
from datetime import date
from decimal import Decimal
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
import xml.etree.ElementTree as ET

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from mis_trial_source import HEAD_ROWS, ZERO, number, ancestry, fetch_months, _objects
from tally_client import TallyClient
from mis_trial_format import accounting_sheet, operating_sheet

INPUT = 'BillBridge monthly MIS v1'
NIGHT = {
    'Rate': {'tariff':2, 'extra bed':2,'retention charge - fom':2,'retention charge - bqt':6},
    'Food & Beverage': {'plan sales':3,'saffron':4,'in room dining':5,'banquet':6},
    'Other Sales': {'banquet':6,'housekeeping':7,'travel desk':8,'miscelleneous charges':9,
                    'miscellaneous charges':9,'tips':10,'roundoff':11}}
LABELS = ('Room revenue','Plan sales','Saffron · food and beverage','In Room Dining · food and beverage',
          'Banquet','Housekeeping sales','Travel Desk','Miscellaneous charges','Tips','RoundOff',
          'Beverage included in outlets · enter amount','Laundry included in housekeeping · enter amount',
          'Minibar included in housekeeping · enter amount','Liquor sales','Night report · total net sales')
TOP = {232:'Interest Income',233:'Other Income',237:'Basic Mgt Fees',238:'Sales & Marketing Fees',
       241:'Depreciation',242:'Corporate Expenses',243:'Lease Rent',244:'Property Tax',245:'Interest & Finance charges',
       246:'Renovation',247:'Assets W/o',248:'Directors Remuneration'}
def norm(name):
    return re.sub('[^a-z0-9]','',str(name).lower())

def business_date(value):
    d=date.fromisoformat(value)
    if d.day!=calendar.monthrange(d.year,d.month)[1]:
        raise ValueError('Choose the closing business date on the last day of the month and attach its final night report.')
    return d

def read_night_sections(path, *, daily=False):
    values={i:ZERO for i in range(2,12)}
    sections={}
    column=3 if daily else 7
    header='For The Day' if daily else 'For The Month'
    with closing(load_workbook(path,read_only=True,data_only=True)) as wb:
        matches=[]
        for sheet in wb:
            rows=list(sheet.values)
            if len(rows)>3 and len(rows[2])>column and rows[1][column-1]==header and rows[2][column]=='NET':
                matches.append(rows)
        if len(matches)!=1:raise ValueError(f'Expected one IDS night report with {header} / NET.')
        rows=matches[0]
        labels=[str(r[0] or '').strip() for r in rows]
        if labels.count('Summary :-')!=1:raise ValueError('Missing or repeated night report summary.')
        summary=labels.index('Summary :-')
        for index,(section,known) in enumerate(NIGHT.items()):
            title=section+' :-'
            if labels[:summary].count(title)!=1:raise ValueError('Missing or repeated night report section: '+section)
            start=labels.index(title)+1
            end_label='Total ( '+chr(65+index)+' )'
            if labels[start:summary].count(end_label)!=1:raise ValueError('Missing night report total for '+section)
            end=labels.index(end_label,start,summary);total=ZERO;details=[]
            for row in rows[start:end]:
                label=str(row[0] or '').strip()
                if not label or label.startswith('___'):continue
                amount=number(row[column])
                if number(row[column-2])-number(row[column-1])!=amount:raise ValueError('Gross less allowance differs for '+label)
                if label.lower() not in known and amount:raise ValueError('Review new night report sales category: '+label)
                if label.lower() in known:values[known[label.lower()]]+=amount
                details.append(dict(label=label,amount=amount))
                total+=amount
            found=[r for r in rows[summary+1:] if r[0]==section]
            if len(found)!=1 or total!=number(rows[end][column]) or total!=number(found[0][column]):
                raise ValueError('Night report detail and summary differ for '+section)
            sections[section]=dict(total=total,details=details)
        carry=[]
        for title in ('Carry Forward - FOM','Carry Forward - BQT'):
            found=[row for row in rows[summary+1:] if row[0]==title]
            if len(found)==1 and found[0][column] not in (None,''):
                carry.append(number(found[0][column]))
    return values,sum(carry,ZERO) if len(carry)==2 else None,sections


def read_night_report(path):
    values,carry,_=read_night_sections(path)
    return values,carry

def read_night(path):
    return read_night_report(path)[0]

def layout(path):
    with closing(load_workbook(path,read_only=True,data_only=False)) as wb:
        s=wb['P&L Schedule']; grid=list(s.iter_rows(max_row=132,max_col=39,values_only=True))
        match=re.fullmatch(r'FY (\d{4})-(\d{2})',str(grid[3][2]).strip())
        if not match or (int(match[1])+1)%100!=int(match[2]):raise ValueError('Unrecognised MIS financial year in C4.')
        year=int(match[1]); columns={}
        for i in range(12):
            month=(i+3)%12+1
            if grid[4][3+3*i]!=calendar.month_abbr[month] or grid[5][5+3*i]!='Cur Yr':
                raise ValueError('MIS month columns do not match this template.')
            columns[(year+(month<4))*100+month]=6+3*i
        heads={r:str(grid[r-1][2] or '').strip() for r in HEAD_ROWS if r>=21}
        top=wb['P&L ']; top_labels=list(top.iter_rows(min_col=3,max_col=3,max_row=48,values_only=True))
        for key,label in TOP.items():
            if norm(top_labels[key-201][0])!=norm(label):raise ValueError('Unexpected MIS summary label for '+label)
        if any(not h for h in heads.values()):raise ValueError('Missing MIS expense labels.')
        return columns,{**heads,**TOP}

def native_trial(client,company,start,end):
    req=ET.fromstring('<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>Export</TALLYREQUEST><TYPE>Data</TYPE><ID>Trial Balance</ID></HEADER><BODY><DESC><STATICVARIABLES><SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT><SVCURRENTCOMPANY/><SVFROMDATE TYPE="Date"/><SVTODATE TYPE="Date"/><EXPLODEFLAG>No</EXPLODEFLAG></STATICVARIABLES></DESC></BODY></ENVELOPE>')
    for tag,value in [('SVCURRENTCOMPANY',company),('SVFROMDATE',start),('SVTODATE',end)]:
        req.find('.//'+tag).text=value
    root=client.request(ET.tostring(req,encoding='utf-8')); nodes=list(root); out=[]
    if not nodes or len(nodes)%2:raise ValueError('Incomplete native Tally trial balance.')
    for name,info in zip(nodes[::2],nodes[1::2]):
        if name.tag!='DSPACCNAME' or info.tag!='DSPACCINFO':raise ValueError('Unexpected Tally trial balance format.')
        dr=info.find('.//DSPCLDRAMTA');cr=info.find('.//DSPCLCRAMTA')
        if dr is None or cr is None:raise ValueError('Missing debit or credit in Tally trial balance.')
        out.append((name.findtext('DSPDISPNAME'),-number(dr.text or 0),number(cr.text or 0)))
    return out

def source_report(template,night,day,company,guid,port):
    d=business_date(day);month=d.strftime('%Y-%m'); key=d.year*100+d.month
    columns,heads=layout(template)
    if key not in columns:raise ValueError('The night report month is outside the MIS financial year.')
    amounts,carry_forward=read_night_report(night)
    c=TallyClient(port,timeout=90);snap=fetch_months(c,company,month,month)
    if snap['company_guid']!=guid:raise ValueError('The Tally company differs from the verified profile.')
    data=snap['months'][0]
    if any(number(ch['difference']) for ch in data['checks']):raise ValueError('Tally group or transaction controls differ. Refresh Tally and retry.')
    tb=native_trial(c,company,d.replace(day=1).strftime('%Y%m%d'),d.strftime('%Y%m%d'))
    # Reconcile the native report against opening balances on the first
    # day of the financial year, including the accumulated P&L ledger.
    fiscal_start=date(d.year if d.month>=4 else d.year-1,4,1).isoformat()
    fiscal_ledgers=_objects(c,'Ledger',company,fiscal_start,fiscal_start)
    opening_total=sum((number(ledger['opening']) for ledger in fiscal_ledgers),ZERO)
    c.companies()
    if c._company_guids.get(company)!={guid}:raise ValueError('Tally company changed while reading the trial balance.')
    return dict(key=key,company=company,guid=guid,heads=heads,amounts=amounts,ledgers=data['ledgers'],
                groups={g['name']:g for g in snap['groups']},tb=tb,checks=data['checks'],night=Path(night).name,day=day,
                carry_forward=carry_forward,opening_total=opening_total)

ALIASES={'Salary and Wages':85,'FOOD COST':21,'Electicity Charges':59,"Employer's Share of PF":90,
         'ESIC Employer Share':91,'LWF EMPLOYER SHARE':91,'Staff Welfare Expenses':97,
         'Telephone Charges':104,'Licence & Taxes':109,'Complimentary F&B':47,'Bad Debts':None}
def ledger_rows(report):
    aliases={norm(v):k for k,v in report['heads'].items() if k<200}
    aliases.update({norm(k):v for k,v in ALIASES.items()})
    for l in report['ledgers']:
        root=l['pl_root'];amount=-number(l['debit'])-number(l['credit'])
        if not amount or root not in ('Direct Expenses','Direct Incomes','Purchase Accounts'):continue
        code=None
        for name in [l['name'],*ancestry(l['parent'],report['groups'])]:
            if norm(name) in aliases:
                code=aliases[norm(name)];break
        yield (l['name'],l['parent'],code,amount)

def safe_append(sheet,values):
    sheet.append(values)
    for cell in sheet[sheet.max_row]:
        if cell.data_type=='f':cell.data_type='s'

def create_report(report,destination):
    wb=Workbook();s=wb.active;s.title='MIS input'
    safe_append(s,[INPUT,report['key'],'Company GUID',report['guid']])
    for idx,label in enumerate(LABELS,2):
        value=report['amounts'].get(idx)
        if idx==15:value=0
        if idx==16:value=sum(report['amounts'].values())
        safe_append(s,[label,value])
    ledgers=list(ledger_rows(report))
    safe_append(s,['Number of expense and other income rows',len(ledgers)])
    safe_append(s,['For older linked MIS workbooks, paste A1:D through the last ledger into the matching legacy month tab.'])
    safe_append(s,['Enter the three yellow splits, including zero where applicable. Choose a code for each uncoded ledger.'])
    safe_append(s,['Net debit is positive. Code 0 explicitly excludes a reviewed ledger from the MIS.'])
    safe_append(s,['Ledger','Tally group','MIS code','Monthly net debit',None,'MIS code','MIS destination'])
    for row in ledgers:safe_append(s,list(row))
    for i,(code,label) in enumerate([(0,'Outside MIS (reviewed)'),*report['heads'].items()],22):
        s.cell(i,6,code);s.cell(i,7,label)
    dv=DataValidation(type='list',formula1=f'$F$22:$F${21+len(report["heads"])+1}',allow_blank=True)
    dv.showErrorMessage=True;dv.error='Choose a code from the list.';s.add_data_validation(dv)
    dv.add('C22:C1048576')
    for r in (12,13,14):s.cell(r,2).fill=PatternFill('solid',fgColor='FFF2B2')
    for r,entry in enumerate(ledgers,22):
        if entry[2] is None:s.cell(r,3).fill=PatternFill('solid',fgColor='FFF2B2')
    accounting_sheet(wb,report)
    operating_sheet(wb,report,ledgers,LABELS)
    wb.active=0
    lsheet=wb.create_sheet('Ledger detail');safe_append(lsheet,['Ledger','Group','Opening (Cr positive)','Month debit','Month credit','Closing (Cr positive)'])
    for l in report['ledgers']:
        safe_append(lsheet,[l['name'],l['parent'],number(l['opening']),-number(l['debit']),number(l['credit']),number(l['closing'])])
    check=wb.create_sheet('Source checks');safe_append(check,['Source / control','Amount or reference','Ledger sum','Difference'])
    for row in [('Night report',report['night']),('Business date (confirmed)',report['day']),('Month net night sales',sum(report['amounts'].values()))]:
        safe_append(check,list(row))
    for ch in report['checks']:safe_append(check,[ch['check'],number(ch['source']),number(ch['ledgers']),number(ch['difference'])])
    sales=next(number(ch['source']) for ch in report['checks'] if ch['check']=='Sales Accounts')
    safe_append(check,['Night sales less Tally bill-wise sales',sum(report['amounts'].values())-sales])
    safe_append(check,['Expense / other-income ledgers needing a code',sum(x[2] is None for x in ledgers)])
    for sheet,widths,header in [(s,(56,34,17,42,3,14,50),21),(lsheet,(48,36,25,22,22,25),1),(check,(57,35,25,25),1)]:
        sheet.freeze_panes=f'B{header+1}' if sheet!=s else 'A2'
        for i,width in enumerate(widths,1):sheet.column_dimensions[get_column_letter(i)].width=width
        for cell in sheet[header]:
            cell.font=Font(name='Calibri',bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='163854')
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value,Decimal):cell.number_format='#,##0.00;[Red](#,##0.00);0.00'
    with NamedTemporaryFile(dir=Path(destination).parent,suffix='.xlsx',delete=False) as file:tmp=Path(file.name)
    try:wb.save(tmp);tmp.replace(destination)
    finally:wb.close();tmp.unlink(missing_ok=True)

