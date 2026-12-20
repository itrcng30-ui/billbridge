"""Printable full trial balance and the four-column monthly MIS paste table."""
from collections import defaultdict
from datetime import date
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from mis_trial_source import number, ZERO, ancestry

NORMAL = '#,##0.00;[Red](#,##0.00);"-"'
LINE = Side(style='thin',color='777777')

def write_line(sheet,row,name,debit=None,credit=None,*,level=0,bold=False,rule=False,start=1):
    for column,value in enumerate((name,debit,credit),start):
        cell=sheet.cell(row,column,value)
        if cell.data_type=='f':cell.data_type='s'
        cell.font=Font(name='Arial',size=10,bold=bold)
        cell.alignment=Alignment(horizontal='left' if column==start else 'right',indent=level if column==start else 0)
        if column>start:cell.number_format=NORMAL
        if rule:cell.border=Border(top=LINE,bottom=LINE)
    sheet.row_dimensions[row].height=16

def heading(sheet,report,title,width,*,merge=True):
    end=date.fromisoformat(report['day'])
    period=f'1-{end:%b-%Y} to {end.day}-{end:%b-%Y}'
    for row,value in enumerate((report['company'].split(' - (from ')[0],title,period),1):
        if merge:
            sheet.merge_cells(start_row=row,start_column=1,end_row=row,end_column=3)
        else:
            for column in range(1,4):
                sheet.cell(row,column).alignment=Alignment(horizontal='centerContinuous',vertical='center')
        cell=sheet.cell(row,1,value)
        if merge:cell.alignment=Alignment(horizontal='center',vertical='center')
        cell.font=Font(name='Arial',size=13 if row<3 else 10,bold=row<3)
        sheet.row_dimensions[row].height=22 if row<3 else 18
    sheet.sheet_view.showGridLines=False
    for letter,size in zip('ABC',(width,20,20)):sheet.column_dimensions[letter].width=size
    sheet.sheet_properties.pageSetUpPr.fitToPage=True
    sheet.page_setup.fitToWidth=1;sheet.page_setup.fitToHeight=0
    sheet.page_setup.paperSize=sheet.PAPERSIZE_A4
    sheet.print_options.horizontalCentered=True
    sheet.freeze_panes='B6'
    sheet.print_title_rows='1:5'
    sheet.oddFooter.center.text='Page &P of &N'

def accounting_sheet(book,report):
    sheet=book.create_sheet('Tally trial balance',0);heading(sheet,report,'Trial Balance',59)
    sheet.merge_cells('B4:C4');sheet['B4']='Closing Balance'
    sheet['B4'].alignment=Alignment(horizontal='center')
    write_line(sheet,5,'Particulars','Debit','Credit',bold=True,rule=True)
    groups=report['groups']; branches=defaultdict(dict); details=defaultdict(list)
    for item in report['ledgers']:
        if item['pl_root'] not in ('Sales Accounts','Direct Expenses'):continue
        amount=number(item['credit'])+number(item['debit'])
        if not amount:continue
        path=list(reversed(ancestry(item['parent'],groups)))
        for index in range(1,len(path)):
            path_key=tuple(path[:index]);child=path[index]
            branches[path_key][child]=branches[path_key].get(child,ZERO)+amount
        details[tuple(path)].append((item['name'],amount))
    def children(path):
        entries=[(name,amount,True) for name,amount in branches[path].items()]
        entries.extend((name,amount,False) for name,amount in details[path])
        for name,amount,is_group in sorted(entries,key=lambda row:row[0].casefold()):
            yield name,amount,len(path),is_group
            if is_group:yield from children((*path,name))
    row=6; debit=credit=ZERO
    for name,dr,cr in report['tb']:
        write_line(sheet,row,name,dr or None,cr or None,bold=True);row+=1
        debit+=dr;credit+=cr
        for label,amount,depth,is_group in children((name,)):
            write_line(sheet,row,label,-amount if amount<0 else None,amount if amount>0 else None,
                       level=min(depth,10),bold=is_group);row+=1
    difference=debit-credit
    opening=report['opening_total'] if 'opening_total' in report else sum(
        (number(item['opening']) for item in report['ledgers']),ZERO)
    if difference and difference==-opening:
        write_line(sheet,row,'Difference in opening balances',-difference if difference<0 else None,
                   difference if difference>0 else None)
        row+=1;debit+=max(-difference,ZERO);credit+=max(difference,ZERO)
    write_line(sheet,row,'Grand Total',debit,credit,bold=True,rule=True)
    if debit!=credit:
        row+=1;write_line(sheet,row,'Unreconciled difference',max(debit-credit,ZERO) or None,max(credit-debit,ZERO) or None)
    sheet.print_area=f'A1:C{row}'

def closing_rows(report):
    """Build the management closing TB from the native Tally closing report."""
    rows=list(report['tb'])
    sales=[(dr,cr) for name,dr,cr in rows if name.casefold()=='sales accounts']
    if len(sales)!=1:
        raise ValueError('Expected one Sales Accounts closing balance in Tally.')
    tally_debit,tally_credit=sales[0]
    tally_sales=tally_credit-tally_debit
    control=next(number(row['source']) for row in report['checks'] if row['check']=='Sales Accounts')
    if tally_sales!=control:
        raise ValueError('Tally closing sales and monthly sales movement differ. Review the Tally period before exporting the MIS.')
    night_debit=sum((-amount for amount in report['amounts'].values() if amount<0),ZERO)
    night_credit=sum((amount for amount in report['amounts'].values() if amount>0),ZERO)
    variance=night_credit-night_debit-tally_sales
    result=[]
    excluded_debit=excluded_credit=ZERO
    for label,debit,credit in rows:
        canonical=label.casefold()
        if canonical in ('indirect incomes','indirect income','indirect expenses'):
            excluded_debit+=debit
            excluded_credit+=credit
        elif canonical=='sales accounts':
            result.append(('Sales Accounts (night report)',night_debit,night_credit))
            result.append(('Sales difference – closing balance',max(variance,ZERO),max(-variance,ZERO)))
        else:
            result.append((label,debit,credit))
    if excluded_debit or excluded_credit:
        result.append(('Other Tally balances excluded from MIS P&L',excluded_debit,excluded_credit))
    debit=sum((row[1] for row in result),ZERO)
    credit=sum((row[2] for row in result),ZERO)
    opening=report['opening_total'] if 'opening_total' in report else sum(
        (number(item['opening']) for item in report['ledgers']),ZERO)
    difference=debit-credit
    if difference and difference==-opening:
        result.append(('Difference in opening balances',max(-difference,ZERO),max(difference,ZERO)))
        debit+=max(-difference,ZERO)
        credit+=max(difference,ZERO)
    result.append(('Grand Total',debit,credit))
    if debit!=credit:
        result.append(('Unreconciled difference',max(debit-credit,ZERO),max(credit-debit,ZERO)))
    return result,tally_sales,night_credit-night_debit


def write_closing_panel(sheet,report):
    closing,tally_sales,night_sales=closing_rows(report)
    for letter,width in (('H',53),('I',21),('J',21)):
        sheet.column_dimensions[letter].width=width
    sheet['H1']='Closing Trial Balance (INR)'
    sheet['H1'].font=Font(name='Arial',size=13,bold=True)
    sheet['H2']='Tally month-end balances with night-report sales'
    sheet['H3']='Sales difference is a reconciliation line for MIS.'
    write_line(sheet,5,'Particulars','Debit','Credit',bold=True,rule=True,start=8)
    for row,(label,debit,credit) in enumerate(closing,6):
        total=label=='Grand Total'
        sales_difference=label=='Sales difference – closing balance'
        write_line(sheet,row,label,debit if debit or sales_difference else None,
                   credit if credit or sales_difference else None,bold=total,rule=total,start=8)
        if sales_difference:
            for column in range(8,11):
                sheet.cell(row,column).fill=PatternFill('solid',fgColor='FFF2B2')
    row=6+len(closing)+1
    write_line(sheet,row,'Sales reconciliation','Amount (INR)',bold=True,rule=True,start=8)
    for label,amount in (('Tally bill-wise sales',tally_sales),('Night-report net sales',night_sales),
                         ('Night report less Tally',night_sales-tally_sales),
                         ('IDS guest folios carried forward',report.get('carry_forward'))):
        row+=1
        write_line(sheet,row,label,amount,start=8)
    return row


def operating_sheet(book,report,ledgers,labels):
    sheet=book.create_sheet('MIS trial balance',1);heading(sheet,report,'MIS Trial Balance',59,merge=False)
    sheet['D1']=report['guid'];sheet['D2']=report['key'];sheet['D3']=len(ledgers)
    for row in range(1,4):sheet.cell(row,4).number_format=';;;'
    sheet['D4']='MIS code';sheet.column_dimensions['D'].width=14
    write_line(sheet,5,'Particulars','Debit','Credit',bold=True,rule=True)
    amounts=report['amounts']
    write_line(sheet,6,'Operating revenue · night report',sum(-v for v in amounts.values() if v<0),
               sum(v for v in amounts.values() if v>0),bold=True)
    for index,value in amounts.items():
        write_line(sheet,index+5,labels[index-2],-value if value<0 else None,value if value>=0 else None,level=1)
    write_line(sheet,17,'Operating ledger movements',sum(v for _,_,_,v in ledgers if v>0),
               sum(-v for _,_,_,v in ledgers if v<0),bold=True,rule=True)
    write_line(sheet,18,'Sales included above · allocation details',bold=True)
    for row,label in enumerate(('Beverage sales','Laundry sales','Minibar sales','Liquor sales'),19):
        write_line(sheet,row,label,None,0 if row==22 else None,level=1)
        if row<22:sheet.cell(row,3).fill=PatternFill('solid',fgColor='FFF2B2')
    write_line(sheet,23,'Operating ledger details','Debit','Credit',bold=True,rule=True)
    sheet['D23']='MIS code'
    for row,(name,_,code,value) in enumerate(ledgers,24):
        write_line(sheet,row,name,value if value>0 else None,-value if value<0 else None,level=1)
        sheet.cell(row,4,code)
        if code is None:sheet.cell(row,4).fill=PatternFill('solid',fgColor='FFF2B2')
    codes=[(0,'Outside MIS'),*((code,label) for code,label in report['heads'].items() if code<200)]
    for row,(code,label) in enumerate(codes,24):
        sheet.cell(row,6,code);sheet.cell(row,7,label)
    sheet['F23']='Code';sheet['G23']='MIS destination'
    sheet.column_dimensions['F'].width=40;sheet.column_dimensions['G'].width=47
    validation=DataValidation(type='list',formula1=f'$F$24:$F${23+len(codes)}',allow_blank=True)
    validation.showErrorMessage=True;sheet.add_data_validation(validation);validation.add('D24:D1048576')
    closing_last=write_closing_panel(sheet,report)
    last=max(23+len(ledgers),closing_last)
    sheet['F1']=f'Copy A1:J{last} and paste values at A1 on the matching TB tab.'
    sheet.print_area=f'A1:J{last}'
    sheet.page_setup.orientation=sheet.ORIENTATION_LANDSCAPE

