"""Install month links into a new copy using desktop Excel to retain MIS formatting."""
from pathlib import Path
from tempfile import TemporaryDirectory
import re
import shutil

from openpyxl.utils import get_column_letter as col
from mis_trial import layout
from mis_trial_calculations import update_calculations, month_matches, month_sheet, legacy_month_sheet

def month_refs(key, sheet, guid, *, legacy=False):
    tab="'"+sheet+"'!"
    valid=month_matches(key,sheet,guid) if legacy else f'{tab}$N$2'
    def linked(expression):
        return f'=IF({valid},{expression},0)'
    def base(r):
        if r>=12:return f'{tab}$C${r+7}'
        return f'({tab}$C${r+5}-{tab}$B${r+5})'
    revenue={8:base(2),9:base(3),10:base(4)+'+'+base(5)+'-'+base(12),11:base(12),
             12:base(15),13:base(6),14:base(13),15:base(8),16:base(14),
             17:'+'.join(base(r) for r in (7,9,10,11))+'-'+base(13)+'-'+base(14)}
    def account(code):
        if not legacy:return f'{tab}$N${code}'
        last=f'MAX(24,23+{tab}$D$3)'
        sign='-' if code in (232,233) else ''
        def total(column):
            return f'SUMIF({tab}$D$24:INDEX({tab}$D:$D,{last}),{code},{tab}${column}$24:INDEX({tab}${column}:${column},{last}))'
        return sign+'('+total('B')+'-'+total('C')+')'
    return linked,revenue,account,base


def matching_cells(sheet,key,name,guid,codes):
    # Keep the match check and the input endpoint on the month tab. The
    # paste range ends at column J, so it preserves these formulas.
    sheet.Range('N2:N3').Formula=(('='+month_matches(key,name,guid),),
                                  ('=MAX(24,23+N(D3))',))
    if not codes:return
    code_set=set(codes)
    first,last=min(code_set),max(code_set)
    def code_formula(code):
        criteria='$D$24:INDEX($D:$D,$N$3)'
        def amount(column):
            return f'SUMIF({criteria},{code},${column}$24:INDEX(${column}:${column},$N$3))'
        return f'=IF($N$2,{amount("B")}-{amount("C")},0)'
    sheet.Range(f'N{first}:N{last}').Formula=tuple(
        (code_formula(code) if code in code_set else None,) for code in range(first,last+1))
    sheet.Range('N:N').EntireColumn.Hidden=True


def replace_column(sheet,letter,first,last,changes):
    target=sheet.Range(f'{letter}{first}:{letter}{last}')
    current=target.Formula
    target.Formula=tuple((changes.get(row,value),) for row,(value,) in enumerate(current,first))


def linked_month_tabs(path,columns):
    from openpyxl import load_workbook
    from contextlib import closing
    with closing(load_workbook(path,read_only=True,data_only=False)) as wb:
        return {key:name for key in columns for name in (month_sheet(key),legacy_month_sheet(key))
                if name in wb.sheetnames and wb[name]['A2'].value=='MIS Trial Balance'}


def optimize_linked_copy(template,destination,progress=lambda _:None):
    """Shorten BillBridge-generated links while retaining the current month inputs."""
    import pythoncom
    from uuid import UUID
    from win32com.client import DispatchEx

    template,destination=map(Path,(template,destination))
    if destination.exists():raise ValueError('Choose a new file name for the faster MIS copy.')
    columns,heads=layout(template)
    months=linked_month_tabs(template,columns)
    if not months:raise ValueError('The selected MIS has no linked trial balance tabs.')
    codes=[code for code in heads if code<200]
    pythoncom.CoInitialize()
    excel=book=schedule=pl=sheet=None
    with TemporaryDirectory(dir=destination.parent) as folder:
        try:
            staged=Path(folder)/'linked.xlsx';shutil.copy2(template,staged)
            progress('Opening the existing MIS in Excel…')
            excel=DispatchEx('Excel.Application')
            excel.DisplayAlerts=False;excel.EnableEvents=False
            excel.AutomationSecurity=3;excel.AskToUpdateLinks=False
            book=excel.Workbooks.Open(str(staged.resolve()),UpdateLinks=0,ReadOnly=False)
            excel.Calculation=-4135
            schedule=book.Worksheets('P&L Schedule');pl=book.Worksheets('P&L ')
            progress('Simplifying the monthly TB links…')
            for key,name in months.items():
                sheet=book.Worksheets(name)
                guid=sheet.Range('D1').Value
                if not isinstance(guid,str):continue
                try:UUID(guid)
                except ValueError:continue
                letter=col(columns[key])
                old_link,revenue,old_account,base=month_refs(key,name,guid,legacy=True)
                new_link,_,new_account,_=month_refs(key,name,guid)
                current=schedule.Range(f'{letter}8:{letter}131').Formula
                changes={row:new_link(expression) for row,expression in revenue.items()
                         if current[row-8][0]==old_link(expression)}
                matched=[code for code in codes if current[code-8][0]==old_link(old_account(code))]
                changes.update({code:'='+new_account(code) for code in matched})
                outlet=pl.Range(f'{letter}63:{letter}66').Formula
                updates={row:new_link(base(source)+'/100000') for row,source in enumerate((4,5,3,6),63)
                         if outlet[row-63][0]==old_link(base(source)+'/100000')}
                if not changes and not updates:continue
                if excel.WorksheetFunction.CountA(sheet.Range('N:N')):
                    raise ValueError(f'{name} already uses column N. Its current formulas were kept.')
                matching_cells(sheet,key,name,guid,matched)
                if changes:replace_column(schedule,letter,8,131,changes)
                if updates:replace_column(pl,letter,63,66,updates)
            progress('Calculating and saving the faster MIS…')
            book.ForceFullCalculation=False
            excel.Calculation=-4105;book.Save();book.Close(False);book=None
            staged.rename(destination)
        finally:
            try:
                if book:book.Close(False)
                schedule=pl=sheet=book=None
                if excel:excel.Quit()
                excel=None
            finally:pythoncom.CoUninitialize()

def extend_ytd(sheet,months_done):
    # Extend the template's six-month sum/count lists only. Retain ratios,
    # subtotal arithmetic, "n.a." rules and the original lakh presentation.
    for i in range(3):
        letter=col(41+i); cols=[col(4+i+3*j) for j in range(12)]
        region=sheet.Range(f'{letter}7:{letter}136')
        original=region.Formula
        changes={}
        for j,(value,) in enumerate(original,7):
            if not isinstance(value,str) or not value.startswith('='):continue
            old=','.join(c+str(j) for c in cols[:6])
            if old not in value:continue
            addition=','.join(f'IF($AR$4>={k+1},{cols[k]}{j},0)' for k in range(6,12))
            value=value.replace('SUM('+old+')','SUM('+old+','+addition+')')
            if 'COUNT('+old+')=6' in value:
                terms='+'.join(f'IF($AR$4>={k+1},COUNT({cols[k]}{j}),0)' for k in range(6,12))
                value=value.replace('COUNT('+old+')=6','COUNT('+old+')+'+terms+'=$AR$4')
            changes[j]=value
        # Only the P&L has a merged YTD heading on row 76.
        ranges=((7,75),(77,136)) if sheet.Name=='P&L ' else ((7,136),)
        for first,last in ranges:
            sheet.Range(f'{letter}{first}:{letter}{last}').Formula=tuple(
                (changes.get(row,original[row-7][0]),) for row in range(first,last+1))
    sheet.Range('AR4').Formula=months_done

def link_fb(book,months,columns):
    if 'F&B-PL' not in [sheet.Name for sheet in book.Worksheets]:return
    fb=book.Worksheets('F&B-PL')
    # Follow the template's existing departmental allocations. Its payroll
    # input is a separately supplied actual and does not come from the TB.
    for key in months:
        i=(columns[key]-6)//3; dest=4+2*i
        prior=4+2*((columns[months[0]]-6)//3-1)
        if prior<4:continue
        prev_pl=col(columns[months[0]]-3); next_pl=col(columns[key])
        for row in (7,12,14,15,16,18,19):
            formula=fb.Cells(row,prior).Formula
            if isinstance(formula,str) and re.fullmatch(r"='P&L '!"+prev_pl+r"\d+(?:\*\d+(?:\.\d+)?%)?",formula):
                if fb.Cells(row,dest).Value is None:
                    fb.Cells(row,dest).Formula=formula.replace("!"+prev_pl,"!"+next_pl)
    cutoff="'P&L Schedule'!$AR$4"
    for i in range(2):
        letters=[col(3+i+2*j) for j in range(12)]
        for row in (7,8,12,14,15,16,17,18,19):
            cell=fb.Cells(row,27+i);formula=cell.Formula
            old=','.join(c+str(row) for c in letters[:6])
            if not isinstance(formula,str) or old not in formula:continue
            extra=','.join(f'IF({cutoff}>={j+1},{letters[j]}{row},0)' for j in range(6,12))
            updated=formula.replace('SUM('+old+')','SUM('+old+','+extra+')')
            counts='+'.join(f'IF({cutoff}>={j+1},COUNT({letters[j]}{row}),0)' for j in range(6,12))
            cell.Formula=updated.replace('COUNT('+old+')=6','COUNT('+old+')+'+counts+'='+cutoff)
    if str(fb.Range('AA5').Value).startswith('YTD '):
        fb.Range('AA5').Formula='="YTD "&INDEX(C5:Z5,1,2*'+cutoff+'-1)'

def link_copy(template,report_path,destination,report,progress=lambda _:None):
    import pythoncom
    from win32com.client import DispatchEx
    template,report_path,destination=map(Path,(template,report_path,destination))
    if destination.exists():raise ValueError('Choose a new file name for the linked MIS copy.')
    columns,heads=layout(template)
    first=report['key']; months=[k for k in columns if k>=first]
    from openpyxl import load_workbook
    from contextlib import closing
    with closing(load_workbook(template,read_only=True,data_only=False)) as wb:
        if any(name(k) in wb.sheetnames for k in months for name in (month_sheet,legacy_month_sheet)):
            raise ValueError('This MIS already has month tabs. Paste the monthly export into the matching month tab.')
        matrix=list(wb['P&L Schedule'].iter_rows(max_row=132,max_col=39,values_only=True))
        for key in months:
            populated=[matrix[r-1][columns[key]-1] for r in [*range(8,18),*[r for r in heads if r<200]]]
            if any(v not in (None,0) and str(v).strip() for v in populated) or populated.count(0)>1:
                raise ValueError('This MIS already contains detail for '+month_sheet(key)+'. Choose an earlier template or use the standalone report.')
    pythoncom.CoInitialize()
    excel=book=source=schedule=pl=input_sheet=sheet=None
    with TemporaryDirectory(dir=destination.parent) as folder:
        try:
            staged=Path(folder)/'linked.xlsx';shutil.copy2(template,staged)
            progress('Opening Excel to link the MIS…')
            excel=DispatchEx('Excel.Application');excel.DisplayAlerts=False;excel.EnableEvents=False
            excel.AutomationSecurity=3;excel.AskToUpdateLinks=False
            book=excel.Workbooks.Open(str(staged.resolve()),UpdateLinks=0,ReadOnly=False)
            source=excel.Workbooks.Open(str(report_path.resolve()),UpdateLinks=0,ReadOnly=True)
            excel.Calculation=-4135
            schedule=book.Worksheets('P&L Schedule');pl=book.Worksheets('P&L ')
            guid=report['guid']
            codes=[code for code in heads if code<200]
            input_sheet=source.Worksheets('MIS trial balance')
            input_sheet._FlagAsMethod('Copy')
            progress('Linking the monthly TB tabs and P&L…')
            for key in months:
                name=month_sheet(key)
                input_sheet.Copy(book.Worksheets(book.Worksheets.Count))
                sheet=book.Worksheets('MIS trial balance');sheet.Name=name
                if key!=first:
                    sheet.Range('D2:D3').ClearContents();sheet.Range('B6:C17').ClearContents()
                    sheet.Range('A3:C3').ClearContents()
                    sheet.Range('C19:C22').ClearContents()
                    sheet.Range('A24:D'+str(max(24,sheet.UsedRange.Rows.Count))).ClearContents()
                    sheet.Range('H1:J'+str(sheet.UsedRange.Rows.Count)).ClearContents()
                    sheet.Range('F1').ClearContents()
                sheet.Range('K2').Value='Month review';sheet.Range('L2').Formula=(
                    f'=IF(D2="","Awaiting export",IF(OR(D2<>{key},D1<>"{guid}",A2<>"MIS Trial Balance"),"WRONG MONTH OR COMPANY",'
                    'IF(OR(COUNT(B7:C16)<>10,ABS(SUM(B7:B16)-B6)>0.005,ABS(SUM(C7:C16)-C6)>0.005,'
                    'ABS(SUM(B24:INDEX(B:B,MAX(24,23+D3)))-B17)>0.005,ABS(SUM(C24:INDEX(C:C,MAX(24,23+D3)))-C17)>0.005),"Check pasted totals",'
                    'IF(OR(COUNT(C19:C21)<>3,MIN(C19:C21)<0,C19>SUM(C9:C10)-SUM(B9:B10),SUM(C20:C21)>C12-B12),"Review beverage, laundry and minibar",'
                    'IF(OR(D3<0,COUNT(D24:INDEX(D:D,MAX(24,23+D3)))<>D3),"Review ledger codes",'
                    f'IF(IF(D3=0,0,SUMPRODUCT(COUNTIF(D24:INDEX(D:D,MAX(24,23+D3)),F24:F{24+sum(code<200 for code in heads)})))<>D3,"Unknown ledger code","Ready"))))))')
                sheet.Range('L2').ColumnWidth=46
                sheet.Range('K3').Value='Uncoded ledgers'
                sheet.Range('L3').Formula='=IF(D2="","",IF(D3=0,0,D3-COUNT(D24:INDEX(D:D,23+D3))))'
                sheet.Range('K3').ColumnWidth=20
                matching_cells(sheet,key,name,guid,codes)
                linked,revenue,account,base=month_refs(key,name,guid)
                c=columns[key]; letter=col(c)
                changes={row:linked(expr) for row,expr in revenue.items()}
                changes.update({code:'='+account(code) for code in codes})
                replace_column(schedule,letter,8,131,changes)
                # Retain the MIS headings and its totals. Future actuals in
                # these sections may contain a fee copied from an older month.
                pl.Range(','.join(letter+str(row) for row in (32,33,37,38,39,41,42,43,44,45,46,47,48))).ClearContents()
                pl.Range(f'{letter}63:{letter}66').Formula=tuple((linked(base(r)+'/100000'),) for r in (4,5,3,6))
            conditions=[f"IF('{month_sheet(k)}'!$N$2,{(columns[k]-3)//3},0)" for k in months]
            cutoff=(columns[first]-6)//3
            month_count='=MAX('+','.join([str(cutoff),*conditions])+')'
            for ws in (pl,schedule):extend_ytd(ws,month_count)
            link_fb(book,months,columns)
            update_calculations(book,{k:columns[k] for k in months},guid)
            book.Worksheets(month_sheet(first)).Activate()
            progress('Calculating and saving the linked MIS…')
            book.ForceFullCalculation=False
            excel.Calculation=-4105;book.Save();book.Close(False);book=None
            source.Close(False);source=None
            staged.rename(destination)
        finally:
            try:
                if source:source.Close(False)
                if book:book.Close(False)
                schedule=pl=input_sheet=sheet=source=book=None
                if excel:excel.Quit()
                excel=None
            finally:pythoncom.CoUninitialize()

