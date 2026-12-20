"""Ratios and missing inputs in the linked hotel MIS."""
from calendar import month_abbr
from openpyxl.utils import get_column_letter as col


def month_sheet(key):
    return f'TB {month_abbr[key%100]} {key//100}'


def legacy_month_sheet(key):
    return 'BB '+month_sheet(key)[3:]


def month_matches(key, sheet, guid):
    tab=f"'{sheet}'!"
    return f'AND({tab}$D$2={key},{tab}$D$1="{guid}",{tab}$A$2="MIS Trial Balance")'


def _replace_missing_text(cell):
    formula=cell.Formula
    if isinstance(formula,str) and formula.startswith('='):
        cell.Formula=formula.replace('"n.a."','""')


def update_calculations(book,columns,guid,*,upgrade=False):
    """Recalculate supplied months and leave unavailable ratios blank."""
    pl=book.Worksheets('P&L ')
    schedule=book.Worksheets('P&L Schedule')
    fb=next((sheet for sheet in book.Worksheets if sheet.Name=='F&B-PL'),None)
    for key,index in columns.items():
        month=month_sheet(key)
        supplied=month_matches(key,month,guid)
        a=col(index)
        source=book.Worksheets(month)
        loaded=(source.Range('D2').Value==key and source.Range('D1').Value==guid
                and source.Range('A2').Value=='MIS Trial Balance')
        if loaded:
            # The October template hides all later month columns.
            for sheet in (pl,schedule):
                sheet.Range(f'{col(index-2)}:{a}').EntireColumn.Hidden=False
        if upgrade:
            # Older links returned text for a missing month. Existing MIS
            # arithmetic expects numeric inputs, including when no month is loaded.
            for sheet,rows in ((schedule,range(8,132)),(pl,range(63,67))):
                for row in rows:
                    cell=sheet.Cells(row,index)
                    formula=cell.Formula
                    if isinstance(formula,str) and formula.startswith('=IF('+supplied+',') and formula.endswith(',"")'):
                        cell.Formula=formula[:-3]+'0)'
        if pl.Cells(57,index).Formula in (None,''):
            pl.Cells(57,index).Formula=f'=IF(COUNT({a}99:{a}100)=2,{a}99*{a}100,"")'

        ratios={
            29:(f'{a}11<>0',f'{a}28/{a}11'),
            52:(f'{a}11<>0',f'{a}51/{a}11'),
            54:(f'AND(ISNUMBER({a}58),N({a}57)>0)',f'{a}58/{a}57'),
            55:(f'N({a}58)>0',f'{a}8*100000/{a}58'),
            56:(f'AND({supplied},N({a}57)>0)',f'{a}8*100000/{a}57'),
            60:(f'AND(ISNUMBER({a}59),N({a}58)>0)',f'({a}59-{a}58)/{a}58'),
        }
        for row,(condition,calculation) in ratios.items():
            pl.Cells(row,index).Formula=f'=IF({condition},{calculation},"")'
        schedule.Cells(27,index).Formula=f'=IF(AND(ISNUMBER(\'{month}\'!C19),{a}11<>0),{a}22/{a}11,"")'
        for row in (26,29,56,64,82,101,122,133,141):
            cell=schedule.Cells(row,index)
            formula=cell.Formula
            if not isinstance(formula,str) or not formula.startswith('='):continue
            if formula.startswith('=IFERROR('):
                _replace_missing_text(cell)
            else:
                cell.Formula=f'=IFERROR({formula[1:]},"")'

        if fb is not None:
            dest=4+2*((index-6)//3)
            a=col(dest)
            if loaded:
                fb.Range(f'{col(dest-1)}:{a}').EntireColumn.Hidden=False
            fb.Cells(13,dest).Formula=f'=IF({a}7<>0,{a}12/{a}7,"")'
            fb.Cells(20,dest).Formula=f'=IF(AND({supplied},COUNT({a}12,{a}14:{a}19)=7),SUM({a}12,{a}14:{a}19),"")'
            fb.Cells(22,dest).Formula=f'=IF(ISNUMBER({a}20),{a}9-{a}20,"")'
            fb.Cells(23,dest).Formula=f'=IF(AND(ISNUMBER({a}22),{a}9<>0),{a}22/{a}9,"")'

    # Excluded management fees are valid blanks. The existing YTD check
    # treated them as missing source data even after the approved exclusion.
    fees=','.join(f'IF($AR$4>={i+1},N({col(6+3*i)}37),0)' for i in range(12))
    pl.Range('AQ37').Formula=f'=SUM({fees})'
    missing='+'.join(
        f'IF(AND($AR$4>={(index-3)//3},NOT(ISNUMBER(\'{month_sheet(key)}\'!C19))),1,0)'
        for key,index in columns.items())
    schedule.Range('AQ26').Formula=f'=IF(OR({missing}>0,SUM(AQ9:AQ10)=0),"",AQ21/SUM(AQ9:AQ10))'
    schedule.Range('AQ27').Formula=f'=IF(OR({missing}>0,AQ11=0),"",AQ22/AQ11)'
    schedule.Range('AQ28').Formula='=IF(AQ12=0,"",AQ23/AQ12)'
    for row in (54,55,58,59,60,72,*range(78,98)):
        for ytd in ('AQ','AR'):
            _replace_missing_text(pl.Range(f'{ytd}{row}'))
    if fb is not None:
        for row in (17,20,22,23):
            _replace_missing_text(fb.Range(f'AB{row}'))
