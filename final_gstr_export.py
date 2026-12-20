"""Export the complete current GSTR workbook with its checked Tally results.

Original reports are preserved. This Excel file is for review and does not
create vouchers, generate an IRN or submit a GST return. SPDX-License-Identifier: MIT
"""
from collections import defaultdict
from datetime import date,datetime,timezone
from decimal import Decimal,InvalidOperation
import json
from math import ceil
from pathlib import Path
import tempfile

from openpyxl import load_workbook
from openpyxl.styles import Alignment,Border,Font,PatternFill,Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties

from monthly_workflow import verify_report_files
from reconciliation import _source_invoices

FIELDS=(('revenue','Net sales'),('service_charges','Service charge'),
        ('taxable','Taxable value'),('cgst','CGST'),('sgst','SGST'),
        ('igst','IGST'),('cess','Cess'),('other_taxes','Other taxes'),('gross','Bill total'))
MONEY='[$₹-en-IN] #,##0.00;[Red]([$₹-en-IN] #,##0.00);[$₹-en-IN] 0.00'
HEADER='24465A';LIGHT='EDF2F6';WARNING='FFF2CC';INK='172E3A'
GENERATED_NAMES=('BillBridge Summary','GSTR vs Tally','Collections','Advance Journals','Corrections Audit','Items to Review')


def _number(value):
    if value is None or value=='':return None
    try:
        amount=Decimal(str(value))
        if not amount.is_finite():return None
        return float(amount)
    except (InvalidOperation,ValueError,TypeError):return None


def _day(value):
    try:return date.fromisoformat(str(value)[:10])
    except ValueError:return str(value or'')


def _text(value):
    if isinstance(value,(dict,list,tuple)):return json.dumps(value,ensure_ascii=False,sort_keys=True,default=str)
    return ''if value is None else str(value)


def _put(sheet,row,column,value,money=False):
    cell=sheet.cell(row,column)
    if isinstance(value,str):
        cell.value=value;cell.data_type='s'
    else:cell.value=value
    cell.font=Font(name='Arial',size=10,color=INK)
    cell.alignment=Alignment(vertical='center',horizontal='right'if money or isinstance(value,(int,float,Decimal))else'left')
    if money:cell.number_format=MONEY
    elif isinstance(value,(date,datetime)):cell.number_format='dd-mmm-yyyy'
    return cell


def _new_sheet(book,name,title,headers,scope):
    if name in book.sheetnames:
        raise ValueError('The source already contains a BillBridge export sheet. Use the attached IDS GSTR source rather than a downloaded review workbook.')
    sheet=book.create_sheet(name)
    sheet.sheet_view.showGridLines=False;sheet.sheet_properties.pageSetUpPr.fitToPage=True
    sheet.sheet_properties.tabColor=HEADER if name in('BillBridge Summary','GSTR vs Tally')else'95A9B8'
    _put(sheet,2,1,title).font=Font(name='Arial',size=14,bold=True,color=INK)
    _put(sheet,3,1,scope).font=Font(name='Arial',size=10,italic=True,color='526A77')
    for col,label in enumerate(headers,1):
        cell=_put(sheet,5,col,label);cell.fill=PatternFill('solid',fgColor=HEADER)
        cell.font=Font(name='Arial',size=10,bold=True,color='FFFFFF')
        cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        cell.border=Border(bottom=Side(style='thin',color='FFFFFF'))
        sheet.column_dimensions[get_column_letter(col)].width=18
    sheet.row_dimensions[5].height=32;sheet.freeze_panes='B6'
    sheet.sheet_properties.outlinePr.summaryRight=False
    return sheet


def _table_finish(sheet,widths=None,money_columns=()):
    if sheet.max_row>=5:sheet.auto_filter.ref=f'A5:{get_column_letter(sheet.max_column)}{sheet.max_row}'
    sheet.print_title_rows='1:5';sheet.page_setup.orientation='landscape';sheet.page_setup.fitToWidth=1;sheet.page_setup.fitToHeight=0
    for key,width in(widths or{}).items():sheet.column_dimensions[key].width=width
    for row in range(6,sheet.max_row+1):
        lines=1
        for cell in sheet[row]:
            if isinstance(cell.value,str)and cell.value:
                width=sheet.column_dimensions[cell.column_letter].width or 13
                cell.alignment=Alignment(vertical='top',horizontal='left',wrap_text=True)
                lines=max(lines,sum(max(1,ceil(len(line)/max(8,width-4)))for line in cell.value.split('\n')))
        sheet.row_dimensions[row].height=min(409,max(19,lines*16+4))
        for column in money_columns:
            sheet.cell(row,column).number_format=MONEY
    sheet.print_options.horizontalCentered=True


def _key(row):return(row.get('invoice',row.get('reference','')),row.get('date',''),row.get('module',''),row.get('outlet',''))


def _audit_rows(value):
    if not value:return []
    if isinstance(value,list):return [x if isinstance(x,dict)else{'changes':x}for x in value]
    if isinstance(value,dict):
        if any(k in value for k in('reference','invoice','changes','reason')):return [value]
        for key in('entries','history','audit'):
            if isinstance(value.get(key),list):return _audit_rows(value[key])
        return [dict(v,reference=k)if isinstance(v,dict)else{'reference':k,'changes':v}for k,v in value.items()]
    return [{'changes':value}]


def _validate_comparison_sources(result,reports,invoices):
    """A refreshed file checksum alone does not refresh a saved Tally check."""
    checked=result.get('report_fingerprints')
    current={role:item.get('sha256')for role,item in reports.items()if item.get('path')}
    if checked is not None and checked!=current:
        raise ValueError('The reports changed after the saved Tally check. Check the month again before downloading.')
    by_identity=defaultdict(list)
    for invoice in invoices:by_identity[_key(invoice)].append(invoice)
    for row in(result.get('comparison')or{}).get('rows',[]):
        candidates=by_identity.get(_key(row),[])
        if not candidates:
            candidates=[x for x in invoices if x['invoice']==row.get('invoice')and x['date']==row.get('date')]
        if len(candidates)!=1:
            raise ValueError('The GSTR bill list changed after the saved Tally check. Check the month again before downloading.')
        current_values=candidates[0]['_values'];checked_values=row.get('source')
        if not isinstance(checked_values,dict):
            raise ValueError('The saved Tally check has no GSTR amount evidence. Check the month again before downloading.')
        for key,_ in FIELDS:
            expected=current_values.get(key);observed=checked_values.get(key)
            if expected is None and observed is None:continue
            try:
                valid=(expected is not None and observed is not None and
                       Decimal(str(expected)).is_finite()and Decimal(str(observed)).is_finite()and
                       Decimal(str(expected))==Decimal(str(observed)))
            except (InvalidOperation,ValueError,TypeError):valid=False
            if not valid:
                raise ValueError('The GSTR amounts changed after the saved Tally check for '+row.get('invoice','this bill')+'. Check the month again before downloading.')


def export_final_gstr(data,target,correction_audit=None):
    """Save a complete review Excel, including every source bill and exception.

    ``data`` is the saved monthly session (reports, period, result, company).
    The optional correction audit can be a list or a dictionary of changes.
    Returns the saved Path. No source file or Tally data is changed.
    """
    if not isinstance(data,dict):raise ValueError('Open the month before downloading GSTR.')
    reports=data.get('reports',{});sales_report=reports.get('sales',{})
    if not sales_report.get('path'):raise ValueError('Attach the GSTR Output Tax Excel first.')
    source=Path(sales_report['path']).resolve();target=Path(target).resolve()
    if target.suffix.lower()!='.xlsx':raise ValueError('Save the final GSTR review as an Excel .xlsx file.')
    if any(target==Path(r['path']).resolve()for r in reports.values()if r.get('path')):
        raise ValueError('Keep the original reports. Choose a different download filename.')
    verify_report_files(reports)
    invoices=_source_invoices(source)
    if not invoices:raise ValueError('The attached GSTR report contains no bills.')
    period=data.get('period')or data.get('result',{}).get('period')or{}
    if not period.get('from')or not period.get('to'):raise ValueError('Choose the month and last included day before downloading.')
    for invoice in invoices:
        if not period['from']<=invoice['date']<=period['to']:
            raise ValueError('The attached GSTR has bills outside the selected month / last day.')
    result=data.get('result')or{};company=data.get('company')or result.get('company','')
    if result.get('period')and result['period']!=period:raise ValueError('The saved Tally check belongs to different dates. Check again before downloading.')
    if result.get('company')and company and result['company']!=company:raise ValueError('The saved Tally check belongs to another company.')
    _validate_comparison_sources(result,reports,invoices)
    comparison=result.get('comparison')or{};comparison_index=defaultdict(list);status_index=defaultdict(list)
    for row in comparison.get('rows',[]):comparison_index[_key(row)].append(row)
    for row in result.get('rows',[]):
        if row.get('kind','Sales')=='Sales':status_index[(row.get('invoice'),row.get('date'))].append(row)
    scope=period['from']+' to '+period['to']
    book=load_workbook(source,data_only=False,keep_links=True)
    temporary=None
    try:
        for name in GENERATED_NAMES:
            if name in book.sheetnames:raise ValueError('Choose the IDS GSTR source rather than a previous final review export.')
        summary=_new_sheet(book,'BillBridge Summary','Final GSTR review',('Amount','Full GSTR','Tally Sales','Tally minus GSTR'),scope)
        bills=_new_sheet(book,'GSTR vs Tally','Every GSTR bill',
            ['Date','Full bill number','Buyer','Module / outlet']+[prefix+' '+label for _,label in FIELDS for prefix in('GSTR','Tally','Difference')]+['Tally RoundOff','Bill status','GST review','IRN pending','Buyer details pending','Notes'],scope)
        bills.freeze_panes='E6';issues=[];not_checked=0;source_totals={k:Decimal(0)for k,_ in FIELDS};source_known={k:True for k,_ in FIELDS}
        for index,invoice in enumerate(invoices,6):
            identity=_key(invoice);matched=comparison_index.get(identity,[])
            if not matched:
                matched=[r for r in comparison.get('rows',[])if r.get('invoice')==invoice['invoice']and r.get('date')==invoice['date']]
            comp=matched[0]if len(matched)==1 else{}
            states=status_index.get((invoice['invoice'],invoice['date']),[]);state=states[0]if comp and len(states)==1 else{}
            details=invoice.get('_detail')or[];buyer=next((str(r.get('nameofrecipient')or'')for r in details if r.get('nameofrecipient')),'')
            values=invoice['_values'];actual=comp.get('tally')or{}
            status=state.get('status')or comp.get('status')or'Not checked'
            if not comp:not_checked+=1
            notes=list(invoice.get('reasons',[]))
            for more in(comp.get('reasons'),comp.get('source_issues'),state.get('notes')):
                if more:notes.extend(more if isinstance(more,list)else[str(more)])
            notes=list(dict.fromkeys(str(n)for n in notes if str(n)))
            row=[_day(invoice['date']),invoice['invoice'],buyer,invoice['module']+' / '+invoice['outlet']]
            for key,_ in FIELDS:
                a=values.get(key);b=actual.get(key)
                if a is None:source_known[key]=False
                else:source_totals[key]+=Decimal(str(a))
                row.extend([_number(a),_number(b),float(Decimal(str(b))-Decimal(str(a)))if a is not None and b is not None else None])
            gst=bool(state.get('gst_pending'));irn=bool(state.get('irn_pending'));address=bool(state.get('address_pending'))
            row.extend([_number(actual.get('roundoff')),status,('Yes'if gst else'No')if comp else'Not checked',('Yes'if irn else'No')if comp else'Not checked',('Yes'if address else'No')if comp else'Not checked','\n'.join(notes)])
            for col,value in enumerate(row,1):_put(bills,index,col,value,money=5<=col<=32)
            if invoice.get('source_duplicate'):issues.append((invoice['date'],invoice['invoice'],'Repeated source bill','The same full bill number appears more than once.'))
            for note in invoice.get('reasons',[]):issues.append((invoice['date'],invoice['invoice'],'GSTR source',note))
            if gst:issues.append((invoice['date'],invoice['invoice'],'GST review','Saved accounting needs GST correction in its existing Tally voucher.'))
            if status not in('Saved and matched','Saved — approved adjustment','Saved — Tally tax retained','Zero-value bill','Matched','Matched with RoundOff'):
                issues.append((invoice['date'],invoice['invoice'],status,'\n'.join(notes)or'Check this bill against the current source and Tally.'))
        for key,label in FIELDS:
            row=summary.max_row+1;a=source_totals[key]if source_known[key]else None
            totals=comparison.get('summary',{});b=totals.get('tally_totals',{}).get(key)
            for col,value in enumerate((label,_number(a),_number(b),float(Decimal(str(b))-a)if b is not None and a is not None else None),1):_put(summary,row,col,value,money=col>1)
        linked_rounding=[];rounding_identities=set()
        for row in comparison.get('rows',[]):
            if row.get('tally')and _key(row)not in rounding_identities:
                rounding_identities.add(_key(row));value=row['tally'].get('roundoff')
                if value is not None:linked_rounding.append(Decimal(str(value)))
        rounding_row=summary.max_row+1
        _put(summary,rounding_row,1,'RoundOff in linked Sales')
        _put(summary,rounding_row,3,float(sum(linked_rounding,Decimal(0)))if linked_rounding else None,money=True)
        info_start=summary.max_row+3
        information=[('Company',company),('Included dates',scope),('GSTR source bills',len(invoices)),('Tally check',result.get('checked_at')or'Not checked'),
            ('GSTR source file',source.name),('Source checksum',sales_report.get('sha256','')),('Download purpose','Excel review report. Not a GST portal upload file.'),
            ('Correction method','BillBridge corrections use separate working copies. Original IDS exports stay unchanged.'),
            ('Source coverage',result.get('coverage_note')or'Confirm IDS includes all bills through the selected last day.'),('IRN generation','Pending for you; downloading Excel does not generate IRNs.'),
            ('RoundOff scope','Recorded Tally bill rounding is already included in bill totals. It is shown separately for review.')]
        for key,label in(('sales_saved','Sales saved'),('amount_pending','Bills with amount differences'),('gst_pending','GST review pending'),('irn_pending','IRN pending'),('address_pending','Buyer details pending')):
            if key in result.get('dashboard',{}):information.append((label,result['dashboard'][key]))
        if not_checked:information.append(('Bills without a Tally comparison',not_checked));issues.append(('','','Tally check incomplete',str(not_checked)+' GSTR bills have no checked Tally comparison.'))
        for offset,(label,value)in enumerate(information):_put(summary,info_start+offset,1,label);_put(summary,info_start+offset,2,value)
        _table_finish(summary,{'A':33,'B':65,'C':22,'D':24});summary.auto_filter.ref='A5:D15';summary.freeze_panes=None
        summary.conditional_formatting.add('D6:D14',CellIsRule(operator='notEqual',formula=['0'],fill=PatternFill('solid',fgColor=WARNING)))
        _table_finish(bills,{'A':15,'B':25,'C':34,'D':20,'AG':32,'AK':75},range(5,33))
        for col in(7+3*i for i in range(len(FIELDS))):bills.conditional_formatting.add(f'{get_column_letter(col)}6:{get_column_letter(col)}{max(6,bills.max_row)}',CellIsRule(operator='notEqual',formula=['0'],fill=PatternFill('solid',fgColor=WARNING)))
        collections=_new_sheet(book,'Collections','Collections and advance controls',('Date','Bill / reference','Type','Mode','IDS amount','Tally amount','Difference','Status','Notes'),scope)
        for index,row in enumerate(result.get('collections',{}).get('rows',[]),6):
            values=(_day(row.get('date')),row.get('invoice',''),row.get('collection_type',''),row.get('category',''),_number(row.get('source_amount')),_number(row.get('tally_amount')),_number(row.get('difference')),row.get('status',''),'; '.join(_text(x)for x in row.get('notes',[])))
            for col,value in enumerate(values,1):_put(collections,index,col,value,money=5<=col<=7)
        _table_finish(collections,{'A':15,'B':30,'C':22,'D':21,'H':25,'I':80},(5,6,7))
        journals=_new_sheet(book,'Advance Journals','Advance applied by separate Journal',('Date','Sales bill','Journal number','Journal reference','Customer / clearing','Advance applied','Status'),scope)
        for index,row in enumerate(result.get('collections',{}).get('advance_journals',[]),6):
            for col,value in enumerate((_day(row.get('date')),row.get('invoice',''),row.get('voucher_number',''),row.get('reference',''),row.get('party',''),_number(row.get('total')),row.get('status','')),1):_put(journals,index,col,value,money=col==6)
        _table_finish(journals,{'A':15,'B':26,'C':18,'D':42,'E':35,'F':20,'G':36},(6,))
        audit=_new_sheet(book,'Corrections Audit','Changes recorded in BillBridge',('Recorded at','Bill','Date','Source','Changes','Reason'),scope)
        supplied=correction_audit if correction_audit is not None else data.get('correction_audit',data.get('report_corrections',data.get('pending_ids_corrections')))
        index=6
        for row in _audit_rows(supplied):
            changes=row.get('changes',row.get('fields',row.get('after','')))
            for change in(changes if isinstance(changes,list)and changes else[changes]):
                values=(row.get('recorded_at',row.get('created_at',row.get('timestamp',row.get('changed_at','')))),row.get('reference',row.get('invoice','')),row.get('date',''),change.get('file',row.get('source',row.get('role','')))if isinstance(change,dict)else row.get('source',row.get('role','')),change,row.get('reason',row.get('note','')))
                for col,value in enumerate(values,1):_put(audit,index,col,_text(value))
                index+=1
        if audit.max_row==5:_put(audit,6,1,'No BillBridge corrections were supplied for this export.')
        _table_finish(audit,{'A':28,'B':26,'C':15,'D':24,'E':85,'F':85})
        for row in result.get('source_alerts',[]):issues.append((row.get('date',''),row.get('reference',''),'IDS source alert',row.get('message','')))
        for warning in result.get('collections',{}).get('attention',[]):issues.append(('','','Collection review',warning))
        review=_new_sheet(book,'Items to Review','Unresolved differences and source checks',('Date','Bill','Item','Details'),scope)
        unique=[];seen=set()
        for item in issues:
            identity=tuple(_text(x)for x in item)
            if identity in seen:continue
            seen.add(identity);unique.append(item)
        for index,row in enumerate(unique or[('','','No unresolved items shown','IRN and buyer-detail completion are shown separately in GSTR vs Tally.')],6):
            for col,value in enumerate(row,1):_put(review,index,col,_day(value)if col==1 else _text(value))
        _table_finish(review,{'A':15,'B':26,'C':35,'D':110})
        if unique:
            _put(summary,info_start+len(information)+1,1,'Review items');_put(summary,info_start+len(information)+1,2,len(unique)).fill=PatternFill('solid',fgColor=WARNING)
        book._sheets=[book[name]for name in('BillBridge Summary','GSTR vs Tally','Items to Review','Collections','Advance Journals','Corrections Audit')]+[s for s in book.worksheets if s.title not in GENERATED_NAMES]
        book.active=0;book.calculation=CalcProperties(fullCalcOnLoad=True)
        target.parent.mkdir(parents=True,exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=target.parent,prefix=target.stem+'-',suffix='.xlsx',delete=False)as stream:temporary=Path(stream.name)
        book.save(temporary)
        verify_report_files(reports)
        temporary.replace(target);temporary=None
        return target
    finally:
        book.close()
        if temporary is not None:temporary.unlink(missing_ok=True)
