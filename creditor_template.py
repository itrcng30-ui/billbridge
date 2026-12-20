"""Preserve the supplied creditor-summary workbook while filling one month.

Unchanged worksheet ZIP parts are retained byte-for-byte. Only the selected
month's cells are edited. The small formula evaluator accepts arithmetic and
SUM only; unknown template calculations stop the export instead of losing them.
"""
import ast
from copy import deepcopy
from datetime import date,datetime
from decimal import Decimal
import hashlib
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape,quoteattr
from zipfile import ZipFile,ZIP_DEFLATED

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter,range_boundaries
from openpyxl.utils.datetime import to_excel
from creditor_monthly import normal_name,name_variant,month_dates,ZERO

NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
def q(tag):return '{'+NS+'}'+tag
def fingerprint(path):return hashlib.sha256(Path(path).read_bytes()).hexdigest()

def inspect_template(path,month):
    path=Path(path).resolve();start,end=month_dates(month)
    if path.suffix.lower()!='.xlsx':raise ValueError('Choose the existing creditor summary .xlsx file.')
    book=load_workbook(path,data_only=False)
    candidates=[]
    for sheet in book:
        name=sheet.title.replace('July','Jul').replace('June','Jun')
        parsed=None
        for fmt in ('%b-%y','%b-%Y'):
            try:parsed=datetime.strptime(name,fmt).date();break
            except ValueError:pass
        if parsed and parsed<=start and all(str(sheet.cell(2,c).value or '').strip().lower()==h for c,h in
            ((6,'total'),(7,'tds'),(8,'debits'),(9,'payable'),(10,'paid'),(11,'balance'),(12,'remark'))):
            candidates.append((parsed,sheet))
    if not candidates:raise ValueError('This workbook has no matching creditor-summary month sheet or the expected columns have changed.')
    parsed,sheet=max(candidates,key=lambda x:x[0]);target=sheet.title if parsed==start else start.strftime('%b-%y')
    if target in book.sheetnames and target!=sheet.title:raise ValueError('The target month exists with an unsupported layout.')
    if sheet.tables or sheet._charts or sheet._images or sheet.merged_cells:
        raise ValueError('This template has extra tables, drawings or merged cells. Use the original creditor-summary format.')
    rows=[]
    for cells in sheet.iter_rows(min_row=3,max_col=13):
        label=cells[0].value;row=cells[0].row
        if isinstance(label,str) and re.sub(r'\s','',str(cells[5].value or '')).upper()==f'=SUM(B{row}:E{row})':
            if re.sub(r'\s','',str(cells[8].value or '')).upper() not in (f'=+F{row}-G{row}-H{row}',f'=F{row}-G{row}-H{row}'):
                raise ValueError('The Payable formula was changed for '+label+'. Review the template before filling it.')
            rows.append(dict(row=row,label=label,remark=str(cells[11].value or '')))
    totals=[row for row in range(3,sheet.max_row+1) if str(sheet.cell(row,1).value or '').casefold() in ('subtotal','grand total')]
    if not rows or not totals:raise ValueError('Could not identify the supplier rows and final total in the template.')
    final_row=max(totals)
    # A previous BillBridge export is a valid template for the next month.
    # Replace its report footer and generated comments rather than carrying
    # stale source dates or repeatedly prefixing the user's original remarks.
    generated=any(str(sheet.cell(r,1).value or '').startswith('Source: Tally supplier ledger balances and vouchers; read ')
                  for r in range(final_row+2,final_row+7))
    footer_rows=[]
    if generated:
        footer_rows=list(range(final_row+2,final_row+6))
        if str(sheet.cell(final_row+6,1).value or '').startswith('No TDS was posted against these supplier accounts'):
            footer_rows.append(final_row+6)
        for row in rows:
            remark=row['remark']
            markers=r'(?:Tally: |No exact Tally match\.|No matched creditor|Non-cash debit adjustments included|Monthly credits include )'
            if remark.startswith('Template note: '):
                remark=re.split('; '+markers,remark[len('Template note: '):],maxsplit=1)[0]
            elif re.match(markers,remark):remark=''
            row['remark']=remark
    labels=[normal_name(r['label']) for r in rows]
    if len(labels)!=len(set(labels)):raise ValueError('The template repeats a supplier name. Review it before filling the month.')
    return dict(path=str(path),hash=fingerprint(path),source_sheet=sheet.title,target_sheet=target,
                create=target!=sheet.title,month=month,rows=rows,final_row=final_row,sheet_names=book.sheetnames,footer_rows=footer_rows)

def match_rows(template,report,choices=None):
    choices=choices or {};records={r['supplier']:r for r in report['records']};used=set();rows=[]
    for source in template['rows']:
        label=source['label'];name=choices.get(label,'');method='Selected ledger'
        if not name:
            matches=[n for n in records if normal_name(n)==normal_name(label)]
            method='Exact name'
            if not matches:
                matches=[n for n in records if name_variant(n)==name_variant(label)];method='Name spelling / company suffix'
            name=matches[0] if len(matches)==1 else ''
        if name and name not in records:raise ValueError('The selected supplier is no longer in Sundry Creditors: '+name)
        if name in used:raise ValueError('Two template rows use the same Tally supplier: '+name)
        if name:used.add(name)
        rows.append(dict(source,supplier=name,match=method if name else 'No exact match — listed separately if active',record=records.get(name)))
    extras=[r for r in report['records'] if r['supplier'] not in used and any(r[k] for k in ('opening','additions','tds','debits','paid','closing'))]
    return rows,sorted(extras,key=lambda r:normal_name(r['supplier']))

def make_plan(template,report,choices=None):
    if template['month']!=report['month']:raise ValueError('Template and Tally month differ.')
    if fingerprint(template['path'])!=template['hash']:raise ValueError('Template changed. Load and check it again before exporting.')
    book=load_workbook(template['path'],data_only=False);sheet=book[template['source_sheet']]
    rows,extras=match_rows(template,report,choices);edits={};styles={};row_copies={};literal=set()
    def put(cell,value):edits[cell]=value
    def text(cell,value):edits[cell]=value;literal.add(cell)
    for row in template.get('footer_rows',[]):put(f'A{row}',None)
    put('B2','Opening');put('C2',None);put('D2',None)
    put('E2',to_excel(date.fromisoformat(report['start'])));put('J1',None)
    def amounts(row,record,remark=''):
        data=record or {k:None for k in ('opening','additions','tds','debits','paid')}
        for col,k in [('B','opening'),('E','additions'),('G','tds'),('H','debits'),('J','paid')]:put(f'{col}{row}',data[k])
        for col in ('C','D'):put(f'{col}{row}',None)
        for col,formula in [('F',f'=SUM(B{row}:E{row})'),('I',f'=F{row}-G{row}-H{row}'),('K',f'=I{row}-J{row}')]:put(f'{col}{row}',formula)
        text(f'L{row}',remark)
        # Old percentage labels describe template calculations, not booked TDS.
        if 'tds' in str(sheet.cell(row,13).value or '').lower():put(f'M{row}',None)
    for row in rows:
        record=row['record'];notes=[]
        if row['remark']:notes.append('Template note: '+row['remark'])
        if not record:notes.append('No matched creditor')
        else:
            if normal_name(row['label'])!=normal_name(record['supplier']):notes.append('Tally: '+record['supplier'])
            if record['notes']:notes.append(record['notes'])
        amounts(row['row'],record,'; '.join(notes))
    last=template['final_row'];supplier_style=rows[0]['row']
    if extras:
        heading=last+2;text(f'A{heading}','Additional Tally creditors')
        for i,record in enumerate(extras,last+3):
            row_copies[i]=supplier_style;text(f'A{i}',record['supplier']);amounts(i,record,record['notes'])
        subtotal=last+3+len(extras);row_copies[subtotal]=last;put(f'A{subtotal}','Additional creditors total')
        for col in 'BCDEFGHIJK':put(f'{col}{subtotal}',f'=SUM({col}{last+3}:{col}{subtotal-1})')
        final=subtotal+2;row_copies[final]=last;put(f'A{final}','Grand Total')
        for col in 'BCDEFGHIJK':put(f'{col}{final}',f'={col}{last}+{col}{subtotal}')
        for row in (subtotal,final):
            for col in ('L','M'):put(f'{col}{row}',None)
    else:final=last
    # Existing formulas and subtotals stay as formulas. Clear unsupported textual
    # totals in the remarks columns only when they were numeric SUM formulas.
    note_row=final+2
    notes=[f"{report['company']} | {report['month']} | Opening {report['start']}; closing {report['end']}.",
           'Opening is the verified supplier balance. Month additions include all posted credits. TDS is booked TDS; Paid is cash/bank payments; Debits are other adjustments.',
           'Debit closing balances are supplier advances. Unmatched template names are not guessed; active Tally creditors appear in the additional section.',
           f"Source: Tally supplier ledger balances and vouchers; read {report['checked']}. No Tally entries changed."]
    if not report['totals']['tds']:notes.append('No TDS was posted against these supplier accounts during this month. Existing template tax estimates have not been used.')
    for i,note in enumerate(notes,note_row):text(f'A{i}',note)
    values={c.coordinate:c.value for row in sheet for c in row if c.value is not None}
    values.update(edits);cache={};visiting=set()
    def calc(address):
        if address in cache:return cache[address]
        if address in visiting:raise ValueError('Circular template formula at '+address)
        visiting.add(address);v=values.get(address)
        if isinstance(v,str) and v.startswith('=') and address not in literal:
            expression=v[1:].replace('$','')
            def summation(match):
                total=ZERO
                for part in match[1].split(','):
                    part=part.strip()
                    if ':' in part:
                        a,b,c,d=range_boundaries(part)
                        total+=sum((calc(f'{get_column_letter(col)}{row}') for row in range(b,d+1) for col in range(a,c+1)),ZERO)
                    elif re.fullmatch(r'[A-Z]+\d+',part):total+=calc(part)
                    else:raise ValueError('Unsupported SUM argument in '+address)
                return '('+str(total)+')'
            expression=re.sub(r'SUM\(([^()]*)\)',summation,expression,flags=re.I)
            expression=re.sub(r'\b([A-Z]+\d+)\b',lambda m:'('+str(calc(m[1]))+')',expression)
            expression=re.sub(r'(\d+(?:\.\d+)?)%',r'(\1/100)',expression)
            def arithmetic(node):
                if isinstance(node,ast.Expression):return arithmetic(node.body)
                if isinstance(node,ast.Constant) and isinstance(node.value,(int,float)):return Decimal(str(node.value))
                if isinstance(node,ast.UnaryOp) and isinstance(node.op,(ast.UAdd,ast.USub)):
                    result=arithmetic(node.operand);return -result if isinstance(node.op,ast.USub) else result
                if isinstance(node,ast.BinOp):
                    a,b=arithmetic(node.left),arithmetic(node.right)
                    if isinstance(node.op,ast.Add):return a+b
                    if isinstance(node.op,ast.Sub):return a-b
                    if isinstance(node.op,ast.Mult):return a*b
                    if isinstance(node.op,ast.Div):return a/b
                raise ValueError('Unsupported template formula at '+address)
            result=arithmetic(ast.parse(expression,mode='eval'))
        else:result=Decimal(str(v)) if isinstance(v,(int,float,Decimal)) else ZERO
        visiting.remove(address);cache[address]=result;return result
    for address,v in values.items():
        if isinstance(v,str) and v.startswith('=') and address not in literal:calc(address)
    for col,k in [('B','opening'),('E','additions'),('G','tds'),('H','debits'),('J','paid'),('K','closing')]:
        if calc(f'{col}{final}')!=report['totals'][k]:raise ValueError('Template '+k+' total does not reconcile to Tally. Review its subtotal formulas.')
    return dict(template=template,report=report,edits=edits,literal=literal,cache=cache,formulas={a:v for a,v in values.items() if isinstance(v,str)and v.startswith('=') and a not in literal},
                row_copies=row_copies,final_row=final,last_row=note_row+len(notes)-1,matched=rows,extras=extras)

def export_template(plan,path):
    """Patch only the selected worksheet, preserving all earlier monthly parts."""
    template=plan['template'];source=Path(template['path']);path=Path(path).resolve()
    if path==source.resolve() or path.suffix.lower()!='.xlsx':raise ValueError('Save a new .xlsx copy; do not overwrite the source template.')
    if fingerprint(source)!=template['hash']:raise ValueError('The template changed after review. Check again before saving.')
    with ZipFile(source) as archive:parts={n:archive.read(n) for n in archive.namelist()}
    book=ET.fromstring(parts['xl/workbook.xml']);rels=ET.fromstring(parts['xl/_rels/workbook.xml.rels'])
    rid='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    selected=next(n for n in book.find(q('sheets')) if n.get('name')==template['source_sheet'])
    target=next(n.get('Target') for n in rels if n.get('Id')==selected.get(rid))
    member=target.lstrip('/') if target.startswith('/') else 'xl/'+target
    original_xml=parts[member].decode('utf-8');xml=ET.fromstring(original_xml);sheet_data=xml.find(q('sheetData'))
    existing_rows={int(n.get('r')):n for n in sheet_data};by_cell={n.get('r'):n for row in sheet_data for n in row if n.tag==q('c')}
    for row,source_row in plan['row_copies'].items():
        row=int(row)
        if row not in existing_rows:
            copied=deepcopy(existing_rows[int(source_row)]);copied.set('r',str(row))
            for cell in list(copied):
                if cell.tag!=q('c'):continue
                old=cell.get('r');cell.set('r',re.sub(r'\d+',str(row),old));
                for child in list(cell):cell.remove(child)
                cell.attrib.pop('t',None);by_cell[cell.get('r')]=cell
            sheet_data.append(copied);existing_rows[row]=copied
    edits=dict(plan['formulas']);edits.update(plan['edits'])
    for address,value in edits.items():
        rownum=int(re.search(r'\d+',address)[0]);row=existing_rows.get(rownum)
        if row is None:row=ET.SubElement(sheet_data,q('row'),r=str(rownum));existing_rows[rownum]=row
        cell=by_cell.get(address)
        if cell is None:
            cell=ET.SubElement(row,q('c'),r=address);by_cell[address]=cell
            sample=by_cell.get(re.sub(r'\d+','3',address))
            if sample is not None and sample.get('s'):cell.set('s',sample.get('s'))
        for child in list(cell):cell.remove(child)
        cell.attrib.pop('t',None)
        if value is None:continue
        if isinstance(value,str) and value.startswith('=') and address not in plan['literal']:
            ET.SubElement(cell,q('f')).text=value[1:]
            ET.SubElement(cell,q('v')).text=str(plan['cache'][address])
        elif isinstance(value,(int,float,Decimal)):
            ET.SubElement(cell,q('v')).text=str(value)
        else:
            cell.set('t','inlineStr');ET.SubElement(ET.SubElement(cell,q('is')),q('t')).text=str(value)
    for row in sheet_data:
        row[:]=sorted(row,key=lambda c:range_boundaries(c.get('r'))[0] if c.tag==q('c') else 100000)
    sheet_data[:]=sorted(sheet_data,key=lambda n:int(n.get('r')))
    # Serialize just sheetData, retaining every namespace/extension outside it.
    ET.register_namespace('',NS)
    new_data=ET.tostring(sheet_data,encoding='unicode')
    new_data=re.sub(r' xmlns(?::\w+)?="[^"]*"','',new_data)
    # ElementTree may introduce namespace prefixes on row extension attributes.
    for prefix,uri in re.findall(r'xmlns:(\w+)="([^"]+)"',original_xml):ET.register_namespace(prefix,uri)
    new_data=ET.tostring(sheet_data,encoding='unicode')
    new_data=re.sub(r' xmlns(?::\w+)?="[^"]*"','',new_data)
    updated=re.sub(r'<sheetData>.*?</sheetData>',lambda _:new_data,original_xml,flags=re.S)
    old_bounds=range_boundaries(xml.find(q('dimension')).get('ref'))
    updated=re.sub(r'<dimension ref="[^"]+"\s*/>',f'<dimension ref="A1:{get_column_letter(max(old_bounds[2],13))}{max(plan["last_row"],old_bounds[3])}"/>',updated)
    if template['create']:
        if '<drawing ' in original_xml or '<tableParts' in original_xml:raise ValueError('Template sheet has objects that cannot be copied safely.')
        index=max(int(re.search(r'sheet(\d+)\.xml$',n)[1]) for n in parts if re.fullmatch(r'xl/worksheets/sheet\d+\.xml',n))+1
        new_member=f'xl/worksheets/sheet{index}.xml';new_rid='rId'+str(max(int(n.get('Id')[3:]) for n in rels if n.get('Id','').startswith('rId'))+1)
        sheetid=max(int(n.get('sheetId')) for n in book.find(q('sheets')))+1
        book_text=parts['xl/workbook.xml'].decode('utf-8').replace('</sheets>',f'<sheet name={quoteattr(template["target_sheet"])} sheetId="{sheetid}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{new_rid}"/></sheets>')
        book_text=re.sub(r'activeTab="\d+"',f'activeTab="{len(template["sheet_names"])}"',book_text)
        parts['xl/workbook.xml']=book_text.encode('utf-8')
        rel_text=parts['xl/_rels/workbook.xml.rels'].decode('utf-8').replace('</Relationships>',f'<Relationship Id="{new_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{index}.xml"/></Relationships>')
        parts['xl/_rels/workbook.xml.rels']=rel_text.encode('utf-8')
        ct=parts['[Content_Types].xml'].decode('utf-8').replace('</Types>',f'<Override PartName="/{new_member}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
        parts['[Content_Types].xml']=ct.encode('utf-8')
        old_rel=member.replace('worksheets/','worksheets/_rels/')+'.rels'
        if old_rel in parts:parts[new_member.replace('worksheets/','worksheets/_rels/')+'.rels']=parts[old_rel]
        member=new_member
    parts[member]=updated.encode('utf-8')
    # The selected sheet's shared formulas have been expanded. Drop the stale
    # calculation chain; retained formulas and cached values remain intact.
    parts.pop('xl/calcChain.xml',None)
    for name,pattern in [('xl/_rels/workbook.xml.rels',r'<Relationship\b[^>]*Type="[^"]*/calcChain"[^>]*/>'),
                         ('[Content_Types].xml',r'<Override\b[^>]*PartName="/xl/calcChain.xml"[^>]*/>')]:
        parts[name]=re.sub(pattern,'',parts[name].decode('utf-8')).encode('utf-8')
    temporary=None
    try:
        with NamedTemporaryFile(dir=path.parent,suffix='.xlsx',delete=False) as f:temporary=Path(f.name)
        with ZipFile(temporary,'w',ZIP_DEFLATED) as archive:
            for n,b in parts.items():archive.writestr(n,b)
        with ZipFile(temporary) as archive:
            assert archive.testzip() is None
            for n in archive.namelist():
                if n.endswith('.xml'):ET.fromstring(archive.read(n))
        check=load_workbook(temporary,data_only=True)
        if Decimal(str(check[template['target_sheet']][f'K{plan["final_row"]}'].value))!=plan['report']['totals']['closing']:
            raise ValueError('Exported closing balance failed verification.')
        temporary.replace(path)
    finally:
        if temporary and temporary.exists():temporary.unlink()
    return path
