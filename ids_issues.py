"""Read dated IDS store issues, retaining document and department controls."""
from collections import Counter
from datetime import datetime
from decimal import Decimal
from pathlib import Path
import hashlib,re
from excel_import import _sheet_rows,_string

_HEADER=['Doc. Date','Ref. No.','Item Code','Type','Description','UOM','Quantity','','Value']

def header_rows(rows):
    return [i for i,row in enumerate(rows[:30]) if [_string(v) for v in (list(row)+[None]*10)[1:10]]==_HEADER]

def inspect_issues(path):
    before=Path(path).read_bytes();rows=[];controls=[];errors=[];tables=0;grand=[]
    for sheet,values,missing in _sheet_rows(path):
        heads=header_rows(values)
        if not heads:
            if any(any(_string(v)for v in row)for row in values):errors.append(sheet+': unsupported populated worksheet.')
            continue
        tables+=len(heads);store=department='';cc_start=store_start=len(rows);cc_open=store_open=False
        for rn,raw in enumerate(values[heads[0]+1:],heads[0]+2):
            c=list(raw)+[None]*10;present=[(i,_string(v))for i,v in enumerate(c)if _string(v)]
            if not present or all(re.fullmatch('[-_]+',v)for _,v in present):continue
            if any(n==rn for n,col in missing):errors.append(f'{sheet} row {rn}: recalculate a formula without a saved value.')
            label=_string(c[1]);footer=_string(c[5])
            if label.startswith('Store Name :'):
                if cc_open or store_open:errors.append(f'{sheet} row {rn}: preceding store/department total missing.')
                store=label.split(':',1)[1].strip();department='';store_start=len(rows);store_open=True;continue
            if label.startswith('Cost Center :'):
                if cc_open:errors.append(f'{sheet} row {rn}: preceding department total missing.')
                department=label.split(':',1)[1].strip();cc_start=len(rows);cc_open=True;continue
            if footer in ('Cost Centre Total','Store Day Total','Grand Total'):
                try:
                    actual=Decimal(_string(c[9]));subset=rows[cc_start:]if footer=='Cost Centre Total'else rows[store_start:]if footer=='Store Day Total'else rows
                    calculated=sum((Decimal(x['value'])for x in subset),Decimal(0));ok=actual==calculated
                    controls.append(dict(label=footer,sheet=sheet,row=rn,declared=str(actual),calculated=str(calculated),valid=ok))
                    if not ok:errors.append(f'{sheet} row {rn}: {footer} does not agree with item values.')
                    if footer=='Cost Centre Total':
                        if not cc_open:errors.append(f'{sheet} row {rn}: unexpected department total.')
                        cc_open=False
                    elif footer=='Store Day Total':
                        if cc_open or not store_open:errors.append(f'{sheet} row {rn}: unexpected store total.')
                        store_open=False
                    else:grand.append(str(actual))
                except Exception:errors.append(f'{sheet} row {rn}: invalid control amount.')
                continue
            try:
                if grand:raise ValueError('item appears after grand total')
                if not cc_open or not store_open or not store or not department:raise ValueError('store and department are required')
                if any(i not in (1,2,3,4,5,6,7,9)for i,v in present):raise ValueError('unexpected populated item columns')
                code=_string(c[3]);unit=_string(c[6]);kind=_string(c[4]);description=_string(c[5])
                if not re.fullmatch(r'\d{8}',code)or not unit or not description:raise ValueError('item code, description and unit are required')
                if kind not in ('Iss','IRT'):raise ValueError('unsupported movement type; expected Iss or IRT (issue return)')
                day=datetime.strptime(label,'%d/%m/%Y').date().isoformat()
                q=Decimal(_string(c[7]));v=Decimal(_string(c[9]))
                if not q.is_finite()or not v.is_finite()or q<=0 or (v>=0 if kind=='IRT' else v<0) or q!=q.quantize(Decimal('.001'))or v!=v.quantize(Decimal('.01')):raise ValueError('check positive quantity, negative IRT return value, nonnegative Iss value and precision')
                rows.append(dict(date=day,reference=_string(c[2]),code=code,description=description,unit=unit,quantity=str(q),value=format(v,'.2f'),store=store,department=department,sheet=sheet,source_row=rn))
                if kind=='IRT':rows[-1]['issue_return']=True
            except Exception as e:errors.append(f'{sheet} row {rn}: {e}.')
        if cc_open or store_open:errors.append(sheet+': missing final department/store total.')
    if tables!=1 or len(grand)!=1 or not rows:errors.append('Expected one dated issue table and one grand total.')
    if Path(path).read_bytes()!=before:errors.append('Source changed while reading. Attach it again.')
    days=[r['date']for r in rows]
    return dict(format='ids_dated_issues',source=str(Path(path).resolve()),sha256=hashlib.sha256(before).hexdigest(),rows=rows,controls=controls,period=dict(from_date=min(days)if days else'',to_date=max(days)if days else''),total=format(sum((Decimal(r['value'])for r in rows),Decimal(0)),'.2f'),valid=not errors,errors=list(dict.fromkeys(errors)))
