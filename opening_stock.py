"""Dated, company-bound opening stock evidence. Reads Tally; never imports."""
from collections import Counter
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path
import hashlib
import json
import re

STORES={
 'FOOD STORE':'INVENTORY FOOD',
 'GENERAL STORE':'INVENTORY GENERAL ITEMS',
 'HOUSEKEEPING STORE':'INVENTORY HOUSEKEEPING STORE',
 'CROCKERY & CUTLERY':'INVENTORY CROCKERY &CUTLERY',
 'ENGINEERING STORE':'INVENTORY ENGINEERING STORE',
 'BEVERAGE STORE':'INVENTORY BEVERAGE',
}

def _text(v):return str(v if v is not None else '').strip()
def _number(v,label,places):
    try:
        if isinstance(v,bool) or not _text(v):raise ValueError()
        n=Decimal(_text(v).replace(',',''))
        if not n.is_finite() or n<0 or n>Decimal('999999999999.99') or n!=n.quantize(Decimal(1).scaleb(-places)):raise ValueError()
        return n
    except (ValueError,InvalidOperation):raise ValueError(label+' must be a non-negative number with at most '+str(places)+' decimals.')from None

def inspect_store(path):
    from openpyxl import load_workbook
    path=Path(path)
    if path.suffix.lower()!='.xlsx':raise ValueError('Choose the original .xlsx stock report.')
    fingerprint=hashlib.sha256(path.read_bytes()).hexdigest()
    book=load_workbook(path,read_only=True,data_only=True,keep_links=False)
    formulas=load_workbook(path,read_only=True,data_only=False,keep_links=False)
    rows=[];controls=[];store='';errors=[];headers=0
    try:
        for sheet in book:
            if sheet.max_row>200000 or sheet.max_column>100:raise ValueError('Stock report exceeds the supported size.')
            values=list(sheet.values)
            if not any(any(v is not None for v in r)for r in values):continue
            if len(values)<3:raise ValueError('Missing stock report header.')
            title=_text(values[0][0]).upper()
            if title not in STORES:raise ValueError('Unsupported store title: '+title)
            if store and store!=title:raise ValueError('Keep each store in a separate workbook.')
            store=title
            header=[_text(v).casefold()for v in values[2]]
            if any(i>=len(header) or header[i]!=label for i,label in {0:'item code',1:'item description',2:'uom',5:'quantity',6:'compl. qty',7:'rate',8:'value'}.items()):raise ValueError('Keep the original Item Code, UOM, Quantity, Rate and Value columns.')
            headers+=1
            for rn,raw in enumerate(values[3:],4):
                v=list(raw)+[None]*10
                if not any(_text(x)for x in v):continue
                if re.fullmatch(r'\d+-\d+',_text(v[0])):
                    try:
                        q=_number(v[5],'Quantity',6);rate=_number(v[7],'Printed rate',6);value=_number(v[8],'Stock value',2)
                        if not _text(v[1])or not _text(v[2]):raise ValueError('Item description and unit are required.')
                        if (q==0)!=(value==0):raise ValueError('Zero quantity and stock value disagree.')
                        if _text(v[6])and _number(v[6],'Complimentary quantity',6)!=0:raise ValueError('Review non-zero complimentary quantity before adding it to stock.')
                        if _text(v[3])and _number(v[3],'Unlabelled quantity',6)!=0:raise ValueError('An unlabelled quantity is non-zero; confirm its meaning.')
                        if any(_text(v[i])for i in (4,9)):raise ValueError('Unexpected populated item columns need review.')
                        rows.append({'store':store,'code':_text(v[0]),'description':_text(v[1]),'unit':_text(v[2]),'quantity':format(q,'f'),'printed_rate':format(rate,'f'),'value':format(value,'.2f'),'sheet':sheet.title,'source_row':rn})
                    except ValueError as e:errors.append(f'{sheet.title} row {rn}: {e}')
                elif _text(v[1])=='Store Total==>':
                    try:controls.append(_number(v[8],'Store total',2))
                    except ValueError as e:errors.append(str(e))
                elif any(_text(x)and not re.fullmatch(r'[-_]+',_text(x))for x in v):errors.append(f'{sheet.title} row {rn}: unrecognised populated stock row.')
            for rn,row in enumerate(formulas[sheet.title].values,1):
                for cn,v in enumerate(row):
                    if isinstance(v,str)and v.startswith('=')and (rn>len(values)or cn>=len(values[rn-1])or values[rn-1][cn]is None):errors.append(f'{sheet.title} row {rn}: formula has no calculated value.')
    finally:book.close();formulas.close()
    if headers!=1:errors.append('Exactly one populated store table is required per file.')
    if not rows:errors.append('No item rows were found.')
    duplicates=[code for code,n in Counter(r['code']for r in rows).items()if n>1]
    if duplicates:errors.append('Repeated item codes in store: '+', '.join(duplicates))
    total=sum((Decimal(r['value'])for r in rows),Decimal(0))
    if len(controls)!=1 or controls[0]!=total:errors.append('Item values do not agree with the single printed Store Total.')
    if hashlib.sha256(path.read_bytes()).hexdigest()!=fingerprint:errors.append('Source changed during reading; attach the report again.')
    return {'path':str(path.resolve()),'sha256':fingerprint,'store':store,'ledger':STORES.get(store,''),'rows':rows,'total':format(total,'.2f'),'printed_total':format(controls[0],'.2f')if len(controls)==1 else'','valid':not errors,'errors':errors}

def prepare_opening(paths,company,company_guid,opening_date):
    day=date.fromisoformat(opening_date)
    if day.day!=1:raise ValueError('Choose the first day of the opening month.')
    if not company or not company_guid:raise ValueError('Select a company with a verified Tally company identity.')
    files=[inspect_store(p)for p in paths]
    errors=[f['store']+': '+e for f in files for e in f['errors']]
    if not files:errors.append('Attach opening stock reports.')
    if len({f['store']for f in files})!=len(files):errors.append('A store report was attached more than once.')
    seen={}
    for f in files:
        for row in f['rows']:
            identity=(row['description'],row['unit'])
            if row['code']in seen and seen[row['code']]!=identity:errors.append('Conflicting description or unit for item '+row['code'])
            seen[row['code']]=identity
    return {'schema':1,'company':company,'company_guid':company_guid,'opening_date':day.isoformat(),'date_basis':'User confirmed prior-month closing as this opening','files':files,'total':format(sum((Decimal(f['total'])for f in files),Decimal(0)),'.2f'),'valid':not errors,'errors':list(dict.fromkeys(errors)),'tally_status':'Not posted; setup and opening comparison required','coverage':'Attached stores only; department stock requires separate evidence.'}

def opening_path(data,company,guid,opening_date):
    key=hashlib.sha256((company+'\0'+guid).encode()).hexdigest()[:24]
    return Path(data)/'stock_openings'/key/(date.fromisoformat(opening_date).isoformat()+'.json')

def save_opening(data,opening):
    if not opening.get('valid')or opening.get('errors'):raise ValueError('Correct the opening report errors before saving.')
    verify_sources(opening)
    path=opening_path(data,opening['company'],opening['company_guid'],opening['opening_date'])
    path.parent.mkdir(parents=True,exist_ok=True)
    if path.exists():
        old=json.loads(path.read_text(encoding='utf-8'))
        if old!=opening:raise ValueError('An opening is already saved for this company/date. Review it before replacing the baseline.')
        return path
    with path.open('x',encoding='utf-8')as stream:json.dump(opening,stream,indent=2,ensure_ascii=False)
    return path

def verify_sources(opening):
    for f in opening['files']:
        p=Path(f['path'])
        if not p.is_file()or hashlib.sha256(p.read_bytes()).hexdigest()!=f['sha256']:raise ValueError('Opening source changed or is missing: '+p.name)

def check_tally(opening,client):
    """Only Export calls. No configuration, master or voucher writes."""
    from tally_client import _envelope
    from datetime import timedelta
    verify_sources(opening)
    company=opening['company'];companies=client.companies()
    if company not in companies or getattr(client,'_company_guids',{}).get(company)!={opening['company_guid']}:raise ValueError('The live Tally company does not match this opening.')
    day=date.fromisoformat(opening['opening_date']);cutoff=day-timedelta(days=1)
    start=date(cutoff.year if cutoff.month>=4 else cutoff.year-1,4,1)
    def fetch(label,typ,fields,dated=False):
        root=client.request(_envelope(label,typ,fields,company,from_date=start.strftime('%Y%m%d')if dated else'',to_date=cutoff.strftime('%Y%m%d')if dated else''))
        return list(client.read_collection(root))
    companies=fetch('BBOpeningFeatures','Company','Name,GUID,IsInventoryOn,IsIntegrated')
    selected=[n for n in companies if(n.findtext('GUID')or'').strip()==opening['company_guid']]
    if len(selected)!=1:raise ValueError('Tally did not return the selected company settings.')
    items=fetch('BBOpeningItems','StockItem','Name,GUID,BaseUnits')
    ledgers=fetch('BBOpeningAccounts','Ledger','Name,Parent,ClosingBalance',True)
    values={(n.get('NAME')or n.findtext('NAME')or'').strip():n for n in ledgers}
    controls=[]
    for f in opening['files']:
        node=values.get(f['ledger']);amount=None
        if node is not None and (node.findtext('CLOSINGBALANCE')or'').strip():amount=-Decimal(node.findtext('CLOSINGBALANCE'))
        controls.append({'store':f['store'],'ledger':f['ledger'],'source':f['total'],'tally':format(amount,'.2f')if amount is not None else None,'difference':format(amount-Decimal(f['total']),'.2f')if amount is not None else None})
    return {'company':company,'as_of':cutoff.isoformat(),'inventory_enabled':selected[0].findtext('ISINVENTORYON')=='Yes','integrated':selected[0].findtext('ISINTEGRATED')=='Yes','item_count':len(items),'ledger_comparison':controls,'imports':0,'status':'Review configuration, missing item matches and any account differences before posting. This check does not verify item quantities.'}
