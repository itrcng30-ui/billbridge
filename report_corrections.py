"""Edit audited local GSTR/XML copies without changing IDS or Tally.

GSTR remains the sales/tax source. XML edits are limited to narration and
reallocating its existing settlement debits; they never manufacture a receipt.
SPDX-License-Identifier: MIT
"""
from copy import deepcopy
from datetime import date as Date,datetime,timezone
from decimal import Decimal
from pathlib import Path
from xml.etree import ElementTree as ET
import hashlib,json,re,uuid

from core import _BAD_CHAR,_decimal,_sanitized_xml,_tag,_text,_children
from excel_import import _load,_key,_date,_string,_summary_index,_reconcile_summary,_amount
from monthly_workflow import verify_report_files,inspect_month_files,_period_check

NUMERIC_FIELDS=('gstrate','taxablevalueofinvoice','cgst','sgstutgst','igst','cessamount','othertaxes','invoicevalue')
TAX_FIELDS=('cgst','sgstutgst','igst','cessamount','othertaxes')
BUYER_FIELDS={'name':'nameofrecipient','gstin':'gstinuinofrecipient','place_of_supply':'placeofsupply','registration_type':'counterpartytype'}
SUMMARY_FIELDS={'taxablevalueofinvoice':'taxableamount','cgst':'centraltax','sgstutgst':'stateuttax','igst':'integratedtax','cessamount':'cess','othertaxes':'othertaxes'}
ZERO=Decimal(0)


def _hash(path):return hashlib.sha256(Path(path).read_bytes()).hexdigest()
def _money(value):return format(Decimal(str(value)).quantize(Decimal('.01')),'.2f')
def _safe_text(value,label,required=False):
    if not isinstance(value,str)or _BAD_CHAR.search(value):raise ValueError(label+' must be valid text.')
    if required and not value.strip():raise ValueError(label+' is required.')
    return value.strip()
def _number(value,label):
    try:number=_decimal(value)
    except ValueError as error:raise ValueError(label+' — '+str(error)) from None
    if number<0:raise ValueError(label+' cannot be negative in a Sales correction.')
    return number
def _json(value):
    if isinstance(value,dict):return {str(k):_json(v)for k,v in value.items()}
    if isinstance(value,(list,tuple)):return [_json(v)for v in value]
    if isinstance(value,(datetime,Date)):return value.isoformat()
    if isinstance(value,Decimal):return _money(value)
    return value
def _header(sheet,required):
    for row in sheet.iter_rows(min_row=1,max_row=min(30,sheet.max_row)):
        names=[_key(c.value)for c in row]
        if required<=set(names):
            if len([n for n in names if n])!=len(set(n for n in names if n)):raise ValueError('The GSTR header contains repeated column names.')
            return row[0].row,{name:index+1 for index,name in enumerate(names)if name}
    raise ValueError('The original GSTR columns could not be located.')
def _write(cell,value):
    if isinstance(value,Decimal):
        # Preserve paise beyond Excel's numeric precision as decimal text.
        cell.value=float(value)if abs(value)<Decimal('1000000000000')else _money(value)
    else:cell.value=value
    if isinstance(cell.value,str):cell.data_type='s'
def _changed(changes,file,sheet,row,field,before,after,derived=False):
    if isinstance(after,Decimal):
        try:
            if _amount(before)==after:return
        except ValueError:pass
    if _json(before)!=_json(after):changes.append({'file':file,'sheet':sheet,'row':row,'field':field,'before':_json(before),'after':_json(after),'derived':derived})


def _correction_sources(reports,period,identities):
    _period_check(period)
    verify_report_files(reports)
    for ref,day in identities:
        _safe_text(ref,'Full bill number',True)
        Date.fromisoformat(day)
        if not period['from']<=day<=period['to']:
            raise ValueError('The bill date is outside the selected month / last day.')
    if 'sales' not in reports:
        raise ValueError('Attach the GSTR Output Tax Excel first.')
    form,records,sheets=_load(reports['sales']['path'])
    if form!='gstr':
        raise ValueError('Bill corrections need the original GSTR detailed report and Tax Summary.')
    selected={identity:[] for identity in identities}
    refs={ref for ref,day in identities}
    for record in records:
        ref=_string(record.get('invoicenumber'))
        if ref in refs:
            identity=(ref,_date(record.get('invoicedate')))
            if identity in selected:
                selected[identity].append(record)
    summaries=_summary_index(sheets)
    sources={}
    for (ref,day),rows in selected.items():
        if not rows:
            raise ValueError('No GSTR bill matches that full invoice number and date.')
        keys={(_string(r.get('modulecode')),_string(r.get('submodule')),ref,day) for r in rows}
        if len(keys)!=1:
            raise ValueError('This bill is repeated in different GSTR sections. Correct its source identity first.')
        key=next(iter(keys))
        matches=summaries.get(key,[])
        if len(matches)!=1:
            raise ValueError('A unique Tax Summary row for this bill is required before editing.')
        if any(r.get('_errors') for r in rows+matches):
            raise ValueError('Recalculate and save the source Excel before correcting formula cells.')
        sources[(ref,day)]=(rows,matches[0],key)
    return sources


def _source_rows(reports,period,reference,day):
    identity=(reference,day)
    return _correction_sources(reports,period,[identity])[identity]


def _xml(reports,reference,day):
    if 'native_xml'not in reports:return None,None,[],[]
    with _sanitized_xml(reports['native_xml']['path'])as(stream,repairs):
        if any(repairs.values()):raise ValueError('The XML needs repair in its original export before editing a working copy.')
        tree=ET.parse(stream)
    matches=[v for v in tree.getroot().iter()if _tag(v)=='VOUCHER'and reference in{_text(v,'VOUCHERNUMBER'),_text(v,'REFERENCE')}and _text(v,'DATE')==day.replace('-','')]
    if len(matches)!=1:raise ValueError('No unique XML voucher matches this full bill number and date.')
    v=matches[0]
    primary=_children(v,'ALLLEDGERENTRIES.LIST')or _children(v,'LEDGERENTRIES.LIST')
    aliases=_children(v,'LEDGERENTRIES.LIST')if _children(v,'ALLLEDGERENTRIES.LIST')else[]
    if aliases:
        a=[(_text(e,'LEDGERNAME'),_decimal(_text(e,'AMOUNT')))for e in primary]
        b=[(_text(e,'LEDGERNAME'),_decimal(_text(e,'AMOUNT')))for e in aliases]
        if a!=b:raise ValueError('The XML contains conflicting accounting aliases; export a clean file again.')
        # Mirrored entries must also agree about linked bills/transactions.
        # Rebuilding aliases must never discard an allocation from one copy.
        for left,right in zip(primary,aliases):
            allocations=lambda row:[ET.tostring(n,encoding='unicode')for n in row.iter()if _tag(n).endswith('ALLOCATIONS.LIST')]
            if allocations(left)!=allocations(right):raise ValueError('The XML contains conflicting bill or bank allocations; leave its payments pending for review.')
    if not primary:raise ValueError('The XML bill has no accounting lines.')
    if sum((_decimal(_text(e,'AMOUNT'))for e in primary),ZERO)!=0:raise ValueError('The XML bill is unbalanced. Correct that export before reallocating payments.')
    return tree,v,primary,aliases


def _settlement_eligible(ledger,profile=None):
    # Source round-off, discounts and revenue/tax rows are never payment inputs.
    if re.search(r'round[ ._-]*off|discount|\b(?:c|s|i|ut)[ ._-]*gst\b|cess|sales|revenue|contribution',ledger,re.I):return False
    if profile is not None:
        known=profile.get('ledgers',[])
        if ledger not in known:
            matches=[name for name in known if ' '.join(name.split()).casefold()==' '.join(ledger.split()).casefold()]
            if len(matches)!=1:return False
            ledger=matches[0]
        parties=profile.get('parties')
        if parties is not None and ledger not in parties:return False
    return True


def _has_allocations(row):
    """An allocated payment cannot be safely retargeted by this small editor."""
    return any(_tag(node).endswith('ALLOCATIONS.LIST') and
               any((child.text or '').strip() for child in node.iter())
               for node in row.iter())


def _tips_suspense_pair(rows):
    """Recognize two explicit offsetting POS lines with no linked allocations."""
    tips = [i for i,row in enumerate(rows) if _text(row,'LEDGERNAME').strip().casefold()=='tips']
    suspense = [i for i,row in enumerate(rows) if _text(row,'LEDGERNAME').strip().casefold()=='suspense entry']
    if len(tips)!=1 or len(suspense)!=1:
        return ()
    pair = (tips[0],suspense[0])
    tip, offset = (rows[i] for i in pair)
    amount = _decimal(_text(tip,'AMOUNT'))
    if (amount<=0 or _decimal(_text(offset,'AMOUNT'))!=-amount
            or _text(tip,'ISDEEMEDPOSITIVE').casefold()!='no'
            or _text(offset,'ISDEEMEDPOSITIVE').casefold()!='yes'
            or any(_has_allocations(rows[i]) for i in pair)):
        return ()
    return pair


def inspect_bill(reports,period,reference,date,profile=None):
    """Return editable rows for one exact bill, with original row identities."""
    rows,summary,key=_source_rows(reports,period,reference,date)
    xml_error=''
    try:tree,v,xml_rows,_=_xml(reports,reference,date)
    except (ValueError,ET.ParseError)as error:
        # A missing or damaged payment control does not prevent correcting the
        # GSTR working copy. The source XML remains untouched and unavailable
        # for payment edits until a unique, balanced voucher can be established.
        tree,v,xml_rows=None,None,[];xml_error=str(error)
    if v is None and not xml_error:xml_error='Attach the matching IDS XML to edit payments and narration.'
    buyers={k:{_string(r.get(column))for r in rows}for k,column in BUYER_FIELDS.items()}
    buyer={k:next(iter(values))if len(values)==1 else''for k,values in buyers.items()}
    values=[]
    for r in rows:
        item={k:(_money(_amount(r.get(k)))if k!='gstrate'else _string(r.get(k)))for k in NUMERIC_FIELDS}
        item['itemdescription']=_string(r.get('itemdescription'))
        values.append({'row':r['_row'],'sheet':r['_sheet'],'values':item})
    settlements=[]
    pair = _tips_suspense_pair(xml_rows) if key[0].upper()=='POS' else ()
    for index,e in enumerate(xml_rows):
        amount=_decimal(_text(e,'AMOUNT'));ledger=_text(e,'LEDGERNAME')
        if amount<0 and _settlement_eligible(ledger,profile):settlements.append({'index':index,'ledger':ledger,'amount':_money(-amount)})
    verify_report_files(reports)
    return {'reference':reference,'date':date,'module':key[0],'outlet':key[1],'gstr_rows':values,'buyer':buyer,
            'buyer_conflicts':[k for k,values in buyers.items() if len(values)>1],
            'summary':{k:_json(v)for k,v in summary.items()if not k.startswith('_')},
            'xml':{'narration':v.findtext('NARRATION')or''if v is not None else'', 'settlements':settlements,
                   'ledger_entries':[{'ledger':_text(entry,'LEDGERNAME'),'signed_amount':_money(_decimal(_text(entry,'AMOUNT')))} for entry in xml_rows],
                   'tips_suspense':_money(_decimal(_text(xml_rows[pair[0]],'AMOUNT'))) if pair else ''},
            'can_edit_xml':v is not None,'xml_error':xml_error,'original_reports':{k:{'path':r['path'],'sha256':r['sha256']}for k,r in reports.items()}}


def _update_summary_footer(book,sheet_name,columns,audit_changes):
    sheet=book[sheet_name];header,_=_header(sheet,{'modulecode','submodule','billdate','invoice','invoicevalue','taxableamount'})
    data_rows=[];total_rows=[]
    for index in range(header+1,sheet.max_row+1):
        if _string(sheet.cell(index,columns['invoice']).value):data_rows.append(index)
        elif any(_key(cell.value)in('total','grandtotal')for cell in sheet[index]):total_rows.append(index)
    for index in total_rows:
        for key in('invoicevalue','taxableamount','integratedtax','centraltax','stateuttax','cess','taxamount','othertaxes'):
            if key not in columns:continue
            cell=sheet.cell(index,columns[key])
            if cell.data_type=='f':continue
            total=sum((_amount(sheet.cell(r,columns[key]).value)for r in data_rows),ZERO)
            _changed(audit_changes,'GSTR',sheet_name,index,key,cell.value,total,True)
            _write(cell,total)


_AMOUNT_NAMES={'invoicevalue':'Bill total','taxablevalueofinvoice':'Taxable amount','cgst':'CGST',
               'sgstutgst':'SGST','gstrate':'GST %','igst':'IGST','cessamount':'Cess','othertaxes':'Other tax'}

def edit_number(row,field,raw):
    return _number(raw,f"Row {row} • {_AMOUNT_NAMES[field]}")

def validate_pos_edit(module,reference,original,revised):
    """Check changed POS totals before queuing and before writing any files."""
    if str(module).strip().upper()!='POS' or not revised:return
    fields=('taxablevalueofinvoice',)+TAX_FIELDS
    if not any(_amount(a.get(k))!=_amount(b.get(k)) for a,b in zip(original,revised)
               for k in fields+('invoicevalue',)):return
    totals={_amount(r.get('invoicevalue'),True) for r in revised}
    if len(totals)!=1:raise ValueError('Enter one bill total for every line of '+reference+'.')
    total=totals.pop()
    actual=sum((_amount(r.get(k),k=='taxablevalueofinvoice') for r in revised for k in fields),ZERO)
    if actual!=total:
        side='short' if actual<total else 'over'
        raise ValueError(f'{reference} • Taxable amount plus taxes is ₹{actual:.2f}. '
                         f'Bill total is ₹{total:.2f}. The lines are ₹{abs(actual-total):.2f} {side}. '
                         'Check the printed invoice. Keep payment RoundOff separate.')

def _apply_gstr_changes(book,rows,summary,changes,headers,summary_headers):
    audit_changes=[]
    for sheet in {r['_sheet'] for r in rows}:
        if sheet not in headers:
            headers[sheet]=_header(book[sheet],{'modulecode','submodule','invoicenumber','invoicedate','itemdescription','taxablevalueofinvoice','invoicevalue'})[1]
    original_rows={(r['_sheet'],r['_row']):r for r in rows}
    by_number={r['_row']:r for r in rows}
    if len(by_number)!=len(rows):raise ValueError('Repeated row numbers across worksheets need a sheet-qualified correction.')
    revised=deepcopy(rows);index={(r['_sheet'],r['_row']):r for r in revised};gross=set();seen=set()
    for update in changes.get('gstr_rows',[]):
        if not isinstance(update,dict)or not isinstance(update.get('row'),int)or not isinstance(update.get('values'),dict):raise ValueError('Choose the original GSTR detail row before editing.')
        r=by_number.get(update['row']);sheet=update.get('sheet',r['_sheet']if r else'')
        identity=(sheet,update['row'])
        if identity not in index or identity in seen:raise ValueError('A changed row is outside this bill or repeated.')
        seen.add(identity)
        for field,raw in update['values'].items():
            if field=='itemdescription'and _string(raw)==_string(r.get(field)):continue
            if field not in NUMERIC_FIELDS:raise ValueError('This editor cannot change '+field+'. Keep the original invoice identity and room references.')
            if field not in headers[sheet]:raise ValueError('The source report has no '+field+' column.')
            value=edit_number(update['row'],field,raw)
            if field=='gstrate'and value>100:raise ValueError('GST rate must be between 0 and 100.')
            if field=='invoicevalue':gross.add(value)
            index[identity][field]=value
    if len(gross)>1:raise ValueError('Every detailed line must use the same complete bill total.')
    if gross:
        for r in revised:r['invoicevalue']=next(iter(gross))
    buyer=changes.get('buyer',{})
    if not isinstance(buyer,dict)or set(buyer)-set(BUYER_FIELDS):raise ValueError('Use the supported buyer fields.')
    for name,value in buyer.items():
        value=_safe_text(value,'Buyer '+name)
        if name=='gstin':
            value=value.upper()
            if value and not re.fullmatch(r'[0-9]{2}[A-Z0-9]{13}',value):raise ValueError('Buyer GSTIN must contain 15 letters/digits, starting with two digits.')
        column=BUYER_FIELDS[name]
        if any(column not in headers[r['_sheet']]for r in rows):raise ValueError('The GSTR file has no '+name.replace('_',' ')+' column.')
        for r in revised:r[column]=value
    gstins={_string(r.get('gstinuinofrecipient'))for r in revised}-{''}
    kinds={_key(r.get('counterpartytype'))for r in revised}-{''}
    if gstins and kinds&{'unregistered','unregisteredperson','consumer','b2c'}:raise ValueError('A buyer with GSTIN must use a registered buyer type.')
    for r in revised:
        for field in NUMERIC_FIELDS:
            if field not in headers[r['_sheet']]:continue
            # Existing IDS reversal lines retain their signed amounts. New
            # numeric values have already passed _number above.
            value=_decimal(r.get(field)or'0')
            if field=='gstrate' and value<0:raise ValueError('GST rate must be between 0 and 100.')
            if field=='gstrate'and value>100:raise ValueError('GST rate must be between 0 and 100.')
    if len({_amount(x.get('invoicevalue'),True)for x in revised})!=1:raise ValueError('The original bill totals disagree across its detail rows. Enter one complete bill total.')
    if changes.get('gstr_rows'):
        validate_pos_edit(rows[0].get('modulecode'),_string(rows[0].get('invoicenumber')),rows,revised)
    for r in revised:
        cols=headers[r['_sheet']];old=original_rows[(r['_sheet'],r['_row'])]
        for field in set(NUMERIC_FIELDS)|set(BUYER_FIELDS.values()):
            if field not in cols or r.get(field)==old.get(field):continue
            value=r.get(field)
            cell=book[r['_sheet']].cell(r['_row'],cols[field])
            if cell.data_type=='f':raise ValueError('Correct the formula in Excel before editing this source cell.')
            _changed(audit_changes,'GSTR',r['_sheet'],r['_row'],field,cell.value,value)
            _write(cell,value)
    name=summary['_sheet']
    summ_sheet=book[name]
    if name not in summary_headers:
        summary_headers[name]=_header(summ_sheet,{'modulecode','submodule','billdate','invoice','invoicevalue','taxableamount'})[1]
    summ_cols=summary_headers[name]
    totals={}
    if changes.get('gstr_rows'):
        totals={control:sum((_amount(r.get(source))for r in revised),ZERO)for source,control in SUMMARY_FIELDS.items()}
        totals['invoicevalue']=_amount(revised[0].get('invoicevalue'),True)
        totals['taxamount']=sum((totals.get(head,ZERO)for head in('centraltax','stateuttax','integratedtax','cess')),ZERO)
    if 'gstn'in summ_cols:totals['gstn']=_string(revised[0].get('gstinuinofrecipient'))
    for field,value in totals.items():
        if field not in summ_cols:continue
        cell=summ_sheet.cell(summary['_row'],summ_cols[field])
        if cell.data_type=='f':raise ValueError('Correct the Tax Summary formula in Excel before editing this source.')
        _changed(audit_changes,'GSTR',summary['_sheet'],summary['_row'],field,cell.value,value,True);_write(cell,value)
    if changes.get('gstr_rows'):_update_summary_footer(book,summary['_sheet'],summ_cols,audit_changes)
    return audit_changes


def save_bill_correction(reports,period,company,base_dir,reference,date,changes,reason,profile=None):
    """Save one audited correction without posting to Tally."""
    saved=_save_corrections(reports,period,company,base_dir,[(reference,date,changes)],reason,profile)
    return {'reports':saved['reports'],'audit':saved['corrections'][0]}


def save_correction_batch(reports,period,company,base_dir,updates,profile=None):
    """Keep per-bill evidence, activate one final copy, and recheck only once.

    Each revision retains its own numeric/XML controls and audit chain. A
    failure never returns a partially revised active report to the caller.
    Intermediate evidence is retained for diagnosis, not attached or posted.
    """
    updates=deepcopy(updates)
    identities=[(u['reference'],u['date']) for u in updates]
    if not identities or len(identities)!=len(set(identities)):
        raise ValueError('Queue each bill once before saving corrections.')
    for update in updates:_safe_text(update.get('reason'),'Correction reason',True)
    _correction_sources(reports,period,identities)
    current=deepcopy(reports);audits=[]
    for update in updates:
        saved=save_bill_correction(current,period,company,base_dir,update['reference'],update['date'],
                                   update['changes'],update['reason'],profile)
        current=saved['reports'];audits.append(saved['audit'])
    verify_report_files(reports)
    return {'reports':current,'corrections':audits}


def _save_corrections(reports,period,company,base_dir,updates,reason,profile=None):
    """Buyer-only carry-forwards share a workbook. Financial edits retain their own revision."""
    company=_safe_text(company,'Company',True)
    reason=_safe_text(reason,'Correction reason',True)
    identities=[(ref,day) for ref,day,changes in updates]
    if not identities or len(set(identities))!=len(identities):
        raise ValueError('Select each corrected bill once.')
    for ref,day,changes in updates:
        if not isinstance(changes,dict) or set(changes)-{'gstr_rows','buyer','xml'}:
            raise ValueError('Use the supported bill correction fields.')
        if len(updates)>1 and (not changes.get('buyer') or changes.get('gstr_rows') or changes.get('xml')):
            raise ValueError('Only buyer corrections can share a workbook revision.')
    sources=_correction_sources(reports,period,identities)
    if profile is not None and profile.get('company')!=company:
        raise ValueError('The correction profile belongs to another company.')
    from openpyxl import load_workbook
    book=load_workbook(reports['sales']['path'],data_only=False,keep_links=False)
    per_bill={}
    detail_headers={}
    summary_headers={}
    try:
        for reference,date,changes in updates:
            rows,summary,key=sources[(reference,date)]
            audit_changes=_apply_gstr_changes(book,rows,summary,changes,detail_headers,summary_headers)
            per_bill[(reference,date)]=audit_changes
        xml_change=changes.get('xml',{})
        if not isinstance(xml_change,dict)or set(xml_change)-{'narration','settlements','exclude_tips_suspense'}:raise ValueError('XML corrections are limited to narration, settlement accounts and reviewed POS tips/suspense.')
        tree,v,xml_rows,aliases=None,None,[],[]
        if xml_change:
            # Do not parse, serialize or replace the XML for a GSTR-only edit.
            # This also permits GSTR fixes when an unrelated XML control fails.
            try:tree,v,xml_rows,aliases=_xml(reports,reference,date)
            except ET.ParseError as error:raise ValueError('The XML cannot be read. Payments and narration remain pending for review.')from error
        if xml_change and v is None:raise ValueError('Attach the matching IDS XML before editing payment or narration details.')
        if 'exclude_tips_suspense' in xml_change:
            pair = _tips_suspense_pair(xml_rows) if key[0].upper()=='POS' else ()
            if xml_change['exclude_tips_suspense'] is not True or not pair or 'settlements' in xml_change:
                raise ValueError('Review one offsetting TIPS credit and SUSPENSE ENTRY debit on this POS bill separately from payment edits.')
            for position in pair:
                row=xml_rows[position]
                _changed(audit_changes,'XML','Voucher',position,'excluded_tips_suspense',
                         {'ledger':_text(row,'LEDGERNAME'),'amount':_text(row,'AMOUNT')},None)
                v.remove(row)
                if aliases:
                    v.remove(aliases[position])
            xml_rows=[row for position,row in enumerate(xml_rows) if position not in pair]
        if 'narration'in xml_change:
            narration=xml_change['narration']
            if not isinstance(narration,str)or _BAD_CHAR.search(narration):raise ValueError('Narration must be valid text.')
            node=next(iter(_children(v,'NARRATION')),None)
            if node is None:node=ET.SubElement(v,'NARRATION')
            _changed(audit_changes,'XML','Voucher',reference,'narration',node.text or'',narration);node.text=narration
        if 'settlements'in xml_change:
            if not isinstance(xml_change['settlements'],list):raise ValueError('Use the full corrected payment list.')
            eligible={index for index,row in enumerate(xml_rows)if _decimal(_text(row,'AMOUNT'))<0 and _settlement_eligible(_text(row,'LEDGERNAME'),profile)}
            seen=set();replacement={};added=[]
            for update in xml_change['settlements']:
                if not isinstance(update,dict)or update.get('index')is not None and not isinstance(update.get('index'),int):raise ValueError('Choose an existing XML payment row, or add a new payment split.')
                position=update.get('index')
                if position is not None and(position not in eligible or position in seen):raise ValueError('An XML payment row is outside this voucher, cannot be edited, or is repeated.')
                if position is not None:seen.add(position)
                oldrow=xml_rows[position]if position is not None else None
                oldledger=_text(oldrow,'LEDGERNAME')if oldrow is not None else''
                oldamount=-_decimal(_text(oldrow,'AMOUNT'))if oldrow is not None else ZERO
                ledger=_safe_text(update.get('ledger'),'Payment account',True);amount=_number(update.get('amount'),'Payment amount')
                if amount<=0:raise ValueError('Payment / applied advance amount must be positive.')
                if not _settlement_eligible(ledger,profile):raise ValueError('Choose an existing customer, cash, bank or room-advance account. Sales, tax and RoundOff cannot be payment accounts.')
                if profile is None and ledger!=oldledger:raise ValueError('Load the Tally company profile before changing payment account names.')
                if oldrow is not None and (ledger!=oldledger or amount!=oldamount) and _has_allocations(oldrow):
                    raise ValueError('This payment has linked bill or bank allocations. Keep its account and amount unchanged; leave the payment correction for review.')
                _changed(audit_changes,'XML','Voucher',position if position is not None else'new','ledger',oldledger,ledger)
                _changed(audit_changes,'XML','Voucher',position if position is not None else'new','debit',oldamount,amount)
                if oldrow is not None:
                    node=deepcopy(oldrow);node.find('LEDGERNAME').text=ledger;node.find('AMOUNT').text=_money(-amount)
                    replacement[position]=node
                else:
                    node=ET.Element(_tag(xml_rows[0]))
                    for tag,value in(('LEDGERNAME',ledger),('AMOUNT',_money(-amount)),('ISDEEMEDPOSITIVE','Yes'),('ISPARTYLEDGER','Yes'),('LEDGERFROMITEM','No')):ET.SubElement(node,tag).text=value
                    added.append(node)
            for position in eligible-seen:
                if _has_allocations(xml_rows[position]):
                    raise ValueError('This payment has linked bill or bank allocations. Keep that payment row; leave the payment correction for review.')
                _changed(audit_changes,'XML','Voucher',position,'debit',-_decimal(_text(xml_rows[position],'AMOUNT')),ZERO)
            primary_tag=_tag(xml_rows[0]);alias_tag='LEDGERENTRIES.LIST'if aliases else None
            new_rows=[replacement[position]if position in replacement else deepcopy(row)for position,row in enumerate(xml_rows)if position not in eligible or position in replacement]+added
            for row in xml_rows+aliases:v.remove(row)
            for row in new_rows:
                row.tag=primary_tag;v.append(row)
                if alias_tag:
                    alias=deepcopy(row);alias.tag=alias_tag;v.append(alias)
            xml_rows=new_rows
        if xml_rows and sum((_decimal(_text(e,'AMOUNT'))for e in xml_rows),ZERO)!=0:
            raise ValueError('Payment corrections must reallocate the same existing total. Do not add collections that have not been received.')
        if not all(any(not change['derived'] for change in entries) for entries in per_bill.values()):raise ValueError('No bill values changed. Enter a correction before saving.')
        verify_report_files(reports)
        month=period['from'][:7];company_key=hashlib.sha256(company.encode('utf-8')).hexdigest()[:24]
        revision=datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S')+'-'+uuid.uuid4().hex[:8]
        folder=Path(base_dir)/'corrections'/company_key/month/revision;folder.mkdir(parents=True,exist_ok=False)
        gstr_path=folder/'GSTR-corrected.xlsx';xml_path=folder/'IDS-corrected.xml'
        book.save(gstr_path)
        if tree is not None:tree.write(xml_path,encoding='utf-8',xml_declaration=True)
        new=inspect_month_files([gstr_path]+([xml_path]if tree is not None else[]),period)['reports']
        # Validate this bill's edited Tax Summary against its detailed amounts.
        form,newrows,sheets=_load(gstr_path)
        revised_rows={identity:[] for identity in identities}
        selected_refs={ref for ref,day in identities}
        for row in newrows:
            ref=_string(row.get('invoicenumber'))
            if ref in selected_refs:
                identity=(ref,_date(row.get('invoicedate')))
                if identity in revised_rows:
                    revised_rows[identity].append(row)
        controls=_summary_index(sheets)
        for identity,billrows in revised_rows.items():
            errors=_reconcile_summary(sources[identity][2],billrows,controls)
            if errors:raise ValueError('The corrected GSTR controls do not agree: '+'; '.join(errors))
        verify_report_files(reports)
        after={**reports,**new}
        audit={'revision':revision,'revision_dir':str(folder.resolve()),'created_at':datetime.now(timezone.utc).isoformat(),'company':company,'period':deepcopy(period),'reason':reason,
               'sources_before':{k:{'path':r['path'],'sha256':r['sha256']}for k,r in reports.items()},'sources_after':{k:{'path':r['path'],'sha256':r['sha256']}for k,r in after.items()},'original_IDS_files_changed':False,'Tally_updated':False,'status':'Correction saved; check with Tally again.'}
        audits=[dict(audit,reference=ref,date=day,changes=entries) for (ref,day),entries in per_bill.items()]
        if len(audits)==1:
            audit=audits[0]
        else:
            audit.update(numeric_values_unchanged=True,
                         selected_invoices=[{'reference':ref,'date':day} for ref,day in identities],
                         changes=[dict(change,reference=ref,date=day) for (ref,day),entries in per_bill.items() for change in entries])
        audit_path=folder/'correction-audit.json';audit_path.write_text(json.dumps(_json(audit),indent=2,ensure_ascii=False),encoding='utf-8')
        final=deepcopy(reports)
        for role,report in new.items():
            previous=reports[role]
            report.update(corrected_copy=True,original_path=previous.get('original_path',previous['path']),original_sha256=previous.get('original_sha256',previous['sha256']),correction_audit_path=str(audit_path.resolve()),correction_revision=revision)
            final[role]=report
        return {'reports':final,'corrections':_json(audits)}
    finally:book.close()
