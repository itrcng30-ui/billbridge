"""Readable, source-based stock narrations; no posting identities are changed."""
from datetime import date
from decimal import Decimal
from xml.etree import ElementTree as E

def clean(value):return' '.join(str(value or'').split())
def day(value):return date.fromisoformat(value).strftime('%d-%b-%Y')
def amount(value):return'Rs. '+format(Decimal(value),',.2f')
def items(rows):
    names=[clean(x.get('description')or x.get('item')or x.get('code'))+' '+format(Decimal(x['quantity']).normalize(),'f')+' '+clean(x['unit'])for x in rows]
    return'Items: '+'; '.join(names[:5])+('; plus '+str(len(names)-5)+' more items ('+str(len(names))+' items in total)'if len(names)>5 else'')+'.'
def accounts(entries,debit=True):return'; '.join(x['ledger']+' '+amount(abs(Decimal(x['amount'])))for x in entries if(Decimal(x['amount'])<0)==debit)

def item_expenses(rows,choices):
    """Keep every source item's approved account visible in the Tally voucher."""
    details=[]
    for row in rows:
        choice=choices['lines'].get(row['id'],{})
        name=clean(row.get('code','')+' '+row.get('description',''))
        stock_name=clean(choice.get('item',''))
        if stock_name and stock_name!=name:name+=' (Tally item: '+stock_name+')'
        direction='Expense credit'if row.get('issue_return')else'Expense debit'
        details.append(name+'; '+format(Decimal(row['quantity']).normalize(),'f')+' '+clean(row['unit'])+
                       '; source value '+amount(row.get('register_value',row['value']))+
                       ('; reviewed stock cost '+amount(row['value']) if 'register_value' in row else '')+
                       '; '+direction+': '+clean(choice.get('expense')or'not matched')+
                       '; inventory account: '+clean(choice.get('inventory')or'not matched'))
    return 'Item expense allocation ('+str(len(rows))+' items): '+' | '.join(details)+'.'

def purchase(bill,choices,steps,freight=None):
    ordinary=[x for x in bill['items']if choices['lines'].get(x['id'],{}).get('treatment')!='CAPEX']
    capital=[x for x in bill['items']if x not in ordinary]
    stores=sorted({choices['lines'].get(x['id'],{}).get('store','')for x in ordinary}-{''})
    party=steps[0]['party'];reference='bill '+bill['invoice']+' dated '+day(bill['invoice_date'])
    receipt='GRR '+bill['grr']+' dated '+day(bill['date'])
    purpose='capital purchase'if capital and not ordinary else'purchase'
    lines=['Being '+purpose+' from '+party+' against '+reference+'; received vide '+receipt+'.']
    if stores:lines.append('Received in '+', '.join(stores)+'.')
    lines.append(items(bill['items']))
    if capital:
        assets={choices['lines'][x['id']].get('asset','')for x in capital}
        capital_value=sum((Decimal(x['value'])for x in capital),Decimal(0))
        if freight and freight.get('included') is True:
            shares=freight.get('item_freight')
            capital_value-=sum(Decimal(shares[x['id']]) for x in capital) if shares else Decimal(freight['amount'])
        lines.append('CAPEX '+amount(capital_value)+' to '+', '.join(sorted(assets))+'.')
    if freight:
        centre=' for '+freight['cost_centre'] if freight['cost_centre'] else ''
        lines.append('Freight '+amount(freight['amount'])+' to '+freight['ledger']+centre+'.')
        if freight.get('item_freight'):
            lines.extend(clean(x['description'])+' included freight '+amount(freight['item_freight'][x['id']])+'.' for x in bill['items'])
    lines.append('Bill value '+amount(bill['total'])+'; full cost including taxes, with no separate input GST.')
    result=['\n'.join(lines)]
    if len(steps)>1:
        total=sum((Decimal(x['value'])for x in steps[1].get('stock',ordinary)),Decimal(0))
        result.append('\n'.join(['Being goods received in '+', '.join(stores)+' from '+party+' against '+reference+'; '+receipt+'.',items(ordinary),'Stock inward value '+amount(total)+'.']))
    return result

def consumption(key,rows,choices,steps):
    dated,store,department,reference=key
    ref='Issue reference '+reference+'.'if reference else'Source issue register has no reference number.'
    total=sum((Decimal(x['value'])for x in rows),Decimal(0))
    centres=sorted({choices['lines'].get(x['id'],{}).get('cost_centre','')for x in rows}-{''})
    context=department+' on '+day(dated)+' from '+store
    detail=item_expenses(rows,choices)
    outward=['Being store items issued for actual consumption by '+context+'.',ref,detail,'Issue value '+amount(total)+'.']
    journal=['Being actual consumption of store items by '+context+'.',ref,detail,'Expense: '+accounts(steps[1]['entries'])+'.','Inventory reduced: '+accounts(steps[1]['entries'],False)+'.']
    if centres:journal.append('Cost centre: '+', '.join(centres)+'.')
    return['\n'.join(outward),'\n'.join(journal)]

def issue_return(key,rows,choices,steps):
    dated,store,department,reference=key
    context=department+' on '+day(dated)+' to '+store
    ref='Issue return reference '+reference+'.' if reference else 'Source issue return has no reference number.'
    common=[ref,item_expenses(rows,choices),'Returned value '+amount(-sum((Decimal(x['value'])for x in rows),Decimal(0)))+'.']
    return ['\n'.join(['Being unused items returned by '+context+'.']+common),
            '\n'.join(['Being reversal of consumption for unused items returned by '+context+'.']+common+['Inventory restored: '+accounts(steps[1]['entries'])+'.','Expense reversed: '+accounts(steps[1]['entries'],False)+'.'])]

def text(doc,index,marker):
    values=doc.get('narrations',[])
    body=values[index]if index<len(values)else doc['steps'][index]['kind']+': '+doc['label']
    # Read the final references here: additive backdated plans replace their
    # references after narration construction, before payload generation.
    journals=[x['reference']for x in doc['steps']if x.get('kind')=='Journal'and x.get('reference')]
    stock=[x['reference']for x in doc['steps']if x.get('kind','').startswith('Stock ')and x.get('reference')]if journals else[]
    if journals and stock:
        body+=' | Related Journal reference: '+', '.join(journals)+' | Related Stock Journal reference: '+', '.join(stock)
    # Tally folds literal XML newlines. Use explicit spaces and a separator so
    # the saved narration stays readable and the audit reference remains last.
    return clean(body)+' | '+marker

def owns(value,marker):
    value=(value or'').replace('\r\n','\n').strip()
    return value.count(marker)==1 and(value==marker or value.startswith(marker+' | ')or value.endswith('\n'+marker)or value.endswith(' '+marker))

def alter_payload(company,native,narration):
    """Tally's documented narration-only alteration, addressed by Master ID."""
    master=(native.findtext('MASTERID')or'').strip();dated=native.findtext('DATE')or'';kind=native.findtext('VOUCHERTYPENAME')or''
    if not master.isdigit()or int(master)<=0 or not kind:raise ValueError('Exact saved voucher identity is required.')
    dated=date(int(dated[:4]),int(dated[4:6]),int(dated[6:8]))
    root=E.Element('ENVELOPE');header=E.SubElement(root,'HEADER');E.SubElement(header,'TALLYREQUEST').text='Import Data'
    imp=E.SubElement(E.SubElement(root,'BODY'),'IMPORTDATA');desc=E.SubElement(imp,'REQUESTDESC');E.SubElement(desc,'REPORTNAME').text='Vouchers';E.SubElement(E.SubElement(desc,'STATICVARIABLES'),'SVCURRENTCOMPANY').text=company
    voucher=E.SubElement(E.SubElement(E.SubElement(imp,'REQUESTDATA'),'TALLYMESSAGE'),'VOUCHER',ACTION='Alter',TAGNAME='MASTER ID',TAGVALUE=master,DATE=dated.strftime('%d-%b-%Y'),VCHTYPE=kind)
    E.SubElement(voucher,'NARRATION').text=narration
    return E.tostring(root,encoding='utf-8')

def financial_snapshot(native):
    """All exported voucher data except common narration and edit metadata."""
    audit={'NARRATION','ALTERID','ALTEREDBY','UPDATEDDATETIME','LASTUPDATEDATE','LASTUPDATEDTIME'}
    def canonical(n,root=False):
        attrs=tuple(sorted((k,v)for k,v in n.attrib.items()if k!='TYPE'and not(root and k=='VCHKEY')))
        return(n.tag,attrs,(n.text or'').strip(),tuple(canonical(x)for x in n if not(root and x.tag in audit)))
    return canonical(native,True)
