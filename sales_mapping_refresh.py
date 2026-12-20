"""Conservative reuse of exact saved mappings against freshly read masters."""
from collections import defaultdict
from copy import deepcopy
from decimal import Decimal,InvalidOperation
import re


def normalized(value):return' '.join(str(value or'').casefold().split())


def _rate(value):
    try:
        number=Decimal(str(value))
        return format(number.normalize(),'f')if number.is_finite()else''
    except InvalidOperation:return''


def refreshed_mappings(gstr,xml,profile,mappings):
    """Never create an account or replace an explicit source mapping.

    Revenue siblings require the same learned income head and an exact new
    rate-named ledger. Customer aliases require the same explicit source name
    and one unique, compatible debtor GSTIN. Ambiguity remains unassigned.
    """
    from excel_import import _load,_string,_date,_revenue_keys
    from ids_native_xml import read_ids_xml
    from customer_ledgers import effective_party_gst
    result=deepcopy(mappings);notes=[];form,records,_=_load(gstr)
    if form!='gstr':return result,notes
    known=set(profile.get('ledgers',[]));parents=profile.get('ledger_parents',{})
    income={name for name in known if parents.get(name)in('Sales Accounts','Direct Incomes','Indirect Incomes')}
    for row in records:
        detail,group=_revenue_keys(row)
        if result.get('revenue',{}).get(detail)or result.get('revenue_defaults',{}).get(group):continue
        for section,key in(('revenue',detail),('revenue_defaults',group)):
            existing=result.get(section,{})
            exact={ledger for saved,ledger in existing.items()if normalized(saved)==normalized(key)and ledger in known}
            if len(exact)==1:
                result.setdefault(section,{})[key]=next(iter(exact));notes.append('Reused the saved account for '+key+'.');break
            parts=key.split(' / ')
            if len(parts)!=4 or not _rate(parts[-1]):continue
            targets=set()
            for saved,ledger in existing.items():
                previous=saved.split(' / ')
                if len(previous)!=4 or tuple(map(normalized,previous[:3]))!=tuple(map(normalized,parts[:3])):continue
                match=re.fullmatch(r'(.+?)\s*@\s*([0-9.]+)\s*%',ledger)
                if not match or _rate(match[2])!=_rate(previous[-1]):continue
                for name in income:
                    candidate=re.fullmatch(r'(.+?)\s*@\s*([0-9.]+)\s*%',name)
                    if candidate and normalized(candidate[1])==normalized(match[1])and _rate(candidate[2])==_rate(parts[-1]):targets.add(name)
            if len(targets)==1:
                ledger=next(iter(targets));result.setdefault(section,{})[key]=ledger
                notes.append('Matched '+key+' to existing '+ledger+' using the saved income head and exact source rate.');break
    if not xml:return result,notes
    source=defaultdict(list)
    for row in records:source[(_string(row.get('invoicenumber')),_date(row.get('invoicedate')))].append(row)
    candidates=defaultdict(set);unsafe=set()
    ledger_names=defaultdict(list)
    for ledger in known:
        ledger_names[ledger.casefold()].append(ledger)
    for voucher in read_ids_xml(xml)['vouchers']:
        rr=source.get((voucher['reference'],voucher['date']),[])
        if not rr:continue
        names={normalized(_string(row.get('nameofrecipient')))for row in rr}
        gstins={_string(row.get('gstinuinofrecipient')).upper()for row in rr}-{''}
        for raw,value in voucher['ledger_amounts'].items():
            aliases=result.get('native_ledger_aliases',{})
            if Decimal(value)>=0 or aliases.get(raw):continue
            if raw in known:
                if raw not in aliases:continue
                # A blank row can be saved when the lookup screen opens before
                # the debtor exists. Restore only a corroborated exact buyer.
                if (names!={normalized(raw)} or len(gstins)!=1 or parents.get(raw)!='Sundry Debtors'
                        or result.get('parties',{}).get(raw) not in (None,'',raw)):
                    unsafe.add(raw);continue
                try:dated=effective_party_gst(profile,raw,voucher['date'])
                except (ValueError,KeyError,TypeError):dated={}
                if (dated and not dated.get('common_party') and dated.get('registration') in ('Regular','Composition')
                        and dated.get('gstin','').upper() in gstins):
                    candidates[raw].add(raw)
                else:unsafe.add(raw)
                continue
            if raw in aliases:continue
            spelling=ledger_names.get(raw.casefold(),[])
            if len(spelling)==1:
                result.setdefault('native_ledger_aliases',{})[raw]=spelling[0]
                notes.append('Matched the XML account '+raw+' to the existing Tally spelling '+spelling[0]+'.')
                continue
            if spelling or names!={normalized(raw)}or len(gstins)!=1:unsafe.add(raw);continue
            gst=next(iter(gstins));found=[]
            for ledger in known:
                if parents.get(ledger)!='Sundry Debtors':continue
                try:setting=effective_party_gst(profile,ledger,voucher['date'])
                except(ValueError,KeyError,TypeError):continue
                if setting and setting.get('registration')in('Regular','Composition')and setting.get('gstin','').upper()==gst:found.append(ledger)
            if len(found)==1:candidates[raw].add(found[0])
            else:unsafe.add(raw)
    for raw,targets in candidates.items():
        if raw in unsafe or len(targets)!=1:continue
        target=next(iter(targets));result.setdefault('native_ledger_aliases',{})[raw]=target;result.setdefault('parties',{}).setdefault(raw,target)
        notes.append('Matched '+raw+' to '+target+' by the same explicit buyer name and unique registered debtor GSTIN.')
    return result,list(dict.fromkeys(notes))
