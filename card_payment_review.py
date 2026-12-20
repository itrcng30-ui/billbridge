"""Keep a card mode from silently reusing a different customer account."""
from decimal import Decimal
from collection_summary import _ledger_categories
from core import _decimal


def card_conflict(source,mappings):
    """Only a recognized card and its explicitly configured settlement are comparable."""
    mode={'american express':'AMEX','amex':'AMEX','visa':'VISA','mastercard':'MASTERCARD',
          'master card':'MASTERCARD','rupay':'RUPAY'}.get(' '.join(source.casefold().split()))
    if not mode:return
    aliases=mappings.get('native_ledger_aliases',{})
    target=mappings.get('settlement',{}).get(mode)
    current=aliases.get(source,source)
    if not target or not current or current==target:return
    categories=_ledger_categories(mappings)
    if categories.get(target)!='Card' or categories.get(current)=='Card':return
    return current,target


def card_hold(voucher,mappings):
    for source,raw in voucher.get('ledger_amounts',{}).items():
        if Decimal(raw)>=0:continue
        conflict=card_conflict(source,mappings)
        if conflict:
            current,target=conflict
            return (f'Card payment mapping needs review. IDS shows {source} ₹{-Decimal(raw):.2f}. '
                    f'The saved match sends it to {current}. The configured card ledger is {target}. '
                    'Confirm the collection account for this bill.')
    return ''


def card_choice(details,profile,mappings):
    xml=details.get('xml',{})
    pay=xml.get('settlements',[])
    if (not details.get('can_edit_xml') or details.get('xml_error') or details.get('module')!='FOM'
            or details.get('outlet')!='BIL' or len(pay)!=1 or xml.get('tips_suspense')):return
    p=pay[0]
    conflict=card_conflict(p['ledger'],mappings)
    if not conflict:return
    current,target=conflict
    if (target not in profile.get('ledgers',[]) or target not in profile.get('parties',[])
            or mappings.get('native_ledger_aliases',{}).get(target,target)!=target
            or target in mappings.get('room_advance_ledgers',[]) or target==mappings.get('sales_clearing_ledger')):return
    rows=xml.get('ledger_entries',[])
    index=p.get('index')
    amount=_decimal(p['amount'])
    if (type(index)!=int or not 0<=index<len(rows) or amount<=0
            or rows[index].get('ledger')!=p['ledger'] or _decimal(rows[index]['signed_amount'])!=-amount
            or sum(_decimal(x['signed_amount']) for x in rows)
            or any(i!=index and _decimal(x['signed_amount'])<0 and x['ledger']!=mappings.get('roundoff')
                   for i,x in enumerate(rows))):return
    label=f"{p['ledger']} ₹{amount:.2f} → {target}"
    return dict(action='Use card ledger',label='Check card payment',confirmation=label,
                changes={'xml':{'settlements':[dict(p,ledger=target)]}},
                text=f'The saved account is {current}. Confirm against the card slip before choosing {label}. This changes only this bill.',
                reason=f'Confirmed card payment for this bill only. {label}. Amount and all other vouchers unchanged.')
