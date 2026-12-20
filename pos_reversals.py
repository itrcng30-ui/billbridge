"""Prove fully reversed room-charge Sales without changing any accounting.

The returned original is source evidence for a checkout link only. Revenue,
GST and settlement for the new checkout still need their own source controls.
SPDX-License-Identifier: MIT
"""
from collections import defaultdict
from copy import deepcopy
from datetime import date
from decimal import Decimal,InvalidOperation
import re
from room_postings import POS


ZERO=Decimal(0)


def _refs(voucher):
    return {str(voucher.get(key)or'').strip()for key in('reference','voucher_number')}-{''}


def _active(voucher):
    return voucher.get('cancelled')is False and voucher.get('optional')is False


def _day(value):
    text=str(value or'').strip()
    if re.fullmatch(r'[0-9]{8}',text):text=text[:4]+'-'+text[4:6]+'-'+text[6:]
    return date.fromisoformat(text)


def _identity(voucher,kind):
    return(voucher.get('kind')==kind and _active(voucher)
        and re.fullmatch(r'[1-9][0-9]*',str(voucher.get('master_id')or'').strip())is not None
        and bool(str(voucher.get('guid')or'').strip())
        and voucher.get('gst_included')is True
        and voucher.get('gst_uncertain')is False and voucher.get('gst_excluded')is False)


def _accounting(voucher):
    values=defaultdict(lambda:ZERO)
    entries=voucher.get('entries')
    if not isinstance(entries,list)or len(entries)<2:raise ValueError('Incomplete accounting.')
    for entry in entries:
        ledger=entry.get('ledger')
        if not isinstance(ledger,str)or not ledger.strip():raise ValueError('Missing ledger.')
        raw=str(entry.get('amount')or'')
        if len(raw)>100 or not re.fullmatch(r'[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)',raw):
            raise ValueError('Invalid accounting amount.')
        value=Decimal(raw)
        if not value.is_finite():raise ValueError('Invalid accounting amount.')
        values[ledger]+=value
    values={key:value for key,value in values.items()if value}
    if len(values)<2 or sum(values.values(),ZERO)!=ZERO:raise ValueError('Unbalanced accounting.')
    return values


def _discount_net_reversal(original,credit,mappings):
    """Permit a declared discount to net against one revenue ledger only."""
    discounts=set(mappings.get('discount_ledgers',[]))
    services=set(mappings.get('service_charge_ledgers',[]))
    # Use the confirmed source description mapping, as reconciliation does.
    # A ledger's own name never establishes that it is a service charge.
    for key,ledger in mappings.get('revenue',{}).items():
        parts=str(key).split(' / ')
        if len(parts)==4 and re.sub(r'[^a-z0-9]','',parts[2].lower())in{'staffcontribution','servicecharge','servicecharges'}:
            services.add(ledger)
    protected=services|set(mappings.get('room_advance_ledgers',[]))|set(mappings.get('taxes',{}).values())|{mappings.get('roundoff','')}
    if discounts&protected:return False
    revenues=(set(mappings.get('revenue',{}).values())|set(mappings.get('revenue_defaults',{}).values()))-discounts-protected
    used={key for key in revenues if original.get(key,ZERO)or credit.get(key,ZERO)}
    if len(used)!=1 or not any(original.get(key,ZERO)<0 for key in discounts):return False
    revenue=next(iter(used))
    if original.get(revenue,ZERO)<=ZERO or credit.get(revenue,ZERO)>=ZERO:return False
    if any(original.get(key,ZERO)>0 or credit.get(key,ZERO)<0 for key in discounts):return False
    # All service contribution, tax, room, rounding and other sales accounts
    # retain their exact ledger-wise reversals. A gross-only match is unsafe.
    normalized={revenue}|discounts
    if any(credit.get(key,ZERO)!=-original.get(key,ZERO)for key in(set(original)|set(credit))-normalized):return False
    original_net=sum((original.get(key,ZERO)for key in normalized),ZERO)
    credit_net=sum((credit.get(key,ZERO)for key in normalized),ZERO)
    return original_net>ZERO and credit_net==-original_net


def reversal_for(reference,checkout_day,sales_snapshot,credit_snapshot,mappings):
    """Return exact native reversal evidence, or None when any control fails.

    Native OriginalVchNumber/OriginalVchDate are mandatory. A narration, equal
    gross amount, short bill number, cancelled entry or partial credit cannot
    establish a reversal. Inputs are read-only and no network is used.
    """
    try:
        if not isinstance(reference,str)or not POS.fullmatch(reference):return None
        company=sales_snapshot.get('company')
        if not company or credit_snapshot.get('company')!=company:return None
        originals=[v for v in sales_snapshot.get('vouchers',[])if _active(v)and reference in _refs(v)]
        credits=[v for v in credit_snapshot.get('vouchers',[])if _active(v)and v.get('original_reference')==reference]
        if len(originals)!=1 or len(credits)!=1:return None
        original,credit=originals[0],credits[0]
        if not _identity(original,'Sales')or not _identity(credit,'Credit Note'):return None
        if(original['master_id']==credit['master_id']or original['guid']==credit['guid']):return None
        original_day=_day(original.get('date'));credit_day=_day(credit.get('date'));checkout=_day(checkout_day)
        if not original_day<=credit_day<=checkout or _day(credit.get('original_date'))!=original_day:return None
        rooms=set(mappings.get('room_advance_ledgers',[]))
        party=original.get('party')
        if party not in rooms or credit.get('party')!=party:return None
        a,b=_accounting(original),_accounting(credit)
        debits={key for key,value in a.items()if key in rooms and value<ZERO}
        if debits!={party}or any(a.get(key,ZERO)>ZERO for key in rooms):return None
        discounts=set(mappings.get('discount_ledgers',[]));roundoff=mappings.get('roundoff','')
        if any(value<ZERO for key,value in a.items()if key not in rooms|discounts|{roundoff}):return None
        if roundoff and abs(a.get(roundoff,ZERO))>Decimal(1):return None
        if b=={key:-value for key,value in a.items()}:basis='exact ledger reversal'
        elif _discount_net_reversal(a,b,mappings):basis='declared discount net reversal'
        else:return None
        return {'original_sale':deepcopy(original),'credit_note':deepcopy(credit),'basis':basis}
    except (ValueError,TypeError,KeyError,InvalidOperation,AttributeError):return None


def room_source(reference,proof):
    """Represent the original room debit as reference-only source controls."""
    original=proof['original_sale']
    if reference not in _refs(original):raise ValueError('The original room bill identity changed.')
    values=_accounting(original)
    return {'reference':reference,'date':_day(original['date']).isoformat(),
            'narration':str(original.get('narration')or('Original Tally room-charge Sales '+reference)),
            'issues':[],'ledger_amounts':{key:format(value,'f')for key,value in values.items()},
            'cancelled':False,'optional':False,'reversal_basis':proof['basis']}
