"""Track POS room postings without recognising another Sales or collection.

The room amount and narration are XML controls only. Final revenue and GST
belong to the checkout invoice in GSTR. This module returns no posting drafts.
SPDX-License-Identifier: MIT
"""
from collections import Counter,defaultdict
from copy import deepcopy
from datetime import date,timedelta
from decimal import Decimal,InvalidOperation
import re


ZERO=Decimal(0)
POS_ROOM_OUTLETS=('HSK','IRD','SAF','BAN')
POS=re.compile(r'^(?P<property>.+)PS(?P<outlet>'+'|'.join(POS_ROOM_OUTLETS)+r')(?P<number>[0-9]+)$')
CHECKOUT=re.compile(r'^(?P<property>.+)FMBIL[0-9]+$')


def _money(value):return format(value.quantize(Decimal('.01')),'.2f')


def _active(snapshot):
    return [v for v in(snapshot or{}).get('vouchers',[])if not v.get('cancelled')and not v.get('optional')]


def _refs(voucher):return {voucher.get('reference',''),voucher.get('voucher_number','')}-{''}


def _short(value):
    text=str(value or'').strip()
    if text.endswith('.0'):text=text[:-2]
    return str(int(text)).zfill(7)if text.isascii()and text.isdigit()and int(text)>0 else''


def room_sales_context(sales,prior,credits):
    """Isolated room-link evidence; never use this snapshot for month totals."""
    company=sales.get('company','')
    if prior and prior.get('company')!=company:raise ValueError('Earlier restaurant Sales belongs to another company.')
    if credits and credits.get('company')!=company:raise ValueError('Restaurant Credit Notes belong to another company.')
    originals=[deepcopy(v)for s in(sales,prior or{})for v in s.get('vouchers',[])
               if any(POS.fullmatch(ref)for ref in _refs(v))]
    return {'company':company,'vouchers':originals,'_pos_credit_snapshot':deepcopy(credits or{'company':company,'vouchers':[]})}


def read_prior_room_sales(client,register,company,period):
    """Read earlier exact POS identities separately from this month's totals.

    A fresh reference check covers the financial year before the selected period and
    at least the preceding month (including March for an April checkout).
    Explicit earlier XML dates extend that range. Returned records are only
    evidence of an existing sale, never permission to prepare another sale.
    """
    refs={row['original_bill']for row in register.get('rows',[])if row.get('checkout_bill')}
    if not refs:return None
    start=date.fromisoformat(period['from']);end=start-timedelta(days=1)
    year_start=date(start.year if start.month>=4 else start.year-1,4,1)
    previous_month=end.replace(day=1)
    first=min(year_start,previous_month)
    for row in register.get('rows',[]):
        if row.get('checkout_bill')and row.get('date'):
            original_day=date.fromisoformat(row['date'])
            if original_day<first:first=original_day
    lookup=getattr(type(client),'prior_sales_for_refs',None)
    if lookup is not None:
        snapshot=lookup(client,company,first.isoformat(),end.isoformat(),refs)
    else:
        snapshot=client.voucher_snapshot(company,first.isoformat(),end.isoformat(),'Sales')
    if snapshot.get('company')!=company:raise ValueError('The earlier restaurant Sales check belongs to another company.')
    vouchers=[]
    for voucher in snapshot.get('vouchers',[]):
        day=date.fromisoformat(voucher.get('date',''))
        if not first<=day<=end:raise ValueError('The earlier restaurant Sales check returned an unexpected date.')
        if refs&_refs(voucher):vouchers.append(voucher)
    return {'company':company,'date_from':first.isoformat(),'date_to':end.isoformat(),
            'exported_at':snapshot.get('exported_at',''),'vouchers':vouchers}


def build_room_postings(gstr_path,native_report,profile,mappings,sales_snapshot,period,prior_sales_snapshot=None,credit_snapshot=None):
    """Return a reference register; never create Sales, Receipts or Journals.

    A link uses the full checkout property's prefix, explicit outlet and outlet
    reference from GSTR. A narration, short-number coincidence or XML amount
    never creates a checkout link. Original dates remain visible across months.
    """
    from reconciliation import _source_invoices
    from excel_import import _string
    start,end=(date.fromisoformat(period[key]).isoformat()for key in('from','to'))
    if start>end:raise ValueError('The room-posting period start must not follow its end.')
    if sales_snapshot.get('company')and sales_snapshot['company']!=profile.get('company'):
        raise ValueError('The room-posting Tally check belongs to another company.')
    if prior_sales_snapshot:
        if prior_sales_snapshot.get('company')!=profile.get('company'):
            raise ValueError('The earlier restaurant Sales check belongs to another company.')
        if any(not isinstance(v.get('date'),str)or v['date']>=start for v in prior_sales_snapshot.get('vouchers',[])):
            raise ValueError('The earlier restaurant Sales check must precede the selected period.')
    inside=lambda day:isinstance(day,str)and start<=day<=end
    invoices=_source_invoices(gstr_path)
    source_ids=defaultdict(list)
    for invoice in invoices:source_ids[invoice['invoice']].append(invoice)
    links=defaultdict(dict);unresolved=[]
    for invoice in invoices:
        if invoice.get('module','').upper()!='FOM'or invoice.get('outlet','').upper()!='BIL':continue
        match=CHECKOUT.fullmatch(invoice['invoice'])
        for detail in invoice.get('_detail',[]):
            outlet=_string(detail.get('outletcode')).upper()
            if outlet not in POS_ROOM_OUTLETS:continue
            from excel_import import _amount
            if not any(_amount(detail.get(k))for k in('taxablevalueofinvoice','cgst','sgstutgst','igst','cessamount','othertaxes')):continue
            short=_short(_string(detail.get('outletref')))
            if not match or not short:
                if inside(invoice['date']):
                    unresolved.append({'checkout_bill':invoice['invoice'],'checkout_date':invoice['date'],
                        'reason':'A GSTR room-charge row has no full property prefix or original POS outlet reference.'})
                continue
            original=match['property']+'PS'+outlet+short
            links[original][(invoice['invoice'],invoice['date'])]=invoice

    aliases=mappings.get('native_ledger_aliases',{})
    rooms=set(mappings.get('room_advance_ledgers',[]))
    known={v.get('name','')if isinstance(v,dict)else str(v)for v in profile.get('ledgers',[])}
    income=set(mappings.get('revenue',{}).values())|set(mappings.get('revenue_defaults',{}).values())|set(mappings.get('service_charge_ledgers',[]))
    taxes=set(mappings.get('taxes',{}).values());discounts=set(mappings.get('discount_ledgers',[]))
    roundoff=mappings.get('roundoff','');allowed=rooms|income|taxes|discounts|{roundoff}
    native_ids=defaultdict(list);mapped={};invalid={}
    for index,voucher in enumerate(native_report.get('vouchers',[])):
        reference=voucher.get('reference','')
        if not POS.fullmatch(reference):continue
        native_ids[reference].append((index,voucher))
        values=defaultdict(lambda:ZERO)
        try:
            for ledger,value in voucher.get('ledger_amounts',{}).items():
                number=Decimal(str(value))
                if not number.is_finite():raise ValueError('Non-finite room-posting amount.')
                values[aliases.get(ledger,ledger)]+=number
            mapped[index]={k:v for k,v in values.items()if v}
        except (InvalidOperation,ValueError,TypeError):
            mapped[index]={};invalid[index]='The XML room-posting amounts are invalid.'

    candidates=set()
    for reference,found in native_ids.items():
        if any(any(amount<0 and ledger in rooms for ledger,amount in mapped[index].items())for index,_ in found):
            if any(inside(v.get('date'))for _,v in found)or any(inside(k[1])for k in links.get(reference,{})):
                candidates.add(reference)
        elif reference in links and any(inside(k[1])for k in links[reference]):candidates.add(reference)
    candidates.update(ref for ref,found in links.items()if any(inside(k[1])for k in found))
    active=_active(sales_snapshot);original_sales=active+_active(prior_sales_snapshot);rows=[]
    from pos_reversals import reversal_for,room_source
    original_snapshot={'company':profile.get('company'),'vouchers':original_sales}
    for reference in sorted(candidates):
        found=native_ids.get(reference,[]);linked=list(links.get(reference,{}).items())
        reasons=[];amount=None;day='';narration=''
        checkout_bill=linked[0][0][0]if len(linked)==1 else''
        checkout_day=linked[0][0][1]if len(linked)==1 else''
        existing=[v for v in original_sales if reference in _refs(v)]
        reversal=reversal_for(reference,checkout_day,original_snapshot,credit_snapshot,mappings)if checkout_day and credit_snapshot else None
        if reversal and not found:found=[(-1,room_source(reference,reversal))]
        for voucher in existing if not reversal else[]:
            reasons.append('The original POS bill '+reference+' is already recorded as Sales in Tally on '+voucher.get('date','')+'. Reconcile the checkout without recording its food sales or tax again.')
        if not found and not existing:reasons.append('The original POS room posting is missing from the XML. Export the original full bill and date.')
        if len(found)>1:reasons.append('The original POS bill number is repeated in XML; no copy can be treated as a unique room posting.')
        if found:
            index,voucher=found[0];day=voucher.get('date','');narration=voucher.get('narration','')
            values={k:Decimal(v)for k,v in voucher['ledger_amounts'].items()}if index==-1 else mapped[index]
            debits={k:-v for k,v in values.items()if k in rooms and v<0}
            if debits:amount=sum(debits.values(),ZERO)
            reasons+=list(voucher.get('issues',[]))
            if voucher.get('cancelled')or voucher.get('optional'):reasons.append('Cancelled or optional POS bills cannot be treated as active room postings.')
            if index in invalid:reasons.append(invalid[index])
            try:date.fromisoformat(day)
            except (ValueError,TypeError):reasons.append('The original POS room-posting date is invalid.')
            if not rooms:reasons.append('Confirm the existing IDS room account before classifying this POS posting.')
            if len(debits)!=1 or any(v>0 for k,v in values.items()if k in rooms):
                reasons.append('A room posting must debit one configured room account without a room-account credit.')
            if not values or sum(values.values(),ZERO)!=ZERO:reasons.append('The original POS XML accounting does not balance.')
            payments=set(mappings.get('settlement',{}).values())|set(mappings.get('collection_ledger_categories',{}))
            if any(v<0 and(k not in known or k not in allowed)or v>0 and k in payments for k,v in values.items()if v):
                reasons.append('An original POS account is unknown or is a payment/customer account; confirm its role before treating it as a room posting.')
            if any(v<0 for k,v in values.items()if k not in rooms|discounts|{roundoff}):
                reasons.append('An original POS debit is not the room account; this is not a pure room posting.')
            if not any(v>0 for k,v in values.items()if k not in rooms|discounts|{roundoff}):
                reasons.append('The POS XML lacks its classified charge controls; confirm this original room posting.')
            if values.get(roundoff,ZERO)and abs(values[roundoff])>Decimal(2):
                reasons.append('The original POS RoundOff exceeds the supported control limit.')
            if not narration.strip():reasons.append('The original POS narration is blank.')
        if any(native_report.get('repairs',{}).values()):reasons.append('The XML required character repairs; export a clean original before using room links.')
        if len(linked)>1:reasons.append('This original POS bill is linked to more than one GSTR checkout invoice.')
        if reference in source_ids:reasons.append('This POS bill is also a separate GSTR invoice. Review it before including the checkout sale; do not count it twice.')
        if len(linked)==1:
            checkout=linked[0][1]
            if day and checkout_day<day:reasons.append('The GSTR checkout date is before the original POS room posting.')
            from housekeeping_rounding import issues as source_issues
            if source_issues(checkout,mappings)or checkout.get('source_duplicate'):
                reasons.append('The linked GSTR checkout invoice has incomplete or repeated source controls.')
            values=checkout.get('_values',{})
            if values and all(v is not None and v==ZERO for v in values.values()):
                reasons.append('The checkout GSTR bill is zero-value; review the room adjustment. No Sales is prepared for a zero-value bill.')
        saved=[v for v in active if checkout_bill and checkout_bill in _refs(v)]
        if saved and(len(saved)!=1 or saved[0].get('date')!=checkout_day):
            reasons.append('The linked checkout invoice has repeated or different-date Sales in Tally. Check its existing voucher.')
        if reasons:status='Needs checking'
        elif saved:status='Checkout sale already in Tally'
        elif linked:status='Included in checkout GSTR'
        else:status='Awaiting checkout'
        reason='\n'.join(dict.fromkeys(reasons))
        if not reason:
            reason=('The original restaurant sale is fully reversed by Credit Note '+(reversal['credit_note'].get('reference')or reversal['credit_note'].get('voucher_number',''))+'. The checkout can be reviewed with its GSTR sales and tax once; no new Credit Note is needed.'if reversal else
                    'The final checkout sale is already recorded; this POS reference remains a room posting only.'if saved else
                    'Use the linked final checkout GSTR invoice for Sales and GST once; this POS reference is not another sale.'if linked else
                    'Keep this as a room posting until its final checkout bill appears in GSTR. No Sales or cash receipt is created here.')
        rows.append({'original_bill':reference,'date':day,'amount':_money(amount)if amount is not None else None,
                     'narration':narration,'checkout_bill':checkout_bill,'checkout_date':checkout_day,'status':status,'reason':reason,
                     'existing_tally_sales':[{'date':v.get('date',''),'reference':v.get('reference',''),
                         'voucher_number':v.get('voucher_number',''),'master_id':v.get('master_id','')}for v in existing],
                     'credit_reversal':deepcopy(reversal)if reversal else None})
    rows.sort(key=lambda r:(r['date'],r['original_bill']))
    counts=Counter(r['status']for r in rows)
    def total(statuses):return _money(sum((Decimal(r['amount'])for r in rows if r['amount']is not None and r['status']in statuses),ZERO))
    summary={'room_postings':len(rows),'status_counts':dict(counts),'awaiting_checkout':counts['Awaiting checkout'],
             'included_in_checkout':counts['Included in checkout GSTR'],'checkout_already_saved':counts['Checkout sale already in Tally'],
             'needs_checking':counts['Needs checking'],'awaiting_checkout_amount':total({'Awaiting checkout'}),
             'linked_room_amount':total({'Included in checkout GSTR','Checkout sale already in Tally'}),
             'sales_created':0,'money_received':'0.00','revenue_recognised':'0.00','gst_recognised':'0.00',
             'unresolved_checkout_links':len(unresolved),
             'note':'Room posting controls only. These amounts are not Sales, GST, advances received or money collected. Revenue and GST use the final GSTR checkout invoice once.'}
    return {'rows':rows,'summary':summary,'unresolved_links':unresolved}


def apply_room_posting_policy(items,register):
    """A room posting cannot become another Sales or payment voucher."""
    originals={r['original_bill']:r for r in register.get('rows',[])}
    conflicts=defaultdict(list)
    for row in register.get('rows',[]):
        if row.get('checkout_bill')and row['status']=='Needs checking':conflicts[row['checkout_bill']].append(row['reason'])
    for item in items:
        if item.status in('Saved','Duplicate'):continue
        reference=item.draft.get('linked_sales_reference')if item.kind=='Receipt'else item.draft.get('reference')
        if reference in originals:
            reason='POS-to-room posting only. Recognise Sales once under the final checkout bill in GSTR; do not create another Sales or Receipt from this room posting.'
        elif reference in conflicts:
            reason='Check the original POS-to-room link before recording checkout Sales: '+'\n'.join(dict.fromkeys(conflicts[reference]))
        else:continue
        item.status='Needs correction';item.message=reason;item.reviewed=False;item._review_signature=''
        item.parsed['entries_review_required']=True;item.parsed['requires_tally_manual']=True
    return items
