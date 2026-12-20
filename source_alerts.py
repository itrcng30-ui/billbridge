"""Source issues shown before posting; no inferred tax corrections."""
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
from xml.etree.ElementTree import ParseError

def room_zero_tax_alert(records):
    from excel_import import _amount,_string
    values=[r for r in records if _string(r.get('modulecode')).upper()=='FOM'
            and _string(r.get('submodule')).upper()=='BIL'
            and _string(r.get('internalitemcode')).upper()=='TRF'
            and _amount(r.get('gstrate'))==0 and _amount(r.get('taxablevalueofinvoice'))>0]
    if not values:return ''
    amount=sum((_amount(r.get('taxablevalueofinvoice')) for r in values),Decimal(0))
    return f'IDS tax check: room tariff {amount:,.2f} is shown at 0% GST. Confirm or correct the IDS tax treatment and export GSTR again before posting. No tax has been guessed.'

def paisa_offset_note(rows,records,summaries,native,mappings,snapshot=None):
    """A one-paisa tariff offset must be explicit in both checkout and original POS.

    This is evidence for review only. No change to source rates, revenue, taxes,
    settlement or the normal room and dated Tally checks.
    """
    from excel_import import _amount,_date,_string,_reconcile_summary,_revenue_keys
    from collection_summary import _ledger_categories,RECEIVED
    from xml_hotel_sales import room_link_evidence
    penny=Decimal('0.01')
    try:
        if len(rows)!=2 or not native or not mappings or not mappings.get('allow_roundoff'):return ''
        tariff,charge=sorted(rows,key=lambda r:_string(r.get('internalitemcode')).upper()!='TRF')
        if (_string(tariff.get('internalitemcode')).upper()!='TRF' or _string(tariff.get('outletcode')).upper()!='TRF'
                or _string(charge.get('outletcode')).upper()!='HSK' or _string(charge.get('internalitemcode')).upper()=='TRF'
                or _amount(tariff['taxablevalueofinvoice'],True)!=penny or _amount(tariff['gstrate'],True)!=0
                or any(_amount(tariff.get(k)) for k in ('cgst','sgstutgst','igst','cessamount','othertaxes'))
                or _amount(charge['gstrate'],True)!=18 or any(_amount(charge.get(k)) for k in ('igst','cessamount','othertaxes'))):return ''
        ref=_string(tariff['invoicenumber']);day=_date(tariff['invoicedate'])
        if not ref or not day or sum(_string(r.get('invoicenumber'))==ref for r in records)!=2:return ''
        for r in rows:
            if (r.get('_errors') or _string(r.get('modulecode'))!='FOM' or _string(r.get('submodule'))!='BIL'
                    or _string(r['invoicenumber'])!=ref or _date(r['invoicedate'])!=day or _string(r.get('gstinuinofrecipient'))
                    or _string(r.get('counterpartytype'))!='Unregistered Person'
                    or _amount(r.get('enteramountofadvancetobeadjustedhere'))
                    or _amount(r.get('proportionatecessadjustedagainstthisadvance'))):return ''
        if _reconcile_summary(('FOM','BIL',ref,day),rows,summaries):return ''
        base=_amount(charge['taxablevalueofinvoice'],True)
        tax=(base*Decimal('0.09')).quantize(penny,rounding=ROUND_HALF_UP)
        if tax<=0 or any(_amount(charge[k],True)!=tax for k in ('cgst','sgstutgst')):return ''
        gross=base+tax*2
        if any(_amount(r['invoicevalue'],True)!=gross+penny for r in rows):return ''
        if not isinstance(native,dict):
            from ids_native_xml import read_ids_xml
            native=read_ids_xml(native)
        if any(native['repairs'].values()):return ''
        warnings=[];reversals={}
        linked,rounding=room_link_evidence(rows,records,native,mappings,ref,day,snapshot,warnings,reversals)
        if len(linked)!=1 or warnings or reversals or not penny<=rounding<=Decimal('0.50'):return ''
        paid=gross+rounding
        if paid!=gross.quantize(Decimal('1'),rounding=ROUND_HALF_UP):return ''
        aliases=mappings.get('native_ledger_aliases',{})
        def exact_lines(reference):
            voucher,=[v for v in native['vouchers'] if v['reference']==reference]
            if voucher['issues'] or voucher['date']!=day:return {}
            lines=voucher['ledger_lines']
            amounts={aliases.get(x['ledger'],x['ledger']):Decimal(x['amount']) for x in lines}
            return amounts if len(amounts)==len(lines) else {}
        checkout=exact_lines(ref);pos=exact_lines(linked[0])
        categories=_ledger_categories(mappings)
        payment,=[k for k in checkout if categories.get(k) in RECEIVED]
        room,=mappings['room_advance_ledgers']
        def account(r):
            key,group=_revenue_keys(r)
            return mappings.get('revenue',{}).get(key) or mappings['revenue_defaults'][group]
        accommodation=account(tariff);goods=account(charge)
        cgst=mappings['taxes']['CGST'];sgst=mappings['taxes']['SGST'];ro=mappings['roundoff']
        ledgers={payment,room,accommodation,goods,cgst,sgst,ro}
        if len(ledgers)!=7 or not all(ledgers):return ''
        if checkout!={payment:-paid,room:base+rounding,accommodation:penny,cgst:tax,sgst:tax,ro:-penny}:return ''
        if pos!={room:-paid,goods:base,cgst:tax,sgst:tax,ro:rounding}:return ''
        return (f'The ₹0.01 tariff at 0% is offset by checkout RoundOff of −₹0.01. '
                f'Outlet bill {linked[0]} adds ₹{rounding:.2f} RoundOff. '
                f'Net RoundOff ₹{rounding-penny:.2f}. Review the invoice before saving. GST is unchanged.')
    except (OSError,ValueError,KeyError,TypeError,ArithmeticError,AttributeError,ParseError):
        return ''

def source_alerts(path,native_report=None,mappings=None,snapshot=None):
    from excel_import import _load,_string,_summary_index
    form,records,sheets=_load(path)
    if form!='gstr':return []
    groups=defaultdict(list)
    for row in records:groups[_string(row.get('invoicenumber'))].append(row)
    alerts=[];summaries=None
    for ref,rows in groups.items():
        message=room_zero_tax_alert(rows)
        if not message:continue
        if native_report and mappings:
            if summaries is None:summaries=_summary_index(sheets)
            if paisa_offset_note(rows,records,summaries,native_report,mappings,snapshot):continue
        alerts.append({'reference':ref,'message':message})
    return alerts

def alert_popup_text(alerts):
    if not alerts:return ''
    lines=[x['reference']+': '+x['message'] for x in alerts[:8]]
    if len(alerts)>8:lines.append(f"Plus {len(alerts)-8} more bills shown in Needs attention.")
    return '\n\n'.join(lines)+'\n\nOther ready bills can continue. If a bill is already saved, correct that existing voucher after confirming IDS; do not post it again.'
