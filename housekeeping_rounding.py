"""Explicitly approved, bounded rounding for source-controlled 18% housekeeping."""
from decimal import Decimal,InvalidOperation,ROUND_HALF_UP

SOURCE_DIFFERENCE='Taxable value plus taxes does not equal the invoice value.'

def limit(records,mappings):
    from excel_import import _amount,_string
    policy=mappings.get('housekeeping_rounding',{})
    if not isinstance(policy,dict)or policy.get('approved')is not True:return Decimal(0)
    try:
        maximum=Decimal(str(policy.get('maximum','0')))
        if not maximum.is_finite()or not Decimal(0)<maximum<=Decimal('2'):return Decimal(0)
        charged=[]
        for row in records:
            if row.get('_errors'):return Decimal(0)
            values={k:_amount(row.get(k))for k in('taxablevalueofinvoice','cgst','sgstutgst','igst','cessamount','othertaxes')}
            if not any(values.values()):continue
            if _string(row.get('modulecode')).upper()!='FOM'or _string(row.get('submodule')).upper()!='BIL'or _string(row.get('outletcode')).upper()!='HSK':return Decimal(0)
            net=values['taxablevalueofinvoice']
            if net<=0 or _amount(row.get('gstrate'))!=18 or any(values[k]for k in('igst','cessamount','othertaxes')):return Decimal(0)
            tax=(net*Decimal('.09')).quantize(Decimal('.01'),rounding=ROUND_HALF_UP)
            if values['cgst']!=tax or values['sgstutgst']!=tax:return Decimal(0)
            charged.append(row)
        if not charged:return Decimal(0)
        headers={_amount(row.get('invoicevalue'),True)for row in records}
        if len(headers)!=1:return Decimal(0)
        base=sum((_amount(r.get(k))for r in records for k in('taxablevalueofinvoice','cgst','sgstutgst')),Decimal(0))
        return maximum if abs(next(iter(headers))-base)<=maximum else Decimal(0)
    except (ValueError,TypeError,InvalidOperation):return Decimal(0)

def issues(invoice,mappings):
    reasons=list(invoice.get('reasons',[]))
    if limit(invoice.get('_detail',[]),mappings):return [reason for reason in reasons if reason!=SOURCE_DIFFERENCE]
    return reasons

def draft_maximum(draft):
    """A larger tax-rounding limit requires the exact unchanged GSTR proof."""
    from excel_import import invoice_proof_rows
    proof=draft.get('xml_hotel_proof',{})
    try:
        rows=invoice_proof_rows(proof['gstr_path'],proof['gstr_sha256'],draft.get('reference'),draft.get('date'))
        return max(Decimal('1'),limit(rows,proof['mappings']))
    except (KeyError,ValueError,TypeError,OSError):return Decimal('1')

def mark_saved(comparison,gstr_path,mappings):
    """Recheck future saved housekeeping rounding, never reuse a Ready flag."""
    if not mappings.get('housekeeping_rounding',{}):return
    from reconciliation import _source_invoices
    from collections import defaultdict
    sources=defaultdict(list)
    for invoice in _source_invoices(gstr_path):sources[(invoice['invoice'],invoice['date'])].append(invoice)
    for row in comparison.get('rows',[]):
        candidates=sources[(row['invoice'],row['date'])]
        if len(candidates)!=1 or row.get('source_duplicate')or not row.get('tally'):continue
        source=candidates[0];maximum=limit(source.get('_detail',[]),mappings)
        if not maximum or issues(source,mappings):continue
        differences=row.get('differences',{})
        heads=('revenue','service_charges','taxable','cgst','sgst','igst','cess','other_taxes')
        if not all(differences.get(k)is not None and Decimal(str(differences[k]))==0 for k in heads):continue
        target=row['tally'];original=row['source'];roundoff=Decimal(str(target.get('roundoff','0')))
        total=Decimal(str(target['gross']));base=sum((Decimal(str(original[k]))for k in('taxable','cgst','sgst')),Decimal(0))
        if abs(roundoff)<=maximum and abs(total-Decimal(str(original['gross'])))<=maximum and total-base==roundoff:
            row['housekeeping_rounding_approved']=True
