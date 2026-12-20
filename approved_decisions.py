"""Carry an existing financial review only while its source and saved entry agree."""
from copy import deepcopy
from decimal import Decimal,InvalidOperation

FIELDS=('gross','taxable','revenue','service_charges','cgst','sgst','igst','cess','other_taxes')


def amounts(value):
    if not isinstance(value,dict)or any(value.get(key)is None for key in FIELDS):return None
    try:
        result={key:Decimal(str(value[key]))for key in FIELDS}
        return result if all(number.is_finite()for number in result.values())else None
    except (ValueError,TypeError,InvalidOperation):return None


def matches(approval,sale,row,company=''):
    if not isinstance(approval,dict)or not approval:return False
    if sale.get('date')!=approval.get('date')or sale.get('master_id')!=approval.get('master_id'):return False
    if approval.get('guid')and approval['guid']!=sale.get('guid'):return False
    if approval.get('company')and approval['company']!=company:return False
    try:
        actual={}
        for entry in sale['entries']:actual[entry['ledger']]=actual.get(entry['ledger'],Decimal(0))+Decimal(str(entry['amount']))
        if actual!={key:Decimal(str(value))for key,value in approval.get('actual_entries',{}).items()}:return False
    except (ValueError,TypeError,KeyError,InvalidOperation):return False
    if approval.get('source_amounts')is not None:
        if amounts(approval['source_amounts'])is None or amounts(approval['source_amounts'])!=amounts(row.get('source')):return False
        if row.get('source_duplicate'):return False
        if row.get('source_issues'):
            from housekeeping_rounding import SOURCE_DIFFERENCE
            if row['source_issues']!=[SOURCE_DIFFERENCE]or approval.get('approved_source_issues')!=[SOURCE_DIFFERENCE]:return False
    return True


def carry_forward(approvals,checked):
    """Bind legacy approvals to checked per-bill values before replacing reports.

    The next fresh check independently revalidates source values, MID, GUID,
    date and complete accounting. No old Ready status or posting approval moves.
    """
    if not isinstance(approvals,dict):return {}
    result={};snapshot=checked.get('sales_snapshot',{});company=snapshot.get('company','')
    for ref,decision in approvals.items():
        if not isinstance(decision,dict):continue
        rows=[row for row in checked.get('comparison',{}).get('rows',[])if row.get('invoice')==ref and row.get('date')==decision.get('date')]
        sales=[sale for sale in snapshot.get('vouchers',[])if sale.get('date')==decision.get('date')and ref in(sale.get('reference'),sale.get('voucher_number'))and not sale.get('cancelled')and not sale.get('optional')]
        if len(rows)==len(sales)==1 and matches(decision,sales[0],rows[0],company)and amounts(rows[0].get('source'))is not None:
            item=deepcopy(decision);item.update(source_amounts=deepcopy(rows[0]['source']),guid=sales[0].get('guid',''),company=company)
            result[ref]=item
        elif decision.get('source_amounts')is not None and amounts(decision['source_amounts'])is not None:
            # Retain the bound decision for a later check, never its old result.
            result[ref]=deepcopy(decision)
    return result
