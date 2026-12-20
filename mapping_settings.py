"""Validate local settings shapes before using them in a review screen."""
from copy import deepcopy


def customer_alias_conflicts(mappings):
    aliases=mappings.get('native_ledger_aliases',{})
    return [(name,party,aliases[name])for name,party in mappings.get('parties',{}).items()
            if party and aliases.get(name)and party!=aliases[name]]


def clean_mappings(value):
    if not isinstance(value,dict):return {}
    result=deepcopy(value)
    for key in ('confirmed_buyer_corrections','invoice_holds','checkout_reviews'):
        if key in result:result[key]={str(k):deepcopy(v)for k,v in result[key].items()if isinstance(v,dict)}if isinstance(result[key],dict)else{}
    for key in ('revenue','revenue_defaults','parties','settlement','taxes','supplier_aliases','purchase_ledgers','purchase_tax_ledgers','inventory_groups','consumption_expenses','native_ledger_aliases','hotel_settlement','collection_ledger_categories'):
        data=result.get(key)
        if data is not None:
            result[key]={str(k):v for k,v in data.items() if isinstance(v,str)} if isinstance(data,dict) else {}
    for key in ('discount_ledgers','room_advance_ledgers','service_charge_ledgers','receipt_modes','pos_credit_payers_only'):
        data=result.get(key)
        if data is not None:result[key]=[v for v in data if isinstance(v,str)] if isinstance(data,list) else []
    for key in ('roundoff','purchase_ledger','purchase_mode','sales_clearing_ledger','pos_buyer_state','pos_buyer_country','hotel_buyer_state','hotel_buyer_country'):
        if key in result and not isinstance(result[key],str):result[key]=''
    for key in ('allow_roundoff','use_net_sales','separate_receipts','receipt_final_total_confirmed'):
        if key in result and not isinstance(result[key],bool):result.pop(key)
    return result
