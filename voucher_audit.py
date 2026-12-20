"""Read-only voucher-type checks; findings never trigger a correction or save."""
from decimal import Decimal

TYPES=('Sales','Receipt','Purchase','Payment','Journal','Contra')


def audit_vouchers(snapshots, collection_ledgers=(), revenue_tax_ledgers=()):
    result={'counts':{},'actual_types':{},'rows':[],'notes':[]}
    for kind in TYPES:
        snapshot=snapshots.get(kind,{})
        active=[v for v in snapshot.get('vouchers',[]) if not v.get('cancelled') and not v.get('optional')]
        result['counts'][kind]=len(active)
        for voucher in active:
            actual_type=voucher.get('actual_type') or kind
            result['actual_types'][actual_type]=result['actual_types'].get(actual_type,0)+1
            entries=voucher.get('entries',[])
            balance=sum((Decimal(e['amount']) for e in entries),Decimal('0'))
            reasons=[]
            if balance:reasons.append('Accounting lines do not balance: '+format(balance,'f'))
            if kind in ('Sales','Purchase'):
                party_total=sum((Decimal(e['amount']) for e in entries if e['ledger']==voucher.get('party')),Decimal('0'))
                if (kind=='Sales' and party_total>=0) or (kind=='Purchase' and party_total<=0):
                    reasons.append('Check the selected party and its debit/credit direction.')
            if kind=='Sales' and any(e['ledger'] in collection_ledgers and Decimal(e['amount'])<0 for e in entries):
                reasons.append('Collection is already inside this Sales voucher. Do not create another Receipt for that collection.')
            if kind in ('Receipt','Payment') and any(e['ledger'] in revenue_tax_ledgers for e in entries):
                reasons.append('Contains a revenue or tax account. Check its purpose against the original document before making another entry.')
            if reasons:result['rows'].append({'kind':actual_type,'reference':voucher.get('reference') or voucher.get('voucher_number',''),'date':voucher['date'],'reasons':reasons})
    result['notes'].append('Tally voucher types checked: '+', '.join(f'{kind} {result["counts"][kind]}' for kind in TYPES)+'.')
    result['notes'].append('Includes these Tally voucher names: '+', '.join(f'{kind} {count}' for kind,count in result['actual_types'].items())+'.')
    result['notes'].append(f'{len(result["rows"])} existing vouchers have review notes. These checks do not change Tally or prove that every IDS receipt or supplier payment is complete.')
    return result


def read_voucher_audit(client, company, date_from, date_to, sales_snapshot, mappings):
    snapshots={'Sales':sales_snapshot}
    for kind in TYPES:
        if kind!='Sales':snapshots[kind]=client.voucher_snapshot(company,date_from,date_to,kind)
    collection=set(mappings.get('settlement',{}).values())
    revenue_tax=set(mappings.get('revenue',{}).values()) | set(mappings.get('revenue_defaults',{}).values()) | set(mappings.get('taxes',{}).values())
    return audit_vouchers(snapshots,collection,revenue_tax),snapshots
