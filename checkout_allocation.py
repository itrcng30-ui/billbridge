"""Explicitly paired Guest Control balances paid in one IDS checkout."""
from copy import deepcopy
from decimal import Decimal
from pathlib import Path
from hashlib import sha256
import json

KEY = '_confirmed_checkout_pairs'


def archive_debits(base, result, native, mappings, ledger, current):
    """Recover only verified, previously reviewed debits omitted by a shorter export."""
    from ids_native_xml import read_ids_xml
    from reconciliation import _source_invoices
    from sales_receipts import accounting_amounts
    from guest_transfers import _facts, _entries
    wanted = {f['amount'] for f in current if f['side']=='in' and not f['issue']}
    if not wanted or not base:
        return []
    present = {v['reference'] for v in native['vouchers']}
    present.update(r.get('invoice') for r in result['comparison']['rows'])
    sales = result['sales_snapshot']['vouchers']
    found = {}
    for path in (Path(base)/'reviewed_bills').glob('*.json'):
        try:
            raw = path.read_bytes()
            plan = json.loads(raw)
            if plan.get('company') != result['company'] or plan.get('approved_by_user') is not True or plan.get('version') != 1:
                continue
            drafts = [d for d in plan['drafts'] if d.get('kind')=='Sales' and d.get('reference') not in present
                      and d.get('party')==ledger and d.get('total') in wanted
                      and result['period']['from']<=d['date']<=result['period']['to']]
            if not drafts:
                continue
            sources = plan['source_files']
            if not all(sha256(Path(s['path']).read_bytes()).hexdigest()==s['sha256'] for s in sources):
                continue
            xml, = [s['path'] for s in sources if s['path'].lower().endswith('.xml')]
            xlsx, = [s['path'] for s in sources if s['path'].lower().endswith('.xlsx')]
            records = [dict(invoice=r['invoice'],date=r['date'],source={k:str(v) for k,v in r['_values'].items()})
                       for r in _source_invoices(xlsx)]
            old = _facts(dict(result,comparison={'rows':records}),read_ids_xml(xml),mappings,ledger)
            for d in drafts:
                ref = d['reference']
                match = [v for v in sales if not v.get('cancelled') and not v.get('optional')
                         and v.get('reference')==ref and v.get('date')==d['date']]
                facts = [f for f in old if f['ref']==ref]
                if len(match)!=1 or len(facts)!=1:
                    continue
                sale,f = match[0],facts[0]
                if (f['issue'] or f['side']!='out' or f['day']!=d['date'] or f['amount']!=d['total']
                        or _entries(sale,ledger)!=[-Decimal(f['amount'])]
                        or accounting_amounts(sale['entries'],True)!=accounting_amounts(d['entries'])):
                    continue
                found.setdefault(ref,{})[f['key']]=dict(f,archive={'path':str(path),'sha256':sha256(raw).hexdigest()})
        except (OSError, KeyError, ValueError, TypeError, ArithmeticError, AttributeError):
            continue
    return [next(iter(q.values())) for q in found.values() if len(q)==1]


def confirmed_mappings(mappings,check,base):
    from guest_transfers import _review_path
    out = dict(mappings)
    out.pop(KEY,None)
    reg = check.get('guest_transfers',{})
    if not base or not reg.get('scope') or reg.get('warnings'):
        return out
    pairs={}
    for row in reg['rows']:
        a,b=row['bill'],row.get('checkout')
        if not b or not row['reviewed'] or row['status']!='Matched in IDS' or a['day'][:7]!=reg['month']:
            continue
        matches = [v for v in check['sales_snapshot']['vouchers'] if v.get('reference')==a['ref']
                   and not v.get('cancelled') and not v.get('optional')]
        if len(matches)!=1 or not matches[0].get('guid') or not matches[0].get('master_id'):
            continue
        v=matches[0]
        pairs[b['ref']] = dict(link={'out':a['ref'],'in':b['ref'],'keys':[a['key'],b['key']]},
            file=str(_review_path(base,reg['scope'],reg['month'])),ledger=reg['ledger'],amount=a['amount'],
            date=b['day'],from_date=a['day'],guid=v['guid'],master=v['master_id'],company=check['company'],
            entries=deepcopy(v['entries']),archive=a.get('archive'))
    if pairs:out[KEY]=pairs
    return out


def validate_link(pair):
    from guest_transfers import _reviews
    data,_ = _reviews(Path(pair['file']))
    link=pair['link']
    if [l for l in data['links'] if l['out']==link['out'] or l['in']==link['in']] != [link]:
        raise ValueError('The approved guest transfer changed. Recheck both bills.')
    archive=pair.get('archive')
    if archive:
        raw=Path(archive['path']).read_bytes()
        if sha256(raw).hexdigest()!=archive['sha256'] or not all(
                sha256(Path(s['path']).read_bytes()).hexdigest()==s['sha256'] for s in json.loads(raw)['source_files']):
            raise ValueError('The original transfer evidence changed. Check the folios again.')


def applied_amount(pair, profile, mappings, voucher, settlement, value, ledger_total):
    from guest_transfers import _entries
    validate_link(pair)
    amount=Decimal(pair['amount'])
    ledger=mappings.get('sales_clearing_ledger')
    aliases=mappings.get('native_ledger_aliases',{})
    legs=[Decimal(e['amount']) for e in voucher['ledger_lines'] if aliases.get(e['ledger'],e['ledger'])==ledger]
    if not (pair['company']==profile['company'] and pair['ledger']==ledger and ledger not in profile.get('billwise_ledgers',[])
            and pair['date']==voucher['date'] and pair['link']['in']==voucher['reference']
            and pair['link']['out']!=voucher['reference'] and pair['from_date']<=pair['date']
            and legs==[amount] and ledger_total==amount and 0<amount<value
            and _entries(pair,ledger)==[-amount] and sum(Decimal(e['amount']) for e in pair['entries'])==0
            and len(settlement)==1 and settlement[0].get('xml_category')=='Collection'):
        raise ValueError('The confirmed guest balance or payment no longer agrees. Review the transfer.')
    return amount


def receipt_matches(draft,sale,profile):
    """Allow only the exact total proved by a checked hotel receipt and an earlier debit."""
    pair=draft.get('checkout_pair')
    try:
        if not pair or pair!=sale.get('checkout_pair') or draft.get('partial_collection'):
            return False
        validate_link(pair)
        ref=draft['linked_sales_reference']
        proof=draft.get('xml_hotel_proof',{})
        return (proof.get('mappings',{}).get(KEY,{}).get(ref)==pair
                and pair['link']['in']==ref and pair['date']==draft['date']
                and pair['ledger']==draft['party'] and pair['company']==profile['company']
                and draft['party'] not in profile.get('billwise_ledgers',[])
                and Decimal(pair['amount'])>0 and Decimal(sale['total'])+Decimal(pair['amount'])==Decimal(draft['total']))
    except (KeyError,ValueError,OSError,TypeError,ArithmeticError,AttributeError):
        return False


def live_guard(client,company,draft):
    """Before sending either entry, recheck the original debit and any clearing credit."""
    from guest_transfers import _entries,_evidence
    pair=draft['checkout_pair']
    validate_link(pair)
    ledger=pair['ledger']
    source=pair['link']['out']
    start=pair['from_date']
    end=pair['date']
    sales=client._reference_voucher_snapshot(company,start,end,'Sales',source)
    matches=[v for v in sales['vouchers'] if not v.get('cancelled') and not v.get('optional')
             and source in (v['reference'],v['voucher_number'])]
    if (company!=pair['company'] or len(matches)!=1 or matches[0]['date']!=start or
        matches[0]['guid']!=pair['guid'] or matches[0]['master_id']!=pair['master'] or
        matches[0]['entries']!=pair['entries'] or _entries(matches[0],ledger)!=[-Decimal(pair['amount'])]):
        raise ValueError('The earlier Guest Control sale changed. Recheck the pair before posting.')
    import datetime
    day=datetime.date.fromisoformat(end)
    fy_end=str(day.year+int(day.month>=4))+'-03-31'
    snapshots={kind:client.voucher_snapshot(company,start,fy_end,kind)['vouchers'] for kind in ('Receipt','Journal','Credit Note')}
    _,credits=_evidence(snapshots,ledger,fy_end)
    if credits.get(source) or credits.get(pair['link']['in']):
        raise ValueError('A related Guest Control credit already exists. Check for duplicate collection.')
