"""Hotel settlement evidence derived from original XML, checked against GSTR."""
from collections import Counter, defaultdict
from copy import deepcopy
from decimal import Decimal
from functools import lru_cache
from pathlib import Path
from typing import NamedTuple
import hashlib
import json
import re
from room_postings import POS_ROOM_OUTLETS


def registration_state(gstin):
    # GST State codes: https://nagalandtax.nic.in/docs/GST/Statistics/GST_State_Code_List.pdf
    # Retired codes 25 and 28 require review rather than a current-state guess.
    names={1:'Jammu & Kashmir',2:'Himachal Pradesh',3:'Punjab',4:'Chandigarh',5:'Uttarakhand',6:'Haryana',7:'Delhi',8:'Rajasthan',9:'Uttar Pradesh',10:'Bihar',11:'Sikkim',12:'Arunachal Pradesh',13:'Nagaland',14:'Manipur',15:'Mizoram',16:'Tripura',17:'Meghalaya',18:'Assam',19:'West Bengal',20:'Jharkhand',21:'Odisha',22:'Chhattisgarh',23:'Madhya Pradesh',24:'Gujarat',26:'Dadra & Nagar Haveli and Daman & Diu',27:'Maharashtra',29:'Karnataka',30:'Goa',31:'Lakshadweep',32:'Kerala',33:'Tamil Nadu',34:'Puducherry',35:'Andaman & Nicobar Islands',36:'Telangana',37:'Andhra Pradesh',38:'Ladakh'}
    state=names.get(int(gstin[:2])) if gstin[:2].isdigit() else None
    if not state:raise ValueError('Confirm the buyer registration State: unsupported GSTIN State code.')
    return state


def reviewed_checkout(mappings, reference, day, gstr_hash, xml_hash):
    review = mappings.get('checkout_reviews', {}).get(reference, {})
    if (review.get('date'), review.get('gstr_sha256'), review.get('xml_sha256')) == (day, gstr_hash, xml_hash):
        return review
    return {}


def xml_hotel_controls(path,profile,mappings,gstr=None):
    from ids_native_xml import read_ids_xml
    from collection_summary import _ledger_categories,RECEIVED
    native=read_ids_xml(path)
    gstr_hash = hashlib.sha256(Path(gstr).read_bytes()).hexdigest() if gstr and mappings.get('checkout_reviews') else ''
    aliases=mappings.get('native_ledger_aliases',{})
    known=set(profile.get('ledgers',[]));parties=set(profile.get('parties',[]))
    rooms=set(mappings.get('room_advance_ledgers',[]))
    revenue=set(mappings.get('revenue',{}).values())|set(mappings.get('revenue_defaults',{}).values())
    nonsettlement=revenue|set(mappings.get('taxes',{}).values())|set(mappings.get('discount_ledgers',[]))|{mappings.get('roundoff','')}
    categories=_ledger_categories(mappings);bills=[]
    for v in native['vouchers']:
        if 'FMBIL' not in v['reference']:continue
        values=defaultdict(Decimal)
        for ledger,value in v['ledger_amounts'].items():values[aliases.get(ledger,ledger)]+=Decimal(value)
        errors=list(v['issues']);settlements=[]
        for ledger,value in values.items():
            if value>=0 or ledger in rooms|nonsettlement:continue
            if ledger==mappings.get('sales_clearing_ledger'):
                errors.append('Checkout remains in guest clearing: '+ledger+'. Confirm whether this is a room transfer, unpaid guest balance or an actual collection. For a room transfer, identify the destination room and bill; do not create a payment Receipt.');continue
            if ledger not in known or ledger not in parties:
                errors.append('Confirm the XML settlement account: '+ledger);continue
            category=categories.get(ledger)
            settlements.append({'raw_description':ledger,'xml_ledger':ledger,'xml_category':'Collection' if category in RECEIVED else 'Credit','amount':str(-value),'source_rows':[v['ordinal']]})
        # IDS can use two aliases of the same room account for original POS
        # clearing credits and an applied-advance debit. Keep their gross legs.
        room_lines=[Decimal(line['amount'])for line in v.get('ledger_lines',[])if aliases.get(line['ledger'],line['ledger'])in rooms]
        advance=-sum((min(value,Decimal(0))for value in room_lines),Decimal(0))if room_lines else-sum((min(value,Decimal(0))for key,value in values.items()if key in rooms),Decimal(0))
        review = reviewed_checkout(mappings, v['reference'], v['date'], gstr_hash, native['sha256']) if gstr_hash else {}
        if review.get('revenue_adjustment') and advance == Decimal(review['revenue_adjustment']):
            advance = Decimal(0)
        bills.append({'full_reference':v['reference'],'short_bill':v['reference'],'date':v['date'],'valid':not errors,'errors':errors,'sheet':'IDS XML','source_rows':[v['ordinal']],
            'amounts':{'net_amount':str(sum((Decimal(s['amount']) for s in settlements),Decimal(0))),'advances':str(-advance),'cgst':str(values[mappings.get('taxes',{}).get('CGST')]),'sgst':str(values[mappings.get('taxes',{}).get('SGST')]),'paidout':'0','vat':'0','others':'0'},'settlements':settlements})
    return {'valid':not any(native['repairs'].values()),'source':str(path),'source_kind':'verified_xml','bills':bills}


def reviewed_tax_rows(gstr,reference,day):
    """Bind inclusive-tax rounding to the saved, exact source correction."""
    if not gstr:return set()
    try:
        path=Path(gstr);expected_hash=None
        for _ in range(20):
            audit=json.loads((path.parent/'correction-audit.json').read_text(encoding='utf-8'))
            source=audit['sources_after']['sales'];actual_hash=hashlib.sha256(path.read_bytes()).hexdigest()
            if (Path(source['path']).resolve()!=path.resolve()or source['sha256']!=actual_hash
                or expected_hash is not None and expected_hash!=actual_hash):return set()
            if audit.get('reference')==reference and audit.get('date')==day:break
            # An audited buyer-only copy preserves this earlier tax decision.
            if not audit.get('numeric_values_unchanged'):return set()
            before=audit['sources_before']['sales'];path=Path(before['path']);expected_hash=before['sha256']
        else:return set()
        changed=defaultdict(set)
        for c in audit['changes']:
            if c['file']=='GSTR' and not c.get('derived'):
                changed[(c['sheet'],c['row'])].add(c['field'])
        return {key for key,fields in changed.items()if {'gstrate','taxablevalueofinvoice','cgst','sgstutgst'}<=fields}
    except (OSError,ValueError,KeyError,TypeError):return set()


def _pos_component(row):
    from excel_import import _string
    outlet=_string(row.get('outletcode')).upper()
    short=_string(row.get('outletref'))
    if short.endswith('.0'):
        short=short[:-2]
    if outlet not in POS_ROOM_OUTLETS or not short.isascii() or not short.isdigit() or not int(short):
        raise ValueError('A room-charge row has no original POS bill reference.')
    return 'PS'+outlet+str(int(short)).zfill(7)


def room_link_index(records):
    """Index all standalone bills and every checkout claiming a POS component."""
    from excel_import import _string
    references=set()
    owners=defaultdict(set)
    for row in records:
        ref=_string(row.get('invoicenumber'))
        references.add(ref)
        if _string(row.get('modulecode')).upper()=='FOM' and _string(row.get('submodule')).upper()=='BIL':
            try:
                component=_pos_component(row)
            except ValueError:
                continue
            owners[component].add(ref)
    return references,owners


class _RoomCharge(NamedTuple):
    net_sales: Decimal
    roundoff: Decimal
    total: Decimal


def _rounded_room_charge(voucher, amounts, expected, mappings, source_base):
    """Prove one original room charge using its recorded sales, tax and room debit."""
    rooms = set(mappings.get('room_advance_ledgers', []))
    rounding = mappings.get('roundoff')
    fixed = (set(mappings.get('taxes', {}).values()) | set(mappings.get('service_charge_ledgers', []))) - {''}
    sales = set(mappings.get('revenue', {}).values()) | set(mappings.get('revenue_defaults', {}).values())
    sales -= fixed | rooms | {rounding, ''} | set(mappings.get('discount_ledgers', []))
    aliases = mappings.get('native_ledger_aliases', {})
    lines = [(aliases.get(row['ledger'], row['ledger']), Decimal(row['amount']))
             for row in voucher.get('ledger_lines', [])]
    allowed = rooms | sales | fixed | {rounding}
    if not lines or any(value and (key not in allowed or key in rooms and value > 0
                                   or key in sales | fixed and value < 0) for key, value in lines):
        return None
    if any(expected.get(key, 0) != amounts.get(key, 0) for key in fixed):
        return None
    net = sum((expected.get(key, 0) for key in sales), Decimal(0))
    service = sum((expected.get(key, 0) for key in mappings.get('service_charge_ledgers', [])), Decimal(0))
    if net <= 0 or net + service != source_base or net != sum(amounts.get(key, 0) for key in sales):
        return None
    recorded = amounts.get(rounding, Decimal(0))
    charge = -sum(amounts.get(key, 0) for key in rooms)
    if charge != net + sum(expected.get(key, 0) for key in fixed) + recorded:
        return None
    return _RoomCharge(net, recorded, charge)


def split_room_rounding(controls, checkout, mappings, payment, rounding):
    """Check when part of the POS round-off is already in checkout room clearing."""
    parts = controls.get('rounded_room_charges', [])
    if len(parts) < 2 or not rounding or abs(rounding) > 1:
        return False
    if sum(part.total for part in parts) != payment or sum(part.roundoff for part in parts) != rounding:
        return False
    rooms = set(mappings.get('room_advance_ledgers', []))
    aliases = mappings.get('native_ledger_aliases', {})
    clearing = []
    received = Decimal(0)
    fixed = controls['room_charge_tax_and_service']
    accounts = defaultdict(Decimal)
    for line in checkout.get('ledger_lines', []):
        key = aliases.get(line['ledger'], line['ledger'])
        value = Decimal(line['amount'])
        accounts[key] += value
        if key in rooms and value:
            if value < 0:
                return False
            clearing.append(value)
        elif key in fixed:
            if value < 0:
                return False
        elif key not in rooms and key != mappings['roundoff']:
            if value > 0:
                return False
            received -= value
    if received != payment or any(accounts[key] != amount for key, amount in fixed.items()):
        return False
    # Each room credit must be its original net sale, or that same sale with
    # its own recorded round-off. Identical components retain their count.
    candidates = defaultdict(set)
    expected = Counter((part.net_sales, part.roundoff) for part in parts)
    for net, recorded in expected:
        candidates[net].add((net, recorded))
        candidates[net + recorded].add((net, recorded))
    matched = Counter()
    for value in clearing:
        if len(candidates[value]) != 1:
            return False
        matched[next(iter(candidates[value]))] += 1
    carried = sum(clearing) - sum(part.net_sales for part in parts)
    return matched == expected and carried + accounts[mappings['roundoff']] == rounding


def room_link_evidence(records,all_records,native,mappings,reference,day,snapshot=None,warnings=None,reversals=None,rounding_controls=None,gstr=None,link_index=None):
    """Prove room links without treating the original POS as a taxable sale.

    GSTR supplies the checkout revenue/GST. Original XML POS revenue/tax are
    diagnostic only; identity, room debit, balance and duplicate controls remain.
    """
    from excel_import import _string,_amount,_revenue_keys
    def require(ok,message):
        if not ok:raise ValueError(message)
    approved_tax_rows=None
    groups=defaultdict(list)
    for row in records:
        if _string(row.get('outletcode')).upper() not in POS_ROOM_OUTLETS:continue
        if any(_amount(row.get(k)) for k in ('taxablevalueofinvoice','cgst','sgstutgst','igst','cessamount','othertaxes')):
            component=_pos_component(row)
            require('FMBIL' in reference,'Hotel invoice prefix is not recognized.')
            groups[component].append(row)
    require(bool(groups),'No original POS bill references for these room charges.')
    aliases=mappings.get('native_ledger_aliases',{});rooms=set(mappings.get('room_advance_ledgers',[]))
    revenues=set(mappings.get('revenue',{}).values())|set(mappings.get('revenue_defaults',{}).values())|set(mappings.get('discount_ledgers',[]))
    taxes=mappings.get('taxes',{});rounding=mappings.get('roundoff');total_round=Decimal(0);inclusive_adjustment=Decimal(0)
    posted={str(v.get(k,'')) for v in (snapshot or {}).get('vouchers',[]) if not v.get('cancelled') and not v.get('optional') for k in ('reference','voucher_number')}
    from pos_reversals import reversal_for,room_source
    context=(snapshot or{}).get('_pos_original_snapshot',snapshot or{})
    credits=context.get('_pos_credit_snapshot',{})
    component_match=all(_string(r.get('outletcode')).upper() in POS_ROOM_OUTLETS or not any(_amount(r.get(k))for k in('taxablevalueofinvoice','cgst','sgstutgst','igst','cessamount','othertaxes'))for r in records)
    only_pos_charges=component_match
    rounded_charges=[]
    tax_and_service={key:Decimal(0) for key in (set(taxes.values())|set(mappings.get('service_charge_ledgers',[])))-{''}}
    references,owners=link_index if link_index is not None else room_link_index(all_records)
    for component,rr in groups.items():
        ref=reference.split('FMBIL')[0]+component
        reversal=reversal_for(ref,day,context,credits,mappings)if credits else None
        require(ref not in posted or reversal,'Original POS bill '+ref+' is already in Tally. Review it before consolidating the hotel bill.')
        require(ref not in references,'POS bill '+ref+' is also a separate GSTR invoice; do not count it twice.')
        require(not owners.get(component,set())-{reference},'POS bill '+ref+' is linked to another hotel invoice.')
        found=[v for v in native['vouchers'] if v['reference']==ref]
        if not found and reversal:found=[room_source(ref,reversal)]
        require(len(found)==1,'Original POS bill '+ref+' is missing or repeated in the XML.')
        v=found[0];require(not v['issues'],'Original POS bill '+ref+' has XML accounting errors.')
        require(v['date']<=day and v['date'][:4]==day[:4],'Original POS date needs review: '+ref)
        a=defaultdict(Decimal)
        for k,value in v['ledger_amounts'].items():a[aliases.get(k,k)]+=Decimal(value)
        require(sum(a.values(),Decimal(0))==0,'Original POS does not balance: '+ref)
        require(any(a[k]<0 for k in rooms) and all(a[k]<=0 for k in rooms),'Original POS is not a room-charge debit: '+ref)
        allowed=rooms|revenues|set(taxes.values())|{rounding}
        # Original POS credit-side sales labels are reference data only. An
        # unknown debit could be another payment/refund, so it remains blocked.
        require(not any(value<0 for k,value in a.items()if k not in allowed),'An original POS debit account needs classification: '+ref)
        payments=set(mappings.get('settlement',{}).values())|{mappings.get('sales_clearing_ledger','')}
        require(not any(value>0 for k,value in a.items()if k in payments and k not in revenues|set(taxes.values())),'An original POS contains a payment/customer credit rather than a pure room posting: '+ref)
        if any(value>0 for k,value in a.items()if k not in allowed)and warnings is not None:
            warnings.append('Original POS credit labels are reference only for '+ref+'. GSTR supplies the checkout sales ledger and GST; no XML sales ledger is created.')
        for head,column in (('CGST','cgst'),('SGST','sgstutgst'),('IGST','igst'),('CESS','cessamount'),('Other Taxes','othertaxes')):
            if a[taxes.get(head)]!=sum((_amount(r.get(column)) for r in rr),Decimal(0))and warnings is not None:
                warnings.append('Original POS XML '+head+' differs for '+ref+'. Checkout sales/GST use GSTR; the POS is a room link only.')
        source=sum((_amount(r.get('taxablevalueofinvoice'),True) for r in rr),Decimal(0))
        delta=sum((a[k] for k in revenues),Decimal(0))-source
        ro=a[rounding]
        require(abs(ro)<=Decimal('2'),'Original POS recorded rounding needs review: '+ref)
        if delta and warnings is not None:
            warnings.append('Original POS XML net revenue differs for '+ref+'. It is not added as another sale.')
        expected=defaultdict(Decimal)
        for row in rr:
            value=_amount(row.get('taxablevalueofinvoice'),True)
            if value:
                detail,group=_revenue_keys(row)
                account=mappings.get('revenue',{}).get(detail)or mappings.get('revenue_defaults',{}).get(group)
                if not account:component_match=False
                else:expected[account]+=value
        for head,column in (('CGST','cgst'),('SGST','sgstutgst'),('IGST','igst'),('CESS','cessamount'),('Other Taxes','othertaxes')):
            value=sum((_amount(row.get(column))for row in rr),Decimal(0))
            if value:
                if not taxes.get(head):component_match=False
                else:expected[taxes[head]]+=value
        if rounding_controls is not None and only_pos_charges and not reversal and all(_amount(r.get('taxablevalueofinvoice'),True)>=0 for r in rr):
            rounded=_rounded_room_charge(v,a,expected,mappings,source)
            if rounded is not None:
                rounded_charges.append(rounded)
                for account in tax_and_service:tax_and_service[account]+=expected.get(account,0)
        original_controls={k:value for k,value in a.items()if value and k not in rooms|{rounding}}
        discount_accounts = set(mappings.get('discount_ledgers', []))
        discount_entries = set(original_controls) & discount_accounts
        taxable_revenue = (set(original_controls) & revenues) - discount_accounts - set(mappings.get('service_charge_ledgers', []))
        # A linked POS with one sales account can prove the same net GSTR
        # revenue when its XML records the discount as a separate debit.
        if not reversal and len(taxable_revenue) == 1 and discount_entries:
            account = next(iter(taxable_revenue))
            discounts = [original_controls[key] for key in discount_entries]
            net = original_controls[account] + sum(discounts)
            if all(value < 0 for value in discounts) and net > 0 and net == expected.get(account):
                original_controls[account] = net
                for key in discount_entries:
                    del original_controls[key]
        if original_controls!={k:value for k,value in expected.items()if value}:
            # An inclusive-price tax correction may redistribute revenue and GST
            # while retaining the recorded component gross to a single paise.
            difference=sum(original_controls.values(),Decimal(0))-sum(expected.values(),Decimal(0))
            tax_accounts=set(taxes.values())
            old_tax=sum((value for account,value in original_controls.items()if account in tax_accounts),Decimal(0))
            new_tax=sum((value for account,value in expected.items()if account in tax_accounts),Decimal(0))
            known_accounts=revenues|tax_accounts
            inclusive=(not reversal and set(original_controls)<=known_accounts and set(expected)<=known_accounts
                       and all(value>=0 for value in original_controls.values())
                       and all(value>=0 for value in expected.values())
                       and new_tax!=old_tax and abs(difference)<=Decimal('.01'))
            if inclusive:
                if approved_tax_rows is None:
                    approved_tax_rows=reviewed_tax_rows(gstr,reference,day)
                inclusive=any((r.get('_sheet'),r.get('_row')) in approved_tax_rows for r in rr)
            if inclusive:inclusive_adjustment+=difference
            else:component_match=False
        # Only the actual XML rounding ledger can support a rounding control.
        # A revenue/GST difference must never be reclassified as RoundOff.
        total_round+=ro
        if reversal:
            if reversals is not None:reversals[ref]=deepcopy(reversal)
            if warnings is not None:warnings.append('Original restaurant bill '+ref+' was fully reversed by Credit Note '+(reversal['credit_note'].get('reference')or reversal['credit_note'].get('voucher_number',''))+'. The checkout is reviewed once from GSTR; no new Credit Note is created.')
    if rounding_controls is not None:
        rounding_controls['all_linked_source_amounts_match']=component_match
        rounding_controls['inclusive_tax_rounding_adjustment']=inclusive_adjustment
        if rounded_charges and len(rounded_charges)==len(groups):
            rounding_controls['rounded_room_charges']=rounded_charges
            rounding_controls['room_charge_tax_and_service']=tax_and_service
    return sorted(reference.split('FMBIL')[0]+component for component in groups),total_round


def add_proof(item,gstr,xml,mappings,room_context=None):
    proof={'gstr_path':str(gstr),'xml_path':str(xml),'gstr_sha256':hashlib.sha256(Path(gstr).read_bytes()).hexdigest(),'xml_sha256':hashlib.sha256(Path(xml).read_bytes()).hexdigest(),'mappings':deepcopy(mappings)}
    if room_context:proof['room_reversal_context']=deepcopy(room_context)
    item.draft['xml_hotel_proof']=proof
    item.parsed['xml_hotel_proof']=deepcopy(proof)


def compound_roundoff_amount(draft,ledger):
    """Read the exact signed RoundOff after source validation, if applicable."""
    from core import _decimal
    control=draft.get('compound_room_roundoff')
    if not isinstance(control,dict)or control.get('ledger')!=ledger:return None
    try:
        entries=[e for e in draft['entries']if e.get('ledger')==ledger]
        if len(entries)!=1 or entries[0].get('is_party')is not False:return None
        amount=_decimal(entries[0].get('credit',''))-_decimal(entries[0].get('debit',''))
        return amount if abs(amount)>1 and amount==_decimal(control['amount']) else None
    except (KeyError,ValueError,TypeError,AttributeError):return None


def verify_existing_compound_rounding(comparison,gstr,xml,profile,mappings,snapshot,tax_masters=None):
    """Recognise saved compound RoundOff only by reconstructing source accounting."""
    from excel_import import prepare_excel
    from hotel_sales import prepare_hotel_sales
    from sales_receipts import accounting_amounts
    heads=('revenue','service_charges','taxable','igst','cess','other_taxes')
    candidates=[]
    for row in comparison.get('rows',[]):
        tally=row.get('tally')or{};diff=row.get('differences',{})
        if row.get('module','').upper()=='FOM'and row.get('outlet','').upper()=='BIL'and abs(Decimal(str(tally.get('roundoff','0'))))>1:
            if row.get('source_issues')or row.get('source_duplicate')or row.get('unclassified_ledgers'):continue
            if not all(diff.get(k)is not None and Decimal(str(diff[k]))==0 for k in heads):continue
            exact_tax=all(diff.get(k)is not None and Decimal(str(diff[k]))==0 for k in('cgst','sgst'))
            exact_round=diff.get('gross')is not None and Decimal(str(diff['gross']))==Decimal(str(tally['roundoff']))
            if exact_tax and exact_round or tax_masters is not None:candidates.append(row)
    if not candidates:return
    items=prepare_excel(gstr,profile,mappings)
    for row in candidates:
        ref,day=row['invoice'],row['date'];source=[i for i in items if i.kind=='Sales'and i.draft.get('reference')==ref and i.draft.get('date')==day]
        saved=[v for v in snapshot.get('vouchers',[])if not v.get('cancelled')and not v.get('optional')and ref in{v.get('reference'),v.get('voucher_number')}]
        if len(source)!=1 or len(saved)!=1 or saved[0]['date']!=day:continue
        comp={'company':profile['company'],'rows':[dict(deepcopy(row),status='Missing in Tally')]}
        others=deepcopy(snapshot);others['vouchers']=[v for v in others.get('vouchers',[])if ref not in{v.get('reference'),v.get('voucher_number')}]
        prepared=prepare_hotel_sales(source,comp,profile,mappings,None,xml,others,attach_proof=tax_masters is not None)
        expected=[i.draft for i in prepared if i.kind=='Sales'and i.status=='Ready']
        if expected:
            from advance_adjustments import split_sales_draft
            expected=[split_sales_draft(d,profile,mappings)[0]for d in expected]
        calculation=None
        if len(expected)==1 and tax_masters is not None:
            from sales_tax_policy import adjust_sales
            try:
                expected=[adjust_sales(expected[0],profile,tax_masters,mappings)]
                calculation=expected[0]['tally_tax_proof']['calculation']
            except (ValueError,KeyError,TypeError,ArithmeticError):continue
        if len(expected)!=1 or accounting_amounts(saved[0]['entries'],True)!=accounting_amounts(expected[0]['entries']):continue
        if calculation is not None:
            saved_gst=saved[0]
            if not(saved_gst.get('gst_included')is True and saved_gst.get('gst_uncertain')is False and saved_gst.get('gst_excluded')is False):continue
            row['tally_tax_retained']=calculation
        row['gross_control_verified']=True
        row['gross_control_source']={'path':str(xml),'sha256':hashlib.sha256(Path(xml).read_bytes()).hexdigest(),'basis':'Exact reconstructed GSTR Sales and original POS compound RoundOff'}
        row.setdefault('reasons',[]).append(
            'The saved entry matches the original POS compound RoundOff and dated Tally tax calculation.'
            if calculation is not None else
            'The saved RoundOff is exactly supported by the original POS components; GSTR revenue and GST are unchanged.')


def _proof_hash(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


# A posting review alternates the full, split-advance and tax-validation
# profiles. Keep their independently checked targets for the same workbook.
@lru_cache(maxsize=4)
def _checked_hotel_batch(gstr_path,xml_path,gstr_sha256,xml_sha256,profile_json,mappings_json,room_context_json='{}'):
    """Reconstruct source targets once per exact report/profile/mapping context."""
    from excel_import import prepare_excel
    from reconciliation import _source_invoices
    from hotel_sales import prepare_hotel_sales
    def unchanged():
        if _proof_hash(gstr_path)!=gstr_sha256 or _proof_hash(xml_path)!=xml_sha256:
            raise ValueError('Source changed during checking. Check again.')
    unchanged()
    profile=json.loads(profile_json);mappings=json.loads(mappings_json)
    sources=_source_invoices(gstr_path)
    comparison={'company':profile['company'],'rows':[dict(source,status='Missing in Tally',source={k:str(v)for k,v in source['_values'].items()})for source in sources]}
    items=prepare_excel(gstr_path,profile,mappings)
    context=json.loads(room_context_json)
    expected=prepare_hotel_sales(items,comparison,profile,mappings,None,xml_path,sales_snapshot=context or None,attach_proof=False)
    source_by=defaultdict(list);targets=defaultdict(list)
    for source in sources:source_by[source['invoice']].append(source)
    for item in expected:
        if item.status=='Ready':
            ref=item.draft.get('linked_sales_reference')if item.kind=='Receipt'else item.draft.get('reference')
            targets[ref].append(deepcopy(item.draft))
    unchanged()
    return {ref:(rows[0]['date'],tuple(targets[ref]))for ref,rows in source_by.items()if len(rows)==1}


def _checked_hotel_targets(gstr_path,xml_path,gstr_sha256,xml_sha256,reference,profile_json,mappings_json,room_context_json='{}'):
    batch=_checked_hotel_batch(gstr_path,xml_path,gstr_sha256,xml_sha256,profile_json,mappings_json,room_context_json)
    if reference not in batch:raise ValueError('The original full invoice number and date must be unique.')
    day,targets=batch[reference]
    if not targets:raise ValueError('This bill no longer passes the XML/GSTR checks.')
    return day,targets


_checked_hotel_targets.cache_clear=_checked_hotel_batch.cache_clear
_checked_hotel_targets.cache_info=_checked_hotel_batch.cache_info


def validate_xml_hotel_proof(draft,profile):
    """Compare each draft with content-bound source accounting before saving."""
    proof=draft.get('xml_hotel_proof')
    if not proof:return []
    try:
        from sales_receipts import accounting_amounts
        for k in ('gstr','xml'):
            if hashlib.sha256(Path(proof[k+'_path']).read_bytes()).hexdigest()!=proof[k+'_sha256']:raise ValueError('The original '+k.upper()+' file changed. Check the batch again.')
        ref=draft.get('linked_sales_reference') if draft['kind']=='Receipt' else draft['reference']
        review=proof['mappings'].get('folio_roundoff_reviews',{}).get(ref)
        if review and hashlib.sha256(Path(review['path']).read_bytes()).hexdigest()!=review['folio_sha256']:
            raise ValueError('The reviewed IDS folio changed. Compare the original bill again.')
        source_day,expected=_checked_hotel_targets(str(Path(proof['gstr_path']).resolve()),str(Path(proof['xml_path']).resolve()),
            proof['gstr_sha256'],proof['xml_sha256'],ref,
            json.dumps(profile,sort_keys=True,ensure_ascii=False,separators=(',',':')),
            json.dumps(proof['mappings'],sort_keys=True,ensure_ascii=False,separators=(',',':')),
            json.dumps(proof.get('room_reversal_context',{}),sort_keys=True,ensure_ascii=False,separators=(',',':')))
        if source_day!=draft['date']:raise ValueError('The original full invoice number and date must be unique.')
        matches=[deepcopy(target)for target in expected if target['kind']==draft['kind']and target['reference']==draft['reference']]
        if len(matches)!=1:raise ValueError('This bill no longer passes the XML/GSTR checks.')
        target=matches[0]
        for key in ('party','total','date','reference','narration','buyer_name','buyer_state','buyer_country','party_gstin','place_of_supply','gst_registration_type','linked_sales_reference','partial_collection','advance_applied_ledger','advance_applied_amount'):
            if draft.get(key,'')!=target.get(key,''):raise ValueError('Keep the checked XML/GSTR '+key.replace('_',' ')+'. Recheck after changes.')
        if draft.get('checkout_pair')!=target.get('checkout_pair'):raise ValueError('Keep the verified guest transfer attached to the checkout.')
        if draft.get('checkout_pair'):
            from checkout_allocation import validate_link
            validate_link(draft['checkout_pair'])
        if draft.get('consolidated_pos_references',[])!=target.get('consolidated_pos_references',[]):raise ValueError('Keep every original POS bill reference for duplicate checking.')
        if draft.get('pos_reversal_proof')!=target.get('pos_reversal_proof'):raise ValueError('The original restaurant Credit Note evidence changed. Check the batch again.')
        if draft.get('native_roundoff_amount')!=target.get('native_roundoff_amount'):raise ValueError('Recorded IDS RoundOff changed. Prepare again.')
        if draft.get('compound_room_roundoff')!=target.get('compound_room_roundoff'):raise ValueError('Keep the exact recorded compound Room RoundOff. Check the batch again.')
        if accounting_amounts(draft['entries'])!=accounting_amounts(target['entries']):raise ValueError('Amounts differ from the checked XML settlements and GSTR revenue/GST.')
        for k in ('gstr','xml'):
            if hashlib.sha256(Path(proof[k+'_path']).read_bytes()).hexdigest()!=proof[k+'_sha256']:raise ValueError('Source changed during checking. Check again.')
        return []
    except (OSError,ValueError,KeyError,TypeError,ArithmeticError) as e:return [str(e)]
