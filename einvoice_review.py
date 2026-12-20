"""Review posted domestic Sales using exact source and Tally buyer identity."""
from collections import Counter, defaultdict
import re
import hashlib
import json

from einvoice_details import agency_room_errors, dispatch_errors, normal, record_errors, saved_dispatch, state_name
from ota_registry import company_index, label_key


REVIEW = 'Review invoice'
BUYER_MISMATCH = 'Source and Tally buyers differ'
OTA_BUYER = 'Confirm OTA invoice buyer'
OTA_PAYER = 'OTA payer out of IRN batch'
ADDRESS = 'Fix buyer details'
DISPATCH = 'Fix hotel dispatch details'
COMPLETE = 'Address checks passed'
B2C = 'Guest / B2C'
IRN = 'IRN recorded'
ZERO = 'Zero-value source'
GROUPS = (ADDRESS, DISPATCH, OTA_BUYER, OTA_PAYER, BUYER_MISMATCH, REVIEW, COMPLETE, IRN, B2C, ZERO)


def pending_irn_group(row):
    if row.get('kind', 'Sales') != 'Sales' or not row.get('irn_pending'):
        return None
    if row.get('source_buyer_pending'):
        return 'buyer'
    if row.get('gst_pending') or row.get('status') == 'Saved — check difference':
        return 'other'
    return 'registered'


def pending_irn_counts(result):
    counts = dict(registered=0, buyer=0, other=0)
    for row in result.get('rows', []):
        group = pending_irn_group(row)
        if group is not None:
            counts[group] += 1
    return counts


def pending_tally_vouchers(result):
    snapshot = result.get('sales_snapshot') or {}
    if not result.get('company') or snapshot.get('company') != result['company'] or 'vouchers' not in snapshot:
        return None
    return [sale for sale in snapshot['vouchers'] if sale.get('kind', 'Sales') == 'Sales'
            and not sale.get('cancelled') and not sale.get('optional')
            and str(sale.get('party_gstin') or '').strip() and not str(sale.get('irn') or '').strip()]


def buyer_confirmation_signature(company,sale,payments):
    """Bind evidence of the billed buyer to one posted voucher and its settlements."""
    fields=('guid','master_id','reference','date','party','buyer_name','party_gstin','gst_registration_type','place_of_supply','entries')
    if not company or any(not sale.get(key) for key in fields) or not payments:return ''
    payment_fields=('category','status','source_amount','tally_amount','ledgers')
    evidence=[{k:p.get(k) for k in payment_fields} for p in payments]
    if any(p['status']!='Matched' for p in evidence):return ''
    content=[company,{k:sale[k] for k in fields},sorted(evidence,key=lambda p:json.dumps(p,sort_keys=True))]
    return hashlib.sha256(json.dumps(content,sort_keys=True,ensure_ascii=False).encode()).hexdigest()


def review_rows(result, expected_local_state='', ota_companies=None, billing_policy=None):
    snapshot = result.get('sales_snapshot', {})
    if snapshot.get('company') != result.get('company') or not result.get('company'):
        raise ValueError('Run Check with Tally for the selected company first.')
    from ota_buyers import OTA_BUYERS
    ota_names = company_index(ota_companies)
    known_ota_gstins = set(OTA_BUYERS.values())
    vouchers = defaultdict(list)
    for voucher in snapshot.get('vouchers', []):
        if voucher.get('cancelled') or voucher.get('optional'):
            continue
        for ref in {voucher.get('reference'), voucher.get('voucher_number')} - {None, ''}:
            vouchers[(ref, voucher.get('date'))].append(voucher)

    payments = defaultdict(list)
    for payment in (result.get('collections') or {}).get('rows', []):
        payments[payment.get('invoice')].append(payment)
    source_rows = [row for row in result.get('rows', []) if row.get('kind') == 'Sales']
    source_keys = Counter((row.get('invoice'), row.get('date')) for row in source_rows)
    reviewed = set()
    for row in source_rows:
        ref, day = row.get('invoice'), row.get('date')
        matches = vouchers[(ref, day)]
        sale = matches[0] if len(matches) == 1 else {}
        if sale:
            reviewed.add(id(sale))
        gstin = str(sale.get('party_gstin') or '').strip().upper()
        ota_buyer = bool(gstin and (label_key(sale.get('buyer_name')) in ota_names or gstin in known_ota_gstins))
        issue = []
        buyer_details_complete = False
        if not matches and row.get('status') == 'Zero-value bill':
            status = ZERO
        elif sale and row.get('source_buyer_pending'):
            status = BUYER_MISMATCH
            issue = ['Compare the actual invoice buyer with the source and saved Tally details before IRN review.']
        elif not sale or source_keys[(ref, day)] != 1 or row.get('gst_pending') or sale.get('gst_uncertain') or sale.get('gst_excluded') or row.get('status') not in (
            'Saved and matched', 'Saved — Tally tax retained', 'Saved — approved adjustment'
        ):
            status = REVIEW
            issue = ['Check the posted voucher, invoice amount or actual GST buyer.']
        elif expected_local_state and state_name(sale.get('place_of_supply')) != state_name(expected_local_state):
            status = REVIEW
            issue = ['Review place of supply before sending. Local sales use '+expected_local_state+'.']
        elif re.fullmatch(r'[0-9a-fA-F]{64}', str(sale.get('irn', ''))):
            status = IRN
        elif sale.get('irn'):
            status, issue = REVIEW, ['Verify this IRN in Tally.']
        elif (not gstin and sale.get('gst_registration_type') == 'Unregistered/Consumer'
              and normal(sale.get('buyer_country')) == 'india'):
            status = B2C
            issue = ['Domestic unregistered guest. A different paying account does not change the buyer.']
        elif (not gstin or sale.get('gst_registration_type') not in ('Regular','Composition','e-Commerce Operator')
              or normal(sale.get('buyer_country')) != 'india'):
            status, issue = REVIEW, ['Check buyer registration and supply type in Tally.']
        else:
            address = sale.get('billing_address') or sale.get('buyer_address') or []
            issue = record_errors(gstin, dict(name=sale.get('buyer_name'), place=sale.get('bill_to_place'),
                state=sale.get('buyer_state'), country=sale.get('buyer_country'), address=address,
                pincode=sale.get('buyer_pincode'), source='Saved Tally voucher', effective_from=day, confirmed=True))
            primary, alternate = sale.get('billing_address'), sale.get('buyer_address')
            if primary and alternate and [normal(v) for v in primary] != [normal(v) for v in alternate]:
                issue.append('The two billing addresses saved in Tally differ. Verify the issued invoice.')
            buyer_details_complete = not issue
            status = COMPLETE if buyer_details_complete else ADDRESS
            if ota_buyer:
                status = OTA_BUYER
                issue.insert(0, 'The OTA GSTIN is saved as the buyer. Check the original invoice. An OTA-booked guest bill uses the guest’s actual buyer details.')
        if sale and gstin and not sale.get('irn'):
            if gstin in (billing_policy or {}).get('ota_payer_gstins', []):
                status = OTA_PAYER
                issue.insert(0, 'The saved GSTIN belongs to an OTA payer. Verify the actual invoice recipient before any buyer correction.')
            buyer = (billing_policy or {}).get('buyers', {}).get(gstin) or {}
            confirmation=(billing_policy or {}).get('confirmed_invoice_buyers',{}).get(sale.get('guid'),{})
            buyer_confirmed=(confirmation.get('source') and confirmation.get('signature')
                             and confirmation['signature']==buyer_confirmation_signature(result['company'],sale,payments[ref]))
            if buyer.get('room_agent_ledger') and not buyer_confirmed:
                agency_issues = agency_room_errors(sale, buyer)
                matches_payment = payments[ref]
                if (len(matches_payment) != 1 or matches_payment[0].get('status') != 'Matched'
                        or matches_payment[0].get('category') != 'Credit'
                        or matches_payment[0].get('ledgers') != [buyer['room_agent_ledger']]):
                    agency_issues.append('Check the invoice recipient and the agency credit settlement for this bill.')
                if agency_issues:
                    issue.extend(agency_issues)
                    if status in (COMPLETE, ADDRESS):
                        status = REVIEW
            dispatch_issues = dispatch_errors(saved_dispatch(sale))
            issue.extend(dispatch_issues)
            if dispatch_issues and status == COMPLETE:
                status = DISPATCH
        yield dict(reference=ref, date=day, buyer=sale.get('buyer_name') or row.get('party',''),
                   gstin=gstin, voucher=sale.get('voucher_number',''), amount=row.get('total'),
                   status=status, issues=issue, sale=sale, buyer_details_complete=buyer_details_complete)
    for sale in pending_tally_vouchers(result) or []:
        if id(sale) in reviewed:
            continue
        yield dict(reference=sale.get('reference') or sale.get('voucher_number', ''), date=sale.get('date', ''),
                   buyer=sale.get('buyer_name', ''), gstin=sale.get('party_gstin', ''), voucher=sale.get('voucher_number', ''),
                   amount='', status=REVIEW, sale=sale, buyer_details_complete=False,
                   issues=['No unique matching source bill. Check the invoice and the selected period.']
                          + dispatch_errors(saved_dispatch(sale)))
