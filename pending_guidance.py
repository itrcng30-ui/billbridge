"""Plain explanations and navigation for pending bills. No reads or writes."""
from collections import Counter
import re
from bill_buyer import buyer_issue


GROUPS=(
    ('ready','Ready to review and post'),
    ('customer','Match customer accounts'),
    ('payment','Review split payment accounts'),
    ('settlement','Review room transfer or guest balance'),
    ('revenue','Match sales accounts'),
    ('buyer','Check buyer GST details'),
    ('prior_pos','Review restaurant sales already in Tally'),
    ('pos','Get original restaurant bills'),
    ('rounding','Check bill / payment totals'),
    ('tax','Check source tax'),
    ('manual_buyer','Review registered POS buyer'),
    ('folio','Get complete guest folio'),
    ('saved','Check an existing Tally bill'),
    ('other','Review another source issue'),
)
GROUP_LABELS=dict(GROUPS)


def _match(pattern,text):
    match=re.search(pattern,text,re.I)
    return match.group(1).strip().rstrip('.') if match else ''


def pending_guide(row):
    """Explain the primary hold without changing its status or financial values.

    Source warnings remain available separately. An account is never inferred
    from the customer name or selected by this explanatory function.
    """
    reason=str(row.get('reason')or'')
    lower=reason.casefold()
    guide=dict(group='other',title='This bill needs one more check',
        why='BillBridge could not prove all the information needed to save this bill.',
        steps=['Read the source invoice and the exact check below.',
               'Correct only information confirmed by the invoice or source report.',
               'Choose Check again. A bill becomes ready only after its checks pass.'],
        action='bill',action_label='Review this bill',can_fix_now=False,
        requirement='Source information needs review',account='',mapping_key='')
    if row.get('review_ready')and not row.get('saved')and not row.get('held'):
        guide.update(group='ready',title='This bill is ready for your review',
            why='The current preparation checks passed. This bill has not been saved in Tally.'+(' Its earlier restaurant sale has a verified Credit Note reversal.'if 'fully reversed' in lower else''),
            steps=['Choose Review ready bill below to open the fresh posting preview.',
                   'Check this bill’s accounts, taxes and total against the invoice.',
                   'Approve posting only when the displayed bill is correct. No entry is saved by this review button.'],
            action='posting',action_label='Review ready bill',can_fix_now=True,requirement='Ready for review; posting still needs your approval')
    elif row.get('saved')and row.get('source_buyer_pending')and not row.get('native_gst_pending'):
        guide.update(group='saved',title='Already posted — compare the source buyer',
            why='The current source report and saved voucher name different buyer GST details. This does not by itself mean the saved Tally entry is wrong.',
            steps=['Compare the final invoice with both the current source report and saved voucher.',
                   'Correct the record that disagrees with the invoice. An OTA tag alone does not change the buyer or GSTIN.',
                   'Choose Check again. Keep the existing voucher identity; do not post another Sales entry.'],
            action='bill',action_label='Compare existing bill and source',requirement='Confirm which buyer record matches the final invoice')
    elif row.get('saved'):
        guide.update(group='saved',title='This bill is already in Tally',
            why='The existing voucher needs a check. Another Sales entry would duplicate the bill.',
            steps=['Open this exact bill in Tally and check the reported GST or amount issue.',
                   'Correct that existing voucher only after verifying the original invoice.',
                   'Return here and choose Check again.'],
            action='bill',action_label='View checked bill details',requirement='Existing Tally voucher needs review')
    elif 'card payment mapping needs review' in lower:
        guide.update(group='payment',title='Check the card collection account',why=reason.splitlines()[0],
            steps=['Compare this payment with the card settlement slip.',
                   'In Fix pending bills choose Use card ledger only if the amount and account agree.',
                   'Use Full editor for a different payment. Save and recheck before posting.'],
            action='bill',action_label='Check payment',can_fix_now=True,requirement='Verify the card account for this bill')
    elif 'issued folio tax review required' in lower:
        guide.update(group='tax',title='Review invoice GST and Tally calculation',
            why='The issued invoice and dated Tally calculation have a small tax difference. The proposed bill total and payment are unchanged.',
            steps=['Open the posting review and select this Sales bill.',
                   'Choose Edit / rectify bill to compare invoice GST, Tally GST and the exact RoundOff. Approve only the treatment you intend to record.',
                   'BillBridge rechecks the approved figures before posting. A changed source, calculation or company requires a new review.'],
            action='posting',action_label='Review tax and RoundOff',can_fix_now=True,requirement='Explicit bill-specific tax treatment')
    elif 'incomplete checkout source' in lower or 'checkout settlement needs review' in lower:
        guide.update(group='folio',title='Reconcile the checkout settlement and room clearing',
            why=reason.split('\n')[0],
            steps=['Keep confirmed non-taxable staff/service contribution at the GSTR amount and zero tax.',
                   'Compare the full guest folio and original restaurant/room-clearing entries with the XML settlement. Saved original XML evidence is retained.',
                   'Reconcile the additional balance, then check again. Payment or room-clearing differences must not become RoundOff.'],
            action='bill',action_label='Review checkout source',requirement='Complete checkout and original restaurant evidence')
    elif 'mixed collection/credit/advance' in lower or 'company-credit settlement is mapped' in lower:
        guide.update(group='payment',title='Review the split payment accounts',
            why=reason.split('\n')[0],
            steps=['Compare each XML debit with the payment receipt and guest folio.',
                   'For a confirmed gateway collection, open Ledger settings and Collection accounts. Choose Gateway, then save matches.',
                   'Keep genuine credit and earlier advances in their respective accounts. Check with Tally again.'],
            action='ledgers',action_label='Review collection accounts',can_fix_now=True,requirement='Confirmed payment or credit treatment')
    elif buyer_issue(reason):
        guide.update(group='buyer',title='Check the buyer on this invoice',
            why='Confirm who was invoiced and the billing details.',
            steps=['Choose Fix buyer.', 'Check the company or guest on the issued invoice, then choose Save buyer.'],
            action='fix_buyer',action_label='Fix buyer',can_fix_now=True,requirement='')
    elif 'e-invoice details' in lower:
        guide.update(group='buyer',title='Complete the actual buyer billing details',
            why='This registered invoice is missing confirmed billing details, or its hotel Place of Supply needs checking. The paying account does not establish the buyer address.',
            steps=['Open e-Invoice details below.',
                   'Confirm the actual buyer GSTIN, billing address, locality and PIN. Keep the hotel supply State separate from the buyer registration State.',
                   'Save the reviewed settings, then Check again and prepare the posting list. Existing Tally bills are never reposted by this action.'],
            action='einvoice',action_label='Complete e-Invoice details',can_fix_now=True,requirement='Confirmed buyer details and service supply State')
    elif ('original pos bill' in lower and 'already recorded as sales in tally' in lower):
        original=_match(r'original POS bill\s+([^\s]+)\s+is already recorded as Sales in Tally',reason)
        day=_match(r'already recorded as Sales in Tally on\s+(\d{4}-\d{2}-\d{2})',reason)
        guide.update(group='prior_pos',title='The restaurant sale is already in Tally',
            why='The original restaurant bill'+(' '+original if original else'')+' already has its food income and tax recorded in Tally'+(' on '+day if day else'')+'. The checkout needs reconciliation before another sale is saved.',
            steps=['Open the existing restaurant bill in Tally and compare it with this checkout bill and the complete guest folio.',
                   'Have the accountant reconcile the food sales, tax and room clearing already recorded. Keep the original entry.',
                   'Do not record the same food sales or tax again. Choose Check again after the checkout is reconciled.'],
            action='bill',action_label='Review existing restaurant sale',
            requirement='Accountant review of the existing restaurant sale and checkout')
    elif 'map the existing revenue ledger' in lower or 'map the gstr revenue' in lower:
        key=_match(r'(?:Map the existing revenue ledger for|Map the GSTR revenue account[^:]*:)\s*([^\n]+)',reason)
        guide.update(group='revenue',title='Choose the Tally sales account',
            why='This source sales item has no confirmed Tally revenue account.'+(' Item: '+key+'.'if key else''),
            steps=['Open Match sales account below.',
                   'Find '+(key or 'the stated sales item')+' under Revenue groups or Revenue details, and choose its existing Tally Sales ledger.',
                   'Save matches, close settings, then choose Check again.'],
            action='ledgers',action_label='Match sales account',can_fix_now=True,
            requirement='You can match an existing ledger now',mapping_key=key)
    elif ('marks the buyer unregistered' in lower or 'buyer confirmation' in lower
          or 'registered pos buyer must match' in lower or 'pos credit buyer registration' in lower
          or 'buyer correction' in lower):
        guide.update(group='buyer',title='The POS credit buyer and Tally debtor GST details do not agree',
            why='The XML credit bill is charged to a GST-registered Tally customer, while the GSTR report marks the buyer as unregistered or with different buyer details.',
            steps=['Open Check invoice buyer below (or Correct bill data) and compare the GSTR recipient name, GSTIN and registration type with the signed credit bill.',
                   'If the invoice is truly a company B2B bill for that Tally debtor, update the recipient name, GSTIN and Registered Person status in the GSTR working copy, or re-confirm the buyer correction.',
                   'If the Tally debtor is only paying for an unregistered guest, confirm that payer-only treatment. Then choose Check again.'],
            action='bill',action_label='Check invoice buyer',requirement='Verify POS credit buyer GST details or payer-only status')
    elif 'map the ids xml ledger name to an existing account:' in lower:
        account=_match(r'Map the IDS XML ledger name to an existing account:\s*([^\n]+)',reason)
        guide.update(group='customer',title='Match '+account,
            why='This IDS account has no confirmed Tally match. The same match can cover every bill using this account.',
            steps=['Open Match repeated accounts.',
                   'Choose the correct existing Tally account once. If it is missing, create the debtor in Customers first.',
                   'Save the reviewed matches and check all affected bills together. Buyer and tax checks still apply.'],
            action='account_batch',action_label='Match repeated accounts',can_fix_now=True,
            requirement='Confirm the existing account or create the missing debtor',account=account)
    elif ('settlement account' in lower or ('check the xml account ' in lower and 'credit, transfer or refund' not in lower)
          or 'customer debtor before preparing credit sales:' in lower or 'customer ledger needs matching' in lower):
        account=_match(r'Confirm the XML settlement account:\s*([^\n]+)',reason)
        if not account:account=_match(r'customer debtor before preparing credit Sales:\s*([^\n]+)',reason)
        if not account:account=_match(r'Check the XML account\s+([^:\n]+):',reason)
        guide.update(group='customer',title='Match '+(account or 'the customer account'),
            why='The IDS account '+('“'+account+'” 'if account else'')+'is not yet confirmed as a customer/payment account in Tally.',
            steps=['Open Match customer below.',
                   'Select '+(account or 'this IDS customer')+' and choose its correct existing Tally customer ledger. Create a separate customer only if it is actually missing.',
                   'Save the customer match, close the customer screen, then choose Check again.'],
            action='customers',action_label='Match customer',can_fix_now=True,
            requirement='You can identify the correct customer now',account=account)
    elif 'checkout remains in guest clearing' in lower or 'room transfer awaiting checkout' in lower:
        guide.update(group='settlement',title='Confirm the room transfer or guest balance',
            why='The checkout uses the guest clearing account without a confirmed payment method or receiving debtor. This does not prove money was received.',
            steps=['For a room transfer, identify the destination room, guest and final bill, then obtain the matching transfer evidence from IDS.',
                   'For an unpaid balance, confirm the actual debtor. For a paid bill, confirm the payment account and amount.',
                   'Keep the bill pending until the source is complete. Do not add a Receipt for a room transfer or post the same charges on both bills.'],
            action='bill',action_label='Review room transfer / settlement',requirement='Destination room/bill or verified payment details')
    elif 'common party' in lower or 'dated tally buyer gst' in lower or 'buyer gst details differ' in lower:
        guide.update(group='buyer',title='The invoice buyer and Tally account do not agree',
            why='The customer account has different dated GST details from the actual invoice buyer.',
            steps=['Open the buyer details and confirm who the hotel invoice is issued to.',
                   'For a dedicated buyer account, correct its dated registration and GSTIN in Tally. Use the dated Common party setting only when the account is deliberately shared by several buyers.',
                   'Choose Check again after the buyer/account setup is correct. An OTA collection account alone does not identify the invoice buyer.'],
            action='bill',action_label='Check invoice buyer',requirement='Verify the buyer and dated Tally account setting')
    elif ('original pos' in lower and ('missing' in lower or 'no original' in lower))or 'no original pos bill reference' in lower:
        guide.update(group='pos',title='The original restaurant bill is missing',
            why='This checkout includes a restaurant charge moved to the room, but its original full POS bill and date are not proved by the attached XML.',
            steps=['Export IDS XML containing the original restaurant bill and the checkout bill. The restaurant bill may be from September.',
                   'Attach the complete XML using Attach source reports below. Keep the same full bill numbers and dates.',
                   'Choose Check again. Do not add the restaurant charge a second time.'],
            action='reports',action_label='Attach source reports',requirement='Needs original POS bill / date from IDS')
    elif 'registered buyer differs from the payment ledger' in lower or 'registered or unknown buyers need separate buyer' in lower:
        guide.update(group='manual_buyer',title='Keep the registered buyer separate from the payment account',
            why='This POS invoice has a registered buyer, while the payment was collected through a different account. The automatic POS path cannot safely combine them.',
            steps=['Check the original invoice buyer name and GSTIN.',
                   'Have the accountant enter this invoice once in Tally with the actual buyer details and its separate payment account.',
                   'Return here and choose Check again. Do not remove a real buyer GSTIN just to make the bill ready.'],
            action='bill',action_label='View buyer and source bill',requirement='Accountant review of this POS invoice')
    elif 'signed hotel revenue' in lower or 'residual after advances' in lower or 'needs full folio' in lower:
        guide.update(group='folio',title='The complete guest folio is needed',
            why='The export contains a negative adjustment or a remaining amount after advances. It does not prove the complete original sale by itself.',
            steps=['Get the complete guest folio, showing room/restaurant charges, taxes, discounts and advances.',
                   'Have the accountant confirm the full sale and how earlier advances were applied. Do not record a new receipt for old money.',
                   'Attach verified source evidence or enter the approved full invoice once in Tally, then choose Check again.'],
            action='bill',action_label='Review guest folio bill',requirement='Needs the full folio and accountant review')
    elif 'roundoff' in lower or 'rounding' in lower:
        amount=_match(r'Tally tax would require RoundOff\s+([+-]?[\d.,]+)',reason)
        detail=(' The required RoundOff is ₹'+amount+'; only up to ₹1 is allowed.'if amount else'')
        unproved='does not prove' in lower
        guide.update(group='rounding',title='Bill total and payment/advance total need checking',
            why=('The attached XML does not prove this rounding difference.'if unproved else'This difference is outside the allowed ₹1 rounding rule.')+detail,
            steps=['Compare the full invoice total with Cash / UPI / Card / Credit and advances applied.',
                   'Use Review bill totals below to see the source values. Change a report-copy value only if the original invoice proves it is wrong.',
                   'If Tally tax needs more than ₹1 RoundOff, keep this bill pending for the accountant. Do not move the excess into rounding.'],
            action='bill',action_label='Review bill totals',requirement='Verify invoice and payment / advance evidence')
        if amount and 'cgst on source' in lower:
            guide.update(title='Invoice GST and calculated GST differ',
                         why=reason.splitlines()[0],requirement='Verify the tax split on the invoice')
            guide['steps'][0]='Compare CGST and SGST on the original invoice with the source and calculated amounts shown above.'
    elif 'inherited or non-taxable gst rates need review' in lower:
        ledger=_match(r'Inherited or non-taxable GST rates need review for\s*([^\n]+)',reason)
        guide.update(group='tax',title='Set the GST rate on '+(ledger or 'the Tally sales ledger'),
            why='The Tally sales ledger '+('“'+ledger+'” 'if ledger else'')+'uses inherited or non-taxable GST rate details in Tally, so BillBridge cannot verify its dated flat GST rate.',
            steps=['In Tally, open Alter -> Ledger -> '+(ledger or 'the stated sales ledger')+' -> Set/Alter GST Rate Details.',
                   'Choose Specify Details Here, set Taxability to Taxable, and enter the applicable GST rate (for example 18% with 9% CGST and 9% SGST) from the effective date.',
                   'Save the ledger in Tally, then return to BillBridge and choose Check again.'],
            action='ledgers',action_label='Check sales ledger match',can_fix_now=True,
            requirement='Set explicit taxable GST rate details on this sales ledger in Tally',account=ledger)
    elif ('source cgst and sgst differ' in lower or 'taxable value plus taxes' in lower
          or 'invoice headers and net revenue/taxes do not agree' in lower
          or 'invoice total and revenue/gst must agree' in lower
          or 'source tax' in lower or 'ids tax check:' in lower):
        guide.update(group='tax',title='The source tax figures need checking',
            why='The source tax figures do not pass the invoice controls. BillBridge has kept the bill unsaved so an unsupported tax amount is not posted.',
            steps=['Compare CGST, SGST, taxable value and the full bill total with the original invoice.',
                   'Use Check tax figures below. Correct only the verified wrong detail line in a report copy, or re-export the corrected IDS report.',
                   'Choose Check again. Do not hide tax differences in RoundOff.'],
            action='bill',action_label='Check tax figures',requirement='Verify the original tax invoice')
    guide['group_label']=GROUP_LABELS[guide['group']]
    if guide['action']=='fix_buyer':
        guide['group_label']='Add billing address' if buyer_issue(reason)=='address' else 'Choose invoice buyer'
    if guide['group']=='customer'and 'taxable value plus taxes does not equal' in lower:
        guide['steps'].insert(2,'This bill also has a source total mismatch. Compare taxable value plus taxes with the original invoice total; the customer match alone will not clear it.')
    if row.get('held'):
        guide['requirement']='Kept pending by your choice; resolve the issue before releasing it'
    return guide


def pending_groups(rows):
    """Stable group counts for filter choices; never changes the supplied rows."""
    counts=Counter(pending_guide(row)['group']for row in rows)
    return [(key,label,counts[key])for key,label in GROUPS if counts[key]]
