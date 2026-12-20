"""Plain next steps without changing an entry's validation or posting status."""

def next_step(item):
    message=(item.message or '').split('\n',1)[0].casefold()
    if item.status=='Saved':
        return 'Saved. Review GST details in Tally; do not post this bill again.' if item.parsed.get('gst_review_required') else 'Saved. Refresh the monthly check to see the updated totals.'
    if item.status=='Duplicate':return 'Already in Tally. No additional entry is needed.'
    if item.status=='Zero-value bill':return 'All source amounts are zero. Keep this as a source record; no Sales or payment entry is needed.'
    if 'e-invoice details' in message:return 'Open e-Invoice details. Confirm the actual buyer billing address, locality and PIN; keep the hotel Place of Supply separate. Then prepare again. Do not repost an existing bill.'
    if item.status=='Ready':return 'Review the amounts, mark checked, then save. Sales and Receipts are separate vouchers.'
    if 'issued folio tax review required' in message:return 'Choose Edit / rectify bill to compare the issued GST with Tally GST and approve this exact bill calculation, edit the source, or leave it pending.'
    if 'checkout remains in guest clearing' in message:return 'For a room transfer, identify the destination room and final checkout bill. Keep it pending while the guest is in house; do not record a payment Receipt.'
    if 'pending by your choice' in message:return 'Kept pending as requested. Updated source reports require another check and your review before saving.'
    if 'checkout settlement needs review' in message or 'incomplete checkout source' in message:return 'Attach the complete guest folio or corrected GSTR including restaurant charges, then check again. Keep staff contribution non-taxable. Do not put the missing checkout balance into RoundOff.'
    if 'ids tax check:' in message:return 'Correct or confirm this room tariff tax treatment in IDS, export GSTR again, then Check with Tally. If already saved, correct the existing voucher; do not post it again.'
    if 'original pos bill' in message and 'already recorded as sales in tally' in message:return 'Review the existing restaurant Sales and reconcile this checkout with the guest folio and room clearing. Keep the original entry; do not record its food sales or tax again.'
    if 'cannot read tally' in message or 'connection' in message:return 'Open the correct company at Gateway of Tally, then Check with Tally again. Check uncertain saves before retrying.'
    if 'common party' in message or 'dated tally buyer gst' in message or 'buyer gst details differ' in message:return 'Compare the invoice buyer with the Tally customer account. For a dedicated buyer, check its dated registration and GSTIN; Common party is only for a deliberately shared account. Keep the confirmed invoice buyer details, then prepare again.'
    if 'map the existing' in message or 'map the gstr' in message:return 'Open Ledger settings and match the stated revenue or tax account to the correct existing Tally ledger, then prepare again.'
    if 'settlement account' in message or 'unknown' in message or 'map the ids xml ledger' in message:return 'Open Customers to identify a customer account. For revenue or payment accounts, open Ledger settings. Then Check with Tally again.'
    if 'missing or repeated' in message or 'no original pos' in message or 'no unique full' in message or ('original pos' in message and 'missing' in message):return 'Export IDS XML including this bill and its original room-charge POS bills. Attach the updated XML with GSTR, then check again.'
    if 'signed hotel revenue' in message or 'residual after advances' in message:return 'Review the complete original folio, signed revenue and advance allocations. Keep this bill pending until its full Sales and tax treatment is verified.'
    if 'mixed' in message or 'partial receipt' in message:return 'Review each split payment. For a confirmed gateway collection, choose its treatment under Ledger settings > Collection accounts, save matches and check again. Keep genuine credit and earlier advances classified separately.'
    if 'inherited or non-taxable gst rates' in message:return 'In Tally, set explicit taxable GST rate details (Specify Details Here) on the stated sales ledger, then Check with Tally again.'
    if 'tally tax would require roundoff' in message:return 'Compare CGST and SGST on the invoice with the calculated amounts. Confirm the tax split before approving RoundOff for this bill.'
    if 'roundoff' in message or 'rounding' in message:return 'Check the bill total and RoundOff ledger in Ledger settings, then check again.'
    if 'registered buyer differs from the payment ledger' in message:return 'Enter this POS invoice manually in Tally with the actual registered buyer details and separate payment account, then check again.'
    if 'marks the buyer unregistered' in message or 'buyer confirmation' in message or 'pos credit held:' in message:return 'Open Correct bill data to update the GSTR buyer details to match the registered Tally debtor, or confirm payer-only treatment, then check again.'
    if 'gst differs' in message or 'cgst' in message or 'sgst' in message or 'tax' in message:return 'The tax figures need checking against IDS. Keep the source amounts visible; do not hide a tax difference in RoundOff.'
    if 'credit, transfer or refund' in message:return 'This is a credit or transfer bill. Confirm the customer and its settlement before entry; it is not a cash collection.'
    if any(reason in message for reason in ('already exists','already saved','already in tally','existing voucher','count it twice')):return 'Open View comparison and inspect the existing Tally bill before continuing. Do not create it again.'
    return 'Read the reason below and check this bill against the source files. Other ready bills can be reviewed and saved.'


def visible_in_filter(item, choice):
    if choice=='Ready':return item.status=='Ready'
    if choice=='Needs attention':return item.status in ('Needs correction','Failed','Not processed') or bool(item.parsed.get('gst_review_required'))
    if choice=='Saved / already entered':return item.status in ('Saved','Duplicate')
    return True
