"""Read-only bill settlement and original advance collection controls.

Credit sales, room transfers and advance applications are not new collections.
Receipt totals cover uniquely linked invoices and validated original advances,
not a bank statement or a complete cash-book reconciliation.
SPDX-License-Identifier: MIT
"""
from collections import Counter, defaultdict
from datetime import date
from decimal import Decimal
import re


CATEGORIES=('Cash','UPI','Card','Gateway','Credit','Other','Room transfer','Advance applied','Uncollected')
RECEIVED=('Cash','UPI','Card','Gateway')
ZERO=Decimal('0')


def _money(value):return format(Decimal(str(value)).quantize(Decimal('.01')),'.2f')


def _short(value):
    match=re.search(r'(\d+)$',str(value or ''))
    return str(int(match.group(1)))if match else''


def _mode_category(mode,description=''):
    mode=str(mode or'').strip().upper();description=str(description or'').strip().upper()
    if mode=='GATEWAY':return 'Gateway'
    if mode in('CAS','CASH'):return 'Cash'
    if mode in('UPI','BHIM','GPAY','PHONEPE','PAYTM'):return 'UPI'
    if mode in('VISA','MASTERCARD','MASTER','RUPAY','AMEX','CARD','DC','CC'):return 'Card'
    if mode=='CRD':return 'UPI'if re.search(r'\bUPI\b',description)else'Card'
    if mode in('CMP','COM','CREDIT'):return 'Credit'
    if mode in('GST','ROOM'):return 'Room transfer'
    return 'Other'


def _ledger_categories(mappings):
    values=defaultdict(set)
    for mode,ledger in mappings.get('settlement',{}).items():
        if ledger:values[ledger].add(_mode_category(mode.split(' / ')[0]))
    for ledger,category in mappings.get('collection_ledger_categories',{}).items():
        if category in CATEGORIES:values[ledger]={category}
    for ledger in mappings.get('room_advance_ledgers',[]):values[ledger].add('Advance applied')
    return {ledger:next(iter(categories))if len(categories)==1 else'Other'for ledger,categories in values.items()}


def _advance_collections(native_report,sales_snapshot,receipt_snapshot,mappings,source_identities,inside,used_vouchers):
    """Validate original advance receipts independently of invoice settlements.

    IDS labels these daily payment/advance pairs as Sales. Their strict identity
    and accounting are required here; no voucher is created or reclassified.
    """
    controls={'native_available':native_report is not None,'accepted_vouchers':0,'matched_vouchers':0,'pending_vouchers':0,'excluded_vouchers':0}
    result={'rows':[],'excluded':[],'attention':[],'controls':controls}
    if native_report is None:return result
    categories=_ledger_categories(mappings)
    aliases=mappings.get('native_ledger_aliases',{})
    advance_ledgers=set(mappings.get('room_advance_ledgers',[]))
    source=list(native_report.get('vouchers',[]))
    identities=Counter((r.get('reference',''),r.get('date',''))for r in source)

    def entries_map(entries,native=False):
        values=defaultdict(lambda:ZERO)
        for ledger,raw in entries.items():
            amount=Decimal(str(raw))
            if not amount.is_finite():raise ValueError('Non-finite accounting amount.')
            target=aliases.get(ledger,ledger)if native else ledger
            values[target]+=amount
        return {ledger:amount for ledger,amount in values.items()if amount}

    def payment_amounts(entries):
        values=defaultdict(lambda:ZERO)
        for ledger,amount in entries.items():
            category=categories.get(ledger)
            if amount<0 and category in RECEIVED:values[category]-=amount
        return dict(values)

    def validate(entries):
        if not entries or sum(entries.values(),ZERO):return 'Advance accounting does not balance.'
        payment=False;advance=False
        for ledger,amount in entries.items():
            if amount<0 and categories.get(ledger)in RECEIVED:payment=True
            elif amount>0 and ledger in advance_ledgers:advance=True
            else:return 'Advance must contain only known payment debits and a room advance credit; GST, revenue, refunds and unknown ledgers are excluded.'
        return ''if payment and advance else'Advance needs both payment debits and a room advance credit.'

    def exclude(row,payments,reason):
        result['excluded'].append({'invoice':row.get('reference',''),'date':row.get('date',''),'payment_amounts':{c:_money(v)for c,v in payments.items()},'reason':reason})
        result['attention'].append(str(row.get('reference',''))+': '+reason)
        controls['excluded_vouchers']+=1

    for row in source:
        ref,day=row.get('reference',''),row.get('date','')
        if not inside(day)or(ref,day)in source_identities:continue
        match=re.fullmatch(r'S-ROOM ADVANCE\(FOM\)([0-9]{6})',ref)
        try:entries=entries_map(row.get('ledger_amounts',{}),True)
        except (ValueError,TypeError,ArithmeticError):
            if match:exclude(row,{},'Invalid advance accounting amounts.')
            continue
        payments=payment_amounts(entries)
        if not match:
            if payments:exclude(row,payments,'Source-only payment control has no GSTR invoice match and is not a validated new room advance; excluded from collection totals.')
            continue
        reason=''
        try:
            if date.fromisoformat(day).strftime('%d%m%y')!=match.group(1):reason='Advance reference date differs from its voucher date.'
        except ValueError:reason='Advance voucher date is invalid.'
        if identities[(ref,day)]!=1:reason='Repeated advance reference/date; no copy is included.'
        issues=[str(issue)for issue in row.get('issues',[])if issue!='The XML narration is blank.']
        if row.get('cancelled')or row.get('optional')or issues:reason='Advance XML needs review: '+'; '.join(issues or['Cancelled or optional voucher.'])
        reason=reason or validate(entries)
        if reason:exclude(row,payments,reason);continue

        candidates=[]
        for snapshot in(sales_snapshot,receipt_snapshot):
            for voucher in snapshot.get('vouchers',[]):
                if voucher.get('cancelled')or voucher.get('optional')or voucher.get('date')!=day:continue
                refs={voucher.get('reference',''),voucher.get('voucher_number','')}
                if ref in refs or'IDS-RCPT-'+ref in refs:candidates.append(voucher)
        tally_entries={};problem=False;note='New room advance received; kept separate from advances applied to invoices.'
        status='Advance receipt pending in Tally'
        if len(candidates)>1:
            problem=True;note+=' Multiple active Tally vouchers use this advance reference; their amounts are excluded.'
        elif candidates:
            candidate=candidates[0]
            if id(candidate)in used_vouchers:
                problem=True;note+=' This Tally voucher is already counted as a bill settlement; excluded here to avoid double counting.'
            else:
                try:
                    actual=defaultdict(lambda:ZERO)
                    for e in candidate.get('entries',[]):actual[e.get('ledger','')]+=Decimal(str(e['amount']))
                    actual=entries_map(actual)
                    error=validate(actual)
                    if error:raise ValueError(error)
                    tally_entries=actual
                    if tally_entries==entries:status='Matched'
                    else:
                        status='Difference';problem=True;note+=' Referenced Tally advance accounting differs from IDS; actual payment amounts are shown for checking.'
                except (ValueError,TypeError,KeyError,ArithmeticError):
                    problem=True;note+=' Referenced Tally voucher is not valid payment/advance-only accounting; excluded from the advance Tally totals.'
        tally_payments=payment_amounts(tally_entries)
        controls['accepted_vouchers']+=1
        controls['matched_vouchers'if status=='Matched'else'pending_vouchers']+=1
        if problem:result['attention'].append(ref+': '+note)
        for category in sorted(set(payments)|set(tally_payments)):
            ledgers={ledger for ledger in set(entries)|set(tally_entries)if categories.get(ledger)==category}
            result['rows'].append({'invoice':ref,'date':day,'category':category,'source_amount':payments.get(category,ZERO),'tally_amount':tally_payments.get(category,ZERO),'source_known':True,'tally_known':True,'ledgers':ledgers,'notes':[note],'problem':problem,'collection_type':'New advance','status_override':status if not problem or status=='Difference'else'Needs checking'})
    return result


def _advance_applications(journal_snapshot,sales_index,source_index,mappings,inside):
    """Accept only a unique, balanced advance-only Journal for one exact bill."""
    prefix='IDS-ADV-APPLY-';rooms=set(mappings.get('room_advance_ledgers',[]))
    candidates=defaultdict(list);accepted={};rows=[];attention=[]
    for journal in(journal_snapshot or{}).get('vouchers',[]):
        if journal.get('cancelled')or journal.get('optional'):continue
        references={str(journal.get(k,'')).strip()for k in('reference','voucher_number')}
        linked={r[len(prefix):]for r in references if r.startswith(prefix)}
        if not linked:continue
        if len(linked)!=1:
            attention.append('Advance Journal has conflicting linked bill references; excluded.');continue
        ref=next(iter(linked));candidates[ref].append(journal)
    for ref,journals in candidates.items():
        journal=journals[0];day=journal.get('date','');key=(ref,day)
        if not inside(day):continue
        try:
            if len(journals)!=1:raise ValueError('multiple active advance Journals use this bill reference')
            sales=sales_index.get(key,[])
            if len(source_index.get(key,[]))!=1 or len(sales)!=1:raise ValueError('no unique GSTR bill and Sales match the full reference and date')
            if source_index[key][0].get('source_duplicate'):raise ValueError('the GSTR bill identity is repeated')
            if journal.get('kind','Journal')!='Journal':raise ValueError('the linked voucher is not a Journal')
            sale=sales[0];party=sale.get('party','')
            if not party or party in rooms:raise ValueError('the Sales customer is not separate from Room Advance')
            source_values=defaultdict(lambda:ZERO);values=defaultdict(lambda:ZERO)
            for entry in sale.get('entries',[]):source_values[entry.get('ledger','')]+=Decimal(str(entry['amount']))
            for entry in journal.get('entries',[]):values[entry.get('ledger','')]+=Decimal(str(entry['amount']))
            if any(not amount.is_finite()for amount in list(source_values.values())+list(values.values())):raise ValueError('invalid accounting amount')
            if any(entry.get('ledger')in rooms and Decimal(str(entry['amount']))<0 for entry in sale.get('entries',[])):raise ValueError('the advance is already debited directly in Sales')
            values={ledger:amount for ledger,amount in values.items()if amount}
            debits={ledger:-amount for ledger,amount in values.items()if ledger in rooms and amount<0}
            applied=sum(debits.values(),ZERO)
            if not applied or sum(values.values(),ZERO)or values.get(party)!=applied:raise ValueError('the advance debit and customer credit do not balance')
            if set(values)!=set(debits)|{party}:raise ValueError('the Journal contains accounts other than advance debits and the Sales customer credit')
            if source_values[party]>=0 or applied>-source_values[party]:raise ValueError('the advance exceeds the Sales customer debit')
            record={'invoice':ref,'date':day,'reference':journal.get('reference',''),'voucher_number':journal.get('voucher_number',''),
                    'master_id':journal.get('master_id',''),'party':party,'total':_money(applied),
                    'advance_ledgers':sorted(debits),'status':'Saved advance adjustment Journal'}
            accepted[key]={'amount':applied,'party':party,'record':record};rows.append(record)
        except (ValueError,KeyError,TypeError,ArithmeticError)as error:
            attention.append(ref+': advance Journal excluded: '+str(error)+'.')
    return accepted,rows,attention


def build_collection_summary(comparison,sales_snapshot,receipt_snapshot,mappings,revenue_info=None,settlement_path='',period=None,native_report=None,journal_snapshot=None,collection_reviews=None):
    """Return JSON-safe linked source/tally collection controls, without writes.

    ``totals`` contains each named category and its source/tally/difference.
    ``rows`` are one invoice/date/category, ``daily`` aggregates the same scope.
    A Credit amount is the amount charged on credit, not a verified outstanding
    debtor balance. Missing payment evidence remains unknown, rather than cash.
    """
    mappings=mappings or{};period=period or comparison.get('period',{})
    start,end=period.get('from',''),period.get('to','')
    inside=lambda day:bool(day)and(not start or start<=day)and(not end or day<=end)
    company=comparison.get('company')or sales_snapshot.get('company')or receipt_snapshot.get('company')
    for snapshot in(sales_snapshot,receipt_snapshot,journal_snapshot or{}):
        if company and snapshot.get('company')and snapshot['company']!=company:raise ValueError('Collection company differs from the invoice comparison.')
    scope=[r for r in comparison.get('rows',[])if inside(r.get('date',''))]
    source_index=defaultdict(list)
    for r in scope:source_index[(r.get('invoice',''),r['date'])].append(r)
    source_by_ref=defaultdict(list)
    for key,matches in source_index.items():
        if len(matches)==1:source_by_ref[key[0]].append(key)
    ledger_cats=_ledger_categories(mappings)
    from collection_reviews import checked_reviews
    reviewed,reviewed_controls,review_notes,review_attention=checked_reviews(collection_reviews,comparison,sales_snapshot,receipt_snapshot,native_report,ledger_cats,period)
    receipt_attention=[]
    sales_index=defaultdict(list)
    for s in sales_snapshot.get('vouchers',[]):
        if s.get('cancelled')or s.get('optional')or not inside(s.get('date','')):continue
        for ref in {s.get('reference',''),s.get('voucher_number','')}-{''}:sales_index[(ref,s['date'])].append(s)
    receipt_index=defaultdict(list)
    for r in receipt_snapshot.get('vouchers',[]):
        if r.get('cancelled')or r.get('optional')or not inside(r.get('date','')):continue
        linked_refs={ref for ref in {r.get('reference',''),r.get('voucher_number','')}-{''}if ref.startswith('IDS-RCPT-')}
        if len(linked_refs)>1:
            receipt_attention.append('Receipt has conflicting linked invoice references; excluded from collection totals.');continue
        for ref in {r.get('reference',''),r.get('voucher_number','')}-{''}:
            if ref.startswith('IDS-RCPT-'):
                keys=source_by_ref.get(ref[9:],[])
                if len(keys)==1 and r['date']>=keys[0][1]:receipt_index[keys[0]].append(r)
                else:
                    receipt_index[(ref[9:],r['date'])].append(r)
                    if not ref[9:].startswith('S-ROOM ADVANCE(FOM)'):
                        receipt_attention.append(ref+': Receipt is earlier than its bill or has no unique source bill in this month; check the original invoice. It is excluded from linked collection totals.')
    # Short bill numbers are join keys only. No full identifier is manufactured.
    fom=defaultdict(list)
    for r in scope:
        if r.get('module','').upper()=='FOM'and r.get('outlet','').upper()=='BIL':fom[(_short(r['invoice']),r['date'])].append(r)
    hotel_index=defaultdict(list);hotel_full_index=defaultdict(list)
    xml_hotels=bool(revenue_info and revenue_info.get('source_kind')=='verified_xml')
    if revenue_info:
        for bill in revenue_info.get('bills',[]):
            if inside(bill.get('date','')):
                hotel_index[(_short(bill['short_bill']),bill['date'])].append(bill)
                if xml_hotels:hotel_full_index[(bill.get('full_reference',''),bill['date'])].append(bill)
    native_index=defaultdict(list)
    for bill in(native_report or{}).get('vouchers',[]):
        native_index[(bill.get('reference',''),bill.get('date',''))].append(bill)
    settlement_index=defaultdict(list);room_transfers=[]
    if settlement_path:
        from excel_import import _settlements,_sheet_rows
        payments,_=_settlements(_sheet_rows(settlement_path))
        for bill in payments:
            if not inside(bill.get('date',''))or bill.get('classification')=='void':continue
            key=(str(bill.get('outlet','')).upper(),_short(bill['short_bill']),bill['date'])
            settlement_index[key].append(bill)
            if bill.get('classification')=='room_transfer':room_transfers.append(bill)
    ledger_cats=_ledger_categories(mappings)
    from reconciliation import _Classifier,_configuration
    classifier=_Classifier(sales_snapshot,_configuration({},mappings))
    clearing=mappings.get('sales_clearing_ledger','')
    grouped={};attention=review_attention+receipt_attention;seen_receipts=set();source_missing=[];used_vouchers=set()
    applied_by_invoice,application_rows,application_attention=_advance_applications(journal_snapshot,sales_index,source_index,mappings,inside)
    attention.extend(application_attention)
    cleared_by_invoice=defaultdict(lambda:ZERO)
    receipt_problems=set()
    configured_allocations=mappings.get('receipt_allocations',{})
    source_by_ref=defaultdict(list)
    for key,matches in source_index.items():
        if len(matches)==1:source_by_ref[key[0]].append(key)
    for receipt_key,linked in receipt_index.items():
        if len(linked)!=1:continue
        receipt=linked[0]
        # Reduce only the exact customer/clearing credit in balanced collection
        # accounting. A customer GSTIN does not turn an already-paid bill into
        # outstanding credit. Invalid receipts still show their review warning.
        entries=receipt.get('entries',[]);credits=[e for e in entries if Decimal(str(e['amount']))>0]
        if sum((Decimal(str(e['amount']))for e in entries),ZERO)or len(credits)!=1 or any(ledger_cats.get(e['ledger'])not in RECEIVED for e in entries if Decimal(str(e['amount']))<0):
            receipt_problems.add(id(receipt));attention.append(str(receipt.get('reference'))+': Receipt accounting needs review; no customer debit was cleared.');continue
        customer=credits[0]['ledger'];credit=Decimal(str(credits[0]['amount']))
        linked_sales=sales_index.get(receipt_key,[])
        if len(linked_sales)==1 and customer!=linked_sales[0].get('party'):
            receipt_problems.add(id(receipt));attention.append(str(receipt.get('reference'))+': Receipt credits a different customer from its linked Sales; no customer debit was cleared.');continue
        allocations=configured_allocations.get(receipt.get('reference',''))
        if receipt_key in reviewed:allocations=None
        if isinstance(allocations,dict)and receipt_key not in source_index and not any(ref in source_by_ref for ref in allocations):
            continue
        if allocations:
            try:
                checked={ref:Decimal(str(amount))for ref,amount in allocations.items()}
                if any(not amount.is_finite()or amount<=0 or len(source_by_ref[ref])!=1 for ref,amount in checked.items())or sum(checked.values(),ZERO)!=credit:raise ValueError
                for ref,amount in checked.items():cleared_by_invoice[(source_by_ref[ref][0],customer)]+=amount
            except (ValueError,TypeError,AttributeError,ArithmeticError):
                attention.append(str(receipt.get('reference'))+': reviewed multi-bill receipt allocation is invalid; clearing left for review.')
        else:cleared_by_invoice[(receipt_key,customer)]+=credit
    def add(ref,day,category,source=None,tally=None,ledger='',note='',problem=False,source_day=None,tally_day=None):
        key=(ref,day,category)
        row=grouped.setdefault(key,{'invoice':ref,'date':day,'category':category,'source_amount':ZERO,'tally_amount':ZERO,'source_known':False,'tally_known':False,'ledgers':set(),'notes':[],'problem':False,'collection_type':'Bill settlement','source_dates':{},'tally_dates':{}})
        if source is not None:
            row['source_amount']+=Decimal(str(source));row['source_known']=True
            keyday=source_day or day;row['source_dates'][keyday]=row['source_dates'].get(keyday,ZERO)+Decimal(str(source))
        if tally is not None:
            row['tally_amount']+=Decimal(str(tally));row['tally_known']=True
            keyday=tally_day or day;row['tally_dates'][keyday]=row['tally_dates'].get(keyday,ZERO)+Decimal(str(tally))
        if ledger:row['ledgers'].add(ledger)
        if note and note not in row['notes']:row['notes'].append(note)
        row['problem']|=problem
    def source_payments(ref,day,payments,errors):
        for p in payments:
            value=p.get('amount');description=p.get('raw_description',p.get('description',''))
            if value is None:
                attention.append(ref+': source settlement amount is missing.');continue
            amount=Decimal(str(value));category=_mode_category(p.get('mode'),description)
            if xml_hotels and p.get('xml_ledger'):
                ledger=p['xml_ledger'];category=ledger_cats.get(ledger)
                if p.get('xml_category')=='Collection':
                    category=category if category in RECEIVED else'Other'
                elif p.get('xml_category')=='Credit':
                    category='Credit'if category in(None,'Credit')else'Other'
                else:category='Other'
            else:ledger=p.get('ledger','')
            if not amount:continue
            if amount<0:category='Other'
            add(ref,day,category,source=amount,ledger=ledger,note=description,problem=bool(errors)or category=='Other')
            if errors:add(ref,day,category,note='Source control needs review: '+'; '.join(errors[:3]),problem=True)
    def pos_credit_control(ref,day,source):
        """Display a strict original credit control without preparing a voucher."""
        if native_report is None or any(native_report.get('repairs',{}).values()):return False
        candidates=native_index.get((ref,day),[])
        if len(candidates)!=1:return False
        original=candidates[0]
        if original.get('issues')or original.get('cancelled')or original.get('optional'):return False
        aliases=mappings.get('native_ledger_aliases',{});values=defaultdict(lambda:ZERO)
        try:
            for ledger,raw in original.get('ledger_amounts',{}).items():
                value=Decimal(str(raw))
                if not value.is_finite():return False
                values[aliases.get(ledger,ledger)]+=value
        except (ValueError,TypeError,ArithmeticError):return False
        if not values or sum(values.values(),ZERO):return False
        revenue=set(mappings.get('revenue',{}).values())|set(mappings.get('revenue_defaults',{}).values())|set(mappings.get('service_charge_ledgers',[]))
        taxes=set(mappings.get('taxes',{}).values());discounts=set(mappings.get('discount_ledgers',[]));rounding=mappings.get('roundoff','')
        excluded=set(mappings.get('room_advance_ledgers',[]))|{clearing}
        credits={}
        for ledger,value in values.items():
            if not value:continue
            if ledger in excluded:return False
            category=ledger_cats.get(ledger)
            if value<0 and(category=='Credit'or'sundrydebtors'in classifier.ancestry(ledger)[0]):
                if ledger in revenue|taxes|discounts|{rounding}or category in RECEIVED:return False
                credits[ledger]=-value
            elif value>0 and ledger in revenue|taxes:pass
            elif value<0 and ledger in discounts:pass
            elif ledger==rounding and abs(value)<=Decimal('1'):pass
            else:return False
        if not credits:return False
        total=sum(credits.values(),ZERO)
        checked_row=source_index[(ref,day)][0];diffs=checked_row.get('differences',{})
        heads=('revenue','taxable','service_charges','cgst','sgst','igst','cess','other_taxes')
        saved=sales_index.get((ref,day),[])
        verified=len(saved)==1 and not checked_row.get('source_issues')and all(diffs.get(k)is not None and Decimal(str(diffs[k]))==0 for k in heads)
        verified=verified and diffs.get('gross')is not None and Decimal(str(diffs['gross']))==values[rounding]
        note=('Saved credit Sales matches GSTR revenue/GST and the original XML debtor amount. 'if verified else'IDS XML credit control only; posting remains for review. ')+'Credit is not money received.'
        gross=source.get('gross')
        if gross is not None and total!=Decimal(str(gross)):
            note+=(' Proven XML bill rounding is '+_money(total-Decimal(str(gross)))+'.'if verified else' XML credit '+_money(total)+' differs from GSTR invoice '+_money(gross)+'; confirm discounts, tax and bill rounding.')
        for ledger,amount in credits.items():add(ref,day,'Credit',source=amount,ledger=ledger,note=note,problem=not verified)
        return True
    for key,matches in source_index.items():
        ref,day=key
        if len(matches)!=1:
            attention.append(ref+': repeated source invoice/date; excluded from collection totals.');continue
        row=matches[0]
        if row.get('source_duplicate'):
            attention.append(ref+': duplicate source identity; excluded from collection totals.');continue
        amounts=row.get('source')or{}
        if amounts and all(value is not None and Decimal(str(value))==0 for value in amounts.values()):continue
        got_source=False
        if key in reviewed:
            for payment in reviewed[key]['payments']:
                add(ref,day,payment['category'],source=payment['amount'],ledger=payment['ledger'],source_day=payment['collection_date'],note=reviewed[key]['note'])
            got_source=True
        elif row.get('module','').upper()=='POS':
            payment=row.get('payment')
            if payment:
                source_payments(ref,day,payment.get('payments',[]),payment.get('errors',[]));got_source=True
            elif settlement_path:
                bills=settlement_index.get((row.get('outlet','').upper(),_short(ref),day),[])
                if len(bills)==1:
                    source_payments(ref,day,bills[0]['payments'],bills[0].get('errors',[]));got_source=True
                elif len(bills)>1:attention.append(ref+': more than one matching payment bill; excluded source collection.')
            if not got_source:got_source=pos_credit_control(ref,day,amounts)
        elif row.get('module','').upper()=='FOM'and row.get('outlet','').upper()=='BIL':
            hk=(_short(ref),day);bills=hotel_full_index.get(key,[])if xml_hotels else hotel_index.get(hk,[])
            unique_source=len(bills)==1 and(xml_hotels or len(fom[hk])==1)
            if xml_hotels and unique_source:
                originals=native_index.get(key,[])
                if len(originals)!=1 or originals[0].get('cancelled')or originals[0].get('optional')or originals[0].get('issues'):
                    attention.append(ref+': XML hotel control is missing, repeated, cancelled, optional or invalid; source settlement excluded.')
                    unique_source=False
                elif not revenue_info.get('valid',False)or not bills[0].get('valid',False)or bills[0].get('errors'):
                    attention.append(ref+': XML hotel accounting or file repairs need review; source settlement excluded.')
                    unique_source=False
            if unique_source:
                b=bills[0];control_errors=list(b.get('errors',[]))
                if not revenue_info.get('valid',False):control_errors.append('The bill-wise report independent controls are not valid.')
                source_payments(ref,day,b.get('settlements',[]),control_errors);got_source=True
                advance=(b.get('amounts')or{}).get('advances')
                if advance is not None and Decimal(str(advance)):
                    applied=-Decimal(str(advance))
                    add(ref,day,'Advance applied'if applied>=0 else'Other',source=applied,note='Advance applied to this bill; not a new receipt in this period.',problem=applied<0 or not b.get('valid',False)or not revenue_info.get('valid',False))
            elif bills:attention.append(ref+': ambiguous or invalid hotel settlement; excluded source collection.')
        if not got_source:source_missing.append(ref)
        matches=sales_index.get(key,[])
        linked=receipt_index.get(key,[])
        if len(matches)>1:
            attention.append(ref+': multiple active Sales; excluded Tally accounting.');continue
        if len(linked)>1:
            attention.append(ref+': multiple linked Receipts; excluded those Receipt amounts.')
            linked=[]
        if matches:
            sale=matches[0];debits={};used_vouchers.add(id(sale))
            for e in sale.get('entries',[]):
                amount=Decimal(str(e['amount']))
                if amount<0:debits[e['ledger']]=debits.get(e['ledger'],ZERO)-amount
            direct_collection=False
            application=applied_by_invoice.get(key)
            if application:
                applied=application['amount'];party=application['party']
                debits[party]-=applied
                add(ref,day,'Advance applied',tally=applied,ledger=', '.join(application['record']['advance_ledgers']),
                    note='Separate Journal '+str(application['record']['voucher_number']or application['record']['reference'])+' applies the earlier advance; no new collection.')
            for ledger,amount in debits.items():
                if not amount:continue
                category=ledger_cats.get(ledger)
                if ledger==clearing:
                    # The clearing debit becomes collected only through its Receipt.
                    cleared=cleared_by_invoice.get((key,ledger),ZERO)
                    if amount-cleared:add(ref,day,'Uncollected',tally=amount-cleared,ledger=ledger,note='Clearing debit less linked Receipt credit; payment evidence may be missing.',problem=amount<cleared)
                    continue
                if category in RECEIVED:direct_collection=True
                if category is None and(ledger==sale.get('party')or'sundrydebtors'in classifier.ancestry(ledger)[0]):category='Credit'
                if category=='Credit':
                    source_credit=grouped.get((ref,day,'Credit'),{})
                    cleared=cleared_by_invoice.get((key,ledger),ZERO)
                    # Mixed checkout credit excludes the collection on that
                    # same bill. A later collection of an all-credit invoice
                    # must not rewrite its original credit-sale control.
                    source_collection=sum((grouped.get((ref,day,c),{}).get('source_amount',ZERO)for c in RECEIVED),ZERO)
                    mixed=(cleared>0 and source_collection==cleared
                           and len(linked)==1 and linked[0]['date']==day
                           and amount-cleared==source_credit.get('source_amount')
                           and not any(ledger_cats.get(k)in RECEIVED for k in debits))
                    if not source_credit.get('source_known')or mixed:
                        amount-=cleared
                        if not amount:continue
                if category:
                    add(ref,day,category,tally=amount,ledger=ledger,problem=category=='Other'or amount<0)
            if direct_collection and linked:
                attention.append(ref+': collection already inside Sales and a linked Receipt exists. Receipt excluded to avoid double counting.');linked=[]
        elif linked:
            attention.append(ref+': Receipt has no uniquely linked Sales; excluded from collections.');linked=[]
        for receipt in linked:
            receipt_id=receipt.get('guid')or receipt.get('master_id')or(ref,day)
            if receipt_id in seen_receipts:continue
            seen_receipts.add(receipt_id)
            used_vouchers.add(id(receipt))
            for e in receipt.get('entries',[]):
                amount=Decimal(str(e['amount']));ledger=e.get('ledger','')
                if amount<0 and ledger!=clearing:
                    category=ledger_cats.get(ledger,'Other')
                    add(ref,day,category,tally=-amount,ledger=ledger,problem=category not in RECEIVED or id(receipt)in receipt_problems,tally_day=receipt['date'],note='Linked Receipt voucher '+str(receipt.get('voucher_number',''))+'; collected '+receipt['date']+('. Bill dated '+day+'.'if receipt['date']!=day else''))
    scoped_pos={(r.get('outlet','').upper(),_short(r['invoice']),r['date'])for r in scope if r.get('module','').upper()=='POS'}
    for bill in room_transfers:
        bk=(str(bill.get('outlet','')).upper(),_short(bill['short_bill']),bill['date'])
        if bk in scoped_pos:continue
        label='POS '+str(bill.get('outlet',''))+' bill '+str(bill['short_bill'])
        if len(settlement_index[bk])!=1:
            attention.append(label+': repeated room-transfer source; excluded.');continue
        if bill.get('net')is not None:add(label,bill['date'],'Room transfer',source=bill['net'],note='Supporting POS room transfer; not an additional GSTR invoice or cash collection.',problem=bool(bill.get('errors')))
    advances=_advance_collections(native_report,sales_snapshot,receipt_snapshot,mappings,set(source_index)|reviewed_controls,inside,used_vouchers)
    for row in advances['rows']:grouped[(row['invoice'],row['date'],row['category'])]=row
    attention.extend(advances['attention'])
    def empty_totals():return {category:{'source_amount':ZERO,'tally_amount':ZERO,'bills':set(),'review_bills':set()}for category in CATEGORIES}
    rows=[];totals=empty_totals();daily={};invoice_totals=empty_totals();advance_totals=empty_totals();invoice_daily={};advance_daily={}
    for key,row in sorted(grouped.items(),key=lambda pair:(pair[0][1],pair[0][0],pair[0][2])):
        difference=row['tally_amount']-row['source_amount']
        if row.get('status_override'):status=row['status_override']
        elif row['category']=='Uncollected':status='Collection pending'if row['tally_amount']>0 else'Check clearing'
        elif row['problem']:status='Needs checking'
        elif row['category']=='Room transfer':status='Transfer only — not a collection'
        elif not row['source_known']:status='Source details missing'
        elif not row['tally_known']:status='Not in linked Tally entries'
        else:status='Matched'if not difference else'Difference'
        is_advance=row.get('collection_type')=='New advance'
        for total_set,daily_set in((totals,daily),(advance_totals,advance_daily)if is_advance else(invoice_totals,invoice_daily)):
            t=total_set[row['category']];t['source_amount']+=row['source_amount'];t['tally_amount']+=row['tally_amount'];t['bills'].add(row['invoice'])
            if status not in('Matched','Transfer only — not a collection'):t['review_bills'].add(row['invoice'])
            for field,dates in(('source_amount',row.get('source_dates',{row['date']:row['source_amount']})),('tally_amount',row.get('tally_dates',{row['date']:row['tally_amount']}))):
                for dayvalue,amount in dates.items():
                    day=daily_set.setdefault(dayvalue,{c:{'source_amount':ZERO,'tally_amount':ZERO}for c in CATEGORIES})
                    day[row['category']][field]+=amount
        public={k:v for k,v in row.items()if k not in('source_dates','tally_dates')}
        rows.append({**public,'collection_dates':sorted(row.get('tally_dates',{})),'source_amount':_money(row['source_amount'])if row['source_known']else None,'tally_amount':_money(row['tally_amount'])if row['tally_known']else None,'difference':_money(difference)if row['source_known']and row['tally_known']else None,'ledger':', '.join(sorted(row['ledgers'])),'ledgers':sorted(row['ledgers']),'status':status})
    for total_set in(totals,invoice_totals,advance_totals):
        for category,t in total_set.items():
            t.update(source_amount=_money(t['source_amount']),tally_amount=_money(t['tally_amount']),difference=_money(t['tally_amount']-t['source_amount']),bills=len(t['bills']),review_bills=len(t['review_bills']))
            if category=='Room transfer':t['difference']=None
    def format_daily(values):return {day:{category:{key:_money(value)for key,value in amounts.items()}for category,amounts in categories.items()}for day,categories in values.items()}
    def received(values):return {key:_money(sum((Decimal(values[c][key])for c in RECEIVED),ZERO))for key in('source_amount','tally_amount','difference')}
    daily=format_daily(daily);invoice_daily=format_daily(invoice_daily);advance_daily=format_daily(advance_daily)
    if revenue_info and not revenue_info.get('valid',False):attention.append('Hotel settlement source controls need review; invalid XML controls are excluded and bill-wise amounts retain their review notes.')
    return {'period':period,'totals':totals,'rows':rows,'daily':daily,
            'received_totals':received(totals),
            'invoice_totals':invoice_totals,'invoice_daily':invoice_daily,'invoice_received_totals':received(invoice_totals),
            'advance_receipt_totals':advance_totals,'advance_receipt_daily':advance_daily,'advance_received_totals':received(advance_totals),
            'advance_receipt_controls':advances['controls'],'excluded_native_controls':advances['excluded'],
            'advance_journals':application_rows,
            'source_missing_invoices':sorted(set(source_missing)),
            'reviewed_collection_bills':len(reviewed),'reviewed_collection_notes':list(dict.fromkeys(review_notes)),
            'attention':list(dict.fromkeys(attention)),
            'room_transfer_rows_excluded_from_received':len(room_transfers),
            'notes':['Cash, UPI, Card and Gateway are collections; Credit is an amount charged to a debtor, not money received.',
                     'Room transfers and advance applications are shown separately and are never added to new collections.',
                     'Combined collections include bill settlements plus validated new room advance receipts. Advances applied to bills are never added again.',
                     'Tally totals use uniquely referenced Sales/Receipts and checked advance Journals; this is not a bank statement, complete cash book or verified debtor balance.',
                     'Unmatched POS room transfers and suspicious source-only payment controls are excluded from received totals.']+list(dict.fromkeys(review_notes))}
