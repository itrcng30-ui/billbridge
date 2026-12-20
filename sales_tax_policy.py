"""Flat local Sales GST from dated Tally ledger masters; source amounts retained.

Only the supported value-based local calculation is prepared. The native GST
readback after saving remains mandatory. No imports are performed here.
"""
from copy import deepcopy
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from collections import Counter
import re
from xml.etree import ElementTree as ET

from core import _decimal, _normal, _money

ZERO=Decimal(0)
MODE='Tally flat local tax'


def source_profile(profile):
    # Validation is read-only. Keep the same context so source reconstruction
    # is shared with preparation rather than rebuilding the entire workbook.
    return profile


def _node(node):
    return [node.tag,(node.text or '').strip(),[_node(child)for child in node]]


def _element(data):
    node=ET.Element(data[0]);node.text=data[1]
    for child in data[2]:node.append(_element(child))
    return node


def read_tax_masters(client,company,names=None):
    from tally_client import _envelope,_text
    filters=''
    if names is not None:
        names=set(names)
        if not names or any(not isinstance(n,str)or not n for n in names):raise ValueError('Confirm the GST ledger names before checking.')
        # Restrict this live read to the proof's ledgers when literal names are
        # safe in TDL. Unusual names retain the complete export and exact check.
        if len(names)<=100 and all(re.fullmatch(r'[A-Za-z0-9 @.%()+/&_-]+',n)for n in names):
            filters=' OR '.join('($Name = "'+name+'")'for name in sorted(names))
    root=client.request(_envelope('BillBridgeSalesTaxMasters','Ledger',
        'Name,Parent,TaxType,GSTDutyHead,GSTApplicable,GSTTypeOfSupply,RoundLimit,RoundType,GSTDETAILS.*',company,filters))
    result=[]
    for ledger in client.read_collection(root).findall('LEDGER'):
        name=_text(ledger,'NAME')or ledger.get('NAME','').strip()
        if not name:raise ValueError('Tally returned an unnamed GST ledger. Check again.')
        result.append({'name':name,'parent':_text(ledger,'PARENT'),'tax_type':_text(ledger,'TAXTYPE'),
            'duty_head':_text(ledger,'GSTDUTYHEAD'),'applicable':_text(ledger,'GSTAPPLICABLE'),
            'supply_type':_text(ledger,'GSTTYPEOFSUPPLY'),
            'round_limit':_text(ledger,'ROUNDLIMIT'),'round_type':_text(ledger,'ROUNDTYPE'),
            'details':[_node(n)for n in ledger.findall('GSTDETAILS.LIST')if len(n)]})
    if any(count!=1 for count in Counter(r['name']for r in result).values()):raise ValueError('Repeated GST ledger masters need review.')
    return sorted(result,key=lambda r:r['name'])


def _rates(master,day,state):
    if _normal(master['parent'])!='sales accounts'or _normal(master['applicable'])!='applicable':
        raise ValueError('Confirm flat local GST for Sales ledger '+master['name']+'.')
    effective=[]
    for data in master['details']:
        node=_element(data);raw=node.findtext('APPLICABLEFROM')or''
        if len(raw)!=8 or not raw.isdigit():raise ValueError('GST effective date is incomplete for '+master['name']+'.')
        value=date.fromisoformat(raw[:4]+'-'+raw[4:6]+'-'+raw[6:])
        if value<=date.fromisoformat(day):effective.append((value,node))
    if not effective:raise ValueError('No dated GST rate is available for '+master['name']+'.')
    latest=max(value for value,_ in effective);found=[n for value,n in effective if value==latest]
    if len(found)!=1:raise ValueError('Repeated effective GST rates need review for '+master['name']+'.')
    node=found[0]
    tx=lambda tag:(node.findtext(tag)or'').strip()
    if tx('SRCOFGSTDETAILS')!='Specify Details Here'or tx('TAXABILITY')!='Taxable':
        raise ValueError('Inherited or non-taxable GST rates need review for '+master['name']+'.')
    if any(tx(key).casefold()not in('','no','not applicable','0')for key in
           ('ISREVERSECHARGEAPPLICABLE','ISNONGSTGOODS','ISTAXONMRP','INCLUDEEXPFORSLABCALC','REVERSECHARGERATE')):
        raise ValueError('Special GST calculation needs review for '+master['name']+'.')
    if tx('CALCULATIONTYPE')not in('','On Value','Based on Value'):
        raise ValueError('Unsupported GST calculation for '+master['name']+'.')
    states=node.findall('STATEWISEDETAILS.LIST')
    chosen=[n for n in states if _normal(n.findtext('STATENAME')or'')==_normal(state)]
    if not chosen:chosen=[n for n in states if _normal(n.findtext('STATENAME')or'')=='any']
    if len(chosen)!=1:raise ValueError('Confirm the GST State rate for '+master['name']+'.')
    state_node=chosen[0]
    if any(len(n)for n in state_node.findall('GSTSLABRATES.LIST')):raise ValueError('Slab GST requires separate review for '+master['name']+'.')
    rates={}
    for rate in state_node.findall('RATEDETAILS.LIST'):
        head=(rate.findtext('GSTRATEDUTYHEAD')or'').strip()
        if not head:continue
        if head in rates:raise ValueError('Repeated GST duty head for '+master['name']+'.')
        amount=_decimal(rate.findtext('GSTRATE')or'0')
        if _decimal(rate.findtext('GSTRATEPERUNIT')or'0')or amount<0:
            raise ValueError('Quantity or negative GST needs review for '+master['name']+'.')
        if amount and(rate.findtext('GSTRATEVALUATIONTYPE')or'').strip()!='Based on Value':
            raise ValueError('Only value-based GST is supported for '+master['name']+'.')
        rates[head]=amount
    if not {'CGST','SGST/UTGST','IGST'}<=set(rates)or rates['CGST']!=rates['SGST/UTGST']or rates['IGST']!=rates['CGST']*2:
        raise ValueError('Local GST rate heads differ for '+master['name']+'.')
    if any(value for head,value in rates.items()if head not in('CGST','SGST/UTGST','IGST')):
        raise ValueError('Cess or other GST requires separate review for '+master['name']+'.')
    return rates


class BillRoundoffReview(ValueError):
    def __init__(self,record,maximum,source_taxes):
        self.record=record
        comparison=' '.join(f"{head} on source ₹{_money(value)}, calculated ₹{record['taxes'][head]}."
                            for head,value in source_taxes.items())
        super().__init__('Tally tax would require RoundOff '+record['roundoff']+'; the limit is ₹'+_money(maximum)+'. '+comparison+' Keep this bill pending.')


class BillFolioTaxReview(ValueError):
    def __init__(self,record):
        self.record=record
        detail=' '.join(f"{head}: invoice ₹{record['source_taxes'][head]}, Tally ₹{record['taxes'][head]}." for head in ('CGST','SGST'))
        super().__init__('Issued folio tax review required. '+detail+' Proposed RoundOff ₹'+record['roundoff']+
                         '; bill total ₹'+record['total']+'. Choose Edit / rectify bill to review this exact calculation. Nothing is approved automatically.')


def _roundoff_record(original,profile,roundoff,amount,totals,basis):
    from stock_workflow import digest
    return dict(company=profile['company'],scope=profile.get('posting_history_scope',{}).get('id',''),
                date=original['date'],reference=original['reference'],ledger=roundoff,roundoff=_money(amount),
                taxes={k:_money(v) for k,v in totals.items()},
                evidence=digest([original['party'],original['entries'],original.get('place_of_supply'),basis,
                                 {k:v.get('gstr_sha256','')+'|'+v.get('xml_sha256','') for k,v in original.items()
                                  if k in ('xml_hotel_proof','xml_credit_proof','xml_payment_proof','advance_split_proof') and isinstance(v,dict)}]))


def _transform(original,profile,masters,taxes,roundoff):
    if original.get('kind')!='Sales'or original.get('tally_tax_proof'):
        raise ValueError('The original source Sales must be retained once.')
    if profile.get('sales_tax_policy',{}).get('mode')!=MODE:raise ValueError('The selected Tally tax policy changed. Prepare again.')
    if profile.get('sales_roundoff_policy')!={'ledger':roundoff,'maximum':'1.00'}:
        raise ValueError('Keep the selected ₹1 RoundOff policy.')
    if not any(original.get(key)for key in('xml_hotel_proof','xml_payment_proof','xml_credit_proof','advance_split_proof')):
        raise ValueError('Tally tax preparation requires the complete GSTR and IDS source proof.')
    state=original.get('place_of_supply','').strip()
    state=state.rsplit('-',1)[0].strip()if state[-2:].isdigit()and '-'in state else state
    if not state or _normal(state)!=_normal(profile.get('state','')):
        raise ValueError('Only confirmed local place of supply supports automatic Tally tax.')
    if set(taxes)!={'CGST','SGST'}or len(set(taxes.values())|{roundoff})!=3:
        raise ValueError('Confirm separate existing CGST, SGST and RoundOff ledgers.')
    index={r['name']:r for r in masters}
    if len(index)!=len(masters):raise ValueError('Repeated GST masters need review.')
    for head,name in taxes.items():
        record=index.get(name,{})
        if _normal(record.get('parent',''))!='duties & taxes'or record.get('duty_head')!=('SGST/UTGST'if head=='SGST'else head):
            raise ValueError('The mapped '+head+' ledger differs from Tally GST masters.')
        if _decimal(record.get('round_limit')or'0'):
            raise ValueError('Separate rounding on the '+head+' ledger needs review before automatic tax.')
    if _normal(index.get(roundoff,{}).get('applicable',''))!='not applicable':
        raise ValueError('RoundOff must be confirmed as not applicable to GST.')
    totals={head:ZERO for head in taxes};lines=[];basis=[];seen=set();taxable_lines=[];discount_debit=ZERO;discount_basis=[]
    for entry in original['entries']:
        ledger=entry['ledger'];debit=_decimal(entry.get('debit',''));credit=_decimal(entry.get('credit',''))
        if ledger in set(taxes.values())|{roundoff}:continue
        if entry.get('is_party',ledger==original['party']):lines.append(deepcopy(entry));continue
        if debit and not credit and ledger in index:
            if ledger in seen:raise ValueError('Repeated revenue ledger needs separate tax review: '+ledger)
            seen.add(ledger);record=index[ledger]
            if _normal(record.get('parent',''))!='indirect expenses'or _normal(record.get('applicable',''))!='not applicable'or record.get('tax_type','')not in('','Others')or record.get('duty_head')or record.get('details'):
                raise ValueError('Discount, debit or unknown Sales ledger needs separate tax review: '+ledger)
            lines.append(deepcopy(entry));discount_debit+=debit;discount_basis.append({'ledger':ledger,'discount_debit':_money(debit)})
            continue
        if debit or not credit or ledger not in index:raise ValueError('Discount, debit or unknown Sales ledger needs separate tax review: '+ledger)
        if ledger in seen:raise ValueError('Repeated revenue ledger needs separate tax review: '+ledger)
        seen.add(ledger)
        record=index[ledger]
        if _normal(record.get('applicable',''))=='not applicable'and record.get('tax_type','')in('','Others')and not record.get('duty_head'):
            lines.append(deepcopy(entry));basis.append({'ledger':ledger,'non_gst_amount':_money(credit)})
            continue
        rates=_rates(index[ledger],original['date'],state)
        taxable_lines.append((ledger,credit,rates))
        lines.append(deepcopy(entry))
    if not taxable_lines and not basis:raise ValueError('No supported taxable Sales amount is available.')
    if discount_debit:
        total_credit=sum((c for _,c,_ in taxable_lines),ZERO)
        if not taxable_lines or total_credit<=discount_debit:
            raise ValueError('Discount exceeds taxable Sales amount.')
        allocated=ZERO
        for idx,(ledger,credit,rates)in enumerate(taxable_lines):
            share=(discount_debit*credit/total_credit).quantize(Decimal('.01'),rounding=ROUND_HALF_UP)if idx+1<len(taxable_lines)else discount_debit-allocated
            allocated+=share;assessable=credit-share
            if assessable<=ZERO:raise ValueError('Discount exceeds taxable Sales amount for '+ledger)
            for head,rate_head in(('CGST','CGST'),('SGST','SGST/UTGST')):
                totals[head]+=(assessable*rates[rate_head]/100).quantize(Decimal('.01'),rounding=ROUND_HALF_UP)
            basis.append({'ledger':ledger,'taxable':_money(credit),'assessable':_money(assessable),'rates':{k:str(v)for k,v in rates.items()}})
        basis.extend(discount_basis)
    else:
        for ledger,credit,rates in taxable_lines:
            for head,rate_head in(('CGST','CGST'),('SGST','SGST/UTGST')):
                totals[head]+=(credit*rates[rate_head]/100).quantize(Decimal('.01'),rounding=ROUND_HALF_UP)
            basis.append({'ledger':ledger,'taxable':_money(credit),'rates':{k:str(v)for k,v in rates.items()}})
    for head,amount in totals.items():
        if amount:lines.append({'ledger':taxes[head],'debit':'','credit':_money(amount),'is_party':False})
    rounding=-sum((_decimal(e.get('credit',''))-_decimal(e.get('debit',''))for e in lines),ZERO)
    from housekeeping_rounding import draft_maximum
    from xml_hotel_sales import compound_roundoff_amount
    review=original.get('xml_hotel_proof',{}).get('mappings',{}).get('folio_roundoff_reviews',{}).get(original['reference'])
    folio_record=None
    if review:
        source_taxes={head:sum((_decimal(e.get('credit',''))-_decimal(e.get('debit','')) for e in original['entries'] if e['ledger']==ledger),ZERO)for head,ledger in taxes.items()}
        if source_taxes!=totals:
            # A small per-line versus per-ledger tax difference still requires
            # an explicit, company/source/calculation-bound bill decision.
            if sum(abs(source_taxes[h]-totals[h])for h in taxes)>Decimal('1.00'):
                raise ValueError('Issued folio GST differs from the dated Tally calculation by more than ₹1. Review the source tax; no rounding approval is offered.')
            folio_record=_roundoff_record(original,profile,roundoff,rounding,totals,basis)
            folio_record.update(review_kind='issued_folio_tax',total=original['total'],
                source_taxes={k:_money(v)for k,v in source_taxes.items()},
                source_roundoff=_money(sum((_decimal(e.get('credit',''))-_decimal(e.get('debit','')) for e in original['entries'] if e['ledger']==roundoff),ZERO)),
                company_guid=profile.get('posting_history_scope',{}).get('company_guid',''),
                folio_sha256=review['folio_sha256'])
    maximum=draft_maximum(original)
    compound=compound_roundoff_amount(original,roundoff)
    exact_native = original.get('native_roundoff_amount') and rounding == _decimal(original['native_roundoff_amount']) and abs(rounding)<=2
    if original.get('xml_payment_proof') or original.get('xml_credit_proof'):
        recorded=sum((_decimal(line.get('credit',''))-_decimal(line.get('debit','')) for line in original['entries'] if line['ledger']==roundoff),ZERO)
        exact_native=rounding==recorded and abs(rounding)<=2
    if abs(rounding)>2 and compound is None:
        raise ValueError('Dated GST would require RoundOff above Rs 2. Keep the bill pending.')
    individual=False
    if compound is not None or folio_record:
        from excel_import import invoice_proof_rows,_amount,_revenue_keys
        proof=original['xml_hotel_proof'];source_maps=proof['mappings']
        rows=invoice_proof_rows(proof['gstr_path'],proof['gstr_sha256'],original['reference'],original['date'])
        computed={line['ledger']:line for line in basis}
        for row in rows:
            if not _amount(row.get('taxablevalueofinvoice'),True):continue
            detail,group=_revenue_keys(row)
            ledger=source_maps.get('revenue',{}).get(detail)or source_maps.get('revenue_defaults',{}).get(group)
            rates=computed.get(ledger,{}).get('rates',{})
            rate=_amount(row.get('gstrate'))
            if (rate and not rates or rates and
                    any(Decimal(rates[head])*factor!=rate for head,factor in(('CGST',2),('SGST/UTGST',2),('IGST',1)))):
                raise ValueError('The dated Tally GST rate differs from GSTR. Keep compound Room RoundOff pending.')
        if compound is not None and abs(rounding-compound)>Decimal('1'):
            raise ValueError('Tally tax would change recorded compound Room RoundOff by more than ₹1. Keep this bill pending.')
    elif abs(rounding)>maximum and not exact_native:
        record=_roundoff_record(original,profile,roundoff,rounding,totals,basis)
        approved=profile.get('reviewed_sales_roundoffs',{}).get(original['reference'])
        if not record['scope'] or approved!=record:
            source_taxes={head:sum((_decimal(e.get('credit',''))-_decimal(e.get('debit',''))
                                    for e in original['entries'] if e['ledger']==ledger),ZERO)
                          for head,ledger in taxes.items()}
            raise BillRoundoffReview(record,maximum,source_taxes)
        individual=True
    if rounding:lines.append({'ledger':roundoff,'debit':_money(-rounding)if rounding<0 else'',
                              'credit':_money(rounding)if rounding>0 else'','is_party':False})
    if folio_record:
        if not folio_record['scope'] or profile.get('reviewed_sales_roundoffs',{}).get(original['reference'])!=folio_record:
            raise BillFolioTaxReview(folio_record)
    adjusted=deepcopy(original);adjusted['entries']=lines;adjusted['verify_gst_after_save']=True
    calculation={'taxes':{k:_money(v)for k,v in totals.items()},'roundoff':_money(rounding),'basis':basis}
    if exact_native and abs(rounding)>1:calculation['exact_source_roundoff']=True
    if individual:calculation['bill_roundoff_approved']=True
    if folio_record:calculation['issued_folio_tax_approved']=True
    return adjusted,calculation


def adjust_sales(original,profile,masters,mappings):
    from core import validate_draft
    errors=validate_draft(original,source_profile(profile))
    if errors:raise ValueError('Original source Sales: '+'; '.join(errors))
    taxes={head:mappings.get('taxes',{}).get(head,'')for head in('CGST','SGST')}
    adjusted,calculation=_transform(original,profile,masters,taxes,mappings.get('roundoff',''))
    used={e['ledger']for e in original['entries']}|set(taxes.values())|{mappings.get('roundoff','')}
    proof={'version':1,'company':profile['company'],'original':deepcopy(original),
           'masters':[deepcopy(m)for m in masters if m['name']in used],
           'tax_ledgers':taxes,'roundoff_ledger':mappings['roundoff'],'calculation':calculation}
    adjusted['tally_tax_proof']=proof
    return adjusted


def validate_adjusted(draft,profile):
    from core import validate_draft
    try:
        proof=draft['tally_tax_proof']
        if proof.get('version')!=1 or proof.get('company')!=profile.get('company'):raise ValueError('Tally tax proof belongs to another company or version.')
        original=proof['original']
        if original.get('tally_tax_proof'):raise ValueError('Repeated Tally tax proof is unsupported.')
        errors=validate_draft(original,source_profile(profile))
        if errors:raise ValueError('Original source Sales: '+'; '.join(errors))
        target,calculation=_transform(original,profile,proof['masters'],proof['tax_ledgers'],proof['roundoff_ledger'])
        target['tally_tax_proof']=deepcopy(proof)
        if draft!=target or calculation!=proof['calculation']:raise ValueError('Keep the checked Tally tax, source Sales and ₹1 RoundOff unchanged. Prepare again.')
        validation_profile=source_profile(profile)
        from xml_hotel_sales import compound_roundoff_amount
        if compound_roundoff_amount(original,proof['roundoff_ledger']) is not None or calculation.get('bill_roundoff_approved') or calculation.get('exact_source_roundoff'):
            # The original proof and exact derived tax and RoundOff passed above.
            validation_profile={k:v for k,v in validation_profile.items()if k!='sales_roundoff_policy'}
        errors=validate_draft({k:v for k,v in draft.items()if k!='tally_tax_proof'and k not in('xml_hotel_proof','xml_payment_proof','xml_credit_proof','advance_split_proof','advance_sales_split')},validation_profile)
        if errors:raise ValueError('; '.join(errors))
        return []
    except (ValueError,KeyError,TypeError,ArithmeticError,AttributeError)as error:return [str(error)]


def check_live_masters(draft,profile,client):
    sale=draft if draft.get('kind')=='Sales'else draft.get('linked_sales_draft',{})
    proof=sale.get('tally_tax_proof')if isinstance(sale,dict)else None
    if not proof:return
    names={m['name']for m in proof['masters']}
    current=read_tax_masters(client,profile['company'],names=names)
    if [m for m in current if m['name']in names]!=proof['masters']:
        raise ValueError('Tally GST ledger settings changed after preparation. Check again before posting; nothing was sent.')


def apply_tax_policy(items,profile,mappings,masters):
    if profile.get('sales_tax_policy',{}).get('mode')!=MODE:return items
    result=deepcopy(items);updated={};held={}
    for item in result:
        if item.kind!='Sales'or item.status!='Ready':continue
        key=(item.draft['reference'],item.draft['date'])
        try:
            item.draft=adjust_sales(item.draft,profile,masters,mappings);updated[key]=item.draft
            c=item.draft['tally_tax_proof']['calculation']
            from housekeeping_rounding import draft_maximum
            from xml_hotel_sales import compound_roundoff_amount
            source=item.draft['tally_tax_proof']['original']
            item.message+=' Tally dated ledger tax: CGST '+c['taxes']['CGST']+', SGST '+c['taxes']['SGST']+'; RoundOff '+c['roundoff']
            if compound_roundoff_amount(source,mappings.get('roundoff')) is not None:
                item.message+=' (recorded compound Room RoundOff '+source['compound_room_roundoff']['amount']+' plus Tally tax rounding within ₹1).'
            elif abs(_decimal(c['roundoff']))>draft_maximum(source):
                item.message+=' (approved for this bill only).'
            else:
                item.message+=' (maximum ₹'+_money(draft_maximum(source))+').'
        except (ValueError,KeyError,TypeError,ArithmeticError)as error:
            if isinstance(error,(BillRoundoffReview,BillFolioTaxReview)):item.roundoff_review=error.record
            item.status='Needs correction';item.message='Tally tax held: '+str(error);held[key]=item.message
        item.reviewed=False;item._review_signature=''
    for item in result:
        if item.kind not in('Receipt','Journal')or item.status!='Ready':continue
        key=(item.draft.get('linked_sales_reference'),item.draft.get('linked_sales_date'))
        if key in held:item.status='Needs correction';item.message=held[key]
        elif key in updated:item.draft['linked_sales_draft']=deepcopy(updated[key])
        item.reviewed=False;item._review_signature=''
    return result


def mark_retained_tax(comparison,snapshot,profile,mappings,masters):
    """Describe native-confirmed saved tax without hiding source differences."""
    from sales_receipts import accounting_amounts
    for row in comparison.get('rows',[]):
        try:
            if row.get('source_issues')or row.get('source_duplicate')or row.get('unclassified_ledgers'):continue
            found=[v for v in snapshot.get('vouchers',[])if not v.get('cancelled')and not v.get('optional')and
                   row['invoice']in{v.get('reference'),v.get('voucher_number')}and v.get('date')==row['date']]
            if len(found)!=1:continue
            v=found[0]
            if v.get('gst_included')is not True or v.get('gst_uncertain')is not False or v.get('gst_excluded')is not False:continue
            differences=row.get('differences',{})
            if any(differences.get(key)is None or Decimal(str(differences[key]))!=0 for key in
                   ('revenue','service_charges','taxable','igst','cess','other_taxes')):continue
            if differences.get('gross')is None or abs(Decimal(str(differences['gross'])))>1:continue
            entries=[{'ledger':e['ledger'],'debit':_money(-Decimal(e['amount']))if Decimal(e['amount'])<0 else'',
                      'credit':_money(Decimal(e['amount']))if Decimal(e['amount'])>0 else'',
                      'is_party':e['ledger']==v['party']}for e in v['entries']]
            candidate={'kind':'Sales','date':v['date'],'reference':row['invoice'],'party':v['party'],
                       'place_of_supply':v.get('place_of_supply',''),'entries':entries,
                       'xml_hotel_proof':{'calculation_only':True}}
            target,calc=_transform(candidate,profile,masters,{head:mappings['taxes'][head]for head in('CGST','SGST')},mappings['roundoff'])
            if accounting_amounts(target['entries'])!=accounting_amounts(v['entries'],True):continue
            row['tally_tax_retained']=calc
        except (KeyError,ValueError,TypeError,ArithmeticError):continue
