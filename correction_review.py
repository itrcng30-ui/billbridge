"""Read-only preparation reasons for missing bills; never return posting drafts.

SPDX-License-Identifier: MIT
"""
from copy import deepcopy
from decimal import Decimal, InvalidOperation


def _zero_source(row):
    values=row.get('source')
    if not isinstance(values,dict)or not values:return False
    try:return all(value is not None and Decimal(str(value))==0 for value in values.values())
    except (InvalidOperation,TypeError,ValueError):return False


def prepare_correction_review(gstr_path,xml_path,profile,mappings,comparison,
                              sales_snapshot,receipt_snapshot,revenue_info=None,room_register=None,room_context=None,
                              tax_masters=None,payment_path=''):
    """Diagnose missing Sales through the normal preparation controls.

    A saved user hold is omitted from a private diagnostic copy so the actual
    source problem can be explained. This does not release the hold, return a
    draft, approve a bill, alter a source file or call Tally.
    """
    saved_refs={ref for voucher in(sales_snapshot or{}).get('vouchers',[])
                if not voucher.get('cancelled')and not voucher.get('optional')
                for ref in(voucher.get('reference'),voucher.get('voucher_number'))if ref}
    eligible={(row.get('invoice'),row.get('date'))for row in comparison.get('rows',[])
              if row.get('status')=='Missing in Tally'and row.get('invoice')not in saved_refs
              and row.get('tally')is None and not _zero_source(row)}
    if not eligible:return []

    from excel_import import prepare_excel
    from xml_pos_credit import prepare_pos_credit
    from sales_receipts import separate_sales_receipts
    from hotel_sales import prepare_hotel_sales
    from ids_native_xml import reference_notes
    from review_guidance import next_step

    diagnostic_mappings=deepcopy(mappings or{})
    diagnostic_mappings.pop('invoice_holds',None)
    diagnostic_profile=deepcopy(profile)
    diagnostic_comparison=deepcopy(comparison)
    items=prepare_excel(gstr_path,diagnostic_profile,diagnostic_mappings,payment_path,
                        native_xml_path=xml_path)
    items=[item for item in items if item.kind=='Sales'
           and(item.draft.get('reference'),item.draft.get('date'))in eligible]
    native_notes={(item.draft.get('reference'),item.draft.get('date')):reference_notes(item)
                  for item in items}
    items=prepare_pos_credit(items,diagnostic_comparison,diagnostic_profile,
                             diagnostic_mappings,xml_path)
    items=separate_sales_receipts(items,diagnostic_profile,diagnostic_mappings,
                                  sales_snapshot,receipt_snapshot,tax_masters=tax_masters)
    hotel_context=deepcopy(sales_snapshot or{})
    if room_context is not None:hotel_context['_pos_original_snapshot']=room_context
    items=prepare_hotel_sales(items,diagnostic_comparison,diagnostic_profile,
                              diagnostic_mappings,revenue_info,xml_path,hotel_context)
    from room_postings import build_room_postings,apply_room_posting_policy
    from ids_native_xml import read_ids_xml
    days=[d for _,d in eligible if d]
    if days:
        register=room_register if room_register is not None else build_room_postings(gstr_path,read_ids_xml(xml_path),diagnostic_profile,diagnostic_mappings,sales_snapshot,{'from':min(days),'to':max(days)})
        items=apply_room_posting_policy(items,register)
    from advance_adjustments import split_advance_adjustments
    from posting_workflow import finalize_prepared
    items=split_advance_adjustments(items,diagnostic_profile,diagnostic_mappings)
    items=finalize_prepared(items,diagnostic_profile,diagnostic_mappings,tax_masters)
    return summarize_prepared(items,eligible,native_notes)


def summarize_prepared(items,eligible,native_notes=None):
    """Describe already prepared bills without rebuilding a diagnostic queue."""
    from ids_native_xml import reference_notes
    from review_guidance import next_step
    native_notes=native_notes or{}
    result=[]
    for item in items:
        key=(item.draft.get('reference'),item.draft.get('date'))
        if item.kind!='Sales'or key not in eligible:continue
        message=item.message or'Check this bill against the attached source reports.'
        if item.status=='Ready':
            message='Ready for review from the current reports. No entry has been saved. '+message
        notes=reference_notes(item)or native_notes.get(key,'')
        if notes and notes not in message:message+='\n'+notes
        result.append({'reference':key[0],'date':key[1],'status':item.status,
                       'message':message,'next_step':next_step(item)})
    return result
