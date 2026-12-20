"""Prepare final supplier invoices from Excel without writing to Tally.

The first supported purchase layout has one complete supplier invoice per row.
Invoice totals are never added across repeated detail rows. Ledger names must
already exist in the selected company profile. Explicit source tax amounts are
kept in the review evidence even when the user chooses gross expense posting.

SPDX-License-Identifier: MIT
"""
from __future__ import annotations

from collections import defaultdict
from copy import deepcopy
from datetime import date, datetime
from decimal import Decimal
import json
from pathlib import Path
import re

from bulk_core import BatchItem, _duplicates
from core import _decimal, _money, validate_draft
from excel_import import _key, _sheet_rows, _string


_ZERO = Decimal("0")
_ALIASES = {
    "reference": ("Bill Number", "Bill No", "Invoice Number", "Invoice No", "Supplier Invoice Number", "Supplier Bill Number"),
    "date": ("Invoice Date", "Bill Date", "Supplier Invoice Date"),
    "party": ("Supplier", "Supplier Ledger", "Party Ledger", "Supplier Name", "Vendor", "Vendor Name", "Vendor Ledger"),
    "total": ("Invoice Total", "Total", "Grand Total", "Bill Total", "Invoice Value"),
    "ledger": ("Expense Ledger", "Purchase Ledger", "Ledger"),
    "gstin": ("GSTIN", "Supplier GSTIN", "GSTIN of Supplier", "Vendor GSTIN"),
    "taxable": ("Taxable Amount", "Taxable Value", "Taxable Value of Invoice", "Base Amount"),
    "CGST": ("CGST", "Central Tax"),
    "SGST": ("SGST", "SGST/UTGST", "State Tax", "State/UT Tax", "UTGST"),
    "IGST": ("IGST", "Integrated Tax"),
    "CESS": ("CESS", "CESS Amount"),
    "discount": ("Discount", "Discount Amount"),
    "charges": ("Other Charges", "Freight", "Freight Amount"),
    "roundoff": ("Round Off", "Rounding", "Round Off Amount"),
    "line_amount": ("Line Amount", "Item Amount", "Expense Amount"),
    "document_type": ("Document Type", "Voucher Type", "Transaction Type"),
    "narration": ("Narration", "Remarks", "Description"),
    "tds": ("TDS", "TDS Amount"),
    "tcs": ("TCS", "TCS Amount"),
    "stock_item": ("Item", "Item Name", "Item Description", "Stock Item", "Stock Item Name", "Inventory Item"),
    "stock_code": ("Item Code", "Stock Code", "SKU", "Material Code"),
    "quantity": ("Quantity", "Qty", "Received Quantity", "Received Qty"),
    "unit": ("Unit", "UOM", "Unit of Measure"),
    "store": ("Store", "Store Name", "Godown", "Warehouse", "Location"),
}
_LOOKUP = {_key(alias): name for name, aliases in _ALIASES.items() for alias in aliases}
_REQUIRED = {"reference", "date", "party", "total"}
_TAX_HEADS = ("CGST", "SGST", "IGST", "CESS")
_STOCK_FIELDS = {"stock_item", "stock_code", "quantity", "unit", "store"}


def _has_stock(record):
    return any(_string(record.get(name)) for name in _STOCK_FIELDS)


def _day(value):
    if isinstance(value, (date, datetime)):
        return value.strftime("%Y-%m-%d")
    text = _string(value)
    if re.fullmatch(r"\d{1,2}[-/]\w{1,3}[-/]\d{2}", text):
        raise ValueError("Use invoice dates with a four-digit year; no century is assumed.")
    for pattern in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d-%m-%Y", "%d/%m/%Y", "%d-%b-%Y", "%d/%b/%Y"):
        try:
            return datetime.strptime(text, pattern).date().isoformat()
        except ValueError:
            pass
    raise ValueError("Missing or invalid final supplier invoice date.")


def _identifier(value):
    if isinstance(value, bool):
        raise ValueError("Invoice number must be text or a whole number.")
    if isinstance(value, (int, float, Decimal)):
        number = _decimal(value)
        if number != number.to_integral_value() or number < 0:
            raise ValueError("Keep the invoice number as text, including any leading zeros.")
        if len(str(int(number))) > 15:
            raise ValueError("Long invoice numbers must be stored as text in Excel to preserve every digit.")
        return str(int(number))
    text = _string(value)
    if not text:
        raise ValueError("Final supplier invoice number is required.")
    return text


def _amount(value, required=False):
    if value is None or _string(value) == "":
        if required:
            raise ValueError("Invoice total is blank or has no calculated value.")
        return _ZERO
    return _decimal(value)


def _header(rows):
    for index, row in enumerate(rows[:30]):
        names = [_LOOKUP.get(_key(value), "") for value in row]
        if _REQUIRED <= set(names):
            present = [name for name in names if name]
            if len(present) != len(set(present)):
                raise ValueError("Two purchase columns have the same meaning. Keep one unambiguous column for each field.")
            return index, names
    return None


def _load(path):
    """Read cached cells only. Source files and formulas are never modified."""
    if Path(path).suffix.casefold() != ".xlsx":
        raise ValueError("Choose an .xlsx workbook containing final supplier invoices.")
    records, columns, sheet_names = [], {}, []
    grn_seen = False
    for title, rows, missing in _sheet_rows(path):
        head = _header(rows)
        if head is None:
            grn_seen |= any("grn" in _key(value) or "goodsreceived" in _key(value) for row in rows[:30] for value in row)
            continue
        index, names = head
        sheet_names.append(title)
        columns.update({name: _string(value) for name, value in zip(names, rows[index]) if name})
        for offset, values in enumerate(rows[index + 1:], index + 2):
            if not any(_string(value) for value in values):
                continue
            record = {name: value for name, value in zip(names, values) if name}
            # A displayed control footer is not an invoice. Blank invoice rows
            # with an amount are retained and held, so omissions stay visible.
            if (_key(record.get("reference")) in {"total", "grandtotal", "subtotal"}
                    and not _string(record.get("date")) and not _string(record.get("party"))):
                continue
            if not any(_string(record.get(name)) for name in _REQUIRED | {"ledger", "taxable", "line_amount"}):
                continue
            record["_sheet"], record["_row"] = title, offset
            record["_errors"] = [f"{title} row {offset}: a formula has no calculated value. Recalculate and save the workbook in Excel."
                                  for number, column in missing if number == offset]
            records.append(record)
    if not sheet_names:
        extra = " A GRN or stock receipt is not a final supplier invoice." if grn_seen else ""
        raise ValueError("No purchase invoice table was found. Required columns: Bill Number, Invoice Date, Supplier Ledger and Invoice Total." + extra)
    if not records:
        raise ValueError("The purchase invoice table contains no bills.")
    return records, columns, sheet_names


def inspect_purchase(path):
    """Return local layout information and source period for the upload screen."""
    records, columns, sheets = _load(path)
    days, invalid_dates, total, amount_errors = [], 0, _ZERO, 0
    identities = set()
    for record in records:
        try:
            day = _day(record.get("date"))
            days.append(day)
        except ValueError:
            day, invalid_dates = _string(record.get("date")), invalid_dates + 1
        identities.add((_string(record.get("reference")), day, _string(record.get("party"))))
        try:
            total += _amount(record.get("total"), True)
        except ValueError:
            amount_errors += 1
    # Repeated totals are intentionally not presented as a valid invoice total.
    unique = len(identities) == len(records)
    return {"format": "purchase", "bill_count": len(identities), "period": {"from": min(days) if days else "", "to": max(days) if days else ""},
            "columns": columns, "supplier_keys": sorted({_string(row.get("party")) for row in records if _string(row.get("party"))}, key=str.casefold),
            "ledger_keys": sorted({_string(row.get("ledger")) for row in records if _string(row.get("ledger"))}, key=str.casefold),
            "tax_heads": [head for head in _TAX_HEADS if head in columns],
            "stock_layout": any(_has_stock(row) for row in records),
            "stock_columns": {key: value for key, value in columns.items() if key in _STOCK_FIELDS},
            "summary": {"source": str(path), "sheets": sheets, "rows": len(records), "invoices": len(identities),
                        "invoice_total": _money(total) if unique and not amount_errors else "", "repeated_invoice_rows": len(records) - len(identities),
                        "invalid_dates": invalid_dates, "invalid_amounts": amount_errors,
                        "stock_rows": sum(_has_stock(row) for row in records),
                        "tax_rows": sum(any(_string(row.get(head)) not in {"", "0", "0.0", "0.00"} for head in _TAX_HEADS) for row in records)}}


def _supplier(record, profile, mappings):
    known = set(profile.get("ledgers", []))
    source = _string(record.get("party"))
    explicit = mappings.get("supplier_aliases", {}).get(source, "")
    gstin = _string(record.get("gstin")).upper()
    if gstin and not re.fullmatch(r"\d{2}[A-Z0-9]{13}", gstin):
        raise ValueError("Supplier GSTIN is invalid; correct the source or leave an unknown GSTIN blank.")
    if gstin and gstin == _string(profile.get("company_gstin")).upper():
        raise ValueError("The supplier GSTIN is the selected company's own GSTIN.")
    candidates = {source} if source in known else set()
    if explicit:
        if explicit not in known:
            raise ValueError(f"Supplier mapping for {source} must use an existing Tally ledger.")
        candidates = {explicit}
    if gstin:
        gst_matches = {name for name, value in profile.get("party_gstins", {}).items() if name in known and _string(value).upper() == gstin}
        if candidates:
            selected = next(iter(candidates))
            learned = _string(profile.get("party_gstins", {}).get(selected)).upper()
            if (learned and learned != gstin) or (gst_matches and selected not in gst_matches):
                raise ValueError("Supplier name and GSTIN point to different existing ledgers. Confirm the correct supplier.")
        else:
            candidates = gst_matches
    if len(candidates) != 1:
        raise ValueError(f"Choose the exact existing supplier ledger for {source or 'this invoice'}; no unique match was found.")
    return next(iter(candidates)), gstin


def _prepare(record, path, profile, mappings):
    item = BatchItem(str(path), "Purchase", {})
    errors = list(record.get("_errors", []))
    source = {"workbook": str(path), "sheet": record["_sheet"], "rows": [record["_row"]], "values": {key: value for key, value in record.items() if not key.startswith("_")}}
    draft = {"kind": "Purchase", "reference": _string(record.get("reference")), "date": "", "reference_date": "", "party": "", "total": "",
             "narration": _string(record.get("narration")), "voucher_number": "", "party_gstin": "", "place_of_supply": "", "gst_registration_type": "",
             "persisted_view": "Invoice Voucher View", "entries": []}
    item.draft = draft
    ledger, note, taxes = "", "", {}
    try:
        draft["reference"] = _identifier(record.get("reference"))
        draft["date"] = draft["reference_date"] = _day(record.get("date"))
        total = _amount(record.get("total"), True)
        draft["total"] = _money(total)
        if total <= 0:
            raise ValueError("Only positive final purchase invoices are supported. Returns and credit notes need their own entry.")
        document_type = _key(record.get("document_type"))
        if any(word in document_type for word in ("grn", "goodsreceived", "stockreceipt", "creditnote", "debitnote", "return")):
            raise ValueError("Use the final supplier purchase invoice, not a GRN, stock receipt, return or credit/debit note.")
        party, source_gstin = _supplier(record, profile, mappings)
        draft.update({"party": party, "party_gstin": source_gstin or profile.get("party_gstins", {}).get(party, ""),
                      "place_of_supply": profile.get("party_states", {}).get(party, profile.get("state", "")),
                      "gst_registration_type": profile.get("party_registration_types", {}).get(party, "")})
        if _has_stock(record):
            raise ValueError("This invoice contains stock items, quantities, units or a store. Confirm the store/inventory accounting method and source layout before importing these rows. Department issues require separate issue documents and valuation. No department expense has been prepared from this stock purchase.")
        known = set(profile.get("ledgers", []))
        source_ledger = _string(record.get("ledger"))
        ledger = mappings.get("purchase_ledgers", {}).get(source_ledger, "") or source_ledger or mappings.get("purchase_ledger", "") or profile.get("defaults", {}).get("Purchase", {}).get("party", {}).get(party, "")
        if ledger not in known or ledger == party:
            raise ValueError("Choose the exact existing expense/purchase ledger. No ledger will be created automatically.")
        taxes = {head: _amount(record.get(head)) for head in _TAX_HEADS}
        if any(value < 0 for value in taxes.values()):
            raise ValueError("Negative tax amounts are not supported for final purchase invoices.")
        if any(_amount(record.get(head)) for head in ("tds", "tcs")):
            raise ValueError("This purchase includes TDS/TCS. Check and enter the withholding/collection lines manually.")
        adjustments = {head: _amount(record.get(head)) for head in ("discount", "charges", "roundoff")}
        if adjustments["discount"] < 0 or adjustments["charges"] < 0:
            raise ValueError("Discount and other charges must not be negative.")
        taxable = _amount(record.get("taxable")) if _string(record.get("taxable")) else None
        if taxable is not None:
            if taxable < 0:
                raise ValueError("Taxable purchase amount must not be negative.")
            if taxable + sum(taxes.values(), _ZERO) + adjustments["charges"] - adjustments["discount"] + adjustments["roundoff"] != total:
                raise ValueError("Source taxable amount, taxes and adjustments do not equal the invoice total. Correct the workbook before preparing this bill.")
        if _string(record.get("line_amount")) and _amount(record.get("line_amount")) != total:
            raise ValueError("This looks like an item/detail row. Supply one final supplier invoice per row; invoice totals must not be added across items.")
        mode = mappings.get("purchase_mode", "")
        if mode not in {"", "gross", "split"}:
            raise ValueError("Choose gross expense or separate input-tax purchase posting.")
        if any(taxes.values()) and not mode:
            raise ValueError("Choose gross expense (tax included) or map separate input-tax ledgers before preparing taxed purchase invoices.")
        if mode == "split":
            if any(adjustments.values()):
                raise ValueError("Separate input-tax posting with discounts, charges or rounding needs explicit manual accounting lines.")
            base = total - sum(taxes.values(), _ZERO)
            if base <= 0 or (taxable is not None and taxable != base):
                raise ValueError("Source input taxes must be less than the invoice total and agree with the taxable amount.")
            rows = [{"ledger": ledger, "debit": _money(base), "credit": "", "is_party": False}]
            tax_ledgers = mappings.get("purchase_tax_ledgers", {})
            for head, value in taxes.items():
                if not value:
                    continue
                tax_ledger = tax_ledgers.get(head, "")
                if tax_ledger not in known or tax_ledger in {party, ledger}:
                    raise ValueError(f"Map source {head} to its exact existing input-tax ledger; output tax ledgers are never selected automatically.")
                rows.append({"ledger": tax_ledger, "debit": _money(value), "credit": "", "is_party": False})
            note = "Separate input-tax amounts use the explicitly selected existing ledgers."
        else:
            rows = [{"ledger": ledger, "debit": _money(total), "credit": "", "is_party": False}]
            note = "Gross expense posting includes the source tax in the expense amount; no separate input-tax credit is posted." if any(taxes.values()) else "Gross expense posting follows the learned purchase ledger."
        rows.append({"ledger": party, "debit": "", "credit": _money(total), "is_party": True})
        draft["entries"] = rows
        if not draft["narration"]:
            draft["narration"] = f"Excel supplier invoice {draft['reference']}"
        errors.extend(validate_draft(draft, profile))
    except (ValueError, TypeError) as error:
        errors.append(str(error))
    item.status = "Needs correction" if errors else "Ready"
    item.message = "\n".join(dict.fromkeys(errors)) if errors else "Prepared for review. " + note
    item.parsed = deepcopy(draft)
    item.parsed.update({"ledger": ledger, "entries_complete": not errors, "entries_review_required": bool(errors), "source": source,
                        "inventory_required": _has_stock(record),
                        "source_tax": {head: _money(value) for head, value in taxes.items()}, "purchase_mode": mappings.get("purchase_mode") or "gross",
                        "source_summary": f"{Path(path).name} / {record['_sheet']} / row {record['_row']}", "warnings": [note] if note else []})
    item.text = json.dumps({"source": source, "source_tax": item.parsed["source_tax"], "notes": errors or [note], "draft": draft}, ensure_ascii=False, indent=2, default=str)
    return item


def prepare_purchases(path, profile, mappings=None, on_progress=None, cancel_event=None):
    """Prepare unapproved purchase drafts; callbacks receive (index,total,item)."""
    profile, mappings = deepcopy(profile), deepcopy(mappings or {})
    records, _columns, _sheets = _load(path)
    items, groups = [], defaultdict(list)
    for index, record in enumerate(records, 1):
        if cancel_event is not None and cancel_event.is_set():
            item = BatchItem(str(path), "Purchase", {}, message="Cancelled before reading this invoice.")
        else:
            item = _prepare(record, path, profile, mappings)
        items.append(item)
        if item.draft.get("reference") and item.draft.get("date"):
            groups[(item.draft["reference"], item.draft["date"], item.draft.get("party") or _string(record.get("party")))].append((record, item))
        if on_progress is not None:
            on_progress(index, len(records), item)
    _duplicates(items, profile)
    # Different source detail rows can otherwise produce the same gross posting.
    # Preserve exact duplicate copies, but hold differing repeats even if their
    # invoice totals and generated two-line gross entries happen to be equal.
    for group in groups.values():
        if len(group) < 2:
            continue
        signatures = {json.dumps({key: value for key, value in record.items() if not key.startswith("_")}, sort_keys=True, default=str) for record, _item in group}
        if len(signatures) > 1:
            for _record, item in group:
                item.status, item.reviewed = "Needs correction", False
                item.message = "The same supplier invoice has different source rows. Supply one complete invoice per row or check every expense/tax detail manually; repeated invoice totals have not been added."
                item.parsed["entries_complete"], item.parsed["entries_review_required"] = False, True
    return items
