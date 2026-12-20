"""Read the IDS Receipt Register as valuation evidence, never as posting consent.

Supplier invoice references and GRR identities are separate. The report's Local
Value is preserved; it is not assumed to be a tax-inclusive final invoice total.
No workbook, master, journal or Tally voucher is written by this module.

SPDX-License-Identifier: MIT
"""
from __future__ import annotations

from collections import Counter, defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
from pathlib import Path
import re

from core import _money
from excel_import import _key, _sheet_rows, _string


_ZERO = Decimal("0")
_HEADER = {0: "itemcode", 1: "itemdescription", 4: "uom", 5: "cur", 6: "quantity", 7: "rate", 10: "localvalue"}
_VENDOR = re.compile(r"^(SUP\d+)\s+(.+)$", re.I)
_GRR = re.compile(r"^Grr\.\s*#\s*:\s*(.*)$", re.I)
_BILL = re.compile(r"^Bill\s*#\s*:\s*(.*)$", re.I)
_CHARGE_NOTES = {"schservicech": "Service charge (SCH)", "frcfrc": "FRC"}
_TWO_DP = Decimal("0.01")


def _source_number(value, label, precision=6, nonnegative=False):
    if value is None or _string(value) == "" or isinstance(value, bool):
        raise ValueError(f"{label} is blank or has no calculated value.")
    try:
        number = Decimal(str(value).strip().replace(",", ""))
    except (InvalidOperation, ValueError):
        raise ValueError(f"{label} is not a valid number.") from None
    if not number.is_finite() or abs(number) > Decimal("999999999999999.99"):
        raise ValueError(f"{label} must be a finite supported number.")
    if number.as_tuple().exponent < -precision and number != number.quantize(Decimal("1").scaleb(-precision)):
        raise ValueError(f"{label} has more than {precision} decimal places.")
    if nonnegative and number < 0:
        raise ValueError(f"{label} is negative; returns/adjustments require separate checking.")
    return number


def _date_label(value, label):
    match = re.fullmatch(re.escape(label) + r"\s*:\s*(.*)", _string(value), re.I)
    if not match:
        raise ValueError(f"Missing or invalid {label}.")
    text = match[1].strip()
    try:
        if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", text):
            raise ValueError
        return datetime.strptime(text, "%d/%m/%Y").date().isoformat()
    except ValueError:
        raise ValueError(f"{label} must be a valid date with a four-digit year.") from None


def _header(rows):
    for index, row in enumerate(rows[:30]):
        if all(column < len(row) and _key(row[column]) == name for column, name in _HEADER.items()):
            return index
    return None


def _push(errors, message):
    if message not in errors:
        errors.append(message)


def _finish_bill(bill):
    errors = bill["errors"]
    if not bill["supplier_code"]:
        _push(errors, "Receipt has no supplier section.")
    if not bill["receipt_number"]:
        _push(errors, "Receipt/GRR number is missing.")
    if not bill["bill_number"]:
        _push(errors, "Supplier invoice/bill number is missing; the GRR is not a substitute invoice reference.")
    if not bill["bill_date"]:
        _push(errors, "Supplier invoice date is missing or invalid.")
    if not bill["receipt_date"]:
        _push(errors, "Receipt date is missing or invalid.")
    if not bill["receipt_type"]:
        _push(errors, "Receipt type is missing.")
    if not bill["items"]:
        _push(errors, "Receipt contains no item valuation lines.")
    total = sum((Decimal(item["value"]) for item in bill["items"] if item.get("value") != ""), _ZERO)
    bill["local_value_total"] = _money(total)
    if bill["declared_total"] == "":
        _push(errors, "Receipt is missing its GRR Total control.")
    elif Decimal(bill["declared_total"]) != total:
        _push(errors, "Receipt item Local Values do not equal the declared GRR Total.")
    if total <= 0:
        _push(errors, "Receipt local value must be positive; returns/adjustments require separate checking.")
    bill["valid"] = not errors
    return bill


def inspect_receipts(path):
    """Return traceable receipts and strict controls from the local .xlsx file.

    Invalid/missing supplier invoice references stay in ``bills`` with errors.
    Unsupported layouts raise ValueError; recognized imperfect reports return a
    result with ``valid=False``. ``period`` reflects observed receipt dates only.
    """
    if Path(path).suffix.casefold() != ".xlsx":
        raise ValueError("Choose an .xlsx IDS Receipt Register export.")
    bills, suppliers, grand_controls, errors, sheets_used = [], [], [], [], []
    orphan_rows, roundoff_count, rate_differences = [], 0, 0
    for sheet, rows, missing_formulas in _sheet_rows(path):
        header = _header(rows)
        if header is None:
            if any(any(_string(cell) for cell in row) for row in rows):
                _push(errors, f"{sheet}: populated worksheet has no supported Receipt Register header.")
            continue
        sheets_used.append(sheet)
        supplier, bill, grand_seen = None, None, False
        for row_number, source_row in enumerate(rows[header + 1:], header + 2):
            row = list(source_row) + [None] * max(0, 13 - len(source_row))
            present = [(column, _string(value)) for column, value in enumerate(row) if _string(value)]
            if not present:
                continue
            first = _string(row[0])
            label = _key(row[7])
            cache_missing = any(number == row_number for number, _column in missing_formulas)
            if all(value.startswith("_") for _column, value in present):
                continue
            if all(column < len(row) and _key(row[column]) == name for column, name in _HEADER.items()):
                continue  # a repeated print header carries no amounts
            vendor_match, grr_match = _VENDOR.fullmatch(first), _GRR.fullmatch(first)
            if vendor_match:
                if bill is not None:
                    _finish_bill(bill)
                    bill = None
                if supplier is not None and supplier["declared_total"] == "":
                    _push(supplier["errors"], "Supplier section is missing its Vendor Total control.")
                supplier = {"supplier_code":vendor_match[1], "supplier_name":vendor_match[2].strip(), "sheet":sheet,
                            "source_rows":[row_number], "declared_total":"", "receipt_total":"", "valid":False, "errors":[], "_bills":[]}
                suppliers.append(supplier)
                if grand_seen:
                    _push(errors, f"{sheet} row {row_number}: supplier data appears after Grand Total.")
                if cache_missing:
                    _push(supplier["errors"], f"{sheet} row {row_number}: formula has no calculated value.")
                continue
            if grr_match:
                if bill is not None:
                    _finish_bill(bill)
                bill = {"supplier_code":supplier["supplier_code"] if supplier else "", "supplier_name":supplier["supplier_name"] if supplier else "",
                        "receipt_number":grr_match[1].strip(), "receipt_date":"", "receipt_type":"", "bill_number":"", "bill_date":"",
                        "items":[], "local_value_total":"", "declared_total":"", "valid":False, "errors":[],
                        "sheet":sheet, "source_rows":[row_number], "roundoff_annotations":[], "notes":[]}
                bills.append(bill)
                if supplier:
                    supplier["_bills"].append(bill)
                try:
                    bill["receipt_date"] = _date_label(row[4], "Grr.Date")
                except ValueError as error:
                    _push(bill["errors"], str(error))
                type_match = re.fullmatch(r"Type\s*:\s*(.*)", _string(row[5]), re.I)
                if type_match:
                    bill["receipt_type"] = type_match[1].strip()
                if cache_missing:
                    _push(bill["errors"], f"{sheet} row {row_number}: formula has no calculated value.")
                if supplier and supplier["declared_total"] != "":
                    _push(bill["errors"], "Receipt appears after the supplier's Vendor Total control.")
                if grand_seen:
                    _push(bill["errors"], "Receipt appears after Grand Total.")
                continue
            if first.lower().startswith("ds #") or _BILL.fullmatch(_string(row[5])):
                if bill is None:
                    orphan_rows.append({"sheet":sheet,"row":row_number,"reason":"Supplier bill reference has no receipt."})
                    continue
                bill["source_rows"].append(row_number)
                if bill["bill_number"] or bill["bill_date"]:
                    _push(bill["errors"], "Receipt contains repeated supplier invoice header rows.")
                bill_match = _BILL.fullmatch(_string(row[5]))
                if bill_match:
                    bill["bill_number"] = bill_match[1].strip()
                try:
                    bill["bill_date"] = _date_label(row[7], "Bill Date")
                except ValueError as error:
                    _push(bill["errors"], str(error))
                bill["delivery_slip"] = first.partition(":")[2].strip()
                if cache_missing:
                    _push(bill["errors"], f"{sheet} row {row_number}: formula has no calculated value.")
                continue
            if re.fullmatch(r"\d+", first) and _string(row[1]):
                if bill is None:
                    orphan_rows.append({"sheet":sheet,"row":row_number,"reason":"Item has no receipt."})
                    continue
                item = {"item_code":first,"description":_string(row[1]),"uom":_string(row[4]),"currency":_string(row[5]),
                        "quantity":"","rate":"","value":"","department_hint":_string(row[11]),"source_rows":[row_number]}
                bill["items"].append(item)
                bill["source_rows"].append(row_number)
                for name, column, precision in (("quantity",6,6),("rate",7,6),("value",10,2)):
                    try:
                        amount = _source_number(row[column], name.capitalize(), precision, nonnegative=True)
                        item[name] = _money(amount) if name == "value" else str(amount)
                    except ValueError as error:
                        _push(bill["errors"], f"Row {row_number}: {error}")
                if item["quantity"] and Decimal(item["quantity"]) <= 0:
                    _push(bill["errors"], f"Row {row_number}: item quantity must be positive.")
                if not item["uom"]:
                    _push(bill["errors"], f"Row {row_number}: item unit is missing.")
                if item["currency"] != "INR":
                    _push(bill["errors"], f"Row {row_number}: currency must be confirmed; only INR valuation is supported.")
                if any(column not in {0,1,4,5,6,7,10,11} for column, _value in present):
                    _push(bill["errors"], f"Row {row_number}: item has unsupported populated columns.")
                if cache_missing:
                    _push(bill["errors"], f"{sheet} row {row_number}: formula has no calculated value.")
                if all(item[name] != "" for name in ("quantity","rate","value")):
                    with localcontext() as context:
                        context.prec = 50
                        computed = (Decimal(item["quantity"]) * Decimal(item["rate"])).quantize(_TWO_DP, rounding=ROUND_HALF_UP)
                    if computed != Decimal(item["value"]):
                        rate_differences += 1
                        with localcontext() as context:
                            context.prec = 50
                            item["displayed_rate_difference"] = format(computed - Decimal(item["value"]), ".2f")
                continue
            if label == "rofroundoff":
                if bill is None:
                    orphan_rows.append({"sheet":sheet,"row":row_number,"reason":"Round-off annotation has no receipt."})
                else:
                    bill["source_rows"].append(row_number)
                    try:
                        value = _source_number(row[10], "Printed round-off annotation",2)
                        bill["roundoff_annotations"].append({"amount":_money(value),"source_rows":[row_number]})
                        roundoff_count += 1
                    except ValueError as error:
                        _push(bill["errors"], f"Row {row_number}: {error}")
                    if cache_missing:
                        _push(bill["errors"], f"{sheet} row {row_number}: formula has no calculated value.")
                continue
            if label in _CHARGE_NOTES and re.fullmatch(r".+\s+===>", _string(row[7])):
                if bill is None:
                    orphan_rows.append({"sheet":sheet,"row":row_number,"reason":"Charge note has no receipt."})
                else:
                    bill["source_rows"].append(row_number)
                    try:
                        if any(column not in {7, 10} for column, _value in present):
                            raise ValueError("Printed charge note has unexpected populated columns.")
                        amount = _source_number(row[10], "Printed charge note", 2)
                        bill.setdefault("charge_notes", []).append({
                            "label": _CHARGE_NOTES[label], "amount": _money(amount), "row": row_number, "sheet": sheet,
                        })
                    except ValueError as error:
                        _push(bill["errors"], f"{sheet} row {row_number}: {error}")
                    if cache_missing:
                        _push(bill["errors"], f"{sheet} row {row_number}: formula has no calculated value.")
                continue
            if label == "grrtotal":
                if bill is None:
                    orphan_rows.append({"sheet":sheet,"row":row_number,"reason":"GRR Total has no receipt or is repeated."})
                else:
                    bill["source_rows"].append(row_number)
                    try:
                        bill["declared_total"] = _money(_source_number(row[10], "GRR Total",2,nonnegative=True))
                    except ValueError as error:
                        _push(bill["errors"], f"Row {row_number}: {error}")
                    if cache_missing:
                        _push(bill["errors"], f"{sheet} row {row_number}: formula has no calculated value.")
                    _finish_bill(bill)
                    bill = None
                continue
            if label == "vendortotal":
                if bill is not None:
                    _finish_bill(bill)
                    bill = None
                if supplier is None:
                    orphan_rows.append({"sheet":sheet,"row":row_number,"reason":"Vendor Total has no supplier."})
                else:
                    supplier["source_rows"].append(row_number)
                    if supplier["declared_total"] != "":
                        _push(supplier["errors"], "Supplier has repeated Vendor Total controls.")
                    try:
                        supplier["declared_total"] = _money(_source_number(row[10], "Vendor Total",2,nonnegative=True))
                    except ValueError as error:
                        _push(supplier["errors"], f"Row {row_number}: {error}")
                    if cache_missing:
                        _push(supplier["errors"], f"{sheet} row {row_number}: formula has no calculated value.")
                continue
            if label == "grandtotal":
                if bill is not None:
                    _finish_bill(bill)
                    bill = None
                control = {"sheet":sheet,"source_rows":[row_number],"declared_total":"","valid":False,"errors":[]}
                try:
                    control["declared_total"] = _money(_source_number(row[10], "Grand Total",2,nonnegative=True))
                except ValueError as error:
                    _push(control["errors"], f"Row {row_number}: {error}")
                if cache_missing:
                    _push(control["errors"], f"{sheet} row {row_number}: formula has no calculated value.")
                grand_controls.append(control)
                grand_seen = True
                continue
            message = f"{sheet} row {row_number}: unrecognized populated receipt row."
            if bill:
                _push(bill["errors"], message)
                bill["source_rows"].append(row_number)
            else:
                orphan_rows.append({"sheet":sheet,"row":row_number,"reason":message})
        if bill is not None:
            _finish_bill(bill)
    if not sheets_used:
        raise ValueError("No supported IDS Receipt Register table was found. Keep the original Item Code, Quantity, Rate and Local Value columns.")
    if not bills:
        _push(errors, "Receipt Register contains no receipt/GRR documents.")
    duplicates = Counter(bill["receipt_number"] for bill in bills if bill["receipt_number"])
    supplier_bills = defaultdict(list)
    for bill in bills:
        if duplicates[bill["receipt_number"]] > 1:
            _push(bill["errors"], "Receipt/GRR number appears more than once; repeated receipts have not been removed or added silently.")
        if bill["supplier_code"] and bill["bill_number"] and bill["bill_date"]:
            supplier_bills[(bill["supplier_code"],bill["bill_number"],bill["bill_date"])].append(bill)
    for group in supplier_bills.values():
        if len(group)>1:
            for bill in group:
                _push(bill["errors"], "The same supplier bill/date spans multiple receipts. Confirm final invoice grouping before entry.")
    for bill in bills:
        bill["valid"] = not bill["errors"]
    for supplier in suppliers:
        supplier_total = sum((Decimal(bill["declared_total"]) for bill in supplier["_bills"] if bill["declared_total"] != ""),_ZERO)
        supplier["receipt_total"] = _money(supplier_total)
        if supplier["declared_total"] == "":
            _push(supplier["errors"], "Supplier section is missing its Vendor Total control.")
        elif supplier_total != Decimal(supplier["declared_total"]):
            _push(supplier["errors"], "Supplier receipt totals do not equal Vendor Total.")
        if any(not bill["valid"] for bill in supplier["_bills"]):
            _push(supplier["errors"], "Supplier includes a receipt that needs checking.")
        supplier["receipt_count"] = len(supplier.pop("_bills"))
        supplier["valid"] = not supplier["errors"]
    total = sum((Decimal(bill["local_value_total"]) for bill in bills),_ZERO)
    for sheet in sheets_used:
        selected = [control for control in grand_controls if control["sheet"] == sheet]
        if len(selected) != 1:
            _push(errors, f"{sheet}: exactly one Grand Total control is required.")
    for control in grand_controls:
        sheet_total = sum((Decimal(bill["local_value_total"]) for bill in bills if bill["sheet"] == control["sheet"]),_ZERO)
        control["receipt_total"] = _money(sheet_total)
        if control["declared_total"] != "" and Decimal(control["declared_total"]) != sheet_total:
            _push(control["errors"], "Receipt Local Values do not equal Grand Total.")
        control["valid"] = not control["errors"]
        for message in control["errors"]:
            _push(errors, f"{control['sheet']}: {message}")
    if orphan_rows:
        _push(errors, "Some populated rows do not belong to a recognized receipt; check the source rows.")
    if any(not bill["valid"] for bill in bills):
        _push(errors, "One or more receipts need checking.")
    if any(not supplier["valid"] for supplier in suppliers):
        _push(errors, "One or more supplier controls need checking.")
    days = [bill["receipt_date"] for bill in bills if bill["receipt_date"]]
    notes = ["Dates are the earliest/latest receipts observed in this export; this does not prove the report includes every transaction in the period.",
             "Local Values are receipt valuations, not a confirmed final tax-inclusive supplier invoice total. Tax amounts and GSTIN are not inferred.",
             "CC/Exp.Date values are retained as department hints only; store, expense and inventory mappings require confirmation."]
    if roundoff_count:
        notes.append("Printed round-off annotations are retained separately and are not added to Local Values; receipt controls must reconcile as exported.")
    if any(bill.get("charge_notes") for bill in bills):
        notes.append("Printed charge notes are kept separately. Compare the GRR total with the supplier invoice before approving the bill amount.")
    if rate_differences:
        notes.append("Some displayed quantity × rate calculations differ from Local Value. Source Local Value is retained; rounded rates are not used to replace it.")
    return {"format":"ids_receipts","source":str(path),"period":{"from":min(days) if days else "","to":max(days) if days else ""},
            "bills":bills,"bill_count":len(bills),"supplier_controls":suppliers,
            "grand_control":grand_controls[0] if len(grand_controls)==1 else None,"grand_controls":grand_controls,
            "total":_money(total),"valid":not errors,"errors":errors,"notes":notes,"orphan_rows":orphan_rows,
            "summary":{"bills":len(bills),"suppliers":len(suppliers),"item_rows":sum(len(bill["items"]) for bill in bills),
                       "roundoff_annotations":roundoff_count,"displayed_rate_differences":rate_differences}}
