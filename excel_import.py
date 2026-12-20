"""Read Excel sales sources into unapproved, traceable BillBridge queue items.

No Tally connection or workbook write occurs here. GSTR invoice values are
non-additive headers; taxable/tax detail values are additive source amounts.
Hotel front-office tax reports can be residual after advances and are always
held for checking against the complete folio. Room transfers also need their
original revenue/tax detail. Runtime dependency: openpyxl.

SPDX-License-Identifier: MIT
"""
from __future__ import annotations

from collections import Counter, defaultdict
from copy import deepcopy
from datetime import date, datetime
from decimal import Decimal
from functools import lru_cache
from io import BytesIO
import json
import hashlib
from pathlib import Path
import re

from bulk_core import BatchItem, _duplicates
from core import _decimal, _money, _normal, validate_draft


_ZERO = Decimal("0")
_TAXES = {"IGST": "igst", "CGST": "cgst", "SGST": "sgstutgst", "CESS": "cessamount", "Other Taxes": "othertaxes"}
_NUMERIC = {"invoicevalue", "taxablevalueofinvoice", "igst", "cgst", "sgstutgst", "cessamount", "totaltaxcess", "othertaxes", "enteramountofadvancetobeadjustedhere", "proportionatecessadjustedagainstthisadvance", "taxableamount", "total", "netamount", "nettamount", "amount", "paidouts", "tip"}


def _key(value):
    return re.sub(r"[^a-z0-9]", "", str(value or "").lower())


def _string(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _date(value):
    if isinstance(value, (date, datetime)):
        return value.strftime("%Y-%m-%d")
    text = _string(value)
    if re.fullmatch(r"\d{1,2}[-/]\w{1,3}[-/]\d{2}", text):
        raise ValueError("Excel dates must use a four-digit year; no century is assumed.")
    for pattern in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d-%b-%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, pattern).date().isoformat()
        except ValueError:
            pass
    raise ValueError("Missing or invalid invoice date.")


def _amount(value, required=False):
    if value is None or _string(value) == "":
        if required:
            raise ValueError("A required source amount is blank or has no calculated value.")
        return _ZERO
    return _decimal(value)


def _sheet_rows(path):
    """Reuse parsed values only for the exact current workbook contents."""
    source=Path(path).resolve();digest=hashlib.sha256(source.read_bytes()).hexdigest()
    rows=_cached_sheet_rows(str(source),digest)
    if hashlib.sha256(source.read_bytes()).hexdigest()!=digest:
        raise ValueError('The workbook changed while being read. Attach it again and check.')
    return deepcopy(rows)


@lru_cache(maxsize=3)
def _cached_sheet_rows(path,digest):
    data=Path(path).read_bytes()
    if hashlib.sha256(data).hexdigest()!=digest:
        raise ValueError('The workbook changed while being read. Attach it again and check.')
    return _read_sheet_rows(data)


def _read_sheet_rows(data):
    """Read cached values and formula metadata, with bounded worksheet sizes."""
    from openpyxl import load_workbook
    value_book = load_workbook(BytesIO(data), read_only=True, data_only=True, keep_links=False)
    formula_book = load_workbook(BytesIO(data), read_only=True, data_only=False, keep_links=False)
    try:
        output = []
        for sheet in value_book.worksheets:
            if sheet.max_row > 200000 or sheet.max_column > 150:
                raise ValueError("Use a workbook with at most 200,000 rows and 150 columns per sheet.")
            values = list(sheet.values)
            formulas = list(formula_book[sheet.title].values)
            missing = set()
            for index, row in enumerate(formulas):
                for column, value in enumerate(row):
                    cached = values[index][column] if index < len(values) and column < len(values[index]) else None
                    if isinstance(value, str) and value.startswith("=") and cached is None:
                        missing.add((index + 1, column))
            output.append((sheet.title, values, missing))
        return output
    finally:
        value_book.close()
        formula_book.close()


def _find_header(rows, required):
    for index, row in enumerate(rows[:30]):
        names = [_key(value) for value in row]
        if required <= set(names):
            if len([name for name in names if name]) != len(set(name for name in names if name)):
                raise ValueError("The source has duplicate column names; make its headers unique.")
            return index, names
    return None


def _records(sheet, required):
    title, rows, missing = sheet
    header = _find_header(rows, required)
    if header is None:
        return []
    index, names = header
    records = []
    for offset, values in enumerate(rows[index + 1:], index + 2):
        if not any(value is not None and _string(value) for value in values):
            continue
        record = dict(zip(names, values))
        record["_row"], record["_sheet"] = offset, title
        record["_errors"] = [f"{title} row {offset}: formula in {names[column] or 'unnamed column'} has no cached value; recalculate and save the workbook in Excel."
                             for row, column in missing if row == offset and column < len(names)]
        records.append(record)
    return records


def _revenue_keys(record):
    module, submodule = _string(record.get("modulecode")), _string(record.get("submodule"))
    description = " ".join(_string(record.get("itemdescription")).split())
    outlet = _string(record.get("outletcode")) or submodule
    rate = _string(record.get("gstrate"))
    return " / ".join((module, submodule, description, rate)), " / ".join((module, submodule, outlet, rate))


def settlement_key(payment):
    """Scope company/OTA settlements by their explicit source company code."""
    mode = _string(payment.get("mode")).upper()
    if mode == "CMP":
        match = re.match(r"^\s*([A-Za-z]+[0-9]+)\s*(?:/|$)", _string(payment.get("description")))
        return f"CMP / {match.group(1).upper()}" if match else "CMP / Missing company code"
    return mode


def _summary_index(sheets):
    result = defaultdict(list)
    for sheet in sheets:
        for row in _records(sheet, {"modulecode", "submodule", "billdate", "invoice", "invoicevalue", "taxableamount"}):
            if not _string(row.get("invoice")):
                continue
            try:
                day = _date(row.get("billdate"))
            except ValueError:
                day = ""
            result[(_string(row.get("modulecode")), _string(row.get("submodule")), _string(row.get("invoice")), day)].append(row)
    return result


def _reconcile_summary(key, rows, summaries):
    matches = summaries.get(key, [])
    if len(matches) != 1:
        return ["A unique matching Tax Summary control row is required for this detailed invoice."]
    summary = matches[0]
    errors = list(summary["_errors"])
    comparisons = {"taxablevalueofinvoice": "taxableamount", "igst": "integratedtax", "cgst": "centraltax", "sgstutgst": "stateuttax", "cessamount": "cess", "othertaxes": "othertaxes"}
    try:
        repeated_totals = {_amount(row.get("invoicevalue"), True) for row in rows}
        if len(repeated_totals) != 1 or next(iter(repeated_totals)) != _amount(summary.get("invoicevalue"), True):
            errors.append("Detailed invoice value disagrees with Tax Summary; recalculate or correct the source workbook.")
        for source, control in comparisons.items():
            detail = sum((_amount(row.get(source), source == "taxablevalueofinvoice") for row in rows), _ZERO)
            if detail != _amount(summary.get(control), control == "taxableamount"):
                errors.append(f"Detailed {source} disagrees with Tax Summary; check its original rows.")
        computed_taxes = sum((_amount(row.get(source)) for row in rows for source in ("igst", "cgst", "sgstutgst", "cessamount")), _ZERO)
        if "taxamount" in summary and _amount(summary.get("taxamount")) != computed_taxes:
            errors.append("Tax Summary total tax disagrees with the individual source tax amounts.")
    except ValueError as error:
        errors.append(str(error))
    return errors


def _settlements(sheets):
    bills, cancelled = [], []
    for title, rows, missing in sheets:
        header = _find_header(rows, {"billdate", "bill", "mode", "amount"})
        if header is None:
            continue
        header_index, names = header
        outlet, current = "", None
        for index, values in enumerate(rows[header_index + 1:], header_index + 2):
            r = dict(zip(names, values))
            first = _string(values[0]) if values else ""
            section = re.match(r"^([A-Za-z0-9]+)\s*-\s*\S", first)
            if section and not _string(r.get("bill")):
                outlet, current = section.group(1).upper(), None
                continue
            if any("cancelled" in _string(value).lower() or "canceled" in _string(value).lower() for value in values) and not _string(r.get("bill")):
                cancelled.append({"sheet": title, "row": index, "outlet": outlet, "short_bill": first})
                current = None
                continue
            mode = _string(r.get("mode")).upper()
            if _string(r.get("billdate")) and _string(r.get("bill")):
                current = {"sheet": title, "rows": [index], "outlet": outlet, "short_bill": _string(r["bill"]), "date": "", "net": None, "payments": [], "errors": []}
                try:
                    current["date"] = _date(r["billdate"])
                    current["net"] = _amount(r.get("nettamount", r.get("netamount")), True)
                except ValueError as error:
                    current["errors"].append(str(error))
                bills.append(current)
            elif mode and current is not None and not first and not _string(r.get("bill")):
                current["rows"].append(index)
            else:
                # Blank and meal-section rows terminate continuation attachment.
                current = None
                continue
            if current is not None:
                current["errors"].extend(f"{title} row {index}: formula has no cached value." for row, _ in missing if row == index)
                try:
                    amount = _amount(r.get("amount"), True)
                    if amount <= 0:
                        current["errors"].append("Settlement payments must be positive; zero or refund amounts need manual review.")
                    current["payments"].append({"mode": mode, "amount": amount, "description": _string(r.get("description")), "row": index})
                    if _amount(r.get("paidouts")) or _amount(r.get("tip")):
                        current["errors"].append("Paid outs or tips require their original accounting breakdown.")
                except ValueError as error:
                    current["errors"].append(str(error))
    for bill in bills:
        if bill["net"] is not None and sum((payment["amount"] for payment in bill["payments"]), _ZERO) != bill["net"]:
            bill["errors"].append("Settlement payment amounts do not add up to its net bill amount.")
        modes = {payment["mode"] for payment in bill["payments"]}
        bill["classification"] = "void" if "VOD" in modes else "room_transfer" if "GST" in modes else "direct"
    return bills, cancelled


@lru_cache(maxsize=2)
def _indexed_gstr_records(path, digest):
    """Only index immutable, byte-verified source rows. No tax decision is cached."""
    rows=_load(path)[1]
    if hashlib.sha256(Path(path).read_bytes()).hexdigest()!=digest:
        raise ValueError('GSTR workbook changed during checking. Attach it again.')
    grouped={}
    for row in rows:
        grouped.setdefault(_string(row.get('invoicenumber')),[]).append(row)
    return grouped


def invoice_proof_rows(path, digest, reference, day):
    source=Path(path).resolve()
    if hashlib.sha256(source.read_bytes()).hexdigest()!=digest:
        raise ValueError('GSTR workbook changed after preparation. Check again.')
    indexed=_indexed_gstr_records(str(source),digest)
    return [deepcopy(row) for row in indexed.get(reference,()) if _date(row.get('invoicedate'))==day]


def _load(path):
    sheets = _sheet_rows(path)
    detailed = []
    for sheet in sheets:
        detailed.extend(_records(sheet, {"modulecode", "submodule", "invoicenumber", "invoicedate", "itemdescription", "taxablevalueofinvoice", "invoicevalue"}))
    if detailed:
        return "gstr", detailed, sheets
    simple = []
    for sheet in sheets:
        simple.extend(_records(sheet, {"invoicenumber", "date", "partyledger", "salesledger", "taxableamount", "total"}) or _records(sheet, {"invoicenumber", "invoicedate", "partyledger", "salesledger", "taxableamount", "total"}))
    if simple:
        return "simple", simple, sheets
    bills, _ = _settlements(sheets)
    if bills:
        return "settlements", bills, sheets
    raise ValueError("No supported sales table was found. Choose a GSTR Tax Detailed report or the simple sales column format.")


def inspect_workbook(path):
    """Inspect supported source keys without changing a workbook or connecting."""
    format_name, records, sheets = _load(path)
    result = {"format": format_name, "revenue_keys": [], "revenue_default_keys": [], "recipient_keys": [], "mode_keys": [], "summary": {"source": str(path), "rows": len(records)}}
    if format_name == "gstr":
        pairs = [_revenue_keys(record) for record in records]
        result["revenue_keys"] = sorted({pair[0] for pair in pairs}, key=str.casefold)
        result["revenue_default_keys"] = sorted({pair[1] for pair in pairs}, key=str.casefold)
        result["recipient_keys"] = sorted({_string(record.get("nameofrecipient")) for record in records if _string(record.get("nameofrecipient"))}, key=str.casefold)
        group_keys = {(_string(r.get("modulecode")), _string(r.get("submodule")), _string(r.get("invoicenumber")), _string(r.get("invoicedate"))) for r in records}
        result["summary"]["invoices"] = len(group_keys)
        result["summary"]["modules"] = dict(Counter(f"{key[0]} / {key[1]}" for key in group_keys))
        result["summary"]["front_office_requires_folio"] = sum(key[0].upper() == "FOM" for key in group_keys)
        result["summary"]["tax_summary_control_rows"] = sum(len(rows) for rows in _summary_index(sheets).values())
        result["summary"]["unsupported_sections"] = [{"sheet": title, "nonempty_rows_after_header": sum(any(value is not None and _string(value) for value in row) for row in rows[1:])}
                                                      for title, rows, _ in sheets if _key(title) in {"creditdebitnote", "advancereceived", "advanceadjustment"} and len(rows) > 1]
    elif format_name == "simple":
        result["recipient_keys"] = sorted({_string(r.get("partyledger")) for r in records}, key=str.casefold)
        result["revenue_keys"] = sorted({_string(r.get("salesledger")) for r in records}, key=str.casefold)
        result["summary"]["invoices"] = len(records)
    else:
        bills, cancelled = _settlements(sheets)
        result["mode_keys"] = sorted({settlement_key(payment) for bill in bills for payment in bill["payments"] if payment["mode"] not in {"GST", "VOD"}})
        result["summary"].update({"invoices": len(bills), "payment_lines": sum(len(bill["payments"]) for bill in bills), "cancelled_reprints": len(cancelled)})
        for classification in ("direct", "room_transfer", "void"):
            selected = [bill for bill in bills if bill["classification"] == classification]
            result["summary"][classification] = {"count": len(selected), "amount": _money(sum((bill["net"] or _ZERO for bill in selected), _ZERO))}
    return result


def suggest_mappings(info, profile):
    """Suggest exact existing names only; confirmation remains in the mapping UI."""
    result = {"revenue": {}, "revenue_defaults": {}, "parties": {}, "settlement": {}, "taxes": {}, "roundoff": "", "allow_roundoff": False, "use_net_sales": True}
    known = set(profile.get("ledgers", []))
    descriptions = {_normal(key): ledger for key, ledger in profile.get("sales_description_map", {}).items() if ledger in known}
    for key in info.get("revenue_keys", []):
        parts = key.split(" / ")
        description = parts[2] if len(parts) == 4 else key
        if _normal(description) in descriptions:
            ledger=descriptions[_normal(description)]
            named_rate=re.search(r'@\s*([0-9.]+)\s*%\s*$',ledger)
            staff_zero=(len(parts)==4 and _key(description)in('staffcontribution','servicecharge','servicecharges')
                        and not _amount(parts[3])and profile.get('ledger_parents',{}).get(ledger)=='Current Liabilities')
            if len(parts)==4 and named_rate and _amount(named_rate[1])!=_amount(parts[3])and not staff_zero:continue
            result["revenue"][key] = ledger
        elif info.get('format')=='simple' and description in known:
            result["revenue"][key] = description
    for name in info.get("recipient_keys", []):
        if name in known:
            result["parties"][name] = name
    for head in _TAXES:
        matches = [name for name in known if name.casefold() == head.casefold()]
        if len(matches) == 1:
            result["taxes"][head] = matches[0]
    matches = [name for name in known if re.fullmatch(r"round\s*off", name, re.I)]
    if len(matches) == 1:
        result["roundoff"] = matches[0]
    return result


def _party(records, profile, mappings):
    names = {_string(record.get("nameofrecipient", record.get("partyledger"))) for record in records} - {""}
    gstins = {_string(record.get("gstinuinofrecipient")).upper() for record in records} - {""}
    if len(names) > 1 or len(gstins) > 1:
        return "", ["The invoice has conflicting recipient names or GSTIN values."]
    name = next(iter(names), "")
    explicit = mappings.get("parties", {}).get(name, "")
    if explicit:
        return explicit, []
    known = set(profile.get("ledgers", []))
    candidates = set()
    if name in known:
        candidates.add(name)
    if gstins:
        gstin = next(iter(gstins))
        candidates.update(party for party, value in profile.get("party_gstins", {}).items() if party in known and _string(value).upper() == gstin)
    if len(candidates) == 1:
        return next(iter(candidates)), []
    return "", [f"Confirm the existing party ledger for {name or 'this recipient'}. Missing or ambiguous exact mapping."]


def _draft(reference, day, total, party, profile):
    return {"kind": "Sales", "date": day, "reference_date": day, "reference": reference, "party": party, "total": _money(total) if total is not None else "",
            "narration": f"Excel sales bill {reference}" if reference else "Excel settlement requiring original tax details",
            "voucher_number": reference if profile.get("sales_invoice_as_voucher_number") else "", "party_gstin": profile.get("party_gstins", {}).get(party, ""),
            "place_of_supply": profile.get("party_states", {}).get(party, profile.get("state", "")), "gst_registration_type": profile.get("party_registration_types", {}).get(party, ""),
            "persisted_view": "Accounting Voucher View", "entries": []}


def _finish(item, errors, profile, provenance):
    source_ledger = next((row["ledger"] for row in item.draft.get("entries", []) if not row.get("is_party") and row.get("credit")), "")
    item.parsed.update(deepcopy(item.draft))
    item.parsed.update({"source": provenance, "ledger": source_ledger, "entries_review_required": bool(errors), "entries_complete": not bool(errors),
                        "source_summary": f"{Path(provenance.get('workbook', item.path)).name} / {provenance.get('sheet', '')} / rows {','.join(map(str,provenance.get('rows', [])))}" + (f" / {provenance['outlet']} bill {provenance.get('short_bill','')}" if provenance.get("outlet") else "")})
    item.text = json.dumps({"source": provenance, "notes": errors, "draft": item.draft}, ensure_ascii=False, indent=2, default=str)
    if not errors:
        errors = validate_draft(item.draft, profile)
    item.status = "Needs correction" if errors else "Ready"
    item.message = "\n".join(dict.fromkeys(errors)) if errors else "Prepared from Excel. Check the source values and every posting line before approval."
    if errors:
        item.parsed["entries_review_required"], item.parsed["entries_complete"] = True, False
    return item


def _tax_lines(totals, mappings, known, credits, errors):
    for head, amount in totals.items():
        if not amount:
            continue
        ledger = mappings.get("taxes", {}).get(head, "")
        if ledger not in known:
            errors.append(f"Map the source {head} amount to an existing ledger.")
        else:
            credits[ledger] += amount


def _lines(party_debits, credits, total, mappings, profile, errors, xml_payment=False):
    difference = total - sum(credits.values(), _ZERO)
    if difference:
        ledger = mappings.get("roundoff", "")
        if mappings.get("allow_roundoff") is True and xml_payment and abs(difference) <= Decimal("2.00") and ledger in profile.get("ledgers", []):
            credits[ledger] += difference
        else:
            errors.append(f"Source amounts differ by {_money(difference)}. Attach the matching IDS RoundOff entry or correct the source breakdown.")
    rows = [{"ledger": ledger, "debit": _money(amount), "credit": "", "is_party": True} for ledger, amount in party_debits.items() if amount]
    rows.extend({"ledger": ledger, "debit": _money(-amount) if amount < 0 else "", "credit": _money(amount) if amount > 0 else "", "is_party": False} for ledger, amount in credits.items() if amount)
    return rows


def _short_bill(reference):
    match = re.search(r"(\d+)$", _string(reference))
    return int(match.group(1)) if match else None


def _held_settlement(path, bill, reason, profile):
    provenance = {"workbook": str(path), "sheet": bill["sheet"], "rows": bill["rows"], "outlet": bill["outlet"], "short_bill": bill["short_bill"], "settlement_payments": [{**payment, "amount": _money(payment["amount"])} for payment in bill["payments"]]}
    item = BatchItem(str(path), "Sales", _draft("", bill["date"], bill["net"], "", profile))
    return _finish(item, [reason] + bill["errors"], profile, provenance)


def prepare_excel(path, profile, mappings=None, settlement_path="", on_progress=None, cancel_event=None, native_xml_path="", invoice_reference=None):
    """Return unreviewed BatchItems; no read or save is made to Tally.

    Mappings dictionaries: revenue (full source key), revenue_defaults (outlet
    group key), parties (recipient), settlement (payment mode), taxes (head),
    roundoff (ledger), allow_roundoff (bool), use_net_sales (explicit bool).
    Native IDS XML supplies narration/reference controls. Without a payment
    workbook, strict POS payment evidence can supply collection debits; GSTR
    still supplies all revenue and taxes. Ambiguous XML accounting stays held.
    """
    profile, mappings = deepcopy(profile), deepcopy(mappings or {})
    format_name, records, sheets = _load(path)
    if invoice_reference is not None and(format_name!='gstr'or settlement_path):
        raise ValueError('A single-bill proof requires detailed GSTR without a separate settlement workbook.')
    native_reference = None
    if native_xml_path:
        from ids_native_xml import read_ids_xml
        native_reference = read_ids_xml(native_xml_path)
    summaries = _summary_index(sheets) if format_name == "gstr" else {}
    if format_name == "settlements":
        bills, cancelled = _settlements(sheets)
        return [_held_settlement(path, bill, "This settlement workbook has no tax or revenue details. Select the corresponding detailed sales report; never calculate sales or GST from payment modes.", profile)
                for bill in bills if bill["classification"] != "void"]
    settlement_bills, cancelled = [], []
    if settlement_path:
        settlement_bills, cancelled = _settlements(_sheet_rows(settlement_path))
    settlement_index = defaultdict(list)
    for bill in settlement_bills:
        if bill["classification"] == "direct":
            try:
                number = int(bill["short_bill"])
            except ValueError:
                number = None
            settlement_index[(bill["outlet"].upper(), number, bill["date"])].append(bill)
    groups = defaultdict(list)
    for record in records:
        try:
            day = _date(record.get("invoicedate", record.get("date")))
        except ValueError:
            day = ""
        reference = _string(record.get("invoicenumber"))
        if format_name == "gstr":
            key = (_string(record.get("modulecode")), _string(record.get("submodule")), reference, day)
        else:
            key = ("simple", record["_sheet"], reference, day, record["_row"])
        groups[key].append(record)
    if invoice_reference is not None:
        groups={key:rows for key,rows in groups.items()if key[2]==invoice_reference}
    items, consumed = [], set()
    known = set(profile.get("ledgers", []))
    for key, source_rows in groups.items():
        module, submodule, reference, day = key[:4]
        provenance = {"workbook": str(path), "sheet": source_rows[0]["_sheet"], "rows": [row["_row"] for row in source_rows], "module": module, "submodule": submodule,
                      "revenue_keys": sorted({_revenue_keys(row)[0] for row in source_rows}) if format_name == "gstr" else []}
        item = BatchItem(str(path), "Sales", _draft(reference, day, None, "", profile))
        if cancel_event is not None and cancel_event.is_set():
            item.status, item.message = "Not processed", "Cancelled before preparing this invoice."
            item.parsed["source"] = provenance
            if module.upper() == "POS":
                matching = settlement_index.get((submodule.upper(), _short_bill(reference), day), [])
                if len(matching) == 1:
                    consumed.add(id(matching[0]))
            items.append(item)
            if on_progress is not None:
                on_progress(len(items), len(groups), item)
            continue
        errors = [error for row in source_rows for error in row["_errors"]]
        party, party_errors = _party(source_rows, profile, mappings)
        credits, party_debits, taxes = defaultdict(lambda: _ZERO), defaultdict(lambda: _ZERO), defaultdict(lambda: _ZERO)
        total = None
        try:
            if not reference or not day:
                errors.append("Invoice number and a valid invoice date are required.")
            if format_name == "gstr":
                errors.extend(_reconcile_summary(key, source_rows, summaries))
                source_totals = {_amount(row.get("invoicevalue"), True) for row in source_rows}
                if len(source_totals) != 1:
                    errors.append("Repeated invoice values conflict; do not sum or choose one of them.")
                else:
                    total = next(iter(source_totals))
                for row in source_rows:
                    amount = _amount(row.get("taxablevalueofinvoice"), True)
                    if amount < 0:
                        errors.append("Negative or refund detail needs manual accounting.")
                    full_key, default_key = _revenue_keys(row)
                    ledger = mappings.get("revenue", {}).get(full_key) or mappings.get("revenue_defaults", {}).get(default_key)
                    if amount and ledger not in known:
                        errors.append(f"Map revenue category: {full_key}")
                    elif amount:
                        credits[ledger] += amount
                    for head, source_column in _TAXES.items():
                        value = _amount(row.get(source_column))
                        if value < 0:
                            errors.append("Negative tax amounts need manual accounting.")
                        taxes[head] += value
                    if _amount(row.get("enteramountofadvancetobeadjustedhere")) or _amount(row.get("proportionatecessadjustedagainstthisadvance")):
                        errors.append("This source includes an advance adjustment; check the full original invoice and its advance entries.")
                if module.upper() == "FOM":
                    errors.append("Front-office GSTR values may be residual after advances. Read the complete original folio and enter its full sales, taxes and advance allocations manually.")
                    errors.extend(party_errors)
                elif module.upper() == "POS":
                    matches = settlement_index.get((submodule.upper(), _short_bill(reference), day), [])
                    if not settlement_path and native_reference is not None:
                        from xml_pos_payments import xml_pos_payment
                        matches=[xml_pos_payment(native_reference,reference,day,total,mappings,profile)]
                    if len(matches) != 1:
                        errors.append("No unique matching settlement bill exists for this outlet, full invoice suffix and date.")
                    else:
                        bill = matches[0]
                        consumed.add(id(bill))
                        provenance["settlement"] = {"workbook": str(settlement_path or native_xml_path), "sheet": bill["sheet"], "rows": bill["rows"], "short_bill": bill.get("short_bill",_short_bill(reference))}
                        if bill.get('xml_proof'):
                            provenance['xml_payment_proof']={**bill['xml_proof'],'gstr_path':str(path),'gstr_sha256':hashlib.sha256(Path(path).read_bytes()).hexdigest()}
                        provenance['settlement_payments'] = [{**payment, 'amount': _money(payment['amount'])} for payment in bill['payments']]
                        errors.extend(bill["errors"])
                        if total is not None and bill["net"] is not None:
                            if abs(bill["net"] - total) > (Decimal("2.00") if bill.get("xml_proof") else Decimal("1.00")):
                                errors.append("Settlement net and source invoice value differ by more than 1.00; check the original bill.")
                            total = bill["net"]
                        for payment in bill["payments"]:
                            payment_key = settlement_key(payment)
                            ledger = payment.get('ledger','') if bill.get('xml_proof') else mappings.get("settlement", {}).get(payment_key, "")
                            if ledger not in known:
                                errors.append(f"Map settlement mode {payment_key} to an existing ledger.")
                            else:
                                party_debits[ledger] += payment["amount"]
                        party = next(iter(party_debits), "")
                    buyer_names = {_string(row.get("nameofrecipient")) for row in source_rows} - {""}
                    buyer_gstins = {_string(row.get("gstinuinofrecipient")).upper() for row in source_rows} - {""}
                    places = {_string(row.get("placeofsupply")) for row in source_rows} - {""}
                    counter_types={_key(row.get('counterpartytype')) for row in source_rows}-{''}
                    registration='Unregistered/Consumer' if counter_types and counter_types <= {'unregisteredperson','unregistered','consumer','b2c'} else ('Regular' if buyer_gstins else '')
                    provenance["buyer"] = {"name": next(iter(buyer_names), "") if len(buyer_names) <= 1 else "", "gstin": next(iter(buyer_gstins), "") if len(buyer_gstins) <= 1 else "", "place_of_supply": next(iter(places), "") if len(places) <= 1 else "",'registration_type':registration,'source_counterparty_types':sorted(counter_types)}
                    if registration=='Unregistered/Consumer' and buyer_gstins:
                        errors.append('The source marks this buyer unregistered but provides a GSTIN. Correct the conflicting source details first.')
                    if len(counter_types)>1 or len(places)>1:
                        errors.append('The source has conflicting buyer registration types or places of supply.')
                    if len(buyer_names) > 1 or len(buyer_gstins) > 1:
                        errors.append("The source invoice has conflicting buyer names or GSTIN values; check its original invoice.")
                    elif buyer_gstins and _string(profile.get("party_gstins", {}).get(party)).upper() != next(iter(buyer_gstins)):
                        try:
                            from pos_buyers import registered_buyer
                            if mappings.get('separate_receipts')is not True or not provenance.get('xml_payment_proof'):
                                raise ValueError('Registered POS collections need exact IDS XML payment proof and separate Sales / Receipts.')
                            registered_buyer(provenance['buyer'],profile,mappings,day)
                            provenance['registered_pos_split']=True
                        except ValueError as error:
                            item.parsed["requires_tally_manual"] = True
                            errors.append("This registered buyer differs from the payment ledger. "+str(error))
                    if mappings.get("use_net_sales") is not True:
                        errors.append("Confirm use of the GSTR net taxable sales amounts. A separate gross-sales and discount breakdown requires the detailed sales report.")
                else:
                    errors.append("This module requires manual accounting review.")
            else:
                errors.extend(party_errors)
                row = source_rows[0]
                total = _amount(row.get("total"), True)
                ledger_name = _string(row.get("salesledger"))
                ledger = mappings.get("revenue", {}).get(ledger_name, ledger_name)
                if ledger not in known:
                    errors.append(f"Map sales ledger {ledger_name} to an existing ledger.")
                else:
                    source_amount = _amount(row.get("taxableamount"), True)
                    if source_amount < 0:
                        errors.append("Negative or refund sales amounts require manual accounting.")
                    credits[ledger] += source_amount
                taxes.update({head: _amount(row.get(_key(head))) for head in _TAXES})
                if any(amount < 0 for amount in taxes.values()):
                    errors.append("Negative or refund tax amounts require manual accounting.")
                if party:
                    party_debits[party] = total
            _tax_lines(taxes, mappings, known, credits, errors)
            item.draft = _draft(reference, day, total, party, profile)
            if provenance.get('xml_payment_proof'):item.draft['xml_payment_proof']=deepcopy(provenance['xml_payment_proof'])
            buyer=provenance.get('buyer',{})
            if buyer.get('registration_type'):
                item.draft['gst_registration_type']=buyer['registration_type']
                item.draft['party_gstin']=buyer.get('gstin','')
                if buyer.get('place_of_supply'):
                    item.draft['place_of_supply']=re.sub(r'\s*-\s*[0-9]{2}\s*$','',buyer['place_of_supply']).strip()
            if total is None or total <= 0:
                errors.append("A positive, unambiguous source invoice total is required.")
            if format_name == "gstr" and module.upper() == "FOM":
                item.draft["entries"] = []
            elif total is not None:
                item.draft["entries"] = _lines(party_debits, credits, total, mappings, profile, errors, bool(provenance.get("xml_payment_proof")))
            if errors:
                # Imported rows with incomplete mapping are never silently
                # approved by their apparently balanced subset of lines.
                item.draft["entries"] = []
        except (ValueError, TypeError, ArithmeticError) as error:
            errors.append(str(error))
            item.draft["entries"] = []
        provenance["net_taxable_sales"] = format_name == "gstr" and mappings.get("use_net_sales") is True
        provenance["source_invoice_values_not_summed"] = True
        item.parsed["excel_import"] = True
        if native_reference is not None:
            from ids_native_xml import match_ids_reference
            # Use the GSTR header rather than a possibly different settlement
            # amount when displaying XML versus source financial controls.
            source_total = None
            try:
                totals = {_amount(row.get('invoicevalue'), True) for row in source_rows} if format_name == 'gstr' else {total}
                if len(totals) == 1:
                    source_total = next(iter(totals))
            except ValueError:
                pass
            native = match_ids_reference(native_reference, reference, day, source_total, taxes, mappings.get('taxes', {}))
            if provenance.get('xml_payment_proof'):
                native['notes']=[n.replace('; XML amounts were not used.','; GSTR revenue and tax are retained.')for n in native['notes']if not n.startswith('IDS XML is reference only.')]
                native['notes'].append('Verified collection amounts come from IDS XML. Revenue and GST come from GSTR. Card brand is not inferred from the ledger.')
            provenance['native_xml'] = native
            if native['narration_applied']:
                item.draft['narration'] = native['narration']
        item = _finish(item, errors, profile, provenance)
        if provenance.get('registered_pos_split')and item.status=='Ready':
            item.status='Needs correction'
            item.message='Registered POS buyer checked. Prepare its customer Sales and separate source-proven collection Receipt.'
            item.parsed['registered_pos_split']=True
        if native_reference is not None:
            from ids_native_xml import reference_notes
            item.message += '\n' + reference_notes(item)
        items.append(item)
        if on_progress is not None:
            on_progress(len(items), len(groups), item)
    # Every unconsumed nonvoid settlement is visible: room transfers lack full
    # tax detail, and an unmatched direct bill needs its missing sales report.
    for bill in settlement_bills:
        if bill["classification"] == "void" or id(bill) in consumed:
            continue
        reason = "Room/guest transfer mode GST is a settlement, not a tax amount. The original revenue and tax details and full invoice number are required." if bill["classification"] == "room_transfer" else "This settlement bill has no matching detailed tax invoice. Obtain its original tax and revenue details; its full invoice number cannot be invented."
        held = _held_settlement(settlement_path, bill, reason, profile)
        if cancel_event is not None and cancel_event.is_set():
            held.status, held.message = "Not processed", "Cancelled before preparing this settlement."
        items.append(held)
    consumption = {"gstr_invoice_groups": len(groups), "settlement_bills": len(settlement_bills), "direct_settlements_consumed": len(consumed),
                   "room_transfers_held": sum(bill["classification"] == "room_transfer" for bill in settlement_bills),
                   "unmatched_direct_held": sum(bill["classification"] == "direct" and id(bill) not in consumed for bill in settlement_bills),
                   "void_bills_excluded": sum(bill["classification"] == "void" for bill in settlement_bills), "cancelled_reprints_excluded": len(cancelled)}
    for item in items:
        item.parsed["consumption_report"] = deepcopy(consumption)
    _duplicates(items, profile)
    return items
