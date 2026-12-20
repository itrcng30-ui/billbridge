"""Local, standard-library invoice review and Tally XML helpers.

The learned profile contains suggestions from existing entries. It is not a tax
calculation engine. Nothing in this module connects to or changes a Tally company.
"""
from __future__ import annotations

import codecs
from collections import Counter, defaultdict
from contextlib import contextmanager
from datetime import date as Date
from decimal import Decimal, InvalidOperation, localcontext
import hashlib
import io
import json
from pathlib import Path
import re
import tempfile
import unicodedata
import uuid
import xml.etree.ElementTree as ET


KINDS = ("Purchase", "Sales")
GST_REGISTRATION_TYPES = ("", "Regular", "Composition", "Unregistered/Consumer", "e-Commerce Operator")
_CENT = Decimal("0.01")
_ZERO = Decimal("0")
_ADJUSTMENT = re.compile(
    r"\b(?:c[ ._-]*gst|s[ ._-]*gst|i[ ._-]*gst|utgst|cess|tds|tcs)\b"
    r"|round[ ._-]*(?:off|ing)|discount|contribution|withholding", re.I
)
_TAX = re.compile(r"\b(?:c[ ._-]*gst|s[ ._-]*gst|i[ ._-]*gst|utgst|cess)\b", re.I)
_NUMERIC_REF = re.compile(r"&#(?:([0-9]+)|[xX]([0-9A-Fa-f]+));")
_BAD_CHAR = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
_AMOUNT_TOKEN = re.compile(r"(?<![\w.])(?:[0-9]{1,3}(?:,[0-9]{2,3})+|[0-9]+)(?:\.[0-9]{1,2})?(?![\w.%])")


def _tag(element):
    return element.tag.rsplit("}", 1)[-1] if isinstance(element.tag, str) else ""


def _children(element, name):
    return [child for child in element if _tag(child) == name]


def _text(element, name, default=""):
    nodes = _children(element, name)
    return (nodes[0].text or "").strip() if nodes else default


def _yes(value):
    return str(value).strip().casefold() in {"yes", "true", "1"}


def _normal(value):
    return " ".join(unicodedata.normalize("NFKC", str(value or "")).casefold().split())


def _xml_character(number):
    return number in (9, 10, 13) or 0x20 <= number <= 0xD7FF or 0xE000 <= number <= 0xFFFD or 0x10000 <= number <= 0x10FFFF


@contextmanager
def _sanitized_xml(path, *, data=None):
    """Repair only forbidden XML characters, never malformed markup or entities.

    Some Tally exports contain references such as &#4; that XML 1.0 forbids.
    A temporary stream keeps memory bounded for large exports. External DTDs and
    entity definitions are rejected; this is data, not an extensible XML document.
    """
    repairs = {"removed_numeric_references": 0, "removed_control_characters": 0}
    with (open(path, "rb") if data is None else io.BytesIO(data)) as source:
        head = source.read(256)
        source.seek(0)
        if head.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
            encoding = "utf-16"
        elif head.startswith(b"<\x00?\x00") or head.startswith(b"<\x00E\x00"):
            encoding = "utf-16-le"
        elif head.startswith(b"\x00<\x00?") or head.startswith(b"\x00<\x00E"):
            encoding = "utf-16-be"
        else:
            declared = re.search(br"encoding\s*=\s*['\"]([^'\"]+)['\"]", head, re.I)
            encoding = declared.group(1).decode("ascii") if declared else "utf-8-sig"
        with io.TextIOWrapper(source, encoding=encoding, errors="strict") as reader, tempfile.TemporaryFile("w+b") as cleaned:
            tail = ""
            first = True

            def repair_reference(match):
                try:
                    number = int(match.group(1), 10) if match.group(1) else int(match.group(2), 16)
                except ValueError:
                    return match.group(0)
                if _xml_character(number):
                    return match.group(0)
                repairs["removed_numeric_references"] += 1
                return ""

            while True:
                block = reader.read(1024 * 1024)
                final = not block
                chunk = tail + block
                tail = ""
                # Keep a partial entity or declaration across a chunk boundary.
                if not final:
                    split_at = max(chunk.rfind("&"), chunk.rfind("<!"))
                    if split_at >= max(0, len(chunk) - 256) and not re.search(r"[;>]", chunk[split_at:]):
                        tail, chunk = chunk[split_at:], chunk[:split_at]
                if re.search(r"<!\s*(?:DOCTYPE|ENTITY)\b", chunk, re.I):
                    raise ValueError("DTD and entity declarations are not accepted in a Tally export.")
                if first:
                    chunk = re.sub(r"(<\?xml\b[^>]*\bencoding\s*=\s*['\"])[^'\"]+(['\"])", r"\1utf-8\2", chunk, count=1, flags=re.I)
                    first = False
                chunk = _NUMERIC_REF.sub(repair_reference, chunk)
                chunk, removed = _BAD_CHAR.subn("", chunk)
                repairs["removed_control_characters"] += removed
                cleaned.write(chunk.encode("utf-8"))
                if final:
                    break
            cleaned.seek(0)
            yield cleaned, repairs


def _decimal(value):
    value = str(value or "0").strip().replace(",", "")
    try:
        number = Decimal(value)
    except (InvalidOperation, ValueError):
        raise ValueError("Enter a valid amount.") from None
    if not number.is_finite():
        raise ValueError("Amounts must be finite numbers.")
    if abs(number) > Decimal("999999999999999.99"):
        raise ValueError("Amount exceeds the supported limit.")
    with localcontext() as context:
        context.prec = 40
        if number != number.quantize(_CENT):
            raise ValueError("Amounts can have at most two decimal places.")
    return number


def _money(number):
    with localcontext() as context:
        context.prec = 40
        return format(number.quantize(_CENT), ".2f")


def _iso_date(value):
    if not isinstance(value, str) or not re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", value):
        raise ValueError("Use a date in YYYY-MM-DD format.")
    try:
        return Date.fromisoformat(value)
    except ValueError:
        raise ValueError("Enter a valid calendar date.") from None


def _kind(value, parents=None):
    canonical = {"purchase": "Purchase", "sales": "Sales"}
    normal = _normal(value)
    if normal in canonical:
        return canonical[normal]
    parent = (parents or {}).get(value, "")
    return canonical.get(_normal(parent), "")


def learn_profile(xml_path):
    """Learn accounting suggestions from an exported Tally XML file.

    Empty inventory/bill allocation placeholders do not count as actual entries.
    Vouchers repeated in a combined export are counted once by GUID, REMOTEID,
    or a nonzero master ID. Ledger names remain exact, including punctuation.
    """
    ledgers, parties, billwise = set(), set(), set()
    masters, type_parents = {}, {}
    company_names, company_gstins, company_states, company_registration_types = Counter(), Counter(), Counter(), Counter()
    party_gstins, party_states = {}, {}
    party_registration_counts = defaultdict(Counter)
    counts, raw_counts = Counter(), Counter()
    views = {kind: Counter() for kind in KINDS}
    invoice_flags = {kind: Counter() for kind in KINDS}
    inventory, bill_refs, tax_vouchers = Counter(), Counter(), Counter()
    main_counts = {kind: defaultdict(Counter) for kind in KINDS}
    seen, duplicate_count, unique_count = set(), 0, 0
    messages = []

    with _sanitized_xml(xml_path) as (stream, repairs):
        stack = []
        for event, element in ET.iterparse(stream, events=("start", "end")):
            if event == "start":
                stack.append(element)
                continue
            tag = _tag(element)
            if tag == "SVCURRENTCOMPANY" and (element.text or "").strip():
                company_names[(element.text or "").strip()] += 100
            elif tag == "COMPANY":
                name = element.get("NAME") or _text(element, "NAME")
                if name:
                    company_names[name] += 1
                    gstin = _text(element, "GSTIN") or _text(element, "CMPGSTIN")
                    state = _text(element, "STATENAME") or _text(element, "STATE")
                    if gstin:
                        company_gstins[gstin] += 1
                    if state:
                        company_states[state] += 1
                    registration_type = _text(element, "GSTREGISTRATIONTYPE") or _text(element, "CMPGSTREGISTRATIONTYPE")
                    if registration_type in GST_REGISTRATION_TYPES and registration_type:
                        company_registration_types[registration_type] += 1
            elif tag == "LEDGER":
                name = element.get("NAME") or _text(element, "NAME")
                if name:
                    ledgers.add(name)
                    gstin = _text(element, "PARTYGSTIN")
                    if not gstin:
                        for registration in _children(element, "LEDGSTREGDETAILS.LIST"):
                            gstin = _text(registration, "GSTIN")
                            if gstin:
                                break
                    masters[name] = {"parent": _text(element, "PARENT"), "gstin": gstin,
                                     "tax_type": _text(element, "TAXTYPE"), "gst_duty_head": _text(element, "GSTDUTYHEAD")}
                    if gstin:
                        party_gstins[name] = gstin
                    if _yes(_text(element, "ISBILLWISEON")):
                        billwise.add(name)
                    if _normal(_text(element, "PARENT")) in {"sundry debtors", "sundry creditors", "cash-in-hand", "bank accounts", "bank od a/c"}:
                        parties.add(name)
                    state = _text(element, "STATENAME")
                    if state:
                        party_states[name] = state
            elif tag == "VOUCHERTYPE":
                name = element.get("NAME") or _text(element, "NAME")
                if name:
                    type_parents[name] = _text(element, "PARENT")
            elif tag == "VOUCHER":
                vtype = _text(element, "VOUCHERTYPENAME") or element.get("VCHTYPE", "")
                raw_counts[vtype] += 1
                guid = _text(element, "GUID")
                remote = element.get("REMOTEID", "").strip()
                master = _text(element, "MASTERID")
                key = ("guid", guid) if guid else (("remote", remote) if remote else (("master", master) if master not in ("", "0") else None))
                if key is not None and key in seen:
                    duplicate_count += 1
                else:
                    if key is not None:
                        seen.add(key)
                    unique_count += 1
                    kind = _kind(vtype, type_parents)
                    if kind:
                        counts[kind] += 1
                        views[kind][_text(element, "PERSISTEDVIEW") or element.get("OBJVIEW", "")] += 1
                        invoice_flags[kind][_text(element, "ISINVOICE")] += 1
                        gstin = _text(element, "CMPGSTIN")
                        state = _text(element, "CMPGSTSTATE") or _text(element, "STATE")
                        if gstin:
                            company_gstins[gstin] += 1
                        if state:
                            company_states[state] += 1
                        registration_type = _text(element, "CMPGSTREGISTRATIONTYPE")
                        if registration_type in GST_REGISTRATION_TYPES and registration_type:
                            company_registration_types[registration_type] += 1
                        explicit_party = _text(element, "PARTYLEDGERNAME")
                        rows = []
                        for node in _children(element, "ALLLEDGERENTRIES.LIST") + _children(element, "LEDGERENTRIES.LIST"):
                            name = _text(node, "LEDGERNAME")
                            if not name:
                                continue
                            ledgers.add(name)
                            try:
                                amount = _decimal(_text(node, "AMOUNT"))
                            except ValueError:
                                amount = None
                            party_flag = _yes(_text(node, "ISPARTYLEDGER"))
                            if party_flag:
                                parties.add(name)
                            allocations = [entry for entry in _children(node, "BILLALLOCATIONS.LIST") if _text(entry, "NAME")]
                            if allocations:
                                billwise.add(name)
                            rows.append((name, amount, party_flag, bool(allocations)))
                        if explicit_party:
                            parties.add(explicit_party)
                            # A party header is evidence of an existing ledger only
                            # when it is actually present in the voucher lines.
                            if explicit_party in {row[0] for row in rows}:
                                gstin = _text(element, "PARTYGSTIN")
                                if gstin:
                                    party_gstins[explicit_party] = gstin
                                state = _text(element, "PLACEOFSUPPLY")
                                if state:
                                    party_states[explicit_party] = state
                                registration_type = _text(element, "GSTREGISTRATIONTYPE")
                                if registration_type in GST_REGISTRATION_TYPES and registration_type:
                                    party_registration_counts[explicit_party][registration_type] += 1
                        inventory[kind] += any(_text(node, "STOCKITEMNAME") for node in _children(element, "ALLINVENTORYENTRIES.LIST") + _children(element, "INVENTORYENTRIES.LIST"))
                        bill_refs[kind] += any(row[3] for row in rows)
                        tax_vouchers[kind] += any(_TAX.search(row[0]) for row in rows)
                        main_candidates = []
                        counterparties = set()
                        if explicit_party:
                            counterparties.add(explicit_party)
                        for name, amount, party_flag, _ in rows:
                            metadata = masters.get(name, {})
                            adjustment = bool(_ADJUSTMENT.search(name)) or _normal(metadata.get("parent")) == "duties & taxes"
                            if party_flag:
                                counterparties.add(name)
                            if amount is None or adjustment or name == explicit_party or party_flag:
                                continue
                            main_sign = amount < 0 if kind == "Purchase" else amount > 0
                            counterparty_sign = amount > 0 if kind == "Purchase" else amount < 0
                            if main_sign:
                                main_candidates.append(name)
                            elif counterparty_sign:
                                counterparties.add(name)
                        parties.update(counterparties)
                        for party in counterparties:
                            for ledger in set(main_candidates):
                                if ledger != party:
                                    main_counts[kind][party][ledger] += 1
            if tag in {"VOUCHER", "LEDGER", "VOUCHERTYPE", "COMPANY", "SVCURRENTCOMPANY"}:
                if len(stack) > 1:
                    stack[-2].remove(element)
                element.clear()
            stack.pop()

    defaults = {}
    frequency_evidence = {}
    for kind in KINDS:
        mapping = {}
        frequency_evidence[kind] = {}
        for party, options in sorted(main_counts[kind].items()):
            ranked = sorted(options.items(), key=lambda item: (-item[1], item[0].casefold()))
            if ranked:
                mapping[party] = ranked[0][0]
                frequency_evidence[kind][party] = dict(ranked)
                if len(ranked) > 1 and ranked[0][1] == ranked[1][1]:
                    messages.append(f"{kind}: more than one equally frequent main ledger for {party}; review the suggestion.")
        defaults[kind] = {"party": mapping}
    if len(company_names) > 1:
        messages.append("The export names more than one company; select and confirm the intended company.")
    if any(repairs.values()):
        messages.append("Forbidden XML control characters were removed from the export while reading it.")
    return {
        "company": company_names.most_common(1)[0][0] if len(company_names) == 1 else "",
        "company_gstin": company_gstins.most_common(1)[0][0] if company_gstins else "",
        "state": company_states.most_common(1)[0][0] if company_states else "",
        "company_gst_registration_type": company_registration_types.most_common(1)[0][0] if company_registration_types else "",
        "ledgers": sorted(ledgers, key=str.casefold), "parties": sorted(parties & ledgers, key=str.casefold),
        "defaults": defaults, "party_gstins": party_gstins, "party_states": party_states,
        "party_registration_types": {party: values.most_common(1)[0][0] for party, values in party_registration_counts.items()},
        "billwise_ledgers": sorted(billwise, key=str.casefold),
        "evidence": {"voucher_counts": dict(counts), "raw_voucher_counts": dict(raw_counts),
                     "deduplicated_vouchers": unique_count, "duplicate_vouchers_ignored": duplicate_count,
                     "inventory_vouchers": dict(inventory), "bill_reference_vouchers": dict(bill_refs),
                     "tax_ledger_vouchers": dict(tax_vouchers), "views": {kind: dict(value) for kind, value in views.items()},
                     "invoice_flags": {kind: dict(value) for kind, value in invoice_flags.items()},
                     "party_main_ledger_counts": frequency_evidence, "xml_repairs": dict(repairs), "warnings": messages,
                     "tax_rules_inferred": False},
    }


def _parse_date_token(token, allow_short_numeric=False):
    token = token.strip().strip(".,:;")
    patterns = ((r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", "ymd"),
                (r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", "dmy"))
    for pattern, order in patterns:
        match = re.fullmatch(pattern, token)
        if match:
            parts = list(map(int, match.groups()))
            year, month, day = parts if order == "ymd" else [parts[2], parts[1], parts[0]]
            try:
                parsed = Date(year, month, day).isoformat()
            except ValueError:
                return "", False
            return parsed, order == "dmy" and day <= 12 and month <= 12 and day != month
    for pattern in ("%d-%b-%Y", "%d %b %Y", "%d %B %Y", "%b %d, %Y", "%B %d, %Y"):
        try:
            from datetime import datetime
            return datetime.strptime(token, pattern).date().isoformat(), False
        except ValueError:
            pass
    short_year = re.fullmatch(r"(\d{1,2})[- ]+([A-Za-z]{3,9})[- ]+(\d{2})", token)
    if short_year:
        # Named-month dates can safely distinguish their month. Short numeric
        # dates require an explicit invoice-date context from the caller below.
        expanded = f"{short_year[1]}-{short_year[2]}-{2000 + int(short_year[3])}"
        return _parse_date_token(expanded)
    short_numeric = re.fullmatch(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{2})", token)
    if short_numeric and allow_short_numeric:
        return _parse_date_token(f"{short_numeric[1]}/{short_numeric[2]}/{2000 + int(short_numeric[3])}")
    return "", False


def _one_choice(values, field, warnings):
    distinct = list(dict.fromkeys(value for value in values if value))
    if len(distinct) == 1:
        return distinct[0]
    if len(distinct) > 1:
        warnings.append(f"More than one {field} was found; choose the correct value.")
    else:
        warnings.append(f"Could not confidently read the {field}; enter it manually.")
    return ""


def _signed_amount(text):
    """An OCR sign is significant; a refund must never become a positive bill."""
    currency = r"(?:(?:INR|Rs\.?|₹)\s*)?"
    return bool(re.search(r"[-−]\s*" + currency + r"\d|\(\s*" + currency + r"\d[\d,.]*\s*\)", text, re.I))


def _party_matches(text, parties):
    normalized = _normal(re.sub(r"[^\w]+", " ", text))
    result = []
    for party in parties:
        target = _normal(re.sub(r"[^\w]+", " ", party))
        if target and re.search(r"(?<!\w)" + re.escape(target) + r"(?!\w)", normalized):
            result.append(party)
    # A complete longer ledger name is more specific than its embedded short name.
    return [party for party in result if not any(party != other and _normal(party) in _normal(other) for other in result)]


def _spaced_header_parties(lines, parties):
    """Match identical letters when a PDF inserts spacing within a header name.

    Only a long exact alphanumeric prefix on a header line is accepted. This
    does not correct OCR characters, expand abbreviations, or merge companies.
    """
    result = set()
    for line in lines[:20]:
        compact_line = re.sub(r"[^\w]", "", _normal(line))
        for party in parties:
            compact_party = re.sub(r"[^\w]", "", _normal(party))
            if len(compact_party) >= 8 and compact_line.startswith(compact_party):
                result.add(party)
    return sorted(result, key=str.casefold)


def _sales_rows(lines, profile, party, total, warnings):
    """Use exact learned ledger labels and printed row amounts, never tax rates.

    This intentionally requires each row's amount on the same text line. OCR
    that separates whole columns must be reviewed manually rather than paired
    by their positions in the text stream.
    """
    main_names = set(profile.get("defaults", {}).get("Sales", {}).get("party", {}).values())
    for options in profile.get("evidence", {}).get("party_main_ledger_counts", {}).get("Sales", {}).values():
        main_names.update(options)
    main_names &= set(profile.get("ledgers", []))
    candidates = set(main_names)
    for name in profile.get("ledgers", []):
        if _TAX.fullmatch(name.strip()) or re.fullmatch(r"round[ ._-]*off", name.strip(), re.I):
            candidates.add(name)
    # Sign-based history can include a revenue ledger in the party suggestions.
    # Exact learned main-ledger evidence takes precedence for printed rows.
    candidates -= set(profile.get("parties", [])) - main_names
    candidates.discard(party)
    patterns = []
    for name in sorted(candidates, key=len, reverse=True):
        label = r"\s+".join(re.escape(part) for part in name.split())
        patterns.append((name, re.compile(r"^\s*(?:\d{1,3}[.)]?\s+)?" + label + r"(?=\s|\d|[:=]|$)\s*[:=]?\s*(.*)$", re.I)))
    amounts = {}
    matched_main, incomplete = set(), False
    for line in lines:
        for name, pattern in patterns:
            match = pattern.match(line)
            if not match:
                continue
            tail = match.group(1).strip()
            if name in main_names:
                matched_main.add(name)
            # Pure tax headings in a tax-analysis table are not posting rows.
            if name not in main_names and not tail:
                break
            roundoff = bool(re.fullmatch(r"round[ ._-]*off", name.strip(), re.I))
            if _signed_amount(tail) and not roundoff:
                incomplete = True
                break
            if re.search(r"\b(?:rate|percentage)\b", tail, re.I) and not re.search(r"\b(?:amount|amt|value)\b", tail, re.I):
                incomplete = True
                break
            tail = re.sub(r"(?:@\s*)?\d+(?:\.\d+)?\s*%", "", tail)
            tail = re.sub(r"\b(?:INR|Rs\.?)\s*(?=\d)", "", tail, flags=re.I)
            tokens = _AMOUNT_TOKEN.findall(tail)
            if len(tokens) != 1 or re.search(r"\b(?:rate|total|taxable)\b", tail, re.I):
                if name in main_names or tail:
                    incomplete = True
                break
            try:
                value = _decimal(tokens[0])
                if value == 0:
                    break
                if roundoff and _signed_amount(tail):
                    value = -value
            except ValueError:
                incomplete = True
                break
            if name in amounts:
                # A repeated amount could be a repeated table or an extra item;
                # neither may silently overwrite a prior posting line.
                incomplete = True
            else:
                amounts[name] = value
            break
    if not matched_main:
        return [], False, False, []
    if not total or not party or incomplete or not matched_main <= amounts.keys():
        warnings.append("The printed sales ledger rows are incomplete or ambiguous; enter and check every posting line manually.")
        return [], False, True, sorted(matched_main, key=str.casefold)
    expected = _decimal(total)
    if sum(amounts.values(), _ZERO) != expected:
        warnings.append("The extracted sales ledger rows do not add up to the bill total; enter and check every posting line manually.")
        return [], False, True, sorted(matched_main, key=str.casefold)
    rows = [{"ledger": party, "debit": _money(expected), "credit": "", "is_party": True}]
    for name, value in amounts.items():
        rows.append({"ledger": name, "debit": _money(-value) if value < 0 else "", "credit": _money(value) if value > 0 else "", "is_party": False})
    return rows, True, False, sorted(matched_main, key=str.casefold)


def _bill_summary(lines):
    """Read the final explicitly labelled folio summary, excluding daily rows."""
    starts = [index for index, line in enumerate(lines) if re.search(r"\bbill\s*summary\s*details\b", line, re.I)]
    if not starts:
        return False, [], "", False
    rows, summary_total, complete = [], "", True
    for line in lines[starts[-1] + 1:]:
        if re.fullmatch(r"description\s+amount", line, re.I):
            continue
        match = re.fullmatch(r"(.+?)\s+(?:(?:INR|Rs\.?|₹)\s*)?([-−]?\d[\d,]*(?:\.\d{1,2})?)", line, re.I)
        if not match:
            complete = False
            break
        description, raw_amount = match.group(1).strip(), match.group(2).replace("−", "-")
        try:
            amount = _money(_decimal(raw_amount))
        except ValueError:
            complete = False
            break
        if _normal(description) in {"total", "grand total", "total amount"}:
            summary_total = amount
            break
        rows.append({"description": description, "amount": amount})
    if not rows or not summary_total:
        complete = False
    return True, rows, summary_total, complete


def _summary_sales_rows(summary, summary_total, summary_complete, profile, party, total, warnings):
    """Map printed descriptions only using an explicit profile configuration."""
    if not summary_complete or not party or not total:
        warnings.append("The folio bill summary is incomplete; enter and check its posting lines manually.")
        return [], False, True, []
    expected = _decimal(total)
    if _decimal(summary_total) != expected or sum((_decimal(row["amount"]) for row in summary), _ZERO) != expected:
        warnings.append("The folio bill summary does not reconcile to the bill total; enter its posting lines manually.")
        return [], False, True, []
    configured = profile.get("sales_description_map", {})
    if not isinstance(configured, dict):
        configured = {}
    mapping = {_normal(description): ledger for description, ledger in configured.items()}
    known_ledgers = set(profile.get("ledgers", []))
    mapped, unmapped = {}, []
    for row in summary:
        ledger = mapping.get(_normal(row["description"]))
        if not isinstance(ledger, str) or ledger not in known_ledgers or ledger == party:
            unmapped.append(row["description"])
            continue
        value = _decimal(row["amount"])
        if value < 0 and not re.fullmatch(r"round[ ._-]*off", ledger.strip(), re.I):
            unmapped.append(row["description"])
            continue
        mapped[ledger] = mapped.get(ledger, _ZERO) + value
    if unmapped:
        warnings.append("Folio summary descriptions need confirmed ledger mappings: " + ", ".join(unmapped) + ". Enter the split manually until mappings are configured.")
        return [], False, True, []
    rows = [{"ledger": party, "debit": _money(expected), "credit": "", "is_party": True}]
    for ledger, value in mapped.items():
        if value:
            rows.append({"ledger": ledger, "debit": _money(-value) if value < 0 else "", "credit": _money(value) if value > 0 else "", "is_party": False})
    main_ledgers = [name for name in mapped if not _ADJUSTMENT.search(name)]
    return rows, True, False, main_ledgers


def parse_bill_text(text, profile, kind):
    """Conservatively read labelled OCR text. Review all returned values.

    Tax amounts are copied only from explicit amount fields; percentages are
    never converted into amounts and existing purchase tax practice is preserved.
    """
    if kind not in KINDS:
        raise ValueError("Choose Purchase or Sales.")
    if not isinstance(text, str):
        raise ValueError("Bill text must be text.")
    warnings = []
    lines = [re.sub(r"[\t ]+", " ", line).strip() for line in text.splitlines() if line.strip()]
    # Some PDF generators split letters in the word Amount while preserving
    # their order. Normalize this one known field label, not arbitrary words.
    lines = [re.sub(r"\ba\s*m\s*o\s*u\s*n\s*t\b", "Amount", line, flags=re.I) for line in lines]
    references, dates, ambiguous_dates, short_year_dates = [], [], [], []
    ref_label = re.compile(r"\b(?:tax[ ]+)?(?:invoice|bill|document|voucher)[ ]*(?:no\.?|number|#)[ ]*[:#=.-]?[ ]*([A-Za-z0-9][A-Za-z0-9_./-]{0,63})", re.I)
    date_label = re.compile(r"(?<!\w)((?:invoice|bill|document|voucher)[ ]+date|date[ ]+of[ ]+(?:invoice|bill)|dated|date)[ ]*[:=.-]?[ ]*(\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}[-/.](?:\d{4}|\d{2})|\d{1,2}[- ]+[A-Za-z]{3,9}[- ]+(?:\d{4}|\d{2}))\b", re.I)
    for line in lines[:80]:
        for match in ref_label.finditer(line):
            value = match.group(1).strip(".,;:")
            if value.casefold() in {"date", "dated", "no", "number"} or _parse_date_token(value)[0]:
                continue
            references.append(value)
        # Due dates and delivery dates must never become the invoice date.
        for match in date_label.finditer(line):
            before = line[max(0, match.start() - 15):match.start()]
            if re.search(r"\b(?:due|delivery|dispatch|despatch|order|payment|ack|arrival|departure|arr|dep)[ .]*$", before, re.I):
                continue
            allow_short_numeric = _normal(match.group(1)) in {"bill date", "invoice date", "date of bill", "date of invoice"}
            parsed, ambiguous = _parse_date_token(match.group(2), allow_short_numeric=allow_short_numeric)
            if parsed:
                priority = 3 if _normal(match.group(1)) != "date" else 1
                dates.append((priority, parsed))
                if ambiguous:
                    ambiguous_dates.append(parsed)
                if re.fullmatch(r"\d{1,2}[- ]+[A-Za-z]{3,9}[- ]+\d{2}|\d{1,2}[-/.]\d{1,2}[-/.]\d{2}", match.group(2)):
                    short_year_dates.append(parsed)
    reference = _one_choice(references, "invoice or bill number", warnings)
    date_priority = max((priority for priority, _ in dates), default=0)
    bill_date = _one_choice([value for priority, value in dates if priority == date_priority], "invoice date", warnings)
    if bill_date and bill_date in ambiguous_dates:
        warnings.append("The numeric date was read as day/month/year; confirm the date.")
    if bill_date and bill_date in short_year_dates:
        warnings.append("The invoice's two-digit year was read as 20xx; confirm the year.")
        if re.search(r"\b(?:bill|invoice)\s+date\s*[:=.-]?\s*\d{1,2}[-/.]\d{1,2}[-/.]\d{2}\b", text, re.I) and bill_date not in ambiguous_dates:
            warnings.append("The numeric invoice date was read as day/month/year; confirm the date.")

    totals = []
    signed_total_found = False
    total_labels = ((4, r"(?:grand\s+total|amount\s+(?:payable|due)|total\s+invoice\s+value|invoice\s+total|net\s+(?:amount|payable))"),
                    (3, r"(?:bill\s+(?:total|amount)|total\s+(?:amount|value))"), (1, r"total"))
    for index, line in enumerate(lines):
        for priority, label in total_labels:
            match = re.match(r"^\s*" + label + r"\s*(?:\((?:\s*(?:₹|INR|Rs\.?)\s*|[^)]*[A-Za-z][^)]*)\))?\s*[:=.]?\s*(?:(?:INR|Rs\.?|₹)\s*)?(.*)$", line, re.I)
            if not match:
                continue
            value_text = match.group(1).strip()
            if not value_text and index + 1 < len(lines):
                following = lines[index + 1].strip()
                if re.fullmatch(r"(?:(?:INR|Rs\.?|₹)\s*)?\d[\d,.]*", following, re.I):
                    value_text = re.sub(r"^(?:INR|Rs\.?|₹)\s*", "", following, flags=re.I)
            if _signed_amount(value_text):
                signed_total_found = True
                warnings.append("A signed or refund bill total was found; enter and review this document manually.")
                break
            if not value_text or not re.match(r"\d", value_text) or "%" in value_text:
                break
            found = _AMOUNT_TOKEN.findall(value_text)
            if len(found) == 1:
                try:
                    number = _decimal(found[0])
                    if number > 0:
                        totals.append((priority, _money(number)))
                except ValueError:
                    pass
            break
    highest = max((priority for priority, _ in totals), default=0)
    total = "" if signed_total_found else _one_choice([value for priority, value in totals if priority == highest], "bill total", warnings)

    parties = profile.get("parties", [])
    party_label = r"(?:supplier|seller|sold\s+by|from)" if kind == "Purchase" else r"(?:customer|buyer|bill(?:ed)?\s+to|sold\s+to)"
    labelled_matches = []
    for index, line in enumerate(lines):
        if re.match(r"^" + party_label + r"\b", line, re.I):
            labelled_matches.extend(_party_matches(" ".join(lines[index:index + 3]), parties))
    named_parties = list(dict.fromkeys(labelled_matches or _party_matches(text, parties) or _spaced_header_parties(lines, parties)))
    own_gstin = str(profile.get("company_gstin", "")).strip().upper()
    known_gstins = defaultdict(set)
    for known_party, gstin in profile.get("party_gstins", {}).items():
        normalized_gstin = str(gstin).strip().upper()
        if known_party in parties and normalized_gstin and normalized_gstin != own_gstin:
            known_gstins[normalized_gstin].add(known_party)
    bill_gstins = set(re.findall(r"(?<![A-Z0-9])[0-9]{2}[A-Z0-9]{13}(?![A-Z0-9])", text.upper())) - {own_gstin}
    gst_parties = set().union(*(known_gstins.get(gstin, set()) for gstin in bill_gstins)) if bill_gstins else set()
    if len(gst_parties) > 1:
        party = ""
        warnings.append("The GSTIN information matches more than one known party ledger; select the correct party manually.")
    elif len(gst_parties) == 1:
        party = next(iter(gst_parties))
        if named_parties and set(named_parties) != {party}:
            party = ""
            warnings.append("The GSTIN and printed party name point to different known ledgers; verify and select the party manually.")
    else:
        party = _one_choice(named_parties, "party ledger", warnings)
    ledger = profile.get("defaults", {}).get(kind, {}).get("party", {}).get(party, "")
    if not ledger:
        warnings.append("Select the main accounting ledger; no reliable learned suggestion is available.")
    taxes = {}
    for head in ("cgst", "sgst", "igst"):
        candidates = []
        rate_only = False
        ambiguous_tax = False
        for line in lines:
            match = re.match(r"^\s*" + head + r"\b\s*[:=.]?\s*(.*)$", line, re.I)
            if not match:
                continue
            value_text = match.group(1)
            if _signed_amount(value_text):
                warnings.append(f"A signed or refund {head.upper()} amount was found; no positive amount was inferred.")
                ambiguous_tax = True
                continue
            has_rate_label = bool(re.search(r"\b(?:rate|percent(?:age)?)\b", value_text, re.I))
            has_percent = "%" in value_text
            rate_only = rate_only or has_percent or has_rate_label
            # An explicitly labelled amount is independent of an earlier rate.
            # Remove any rate segment before counting amount tokens, including
            # OCR output that joins labels directly to their numbers.
            amount_label = re.search(r"\b(?:amount|amt|value)\s*[:=.]?\s*(.*)$", value_text, re.I)
            if amount_label:
                value_text = amount_label.group(1)
                value_text = re.split(r"\b(?:rate|percent(?:age)?)\s*[:=.]?", value_text, maxsplit=1, flags=re.I)[0]
                if "%" in value_text:
                    ambiguous_tax = True
                    continue
            elif has_rate_label and not has_percent:
                # 'CGST Rate: 9' contains a rate, even without a % symbol.
                continue
            value_text = re.sub(r"(?:@\s*)?\d+(?:\.\d+)?\s*%", "", value_text)
            value_text = re.sub(r"\b(?:INR|Rs\.?)\s*(?=\d)", "", value_text, flags=re.I)
            tokens = _AMOUNT_TOKEN.findall(value_text)
            if len(tokens) == 1:
                try:
                    number = _decimal(tokens[0])
                    if number >= 0:
                        candidates.append(_money(number))
                except ValueError:
                    pass
            elif len(tokens) > 1:
                ambiguous_tax = True
        unique = list(dict.fromkeys(candidates))
        taxes[head] = unique[0] if len(unique) == 1 and not ambiguous_tax else ""
        if len(unique) > 1:
            warnings.append(f"More than one {head.upper()} amount was found; enter the correct total.")
        elif rate_only and not unique:
            warnings.append(f"Only a {head.upper()} rate was readable; no tax amount was inferred.")
        elif ambiguous_tax:
            warnings.append(f"The {head.upper()} amount is ambiguous; enter the correct amount manually.")
    summary_present, bill_summary, summary_total, summary_complete = _bill_summary(lines)
    if kind == "Sales" and summary_present:
        entries, entries_complete, entries_review_required, printed_ledgers = _summary_sales_rows(bill_summary, summary_total, summary_complete, profile, party, total, warnings)
    elif kind == "Sales":
        entries, entries_complete, entries_review_required, printed_ledgers = _sales_rows(lines, profile, party, total, warnings)
        # A guest folio with daily room/tax postings requires its final summary;
        # a missing summary must not collapse into a gross revenue suggestion.
        if re.search(r"\bguest\s+name\b", text, re.I) and re.search(r"\bgst\s+bill\s+no\b", text, re.I) and re.search(r"\b(?:room\s+rate|tariff)\b", text, re.I):
            entries, entries_complete, entries_review_required, printed_ledgers = [], False, True, []
            warnings.append("This guest folio requires a complete bill summary and confirmed ledger mappings; enter the split manually.")
    else:
        entries, entries_complete, entries_review_required, printed_ledgers = [], False, False, []
    if len(printed_ledgers) == 1:
        ledger = printed_ledgers[0]
    return {"date": bill_date, "reference_date": bill_date, "reference": reference, "party": party, "total": total,
            "narration": f"Scanned {kind.lower()} bill" + (f" {reference}" if reference else ""),
            "ledger": ledger, "cgst": taxes["cgst"], "sgst": taxes["sgst"], "igst": taxes["igst"],
            "party_gstin": profile.get("party_gstins", {}).get(party, "") if party and gst_parties else "",
            "entries": entries, "entries_complete": entries_complete, "entries_review_required": entries_review_required,
            "bill_summary": bill_summary,
            "warnings": warnings}


def _validate_consumption_journal(draft, profile):
    """Validate the limited monthly accounting-value consumption Journal."""
    errors = []
    if not isinstance(profile.get('company'), str) or not profile['company'].strip():
        errors.append('Confirm the Tally company before creating a voucher.')
    for key in ('reference', 'narration', 'voucher_number', 'consumption_month', 'period_from', 'period_to'):
        value = draft.get(key, '')
        if not isinstance(value, str):
            errors.append(f'{key.replace("_", " ").capitalize()} must be text.')
        elif _BAD_CHAR.search(value):
            errors.append(f'{key.replace("_", " ").capitalize()} contains a forbidden XML character.')
    month = draft.get('consumption_month', '')
    if not isinstance(month, str) or not re.fullmatch(r'[0-9]{4}-(?:0[1-9]|1[0-2])', month):
        errors.append('Choose the consumption month as YYYY-MM.')
        month = ''
    if not month or draft.get('reference') != 'IDS-CONS-' + month:
        errors.append('The monthly consumption reference must be IDS-CONS-YYYY-MM for the selected month.')
    parsed_dates = {}
    for key in ('date', 'period_from', 'period_to'):
        try:
            parsed_dates[key] = _iso_date(draft.get(key, ''))
            if month and parsed_dates[key].strftime('%Y-%m') != month:
                errors.append(f'{key.replace("_", " ").capitalize()} must be in the selected consumption month.')
        except ValueError as error:
            errors.append(f'{key.replace("_", " ").capitalize()}: {error}')
    if len(parsed_dates) == 3:
        if parsed_dates['period_from'].day != 1:
            errors.append('Consumption period must start on the first day of the selected month.')
        if parsed_dates['period_from'] > parsed_dates['period_to']:
            errors.append('Consumption period From date must not be after To date.')
        if parsed_dates['date'] != parsed_dates['period_to']:
            errors.append('Journal date must equal the confirmed consumption period To date.')
    if draft.get('persisted_view', 'Accounting Voucher View') != 'Accounting Voucher View':
        errors.append('A consumption Journal must use Accounting Voucher View.')
    if draft.get('party', '') not in ('', None):
        errors.append('A consumption Journal has no party ledger.')
    for key in ('party_gstin', 'place_of_supply', 'gst_registration_type', 'reference_date',
                'bill_allocations', 'allocations', 'inventory_entries'):
        if draft.get(key):
            errors.append(f'A consumption Journal cannot include {key.replace("_", " ")}.')
    ledger_names = set(profile.get('ledgers', []))
    entries = draft.get('entries')
    if not isinstance(entries, list) or len(entries) < 2:
        errors.append('Add at least two accounting lines.')
        return errors
    debits, credits = _ZERO, _ZERO
    for index, entry in enumerate(entries, 1):
        if not isinstance(entry, dict):
            errors.append(f'Line {index}: accounting line must be an object.')
            continue
        if not isinstance(entry.get('ledger'), str) or entry['ledger'] not in ledger_names:
            errors.append(f'Line {index}: choose an existing Tally ledger.')
        if entry.get('is_party', False) is not False:
            errors.append(f'Line {index}: a consumption Journal cannot have a party/settlement line.')
        for key in ('bill_allocations', 'allocations', 'party_gstin', 'gst_rate', 'tax_rate', 'inventory_entries'):
            if entry.get(key):
                errors.append(f'Line {index}: consumption accounting lines cannot include {key.replace("_", " ")}.')
        try:
            debit, credit = _decimal(entry.get('debit', '')), _decimal(entry.get('credit', ''))
        except ValueError as error:
            errors.append(f'Line {index}: {error}')
            continue
        if debit < 0 or credit < 0 or (debit > 0) == (credit > 0):
            errors.append(f'Line {index}: enter one positive debit or one positive credit.')
            continue
        debits += debit
        credits += credit
    if debits != credits:
        errors.append(f'Debits ({_money(debits)}) and credits ({_money(credits)}) must balance exactly.')
    try:
        total = _decimal(draft.get('total', ''))
        if total <= 0 or total != debits:
            errors.append('Journal total must be positive and equal the sum of its debits.')
    except ValueError as error:
        errors.append('Journal total: ' + str(error))
    return errors


def validate_draft(draft, profile):
    """Return blocking validation errors without changing the draft or profile."""
    if not isinstance(draft, dict):
        return ["The voucher draft must be an object."]
    if draft.get('reviewed_bill_plan'):
        from reviewed_bill_plan import errors as reviewed_errors
        issues=reviewed_errors(draft,profile)
        if issues:return issues
    from einvoice_details import validate_sale
    billing_errors = validate_sale(draft, profile)
    if billing_errors:
        return billing_errors
    if draft.get('tally_tax_proof'):
        from sales_tax_policy import validate_adjusted
        return validate_adjusted(draft, profile)
    if draft.get('kind') == 'Journal':
        if draft.get('journal_purpose') == 'Room advance adjustment':
            from advance_adjustments import validate_advance_adjustment
            return validate_advance_adjustment(draft, {k:v for k,v in profile.items()if k!='einvoice_details'})
        return _validate_consumption_journal(draft, profile)
    if draft.get('kind') == 'Receipt':
        if draft.get('receipt_purpose') == 'Room advance':
            from advance_receipts import validate_advance_receipt
            return validate_advance_receipt(draft, profile)
        from sales_receipts import validate_receipt
        # A Receipt proves the existing linked Sales accounting; it does not
        # recreate its invoice address. New Sales are checked independently.
        return validate_receipt(draft, {k:v for k,v in profile.items()if k!='einvoice_details'})
    errors = []
    kind = draft.get("kind")
    if kind not in KINDS:
        errors.append("Choose Purchase or Sales.")
    view = draft.get("persisted_view", "")
    if view and view not in ("Accounting Voucher View", "Invoice Voucher View"):
        errors.append("Choose Accounting Voucher View or Invoice Voucher View.")
    if not str(profile.get("company", "")).strip():
        errors.append("Confirm the Tally company before creating a voucher.")
    for key, label in (("reference", "Invoice or bill number"), ("party", "Party ledger")):
        if not isinstance(draft.get(key), str) or not draft[key].strip():
            errors.append(f"{label} is required.")
    for key in ("date", "reference_date"):
        if key == "reference_date" and not draft.get(key):
            continue
        try:
            _iso_date(draft.get(key, ""))
        except ValueError as error:
            errors.append(("Voucher date: " if key == "date" else "Reference date: ") + str(error))
    for key in ("reference", "party", "narration", "voucher_number", "party_gstin", "place_of_supply", "gst_registration_type", "buyer_name", "buyer_state", "buyer_country"):
        value = draft.get(key, "")
        if not isinstance(value, str):
            errors.append(f"{key.replace('_', ' ').capitalize()} must be text.")
        elif _BAD_CHAR.search(value):
            errors.append(f"{key.replace('_', ' ').capitalize()} contains a forbidden XML character.")
    gstin = draft.get("party_gstin", "")
    if isinstance(gstin, str) and gstin and not re.fullmatch(r"[0-9]{2}[A-Za-z0-9]{13}", gstin.strip()):
        errors.append("Party GSTIN must contain 15 letters and digits, starting with two digits, or be left blank.")
    if draft.get("gst_registration_type", "") not in GST_REGISTRATION_TYPES:
        errors.append("Choose a supported party GST registration type or leave it blank.")
    if profile.get("company_gst_registration_type", "") not in GST_REGISTRATION_TYPES:
        errors.append("The company GST registration type in the profile is unsupported; check the profile.")
    ledger_names = set(profile.get("ledgers", []))
    party = draft.get("party", "")
    if isinstance(party, str) and party and party not in ledger_names:
        errors.append("Party ledger is not in the learned list of existing Tally ledgers.")
    entries = draft.get("entries")
    if not isinstance(entries, list) or len(entries) < 2:
        errors.append("Add at least two accounting lines.")
        return errors
    known_parties = set(profile.get("parties", []))
    debits, credits, party_rows, party_debit_total = _ZERO, _ZERO, [], _ZERO
    for index, entry in enumerate(entries, 1):
        if not isinstance(entry, dict):
            errors.append(f"Line {index}: accounting line must be an object.")
            continue
        ledger = entry.get("ledger", "")
        if not isinstance(ledger, str) or ledger not in ledger_names:
            errors.append(f"Line {index}: choose an existing Tally ledger.")
        is_party = entry.get("is_party", ledger == party)
        if not isinstance(is_party, bool):
            errors.append(f"Line {index}: party/settlement must be true or false.")
            is_party = False
        if is_party and isinstance(ledger, str) and ledger != party and "parties" in profile and ledger not in known_parties:
            errors.append(f"Line {index}: a party/settlement line must use a known party or settlement ledger.")
        try:
            debit, credit = _decimal(entry.get("debit", "")), _decimal(entry.get("credit", ""))
        except ValueError as error:
            errors.append(f"Line {index}: {error}")
            continue
        if debit < 0 or credit < 0 or (debit > 0) == (credit > 0):
            errors.append(f"Line {index}: enter one positive debit or one positive credit.")
            continue
        debits += debit
        credits += credit
        if ledger == party:
            party_rows.append((debit, credit, is_party))
        if is_party and kind == "Sales":
            # Credit-side party lines can represent previously posted advances.
            # They balance the voucher, but are not subtracted from the invoice's
            # gross party-debit total. Discounts remain unmarked accounting rows.
            party_debit_total += debit
            if credit > 0 and ledger in profile.get("billwise_ledgers", []):
                errors.append(f"Line {index}: billwise advance allocations require manual entry in Tally.")
    if debits != credits:
        errors.append(f"Debits ({_money(debits)}) and credits ({_money(credits)}) must balance exactly.")
    if len(party_rows) != 1:
        errors.append("The selected party ledger must appear exactly once.")
    elif not party_rows[0][2]:
        errors.append("The selected party ledger must be marked as a party/settlement line.")
    elif kind == "Purchase" and party_rows[0][1] <= 0:
        errors.append("A purchase must credit the selected party ledger.")
    elif kind == "Sales" and party_rows[0][0] <= 0:
        errors.append("A sale must debit the selected party ledger.")
    if "total" in draft:
        try:
            displayed_total = _decimal(draft["total"])
            if displayed_total <= 0:
                errors.append("Bill total must be positive.")
            elif len(party_rows) == 1:
                party_amount = party_rows[0][1] if kind == "Purchase" else party_debit_total
                if displayed_total != party_amount:
                    errors.append("The party/settlement amount must match the displayed bill total; prepare the accounting lines again.")
        except ValueError as error:
            errors.append("Bill total: " + str(error))
    hotel_source_errors = None
    if draft.get('advance_sales_split'):
        from advance_adjustments import validate_split_sales
        hotel_source_errors = validate_split_sales(draft,profile)
    elif draft.get('xml_hotel_proof'):
        from xml_hotel_sales import validate_xml_hotel_proof
        hotel_source_errors = validate_xml_hotel_proof(draft,profile)
    if kind == 'Sales' and 'sales_roundoff_policy' in profile:
        policy = profile['sales_roundoff_policy']
        if not isinstance(policy, dict) or policy.get('maximum') != '1.00' or policy.get('ledger') not in ledger_names:
            errors.append('Confirm the existing Sales RoundOff ledger and the ₹1 limit before posting.')
        else:
            try:
                rounding = sum((_decimal(e.get('debit', '')) + _decimal(e.get('credit', ''))
                                for e in entries if isinstance(e, dict) and e.get('ledger') == policy['ledger']), _ZERO)
                if rounding > Decimal('1.00'):
                    from xml_hotel_sales import compound_roundoff_amount
                    compound = compound_roundoff_amount(draft,policy['ledger']) if hotel_source_errors == [] else None
                    native_verified = hotel_source_errors == [] and draft.get('xml_hotel_proof') and rounding <= 2 and abs(_decimal(draft.get('native_roundoff_amount') or '0')) == rounding
                    if compound is None and not native_verified and not (rounding<=2 and any(isinstance(draft.get(key),dict) and draft[key].get('mappings',{}).get('roundoff')==policy['ledger'] for key in ('xml_payment_proof','xml_credit_proof'))):
                        errors.append('RoundOff exceeds ₹1. Keep this bill pending; do not move a larger difference into RoundOff.')
            except (ValueError, TypeError):
                errors.append('Check the Sales RoundOff amount before posting.')
    if hotel_source_errors:
        errors.extend(hotel_source_errors)
    if draft.get('xml_payment_proof'):
        from xml_pos_payments import validate_xml_pos_proof
        errors.extend(validate_xml_pos_proof(draft,profile))
    if draft.get('xml_credit_proof'):
        from xml_pos_credit import validate_credit_proof
        errors.extend(validate_credit_proof(draft,profile))
    return errors


def build_xml(draft, profile):
    """Create an accounting-voucher import envelope, never an alteration request."""
    errors = validate_draft(draft, profile)
    if errors:
        raise ValueError("\n".join(errors))
    if draft.get('kind')=='Sales'and draft.get('xml_payment_proof')and draft.get('party_gstin')and not draft.get('linked_receipt_reference'):
        raise ValueError('Prepare the registered POS customer Sales and separate collection Receipt before saving. Do not post the payment account as the registered buyer.')
    kind = draft["kind"]
    view = draft.get("persisted_view") or ("Invoice Voucher View" if kind == "Purchase" else "Accounting Voucher View")
    envelope = ET.Element("ENVELOPE")
    header = ET.SubElement(envelope, "HEADER")
    ET.SubElement(header, "TALLYREQUEST").text = "Import Data"
    body = ET.SubElement(envelope, "BODY")
    import_data = ET.SubElement(body, "IMPORTDATA")
    description = ET.SubElement(import_data, "REQUESTDESC")
    ET.SubElement(description, "REPORTNAME").text = "Vouchers"
    variables = ET.SubElement(description, "STATICVARIABLES")
    ET.SubElement(variables, "SVCURRENTCOMPANY").text = profile["company"]
    data = ET.SubElement(import_data, "REQUESTDATA")
    message = ET.SubElement(data, "TALLYMESSAGE", {"xmlns:UDF": "TallyUDF"})
    identifier = str(uuid.uuid4())
    voucher = ET.SubElement(message, "VOUCHER", {"REMOTEID": identifier, "VCHTYPE": kind, "ACTION": "Create", "OBJVIEW": view})

    def add(name, value):
        ET.SubElement(voucher, name).text = value

    add("DATE", draft["date"].replace("-", ""))
    add("EFFECTIVEDATE", draft["date"].replace("-", ""))
    add("GUID", identifier)
    add("VOUCHERTYPENAME", kind)
    if kind != 'Journal':
        add("PARTYLEDGERNAME", draft["party"])
    add("REFERENCE", draft["reference"].strip())
    if kind != 'Journal' and draft.get("reference_date"):
        add("REFERENCEDATE", draft["reference_date"].replace("-", ""))
    if draft.get("voucher_number", "").strip():
        add("VOUCHERNUMBER", draft["voucher_number"].strip())
    add("PERSISTEDVIEW", view)
    add("ISINVOICE", "Yes" if view == "Invoice Voucher View" else "No")
    add("ISOPTIONAL", "No")
    add("ISCANCELLED", "No")
    add("NARRATION", draft.get("narration", ""))
    if kind=='Sales':
        from customer_ledgers import effective_party_gst
        settings=effective_party_gst(profile,draft['party'],draft['date'])
        if settings and settings['common_party']:add('ISCOMMONPARTY','Yes')
    for name, value in (("CMPGSTIN", profile.get("company_gstin", "")), ("CMPGSTSTATE", profile.get("state", "")),
                        ("CMPGSTREGISTRATIONTYPE", profile.get("company_gst_registration_type", "")),
                        ("PARTYGSTIN", draft.get("party_gstin", "")), ("PLACEOFSUPPLY", draft.get("place_of_supply", "")),
                        ("GSTREGISTRATIONTYPE", draft.get("gst_registration_type", ""))):
        if kind in KINDS and value:
            add(name, value.strip())
    if kind == 'Sales' and draft.get('gst_registration_type'):
        # Tally retains this legacy party classification independently from
        # GSTREGISTRATIONTYPE; both must describe the source buyer.
        add('VATDEALERTYPE', draft['gst_registration_type'].strip())
    if kind == 'Sales':
        for tag,key in [('PARTYNAME','buyer_name'),('PARTYMAILINGNAME','buyer_name'),('STATENAME','buyer_state'),('COUNTRYOFRESIDENCE','buyer_country')]:
            if draft.get(key):add(tag,draft[key].strip())
        from einvoice_details import add_billing_xml
        add_billing_xml(voucher, draft, profile)
    entries = draft["entries"]
    if kind == "Purchase":
        # Put the selected supplier credit first in Tally's Purchase Register.
        entries = sorted(entries, key=lambda entry: entry["ledger"] != draft["party"])
    for entry in entries:
        debit, credit = _decimal(entry.get("debit", "")), _decimal(entry.get("credit", ""))
        amount = -debit if debit else credit
        adjustment = kind == 'Journal' and draft.get('journal_purpose') == 'Room advance adjustment'
        is_party = False if kind == 'Journal' and not adjustment else entry.get("is_party", entry["ledger"] == draft["party"])
        row = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
        for name, value in (("LEDGERNAME", entry["ledger"]), ("ISDEEMEDPOSITIVE", "Yes" if debit else "No"),
                            ("ISPARTYLEDGER", "Yes" if is_party else "No"),
                            ("LEDGERFROMITEM", "No"), ("AMOUNT", _money(amount))):
            ET.SubElement(row, name).text = value
        if is_party and entry["ledger"] in profile.get("billwise_ledgers", []):
            allocation = ET.SubElement(row, "BILLALLOCATIONS.LIST")
            ET.SubElement(allocation, "NAME").text = (draft['linked_sales_reference'] if kind == 'Receipt' or adjustment else draft["reference"]).strip()
            ET.SubElement(allocation, "BILLTYPE").text = "Agst Ref" if kind == 'Receipt' or adjustment else "New Ref"
            ET.SubElement(allocation, "AMOUNT").text = _money(amount)
    return ET.tostring(envelope, encoding="utf-8", xml_declaration=True)


def fingerprint(draft, company):
    """Bill identity for duplicate prevention, unchanged by edited amounts.

    Identity uses the Indian financial year (April to March). Existing exports
    may use the voucher number when their reference field is blank.
    """
    bill_date = _iso_date(draft.get("date", ""))
    fiscal_start = bill_date.year if bill_date.month >= 4 else bill_date.year - 1
    reference = draft.get("reference") or draft.get("voucher_number") or ""
    identity = {"company": _normal(company), "kind": _normal(draft.get("kind")),
                "party": '' if _normal(draft.get('kind')) in ('journal', 'receipt') else _normal(draft.get("party")),
                "reference": _normal(reference), "financial_year": fiscal_start}
    return hashlib.sha256(json.dumps(identity, sort_keys=True, ensure_ascii=False, separators=(",", ":")).encode("utf-8")).hexdigest()
