"""Sequential local preparation and explicitly reviewed batch saves.

Preparation never contacts Tally. ``prepare_items`` returns new BatchItem objects;
``approve_item`` and ``save_reviewed`` update those same objects in place. Progress
callbacks receive ``(completed_count, total_count, item)`` after each item. Cancel
is checked between items and never interrupts a save already in progress.

SPDX-License-Identifier: MIT
"""
from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass, field
from decimal import Decimal
import hashlib
import json
import uuid

from core import KINDS, _decimal, _money, fingerprint, parse_bill_text, validate_draft
from pdf_text import read_bill
from tally_client import DuplicateBillError


STATUSES = {"Ready", "Needs correction", "Duplicate", "Saved", "Failed", "Not processed"}


@dataclass
class BatchItem:
    path: str
    kind: str
    draft: dict
    text: str = ""
    status: str = "Not processed"
    message: str = ""
    reviewed: bool = False
    id: str = field(default_factory=lambda: str(uuid.uuid4()))
    parsed: dict = field(default_factory=dict)
    _review_signature: str = field(default="", repr=False, init=False)


def _hash(value):
    return hashlib.sha256(json.dumps(value, sort_keys=True, ensure_ascii=False, separators=(",", ":"), allow_nan=False).encode("utf-8")).hexdigest()


def _review_signature(draft, profile):
    # Include the company and every setting that can affect generated XML or the
    # meaning of its ledgers. A changed profile must be reviewed again too.
    return _hash({"draft": draft, "profile": profile})


def _clear_review(item):
    item.reviewed = False
    item._review_signature = ""


def _identity(item, profile):
    draft = item.draft
    if not isinstance(draft, dict) or draft.get("kind") not in (*KINDS, 'Journal', 'Receipt'):
        return None
    required = ('date', 'reference') if draft.get('kind') == 'Journal' else ('date', 'reference', 'party')
    if not all(draft.get(key) for key in required):
        return None
    try:
        return fingerprint(draft, profile.get("company", ""))
    except (ValueError, TypeError):
        return None


def _posting_signature(draft):
    """Compare actual accounting values, ignoring OCR text, file and narration."""
    def amount(value):
        try:
            return _money(_decimal(value))
        except (ValueError, TypeError):
            return str(value)
    lines = []
    for line in draft.get("entries", []):
        if not isinstance(line, dict):
            lines.append(["invalid", repr(line)])
        else:
            lines.append([line.get("ledger", ""), amount(line.get("debit", "")), amount(line.get("credit", "")), line.get("is_party", line.get("ledger") == draft.get("party"))])
    content = {key: draft.get(key, "") for key in ("kind", "reference", "date", "reference_date", "party", "party_gstin", "place_of_supply", "gst_registration_type", "persisted_view", "voucher_number")}
    content["total"] = amount(draft.get("total", ""))
    content["entries"] = sorted(lines, key=lambda line: json.dumps(line, ensure_ascii=False))
    return _hash(content)


def _duplicates(items, profile):
    groups = {}
    for item in items:
        if item.status in {"Failed", "Not processed"}:
            continue
        identity = _identity(item, profile)
        if identity:
            groups.setdefault(identity, []).append(item)
    for group in groups.values():
        if len(group) < 2:
            continue
        signatures = {_posting_signature(item.draft) for item in group}
        if len(signatures) > 1:
            for item in group:
                # Already confirmed saves remain a record of what happened.
                if item.status != "Saved":
                    item.status = "Needs correction"
                    item.message = "The same bill appears more than once with different dates, amounts or posting details. Check every copy; none will be saved from this queue."
                    _clear_review(item)
        else:
            first = next((item for item in group if item.status == "Saved"), group[0])
            for item in group:
                if item is not first and item.status != "Saved":
                    item.status = "Duplicate"
                    item.message = "The same bill is already in this batch. Keep and review one copy only."
                    _clear_review(item)


def prepare_item(path, profile, kind, reader=read_bill):
    """Read one bill locally and prepare a draft, without approving it."""
    item = BatchItem(str(path), kind, {})
    profile = deepcopy(profile)
    try:
        if kind not in KINDS:
            raise ValueError("Choose Purchase or Sales for this batch.")
        item.text = reader(path)
        parsed = parse_bill_text(item.text, profile, kind)
        item.parsed = deepcopy(parsed)
        party = parsed.get("party", "")
        draft = {
            "kind": kind, "date": parsed.get("date", ""), "reference_date": parsed.get("reference_date") or parsed.get("date", ""),
            "reference": parsed.get("reference", ""), "party": party, "total": parsed.get("total", ""),
            "narration": parsed.get("narration", ""),
            "voucher_number": parsed.get("reference", "") if kind == "Sales" and profile.get("sales_invoice_as_voucher_number") else "",
            "party_gstin": profile.get("party_gstins", {}).get(party, ""),
            "place_of_supply": profile.get("party_states", {}).get(party, profile.get("state", "")),
            "gst_registration_type": profile.get("party_registration_types", {}).get(party, ""),
            "persisted_view": "Invoice Voucher View" if kind == "Purchase" else "Accounting Voucher View", "entries": [],
        }
        item.draft = draft
        ledger = parsed.get("ledger", "")
        if kind == "Sales" and parsed.get("entries_review_required"):
            raise ValueError("The sales split needs manual correction. Check the bill summary and enter every posting line before review.")
        if kind == "Sales" and parsed.get("entries_complete"):
            draft["entries"] = deepcopy(parsed.get("entries", []))
        else:
            if party not in profile.get("ledgers", []) or ledger not in profile.get("ledgers", []) or party == ledger:
                raise ValueError("Choose the exact existing party and expense/revenue ledger names.")
            total = _decimal(draft["total"])
            if total <= 0:
                raise ValueError("Bill total must be greater than zero.")
            if kind == "Purchase":
                draft["entries"] = [{"ledger": ledger, "debit": _money(total), "credit": "", "is_party": False},
                                    {"ledger": party, "debit": "", "credit": _money(total), "is_party": True}]
            else:
                tax_rows = []
                for head in ("cgst", "sgst", "igst"):
                    tax = _decimal(parsed.get(head, "") or "0")
                    if tax > 0:
                        matches = [name for name in profile.get("ledgers", []) if name.casefold() == head]
                        if len(matches) != 1:
                            raise ValueError(f"Choose the correct {head.upper()} ledger manually; no exact match was found.")
                        tax_rows.append({"ledger": matches[0], "debit": "", "credit": _money(tax), "is_party": False})
                revenue = total - sum((_decimal(row["credit"]) for row in tax_rows), Decimal("0"))
                if revenue <= 0:
                    raise ValueError("Tax amounts must be less than the bill total.")
                draft["entries"] = [{"ledger": party, "debit": _money(total), "credit": "", "is_party": True},
                                    {"ledger": ledger, "debit": "", "credit": _money(revenue), "is_party": False}] + tax_rows
        errors = validate_draft(draft, profile)
        if errors:
            raise ValueError("\n".join(errors))
        item.status = "Ready"
        item.message = "Prepared for review. " + " ".join(parsed.get("warnings", []))
    except Exception as error:
        item.status = "Needs correction"
        item.message = str(error) or "This bill could not be prepared."
    return item


def prepare_items(paths, profile, kind, on_progress=None, cancel_event=None):
    """Prepare every path sequentially; one unreadable file does not stop others."""
    paths, profile = list(paths), deepcopy(profile)
    items = []
    for index, path in enumerate(paths, 1):
        if cancel_event is not None and cancel_event.is_set():
            item = BatchItem(str(path), kind, {}, message="Cancelled before reading this file.")
        else:
            item = prepare_item(path, profile, kind)
        items.append(item)
        _duplicates(items, profile)
        if on_progress is not None:
            on_progress(index, len(paths), item)
    return items


def approve_item(item, draft, profile):
    """Accept the user's reviewed draft; raise ValueError if it needs correction."""
    if item.status == "Saved":
        raise ValueError("This batch item was already saved; keep its original record.")
    reviewed_draft, reviewed_profile = deepcopy(draft), deepcopy(profile)
    errors = validate_draft(reviewed_draft, reviewed_profile)
    item.draft = reviewed_draft
    item.kind = reviewed_draft.get("kind", item.kind) if isinstance(reviewed_draft, dict) else item.kind
    _clear_review(item)
    if errors:
        item.status, item.message = "Needs correction", "\n".join(errors)
        raise ValueError(item.message)
    item._review_signature = _review_signature(reviewed_draft, reviewed_profile)
    item.reviewed, item.status, item.message = True, "Ready", "Reviewed and ready to save."
    return item


def _duplicate_error(error):
    # Only the client's successful existing-voucher check proves a duplicate.
    # A message about a failed "duplicate check" is an ordinary failure.
    return isinstance(error, DuplicateBillError)


def save_reviewed(items, profile, client, db_path, on_progress=None, cancel_event=None):
    """Save reviewed snapshots once, sequentially, using the existing client.

    Mutates and returns the supplied items. Each ``client.save`` performs its own
    company, existing-voucher and durable-history checks. Any nonduplicate failure
    stops further sends; cancellation never interrupts an in-flight request.
    """
    items, profile = list(items), deepcopy(profile)
    _duplicates(items, profile)
    stopped_message = ""
    for index, item in enumerate(items, 1):
        if item.status in {"Saved", "Duplicate"} or not item.reviewed:
            # Only previously approved drafts were due to be sent. Keep the
            # reason on excluded bills when an unrelated save stops the batch.
            pass
        elif stopped_message or (cancel_event is not None and cancel_event.is_set()):
            item.status = "Not processed"
            item.message = stopped_message or "Cancelled before saving this bill."
            _clear_review(item)
        else:
            snapshot = deepcopy(item.draft)
            errors = validate_draft(snapshot, profile)
            if errors:
                item.status, item.message = "Needs correction", "\n".join(errors)
                _clear_review(item)
            elif not item._review_signature or item._review_signature != _review_signature(snapshot, profile):
                item.status = "Needs correction"
                item.message = "The bill or company profile changed after review. Check it and approve it again."
                _clear_review(item)
            else:
                try:
                    result = client.save(snapshot, deepcopy(profile), db_path)
                    if not isinstance(result, dict) or result.get("created") != 1:
                        raise RuntimeError("The save did not confirm exactly one new voucher.")
                    item.status, item.message = "Saved", "Tally confirmed one new voucher. Verify it in Day Book."
                    if result.get('gst_verified') is False:
                        item.parsed['gst_review_required']=True
                        item.message='Saved in Tally; GST details still require correction. '+' '.join(result.get('verification_warnings',[]))
                        stopped_message='Stopped because a saved Sales voucher needs GST review. Check the existing voucher in Tally before continuing; do not send it again.'
                    _clear_review(item)
                except Exception as error:
                    _clear_review(item)
                    if _duplicate_error(error):
                        item.status, item.message = "Duplicate", str(error)
                    else:
                        item.status = "Failed"
                        item.message = "Check Tally before retrying this bill. " + (str(error) or "The save could not be confirmed.")
                        stopped_message = "Stopped after a save could not be confirmed. Check Tally before continuing."
                finally:
                    timings=getattr(client,'last_save_timings',None)
                    if isinstance(timings,dict):item.parsed['save_timings']=deepcopy(timings)
        if on_progress is not None:
            on_progress(index, len(items), item)
    return items
