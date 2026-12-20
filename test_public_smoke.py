"""Synthetic, offline smoke tests for the public snapshot."""
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from decimal import Decimal
from copy import deepcopy
from unittest.mock import patch

from core import _decimal, fingerprint
from mapping_settings import clean_mappings, customer_alias_conflicts
from ota_registry import load_companies, validate_companies, save_companies
from ota_buyers import OTA_BUYERS, OTA_TAG_ONLY
from approved_decisions import amounts, FIELDS
from tally_client import TallyClient


class PublicSmokeTests(unittest.TestCase):
    def test_decimal_validation(self):
        self.assertEqual(_decimal("123.45"), Decimal("123.45"))
        for invalid in ("NaN", "123.456", "bad"):
            with self.subTest(invalid=invalid):
                with self.assertRaises(ValueError):
                    _decimal(invalid)

    def test_bill_fingerprint_scope(self):
        bill = dict(date="2025-04-10", party="Demo Buyer", kind="Sales", reference="DEMO-001")
        digest = fingerprint(bill, "Synthetic Company")
        self.assertEqual(len(digest), 64)
        self.assertEqual(digest, fingerprint(dict(bill, total="999"), "Synthetic Company"))
        self.assertNotEqual(digest, fingerprint(bill, "Other Synthetic Company"))

    def test_clean_mappings(self):
        settings = {"parties": {"Example Buyer": "Example Ledger", "Bad": 123}, "roundoff": []}
        before = deepcopy(settings)
        self.assertEqual(clean_mappings(settings), {"parties": {"Example Buyer": "Example Ledger"}, "roundoff": ""})
        self.assertEqual(settings, before)

    def test_alias_conflict(self):
        self.assertEqual(customer_alias_conflicts({"parties": {"Demo": "Ledger A"}, "native_ledger_aliases": {"Demo": "Ledger B"}}),
                         [("Demo", "Ledger A", "Ledger B")])

    def test_ota_defaults_empty_and_local_save(self):
        self.assertEqual(OTA_BUYERS, {})
        self.assertEqual(OTA_TAG_ONLY, {})
        with TemporaryDirectory() as td:
            self.assertEqual(load_companies(Path(td), "Demo Company")["companies"], [])
            rows = [{"name": "Demo Channel", "aliases": ["Demo Alias"], "active": True}]
            saved = save_companies(Path(td), "Demo Company", rows, 0)
            self.assertEqual(saved["revision"], 1)
            self.assertEqual(load_companies(Path(td), "Demo Company")["companies"], rows)

    def test_ota_duplicate_alias(self):
        with self.assertRaises(ValueError):
            validate_companies([{"name": "Example", "aliases": ["example"], "active": True}])

    def test_amount_validation(self):
        self.assertEqual(amounts({key: "0.00" for key in FIELDS})["gross"], Decimal("0.00"))
        self.assertIsNone(amounts({"gross": "1"}))

    def test_tally_loopback_config_only(self):
        self.assertEqual(TallyClient(9000).url, "http://127.0.0.1:9000")
        with self.assertRaises(ValueError):
            TallyClient(80)


if __name__ == "__main__":
    unittest.main()
