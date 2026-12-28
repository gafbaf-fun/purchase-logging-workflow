#!/usr/bin/env python3
"""Tests for sync_purchase_inbox.py. Workbook writes go to temp copies; Google and Ollama are faked."""

from __future__ import annotations

import argparse
from datetime import datetime
import hashlib
from pathlib import Path
import shutil
import sys
import tempfile
import unittest
from unittest import mock
from zoneinfo import ZoneInfo

ROOT_DIR = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT_DIR / "scripts"
TESTS_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS_DIR))
sys.path.insert(0, str(TESTS_DIR))

import openpyxl  # noqa: E402

import sync_purchase_inbox as s  # noqa: E402
from inbox_parser import load_config, parse_inbox_text  # noqa: E402
from test_budget_pipeline import build_synthetic_workbook  # noqa: E402

CONFIG_PATH = ROOT_DIR / "config.example.json"
CONFIG = load_config(CONFIG_PATH)
TODAY = datetime.now(ZoneInfo(CONFIG["timezone"])).date().isoformat()


def block(eid, merchant, amount, category="Groceries", pm="Primary Card", desc="test item", conf="high", notes=""):
    return (
        f"PURCHASE_LOG\n---\nentry_id: {eid}\ndate: {TODAY}\nmerchant: {merchant}\ncategory: {category}\n"
        f"description: {desc}\namount: {amount}\npayment_method: {pm}\nnotes: {notes}\nconfidence: {conf}\n---\n"
    )


def doc(*blocks):
    return (
        "Purchase Inbox\nLIVE BUDGET SNAPSHOT (Auto-Updated)\nUNPROCESSED\n"
        + "\n".join(blocks)
        + "\nRECENTLY LOGGED (Last 14 Days)\n"
    )


def items(*blocks):
    return parse_inbox_text(doc(*blocks))["purchases"]


def answer(**kw):
    base = {
        "category": "Dining & Coffee",
        "payment_method": "Unspecified",
        "description": "lunch",
        "amount": 999.0,
        "merchant": "WRONG",
        "date": "2001-01-01",
    }
    return lambda text, today: {**base, **kw}


class FillGaps(unittest.TestCase):
    def test_complete_purchase_never_reaches_the_model(self):
        ask = mock.Mock()
        got = items(block("PL-1", "Kroger", "10.00"))
        self.assertEqual(s.fill_gaps(got, CONFIG, TODAY, ask), [])
        ask.assert_not_called()

    def test_low_confidence_unreviewed_is_left_for_review(self):
        ask = mock.Mock()
        s.fill_gaps(items(block("PL-1", "Venmo", "10.00", category="Unreviewed", conf="low")), CONFIG, TODAY, ask)
        ask.assert_not_called()

    def test_fills_category_but_never_amount_merchant_or_date(self):
        got = items(block("PL-1", "Chipotle", "12.50", category="Food"))
        s.fill_gaps(got, CONFIG, TODAY, answer())
        self.assertEqual(got[0]["category"], "Dining & Coffee")
        self.assertEqual((got[0]["amount"], got[0]["merchant"], got[0]["date"]), (12.5, "Chipotle", TODAY))
        self.assertIn("Budget specialist set category", got[0]["notes"])

    def test_payment_method_needs_support_in_the_doc(self):
        ok = items(block("PL-1", "Kroger", "10.00", pm="Primary Rewards 0000"))
        s.fill_gaps(ok, CONFIG, TODAY, answer(payment_method="Primary Card"))
        self.assertEqual(ok[0]["payment_method"], "Primary Card")
        bad = items(block("PL-1", "Kroger", "10.00", pm="Other Bank Card"))
        s.fill_gaps(bad, CONFIG, TODAY, answer(payment_method="Debit/Cash"))
        self.assertEqual(bad[0]["payment_method"], "Other Bank Card")

    def test_bad_model_answers_change_nothing(self):
        def boom(text, today):
            raise OSError("connection refused")

        for ask in (boom, answer(category="Food"), answer(category=None)):
            got = items(block("PL-1", "Kroger", "10.00", category="Snacks"))
            log = s.fill_gaps(got, CONFIG, TODAY, ask)
            self.assertEqual(got[0]["category"], "Snacks")
            self.assertEqual(len(log), 1)


class SecondOpinion(unittest.TestCase):
    ROW = {
        "merchant": "Fitness Tracker",
        "description": "replacement band",
        "amount": 49.99,
        "payment_method": "Primary Card",
        "date": TODAY,
        "notes": "",
        "category": "Gifts & Misc",
    }

    def test_reports_only_real_disagreement_and_changes_nothing(self):
        row = dict(self.ROW)
        got = s.second_opinions([row], CONFIG, TODAY, answer(category="Health & Fitness"))
        self.assertEqual(len(got), 1)
        self.assertIn("logged as Gifts & Misc, specialist suggests Health & Fitness", got[0])
        self.assertEqual(row, self.ROW)
        for quiet in ("Gifts & Misc", "Unreviewed", "Made Up", None):
            self.assertEqual(s.second_opinions([row], CONFIG, TODAY, answer(category=quiet)), [])

    def test_model_is_not_shown_the_logged_category(self):
        self.assertNotIn("Gifts", s.purchase_text(self.ROW))

    def test_stops_asking_when_ollama_is_down(self):
        ask = mock.Mock(side_effect=OSError("refused"))
        self.assertEqual(len(s.second_opinions([self.ROW] * 5, CONFIG, TODAY, ask)), 1)
        self.assertEqual(ask.call_count, 1)


class FullSync(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls._fixture_dir = tempfile.TemporaryDirectory(prefix="sync_fixture_")
        cls.fixture_path = Path(cls._fixture_dir.name) / "synthetic.xlsx"
        build_synthetic_workbook(cls.fixture_path)

    @classmethod
    def tearDownClass(cls):
        cls._fixture_dir.cleanup()

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.dir = Path(self.tmp.name)
        self.book = str(self.dir / "copy.xlsx")
        shutil.copy2(self.fixture_path, self.book)
        self.args = argparse.Namespace(
            config=str(CONFIG_PATH), inbox_file=None, workbook=self.book, dry_run=False
        )
        self.pushed: list[str] = []

    def run_sync(self, *docs, push_error=None, ask=None):
        """Run a live sync against fake Google: each export returns the next text in `docs`."""
        queue = list(docs)

        def fake(args):
            if args[1] == "export":
                Path(args[args.index("--output") + 1]).write_text(queue.pop(0) if len(queue) > 1 else queue[0])
            elif push_error:
                raise s.SyncError(push_error)
            else:
                self.pushed.append(Path(args[2]).read_text())

        with mock.patch.object(s, "gdocs", fake), mock.patch.object(s, "ask_specialist", ask or mock.Mock()):
            work = Path(tempfile.mkdtemp(dir=self.dir))
            return s.sync(self.args, work)

    def ids(self):
        ws = openpyxl.load_workbook(self.book)[CONFIG["years"][TODAY[:4]]["tracker_sheet"]]
        return [r[0] for r in ws.iter_rows(min_row=3, max_col=1, values_only=True) if r[0]]

    def digest(self):
        return hashlib.sha256(Path(self.book).read_bytes()).hexdigest()

    def test_logs_and_updates_doc(self):
        code, report = self.run_sync(doc(block("PL-T1", "Kroger", "10.00"), block("PL-T2", "Mystery", "UNKNOWN")))
        self.assertEqual(code, 0)
        self.assertIn("Logged 1 purchase(s), $10.00", report)
        self.assertIn("Mystery: missing_or_invalid_amount", report)
        self.assertIn("PL-T1", self.ids())
        after = parse_inbox_text(self.pushed[0])
        self.assertEqual([p["entry_id"] for p in after["purchases"]], ["PL-T2"])
        self.assertIn("PL-T1", [e["entry_id"] for e in after["existing_logged"]])

    def corrupt(self, column, value):
        """Run the real logger, then damage the last saved row, as a bad write would."""
        real = s.log_to_excel

        def wrapped(*a):
            out = real(*a)
            wb = openpyxl.load_workbook(self.book)
            ws = wb[CONFIG["years"][TODAY[:4]]["tracker_sheet"]]
            row = max(r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value)
            ws.cell(row, column).value = value
            wb.save(self.book)
            return out

        return mock.patch.object(s, "log_to_excel", wrapped)

    def test_row_check_catches_each_wrong_field(self):
        for column, value, word in (
            (1, "PL-OTHER", "found 0"),
            (2, datetime(2020, 1, 1), "date"),
            (4, "Wrong", "merchant"),
            (5, "Dining & Coffee", "category"),
            (6, "Wrong", "description"),
            (7, 99.0, "amount"),
            (8, "Secondary Card", "payment method"),
        ):
            with self.subTest(word):
                shutil.copy2(self.fixture_path, self.book)
                self.pushed.clear()
                with self.corrupt(column, value):
                    code, report = self.run_sync(
                        doc(block("PL-GOOD", "Target", "5.00"), block("PL-BAD", "Kroger", "10.00"))
                    )
                self.assertEqual(code, 1)
                self.assertIn("ROW CHECK FAILED", report)
                self.assertIn(word, report)
                after = parse_inbox_text(self.pushed[0])
                self.assertEqual([p["entry_id"] for p in after["purchases"]], ["PL-BAD"])
                self.assertIn("PL-GOOD", [e["entry_id"] for e in after["existing_logged"]])

    def test_bad_row_is_not_marked_logged_by_the_next_sync(self):
        text = doc(block("PL-BAD", "Kroger", "10.00"))
        with self.corrupt(7, 99.0):
            self.run_sync(text)
        code, _ = self.run_sync(self.pushed[-1])
        self.assertEqual(code, 1)
        self.assertEqual([p["entry_id"] for p in parse_inbox_text(self.pushed[-1])["purchases"]], ["PL-BAD"])

    def test_two_different_purchases_sharing_an_id_are_caught(self):
        code, report = self.run_sync(doc(block("PL-X", "Kroger", "10.00"), block("PL-X", "Target", "20.00")))
        self.assertEqual(code, 1)
        self.assertIn("ROW CHECK FAILED", report)

    def test_awkward_but_valid_rows_pass(self):
        code, report = self.run_sync(
            doc(
                block("PL-A", "Kroger", "-12.30"),
                block("PL-B", "Venmo", "1,234.56", category="Junk", desc=""),
                block("PL-C", "", "3.00"),
                block("PL-D", "Kroger", "10.00", conf="low"),
            ),
            ask=mock.Mock(side_effect=OSError("down")),
        )
        self.assertEqual(code, 0, report)
        self.assertIn("matches the Doc", report)

    def test_purchase_arriving_mid_run_survives(self):
        one = block("PL-T1", "Kroger", "10.00")
        self.run_sync(doc(one), doc(one, block("PL-LATE", "Target", "20.00"), "a stray note"))
        after = parse_inbox_text(self.pushed[0])
        self.assertEqual([p["entry_id"] for p in after["purchases"]], ["PL-LATE"])
        self.assertIn("a stray note", self.pushed[0])
        self.assertNotIn("PL-LATE", self.ids())

    def test_failed_push_then_rerun_logs_nothing_twice(self):
        text = doc(block("PL-T1", "Kroger", "10.00"))
        with self.assertRaisesRegex(s.SyncError, "workbook WAS updated"):
            self.run_sync(text, push_error="quota")
        code, report = self.run_sync(text)
        self.assertEqual(code, 0)
        self.assertEqual(self.ids().count("PL-T1"), 1)
        self.assertIn("not logged again", report)
        self.assertEqual(parse_inbox_text(self.pushed[0])["purchases"], [])

    def test_dry_run_and_empty_inbox_write_nothing(self):
        before = self.digest()
        self.args.dry_run = True
        self.run_sync(doc(block("PL-T1", "Kroger", "10.00")))
        self.args.dry_run = False
        code, report = self.run_sync(doc("_No unprocessed purchases._"))
        self.assertEqual((code, report), (0, "No new purchases in Purchase Inbox."))
        self.assertEqual((self.digest(), self.pushed), (before, []))

    def test_open_workbook_defers(self):
        (self.dir / "~$copy.xlsx").write_text("")
        before = self.digest()
        code, _ = self.run_sync(doc(block("PL-T1", "Kroger", "10.00")))
        self.assertEqual((code, self.digest(), self.pushed), (2, before, []))

    def test_damaged_doc_aborts(self):
        before = self.digest()
        with self.assertRaises(s.SyncError):
            self.run_sync("Purchase Inbox\n" + block("PL-T1", "Kroger", "10.00"))
        self.assertEqual((self.digest(), self.pushed), (before, []))


if __name__ == "__main__":
    unittest.main()
