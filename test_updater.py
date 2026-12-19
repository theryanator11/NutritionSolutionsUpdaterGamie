"""Offline regression tests. Run with python test_updater.py."""
import sys
import tempfile
import unittest
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parent))
from main import configure_imports

configure_imports()

import settings
import updater
from excel_reader import read_source
from models import Problem, as_date
from practice import practice_source
from openpyxl import Workbook, load_workbook

HEAD = ["Order Type", "Location", "Address", "Arrival Time", "# Meals", "Date", "Status", "Actual Start", "Driver"]
D = date(2026, 10, 19)


def row(name="Test, Alex", meals=3, day=D, status="Completed", address="10 Test Road", kind="Delivery"):
    return [kind, name, address, "12:30 PM", meals, day, status, D, "Driver Test"]


class UpdaterTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.out = self.root / "patient files"
        self.path = self.root / "source.xlsx"

    def src(self, rows, header=HEAD, extra=None):
        book = Workbook()
        ws = book.active
        ws.title = "Routes"
        ws.append(header)
        for line in rows:
            ws.append(line)
        if extra:
            extra(book)
        book.save(self.path)
        book.close()
        return self.path

    def plan(self, **kwargs):
        return updater.prepare(read_source(self.path, **kwargs), self.out)

    def first(self, rows=None):
        self.src(rows or [row()])
        result = updater.apply(self.plan())
        self.assertFalse(result.failed)
        return self.out / "Test, Alex.xlsx"

    def test_two_days_and_rerun(self):
        self.path = practice_source(self.root, False)
        source = self.path.read_bytes()
        first = updater.apply(self.plan())
        self.assertEqual(first.made, 2)
        self.assertEqual(source, self.path.read_bytes())
        self.path = practice_source(self.root, True)
        plan = self.plan()
        self.assertEqual((plan.changes, plan.new, plan.unchanged), (1, 1, 1))
        result = updater.apply(plan)
        self.assertFalse(result.failed)
        self.assertEqual((result.made, result.updated), (1, 1))
        before = {p.name: p.read_bytes() for p in self.out.iterdir()}
        self.assertEqual(len(before), 3)
        repeat = self.plan()
        self.assertEqual((len(repeat.jobs), repeat.unchanged), (0, 3))
        updater.apply(repeat)
        self.assertEqual(before, {p.name: p.read_bytes() for p in self.out.iterdir()})
        book = load_workbook(self.out / "Sample, Avery.xlsx")
        self.assertEqual(book.sheetnames, ["Deliveries"])
        self.assertEqual(list(book.active.values), [
            ("Name", "# Meals", "Date", "Status"),
            ("Sample, Avery", 5, datetime(2026, 10, 19), "Completed"),
            ("Sample, Avery", 3, datetime(2026, 11, 1), "Completed"),
            ("Sample, Avery", 4, datetime(2026, 11, 2), "Completed")])
        self.assertEqual(book.active.tables["MealDeliveries"].ref, "A1:D4")
        self.assertEqual(book.active.freeze_panes, "A2")
        book.close()
        with zipfile.ZipFile(self.out / "Sample, Avery.xlsx") as z:
            parts = b"".join(z.read(x) for x in z.namelist())
            for forbidden in (b"Sample Road", b"Demo driver", b"Morgan", b"Example, Riley"):
                self.assertNotIn(forbidden, parts)

    def test_headers_reordered_hidden_rows_and_other_tabs(self):
        def tabs(book):
            book.active.row_dimensions[2].hidden = True
            book.active.auto_filter.ref = "A1:D3"
            book.create_sheet("Blank Format").append(HEAD)
            book.create_sheet("Report").append(["totals"])
            hidden = book.create_sheet("Archive")
            hidden.append(HEAD)
            hidden.append(row())
            hidden.sheet_state = "hidden"
            ws = book.create_sheet("Next")
            ws.append(["A title"])
            ws.append(HEAD)
            ws.append(row(" test,  alex  ", day="10/20/2026"))
        self.src([["Rejected", 46314, "Test, Alex", "4"], ["Failed", "10/20/26", "Test, Sam", 0]],
                 ["STATUS", "Date", " Location ", "# Meals"], tabs)
        p = self.plan()
        self.assertEqual((p.new, p.snap.count, len(p.snap.ignored)), (2, 3, 3))
        updater.apply(p)
        book = load_workbook(self.out / "Test, Sam.xlsx")
        self.assertEqual(tuple(book.active.values)[1][1:], (0, datetime(2026, 10, 20), "Failed"))
        book.close()

    def test_cutoff_and_duplicate_rows_are_preserved(self):
        self.src([row(day=D - timedelta(days=1)), row(), row(), row(day=D + timedelta(days=2))])
        p = self.plan(start=D, end=D)
        self.assertEqual((p.snap.count, p.snap.excluded["Outside date range"]), (2, 2))
        self.assertEqual(len(p.snap.warnings), 1)
        updater.apply(p)
        self.assertEqual(self.plan(start=D, end=D).unchanged, 1)
        with self.assertRaises(Problem):
            self.plan(start=D + timedelta(days=1), end=D)

    def test_missing_patient_stays_put_and_shorter_requires_consent(self):
        a = self.first([row(), row(day=D + timedelta(days=1)), row("Other, Jordan")])
        b = self.out / "Other, Jordan.xlsx"
        original, untouched = a.read_bytes(), b.read_bytes()
        self.src([row()])
        p = self.plan()
        self.assertEqual((p.shorter, p.absent), (1, [b.name]))
        with self.assertRaises(Problem):
            updater.apply(p)
        self.assertEqual(a.read_bytes(), original)
        self.assertEqual(updater.apply(p, allow_shorter=True).updated, 1)
        self.assertEqual(b.read_bytes(), untouched)

    def test_bad_locations_ambiguities_and_invalid_date(self):
        self.src([row(), row(address="15 Other Road"), row("10 Test Road"), row(""), row("55 South St, Example"),
                  row("Next, Lee"), row("Next, Lee", day="oops"), row("Other, Guest", kind="Pickup"),
                  row("Safe, Morgan", status="On Route")])
        p = self.plan()
        self.assertEqual([j.person.name for j in p.jobs], ["Safe, Morgan"])
        self.assertEqual(p.snap.excluded["Held patient files"], 2)
        self.assertEqual(p.snap.excluded["Missing name or address in Location"], 3)
        self.assertIn("row 8", p.report())
        self.assertNotIn("Other Road", p.report())

    def test_explicit_ids_disambiguate_same_name(self):
        self.src([row() + ["private-001"], row() + ["private-002"]], HEAD + ["Patient ID"])
        p = self.plan()
        self.assertEqual(p.new, 2)
        updater.apply(p)
        self.assertEqual(len(list(self.out.glob("*.xlsx"))), 2)
        self.assertTrue(all("private" not in f.name for f in self.out.iterdir()))
        self.assertEqual(self.plan().unchanged, 2)
        self.src([row() + ["private-001"], row() + [None]], HEAD + ["Patient ID"])
        self.assertEqual(self.plan().new, 0)
        self.assertEqual(self.plan().snap.excluded["Held patient files"], 2)

    def test_protect_user_edits_and_unrelated_excel(self):
        a = self.first()
        book = load_workbook(a)
        book.active["B2"] = 800
        book.save(a)
        book.close()
        extra = self.out / "New, Person.xlsx"
        extra.write_bytes(b"unrelated file")
        self.src([row(meals=7), row("New, Person")])
        plan = self.plan()
        self.assertEqual(len(plan.blocked), 2)
        self.assertEqual(len(plan.jobs), 0)
        self.assertEqual(extra.read_bytes(), b"unrelated file")

    def test_file_changed_or_locked_after_preview(self):
        a = self.first()
        self.src([row(meals=7)])
        p = self.plan()
        lock = self.out / ("~$" + a.name)
        lock.touch()
        self.assertEqual(len(self.plan().blocked), 1)
        self.assertEqual(len(updater.apply(p).failed), 1)
        lock.unlink()
        a.write_bytes(b"changed by user")
        self.assertEqual(len(updater.apply(p).failed), 1)
        self.assertEqual(a.read_bytes(), b"changed by user")
        self.assertFalse(list(self.out.glob("*.tmp")))

    def test_stale_input_and_atomic_failure(self):
        a = self.first()
        old = a.read_bytes()
        self.src([row(meals=7)])
        p = self.plan()
        with patch.object(updater.os, "replace", side_effect=PermissionError):
            self.assertEqual(len(updater.apply(p).failed), 1)
        self.assertEqual(old, a.read_bytes())
        self.path.write_bytes(b"changed")
        with self.assertRaises(Problem):
            updater.apply(p)
        self.assertEqual(old, a.read_bytes())

    def test_bad_input_no_empty_exports(self):
        self.src([[1, 2, 3]], ["alpha", "date", "meals"])
        with self.assertRaises(Problem):
            self.plan()
        self.path.write_bytes(b"corrupt")
        with self.assertRaises(Problem):
            self.plan()
        self.src([])
        self.assertEqual(updater.apply(self.plan()).made, 0)
        self.assertFalse(self.out.exists())
        generated = self.first()
        with self.assertRaises(Problem):
            read_source(generated)

    def test_literal_text_filename_safety_and_missing_values(self):
        self.src([row("A/B"), row("A:B"), row("CON"), row("Test, Alex", meals="", status=""),
                  row("Test, Alex", status="=1+1", day=D + timedelta(days=1))],
                  extra=lambda b: setattr(b.active["G6"], "data_type", "s"))
        p = self.plan()
        self.assertEqual(p.new, 4)
        self.assertEqual(len({j.path.name.casefold() for j in p.jobs}), 4)
        self.assertFalse(updater.apply(p).failed)
        self.assertFalse((self.out / "CON.xlsx").exists())
        book = load_workbook(self.out / "Test, Alex.xlsx")
        self.assertEqual(book.active["D3"].data_type, "s")
        self.assertEqual(book.active["D3"].value, "=1+1")
        self.assertIsNone(book.active["B2"].value)
        self.assertIsNone(book.active["D2"].value)
        book.close()

    def test_iso_date_and_settings(self):
        self.src([row(day="2026-10-19T08:14:00")])
        plan = self.plan(start=D)
        with patch.object(settings, "settings_file", return_value=self.root / "prefs.json"):
            settings.remember(plan)
            self.assertEqual(settings.preferences(), (self.root, self.out, D, None))
            self.assertNotIn("Alex", settings.settings_file().read_text())

    def test_excel_serial_and_1904_date_system(self):
        self.assertEqual(as_date(46314), date(2026, 10, 19))
        self.assertEqual(as_date(46314 - 1462, True), date(2026, 10, 19))
        self.assertEqual(as_date("10/19/2026 1:45 PM"), date(2026, 10, 19))


if __name__ == "__main__":
    unittest.main(verbosity=2)
