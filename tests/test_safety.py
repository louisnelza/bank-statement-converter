"""Safety tests. All data is fake and generated on the fly: never add real statements."""
import csv
import os
import subprocess
import sys
import tempfile
import unittest

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import converter  # noqa: E402
import parse_standardbank_pdf as pdfparser  # noqa: E402


def make_workbook(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Transactions"
    ws.append(["Date", "Description 1", "Description 2", "Amount"])
    ws.append(["2026-01-05", "=HYPERLINK(\"http://example.invalid\",\"x\")", "Test Shop", -100.5])
    ws.append(["2026-01-06", "-2+3", "", 2500])
    ws.append(["2026-01-07", "Normal payment", "Ref 1", -42])
    wb.save(path)


class CsvSafeTests(unittest.TestCase):
    def test_prefixes_formula_starters(self):
        for text in ["=1+1", "+1", "-1", "@sum"]:
            self.assertEqual(converter.csv_safe(text), "'" + text)
            self.assertEqual(pdfparser.csv_safe(text), "'" + text)

    def test_leaves_normal_text_alone(self):
        for text in ["Shop", "", "Pay 5 - 3"]:
            self.assertEqual(converter.csv_safe(text), text)


class ConverterCliTests(unittest.TestCase):
    def run_converter(self, *args):
        return subprocess.run(
            [sys.executable, os.path.join(ROOT, "converter.py"), *args],
            capture_output=True, text=True, cwd=self.tmp,
        )

    def setUp(self):
        self._dir = tempfile.TemporaryDirectory()
        self.tmp = self._dir.name
        self.src = os.path.join(self.tmp, "statement.xlsx")
        self.out = os.path.join(self.tmp, "out.csv")
        make_workbook(self.src)

    def tearDown(self):
        self._dir.cleanup()

    def rows(self):
        with open(self.out, newline="", encoding="utf-8") as f:
            return list(csv.reader(f))

    def test_formulas_are_neutralised_and_amounts_kept(self):
        result = self.run_converter(self.src, self.out)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        rows = self.rows()
        self.assertTrue(rows[1][1].startswith("'=HYPERLINK"))
        self.assertTrue(rows[2][1].startswith("'-2+3"))
        self.assertEqual(rows[2][2], "2,500.00")  # deposit unchanged
        self.assertEqual(rows[3][1], "Normal payment - Ref 1")
        self.assertEqual(rows[3][3], "42.00")  # withdrawal unchanged

    def test_refuses_to_overwrite_without_force(self):
        with open(self.out, "w") as f:
            f.write("keep me")
        result = self.run_converter(self.src, self.out)
        self.assertEqual(result.returncode, 1)
        self.assertIn("already exists", result.stdout)
        with open(self.out) as f:
            self.assertEqual(f.read(), "keep me")

    def test_force_overwrites(self):
        with open(self.out, "w") as f:
            f.write("old")
        result = self.run_converter(self.src, self.out, "--force")
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(self.rows()[0], ["Date", "Description", "Deposits", "Withdrawals"])


class PdfParserTests(unittest.TestCase):
    def test_sage_csv_neutralises_formulas(self):
        with tempfile.TemporaryDirectory() as d:
            out = os.path.join(d, "o.csv")
            pdfparser.write_sage_csv(
                [{"date": "2026-01-05", "description": "=cmd|' /C calc'!A0", "amount": -10.0}], out
            )
            with open(out, newline="", encoding="utf-8") as f:
                rows = list(csv.reader(f))
            self.assertTrue(rows[1][1].startswith("'="))
            self.assertEqual(rows[1][2], "-10.00")

    def test_unlock_pdf_with_correct_password(self):
        from pypdf import PdfReader, PdfWriter
        with tempfile.TemporaryDirectory() as d:
            locked = os.path.join(d, "locked.pdf")
            w = PdfWriter()
            w.add_blank_page(width=100, height=100)
            w.encrypt("fake-password")
            with open(locked, "wb") as f:
                w.write(f)
            unlocked, tmp_dir = pdfparser.unlock_pdf(locked, "fake-password")
            try:
                self.assertFalse(PdfReader(unlocked).is_encrypted)
            finally:
                import shutil
                shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
