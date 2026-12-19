import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "skills/monthly-profit-review/scripts"))
from review import HEADER, analyze, rows, render


def pair(a, b):
    return [HEADER, ["2025-12", "费用", "推广", a], ["2026-01", "费用", "推广", b]]


class ReviewTests(unittest.TestCase):
    def test_example(self):
        first, last, a, b, lines = analyze(rows(ROOT / "examples/demo.csv"))
        self.assertEqual((a, b), (2800000, 2650000))
        self.assertEqual(sum(r[4] for r in lines), -150000)
        self.assertEqual([r[1] for r in lines if r[5]], ["推广费", "展位费"])

    def test_exact_boundary_and_year(self):
        self.assertTrue(analyze(pair("5,000", 6000))[4][0][5])
        self.assertFalse(analyze(pair(5000, "5999.99"))[4][0][5])
        self.assertFalse(analyze(pair(6000, 7000))[4][0][5])

    def test_zero_and_credit(self):
        self.assertEqual(analyze(pair(0, 1000))[4][0][5], "新增费用")
        self.assertEqual(analyze(pair(-1000, 0))[4][0][4], -100000)

    def test_duplicate(self):
        with self.assertRaises(ValueError):
            analyze(pair(0, 1) + pair(0, 1)[1:])

    def test_missing(self):
        data = pair(0, 1)
        data[2][2] = "租金"
        with self.assertRaises(ValueError):
            analyze(data)

    def test_bad_amount(self):
        for value in ["1,00", "NaN", "1.333", None]:
            with self.assertRaises(ValueError):
                analyze(pair(0, value))

    def test_html_escape(self):
        data = pair(0, 1)
        data[1][2] = data[2][2] = "<script>"
        self.assertNotIn("<script>", render(data))

    def test_xlsx(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "demo.xlsx"
            book = Workbook()
            book.active.title = "经营明细"
            for line in pair(0, 0.01):
                book.active.append(line)
            book.save(path)
            self.assertEqual(analyze(rows(path))[3], -1)
            book.active["D3"] = "=2+1"
            book.save(path)
            with self.assertRaises(ValueError):
                analyze(rows(path))
            book.close()
