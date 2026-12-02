"""Run the three tools on the fictional examples and check the known answers.

    python -m unittest discover -s tests
"""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def run(tool, *args):
    out = Path(tempfile.mkdtemp())
    r = subprocess.run([sys.executable, "-I", str(ROOT / "tools" / tool), *map(str, args),
                        str(out / "out.xlsx"), str(out / "report.json")],
                       cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=300)
    report = json.loads((out / "report.json").read_text(encoding="utf-8")) if (out / "report.json").exists() else None
    return r, report, out / "out.xlsx"


class ExampleTests(unittest.TestCase):
    def test_reconcile_english_example(self):
        r, rep, xlsx = run("reconcile_tables.py", ROOT / "examples" / "config_en.json",
                           ROOT / "examples" / "orders_sample.csv", ROOT / "examples" / "payouts_sample.csv")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual((rep["fee_difference"], rep["only_left"], rep["only_right"]), (6, 2, 1))
        self.assertTrue(rep["conservation_ok"] and rep["deliverable"])
        self.assertTrue(xlsx.exists())

    def test_reconcile_chinese_example(self):
        r, rep, _ = run("reconcile_tables.py", ROOT / "examples" / "config.json",
                        ROOT / "examples" / "示範_訂單.csv", ROOT / "examples" / "示範_撥款.csv")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertTrue(rep["conservation_ok"])

    def test_invoice_extract_flags_problems_and_never_guesses(self):
        r, rep, _ = run("invoice_extract.py", "-", ROOT / "examples" / "invoices")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual((rep["files"], rep["ok"], rep["needs_review"]), (8, 4, 4))
        self.assertTrue(rep["conservation_ok"])

    def test_invoice_make(self):
        r, rep, xlsx = run("invoice_make.py", ROOT / "examples" / "invoice_config.json",
                           ROOT / "examples" / "line_items.csv")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertTrue(rep["conservation_ok"])
        self.assertEqual(rep["invoices"], 3)
        self.assertTrue(xlsx.exists())


if __name__ == "__main__":
    unittest.main()
