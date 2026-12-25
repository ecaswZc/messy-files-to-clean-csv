import csv
import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).parent.parent
sys.path.insert(0, str(ROOT))
import clean  # noqa: E402

RULES = json.loads((ROOT / "rules.json").read_text(encoding="utf-8"))
HEADER = "order_id,customer,email,order_date,amount\n"


class Numbers(unittest.TestCase):
    def test_accepts(self):
        for given, want in [("1.234,50", "1234.50"), ("1,234.50", "1234.50"), ("12,5", "12.5"),
                            ("€ 9.90", "9.90"), (310.4, "310.4"), ("0,125", "0.125"), ("1,234,567", "1234567")]:
            self.assertEqual(clean.to_number(given), want, given)

    def test_refuses(self):
        for given in ["1,250", "1.250", "tbc", "NaN", "Infinity", "1.2.3", True]:
            with self.assertRaises(clean.Bad, msg=str(given)):
                clean.to_number(given)


class Pipeline(unittest.TestCase):
    def run_on(self, text):
        with tempfile.TemporaryDirectory() as d:
            Path(d, "a.csv").write_text(text, encoding="utf-8")
            return clean.process(d, RULES)

    def test_samples(self):
        rows, rejects, report = clean.process(ROOT / "samples", RULES)
        self.assertEqual((report["rows_read"], len(rows), len(rejects)), (73, 64, 9))
        self.assertEqual(report["files"]["invoice_list.pdf"]["clean"], 60)
        self.assertEqual(report["reasons"]["duplicate"], 2)
        by_id = {r["order_id"]: r for r in rows}
        self.assertEqual(by_id["ORD-2001"]["order_date"], "2026-11-07")

    def test_rejected_row_does_not_block_a_later_good_one(self):
        rows, rejects, _ = self.run_on(HEADER + "ORD-0001,,a@b.co,2026-01-02,5\nORD-0001,Ana,a@b.co,2026-01-02,5\n")
        self.assertEqual((len(rows), len(rejects)), (1, 1))

    def test_missing_required_column_stops_the_run(self):
        with self.assertRaises(SystemExit):
            self.run_on("order_id,customer\nORD-0001,Ana\n")

    def test_main_writes_three_files(self):
        with tempfile.TemporaryDirectory() as d:
            clean.main([str(ROOT / "samples"), "--rules", str(ROOT / "rules.json"), "--out", d])
            self.assertEqual({p.name for p in Path(d).iterdir()}, {"clean.csv", "rejects.csv", "report.json"})
            with open(Path(d, "clean.csv"), encoding="utf-8-sig", newline="") as f:
                self.assertEqual(next(csv.DictReader(f))["amount"], "7.25")


if __name__ == "__main__":
    unittest.main()
