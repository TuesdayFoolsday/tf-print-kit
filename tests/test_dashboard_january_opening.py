"""FX-10 follow-up (David 2026-12-08): the dashboard opens on Trailing 12 months in January, YTD in every other month.
Run: python3 -m unittest discover tests"""
import csv
import shutil
import sys
import tempfile
import unittest
from argparse import Namespace
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "dashboard"))
import build_dashboard as bd  # noqa: E402


def write(path, cols, rows):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        w.writerows(rows)
    return str(path)


def build(d, period, as_of):
    bl = write(d / "bl.csv", ["bid_id", "project", "city", "job_type", "gc", "bid_date", "status", "submitted_amount"], [
        dict(bid_id="b-2026-1", project="Harbor Warehouse", city="Austin", job_type="education", gc="Acme GC",
             bid_date="2026-03-01", status="awarded", submitted_amount="100000"),
        dict(bid_id="b-2026-2", project="Dec Elementary", city="Austin", job_type="education", gc="Acme GC",
             bid_date="2026-12-30", status="lost", submitted_amount="90000"),
        dict(bid_id="b-2027-1", project="Jan Clinic", city="Austin", job_type="education", gc="Acme GC",
             bid_date="2027-01-02", status="awarded", submitted_amount="80000")])
    bm = write(d / "bm.csv", ["metrics_id", "project", "estimate_status", "bid_id", "bid_price", "job_number", "wages",
                              "wages_vs_standard", "notes"], [])
    out = str(d / f"D-{period}-{as_of}.xlsx")
    a = Namespace(bid_log=bl, bid_metrics=bm, prices="", job_cost="", units="", open_jobs="", out=out,
                  data=str(d / "data.txt"), previous="", period=period, stamp="2027-01-02 12:00", no_recalc=True,
                  as_of=as_of)
    bd.build(a, bd.prepare(a))
    import openpyxl
    wb = openpyxl.load_workbook(out)
    return out, wb["Dashboard"]["C4"].value


class Opening(unittest.TestCase):
    def test_default_period_is_auto(self):
        self.assertEqual(bd.AUTO_PERIOD, "auto")

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"), "LibreOffice not installed")
    def test_january_opens_on_trailing_12_and_other_months_on_ytd(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as tmp:
            d = Path(tmp)
            for as_of, want in (("2026-12-31", "YTD"), ("2027-01-01", "Trailing 12 months"),
                                ("2027-01-31", "Trailing 12 months"), ("2027-02-01", "YTD"),
                                ("2027-06-15", "YTD"), ("2028-01-15", "Trailing 12 months")):
                out, c4 = build(d, "auto", as_of)
                self.assertTrue(str(c4).startswith("=IF(MONTH("), (as_of, c4))
                self.assertIsNone(bd.recalc(out))
                self.assertEqual(openpyxl.load_workbook(out, data_only=True)["Dashboard"]["C4"].value, want, as_of)

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"), "LibreOffice not installed")
    def test_explicit_period_is_still_fixed(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as tmp:
            out, c4 = build(Path(tmp), "YTD", "2027-01-15")
            self.assertEqual(c4, "YTD")
            self.assertIsNone(bd.recalc(out))
            self.assertEqual(openpyxl.load_workbook(out, data_only=True)["Dashboard"]["C4"].value, "YTD")

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"), "LibreOffice not installed")
    def test_january_opening_view_keeps_december_2026_bids(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as tmp:
            out, _ = build(Path(tmp), "auto", "2027-01-02")
            self.assertIsNone(bd.recalc(out))
            wb = openpyxl.load_workbook(out, data_only=True)
            ws = wb["Bid Log"]
            head = [c.value for c in ws[1]]
            ids = {r["bid_id"]: r["in_period"] for r in (dict(zip(head, row)) for row in ws.iter_rows(min_row=2, values_only=True)) if r["bid_id"]}
            self.assertEqual(ids, {"b-2026-1": 1, "b-2026-2": 1, "b-2027-1": 1})


if __name__ == "__main__":
    unittest.main()
