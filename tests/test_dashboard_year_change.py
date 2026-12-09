"""FX-10 (David 2026-12-08): the dashboard counts both years across the 2026 -> 2027 change.

The Period picker gets From and To (C5, C6). 'Previous year' and 'Trailing 12 months' keep 2026 in view through 2027,
and no bid is ever dropped from the data tables. The Python period_bounds() is the twin of the sheet formulas; one test
recalculates the real workbook (LibreOffice, as the nightly build does) as of Jan 2, 2027 and compares.
Run: python3 -m unittest discover tests"""
import csv
import datetime as dt
import shutil
import sys
import tempfile
import unittest
from argparse import Namespace
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "dashboard"))
import build_dashboard as bd  # noqa: E402

D = dt.date.fromisoformat
FAR = dt.date(9999, 12, 31)


class Bounds(unittest.TestCase):
    def test_new_years_day_2027(self):
        t = D("2027-01-01")
        self.assertEqual(bd.period_bounds("YTD", t), (D("2027-01-01"), FAR))
        self.assertEqual(bd.period_bounds("Previous year", t), (D("2026-01-01"), D("2026-12-31")))
        self.assertEqual(bd.period_bounds("Trailing 12 months", t), (D("2026-01-01"), FAR))
        self.assertEqual(bd.period_bounds("Quarter to date", t), (D("2027-01-01"), FAR))
        self.assertEqual(bd.period_bounds("Previous quarter", t), (D("2026-10-01"), D("2026-12-31")))
        self.assertEqual(bd.period_bounds("All", t), (D("2000-01-01"), FAR))

    def test_dec_31_2026_is_still_2026(self):
        t = D("2026-12-31")
        self.assertEqual(bd.period_bounds("YTD", t)[0], D("2026-01-01"))
        self.assertEqual(bd.period_bounds("Previous year", t), (D("2025-01-01"), D("2025-12-31")))
        self.assertEqual(bd.period_bounds("Previous quarter", t), (D("2026-07-01"), D("2026-09-30")))

    def test_leap_day_and_quarter_edges(self):
        self.assertEqual(bd.period_bounds("Trailing 12 months", D("2028-02-29"))[0], D("2027-02-28"))   # EDATE clips
        self.assertEqual(bd.period_bounds("Previous quarter", D("2027-04-01")), (D("2027-01-01"), D("2027-03-31")))
        self.assertEqual(bd.period_bounds("Previous quarter", D("2027-12-31")), (D("2027-07-01"), D("2027-09-30")))

    def test_every_period_is_offered(self):
        for p in ("All", "YTD", "Quarter to date", "Previous quarter", "Trailing 12 months", "Previous year"):
            self.assertIn(p, bd.PERIODS)


def write(path, cols, rows):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        w.writerows(rows)
    return str(path)


@unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"), "LibreOffice not installed")
class Workbook(unittest.TestCase):
    """Bids dated Mar 1 2026, Dec 30 2026 and Jan 2 2027; the sheet is recalculated 'as of' Jan 2, 2027."""
    BIDS = [("b-2026-1", "Harbor Warehouse", "2026-03-01", "awarded"),
            ("b-2026-2", "Dec Elementary", "2026-12-30", "lost"),
            ("b-2027-1", "Jan Clinic", "2027-01-02", "awarded"),
            ("b-open", "Future Bid", "2027-02-15", "submitted")]

    def build(self, d, period, as_of):
        bl = write(d / "bl.csv", ["bid_id", "project", "city", "job_type", "gc", "bid_date", "status", "submitted_amount"],
                   [dict(bid_id=i, project=p, city="Austin", job_type="education", gc="Acme GC", bid_date=bd_, status=s,
                         submitted_amount="100000") for i, p, bd_, s in self.BIDS])
        bm = write(d / "bm.csv", ["metrics_id", "project", "estimate_status", "bid_id", "bid_price", "job_number", "wages",
                                  "wages_vs_standard", "notes"], [])
        out = str(d / f"D-{period}.xlsx")
        a = Namespace(bid_log=bl, bid_metrics=bm, prices="", job_cost="", units="", open_jobs="", out=out,
                      data=str(d / "data.txt"), previous="", period=period, stamp="2027-01-02 12:00", no_recalc=True,
                      as_of=as_of)
        bd.build(a, bd.prepare(a))
        self.assertIsNone(bd.recalc(out))
        import openpyxl
        wb = openpyxl.load_workbook(out, data_only=True)
        dash = wb["Dashboard"]
        ids = {}
        ws = wb["Bid Log"]
        head = [c.value for c in ws[1]]
        for row in ws.iter_rows(min_row=2, values_only=True):
            r = dict(zip(head, row))
            if r["bid_id"]:
                ids[r["bid_id"]] = r["in_period"]
        return dash["C5"].value, dash["C6"].value, ids

    def test_workbook_matches_python_and_keeps_2026(self):
        today = D("2027-01-02")
        want_ids = {
            "YTD": {"b-2027-1", "b-open"},
            "Previous year": {"b-2026-1", "b-2026-2"},
            "Trailing 12 months": {"b-2026-1", "b-2026-2", "b-2027-1", "b-open"},   # Jan 2 2026 on: all of them
            "Previous quarter": {"b-2026-2"},
            "Quarter to date": {"b-2027-1", "b-open"},
            "All": {"b-2026-1", "b-2026-2", "b-2027-1", "b-open"},
        }
        with tempfile.TemporaryDirectory() as tmp:
            d = Path(tmp)
            for period, want in want_ids.items():
                frm, to, ids = self.build(d, period, "2027-01-02")
                pf, pt = bd.period_bounds(period, today)
                self.assertEqual(frm.date(), pf, period)
                self.assertEqual(to.date(), pt, period)
                self.assertEqual({i for i, v in ids.items() if v == 1}, want, period)
                self.assertEqual(len(ids), 4, f"{period}: no bid may leave the table")


if __name__ == "__main__":
    unittest.main()
