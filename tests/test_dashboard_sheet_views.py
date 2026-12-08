"""Every sheet view in the built Dashboard must be one Excel accepts without repairing it.

Excel repairs a sheet view ("Repaired Records: View from /xl/worksheets/sheetN.xml") when a <selection> names a
pane that does not exist (e.g. bottomRight with only rows frozen) or when two <selection>s name the same pane.
openpyxl's freeze_panes setter leaves the extra selections of an earlier 4-pane freeze behind when the freeze is
changed to rows-only, which happened on the Labor by Size tab (sheet4) since Nov 2.
"""
import csv
import sys
import tempfile
import unittest
import zipfile
from argparse import Namespace
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "dashboard"))
import build_dashboard as bd  # noqa: E402

M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def view_problems(path):
    z = zipfile.ZipFile(path)
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
    out = []
    for s in wb.find(M + "sheets"):
        t = rels[s.get(R + "id")].lstrip("/")
        t = t if t.startswith("xl/") else "xl/" + t
        for sv in ET.fromstring(z.read(t)).iter(M + "sheetView"):
            pane = sv.find(M + "pane")
            x = float(pane.get("xSplit", 0) or 0) if pane is not None else 0
            y = float(pane.get("ySplit", 0) or 0) if pane is not None else 0
            panes = {"topLeft"}
            if x > 0:
                panes |= {"topRight"}
            if y > 0:
                panes |= {"bottomLeft"}
            if x > 0 and y > 0:
                panes |= {"bottomRight"}
            seen = []
            for sel in sv.findall(M + "selection"):
                p = sel.get("pane", "topLeft")
                if p not in panes:
                    out.append(f"{s.get('name')} ({t}): selection pane={p}, panes present={sorted(panes)}")
                if p in seen:
                    out.append(f"{s.get('name')} ({t}): duplicate selection pane={p}")
                seen.append(p)
    return out


def write(path, cols, rows):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        w.writerows(rows)
    return str(path)


class SheetViews(unittest.TestCase):
    def test_every_sheet_view_is_consistent(self):
        with tempfile.TemporaryDirectory() as tmp:
            d = Path(tmp)
            bl = write(d / "bl.csv",
                       ["bid_id", "project", "city", "job_type", "gc", "bid_date", "status", "submitted_amount"],
                       [dict(bid_id="b1", project="Harbor Warehouse", city="Austin", job_type="education",
                             gc="Acme GC", bid_date="2026-03-01", status="awarded", submitted_amount="100000")])
            bm = write(d / "bm.csv",
                       ["metrics_id", "project", "estimate_status", "bid_id", "bid_price", "job_number",
                        "wages", "wages_vs_standard", "notes"], [])
            row = {k: "" for k in bd.OPEN_COLS}
            row.update(job="4101", project="Harbor Warehouse", status="Active")
            oj = write(d / "oj.csv", bd.OPEN_COLS, [row])
            for open_jobs in ("", oj):
                out = str(d / f"Dashboard-{bool(open_jobs)}.xlsx")
                a = Namespace(bid_log=bl, bid_metrics=bm, prices="", job_cost="", units="", open_jobs=open_jobs,
                              out=out, data=str(d / "Dashboard Data.txt"), previous="",
                              period="YTD", stamp="2026-12-08 12:00", no_recalc=True)
                bd.build(a, bd.prepare(a))
                self.assertEqual(view_problems(out), [])


if __name__ == "__main__":
    unittest.main()
