"""One bid item never replaces another in the cost history because of a long name (Costco Roanoke, Dec 14, 2026)."""
import csv, json, subprocess, sys, tempfile, unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "metrics")); sys.path.insert(0, str(ROOT / "tests"))
import metrics_log as ml  # noqa: E402
from test_system_source import COST_MAP, synthetic  # noqa: E402

LONG = "Sample Wholesale New Warehouse & Fuel Station In A Long Town Name"
ALTS = [LONG, LONG + " - Alternate 2 Tank Wall", LONG + " - Alternate 3 Compactor Enclosure"]
HDR = ["metrics_id", "project", "source", "estimate_status", "bid_price"]


def row(i, project, price="1", status="final", source="system", ts="2026-12-14T22:00-06:00"):
    return {"metrics_id": i, "ts": ts, "by": "t", "set": {"project": project, "source": source, "estimate_status": status, "bid_price": price}}


class Ids(unittest.TestCase):
    def test_long_names_stay_apart(self):
        for src in ("system", "chat", "india", "tradesmen"):
            self.assertEqual(len({ml.make_id(src, "", p) for p in ALTS}), 3)

    def test_short_ids_do_not_change(self):
        self.assertEqual(ml.make_id("india", "", "Hobby Lobby - Princeton"), "in-hobby-lobby-princeton")

    def test_old_cut_id_is_kept_for_the_same_project_only(self):
        old = "in-" + ml.slug(LONG)[:40]
        hist = [{"metrics_id": old, "project": LONG}]
        self.assertEqual(ml.make_id("india", "", LONG, hist), old)
        self.assertNotEqual(ml.make_id("india", "", ALTS[1], hist), old)

    def test_no_name_stops(self):
        with self.assertRaises(SystemExit):
            ml.make_id("system", "", " - ")


class Merge(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.TemporaryDirectory(); self.p = Path(self.d.name); (self.p / "pend").mkdir()
        self.base = self.p / "base.csv"

    def run_merge(self, base_rows, patches):
        with open(self.base, "w", newline="") as f:
            w = csv.writer(f); w.writerow(HDR); w.writerows(base_rows)
        for n, q in enumerate(patches):
            (self.p / "pend" / f"{n}.json").write_text(json.dumps(q))
        h, rows, applied, warns = ml.merge(str(self.base), str(self.p / "pend"))
        return {r[0]: dict(zip(h, r)) for r in rows}, applied, warns

    def test_other_bid_never_replaces_a_row(self):
        rows, applied, warns = self.run_merge([["sy-a", "Job A", "system", "final", "100"]], [row("sy-a", "Job A - Alt 2", "5")])
        self.assertEqual(rows["sy-a"]["bid_price"], "100"); self.assertEqual(applied, []); self.assertEqual(len(warns), 1)

    def test_two_pending_files_with_one_id(self):
        rows, applied, warns = self.run_merge([], [row("sy-a", "Job A", "100"), row("sy-a", "Job A - Alt 2", "5", ts="2026-12-14T22:01-06:00")])
        self.assertEqual(rows["sy-a"]["bid_price"], "100"); self.assertEqual(len(warns), 1)

    def test_new_price_rename_and_tradesmen_still_work(self):
        rows, _, warns = self.run_merge(
            [["sy-a", "Job A", "system", "iteration", "100"], ["tm-26001", "Old title", "tradesmen", "iteration", "7"]],
            [row("sy-a", "Job  A", "120"), {"metrics_id": "sy-a", "ts": "2026-12-15T01:00-06:00", "set": {"project": "Job A renamed"}},
             row("tm-26001", "New title", "9", source="tradesmen")])
        self.assertEqual(warns, []); self.assertEqual(rows["sy-a"]["bid_price"], "120")
        self.assertEqual(rows["sy-a"]["project"], "Job A renamed"); self.assertEqual(rows["tm-26001"]["bid_price"], "9")

    def test_long_keys_get_their_own_files(self):
        hdr = ["unit_key", "project", "source", "estimate_status"]
        k = "sy-" + "x" * 120
        names = {ml.write_patch({"unit_key": k + t, "ts": "2026-12-14T22:00-06:00",
                                 "set": {"project": "P", "source": "system", "estimate_status": "final"}}, hdr, set(), str(self.p / "o"))
                 for t in ("|cmu_gray|8|full", "|cmu_gray|12|full")}
        self.assertEqual(len(names), 2); self.assertEqual(len(list((self.p / "o").glob("*.json"))), 2)


class BidCheck(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.TemporaryDirectory(); self.p = Path(self.d.name)
        (self.p / "map.csv").write_text(COST_MAP); (self.p / "sys.json").write_text(json.dumps(synthetic()))
        import bid_metrics as m, units as U
        r = m.compute(str(self.p / "sys.json"), str(self.p / "map.csv"))
        keys = [k for k in r if not k.startswith("_") and k not in ("walls", "metrics_id")]
        (self.p / "h.csv").write_text(",".join(["metrics_id", "estimate_status", "estimator", "source_detail", "notes", "matches_bid_log"]
                                               + [k for k in keys if k not in ("estimate_status", "estimator", "source_detail", "notes")]) + "\n")
        (self.p / "u.csv").write_text(",".join(U.UNITS_COLS) + "\n")

    def check(self, project, status="final"):
        return subprocess.run([sys.executable, str(ROOT / "metrics" / "bid_check.py"), str(self.p / "sys.json"), str(self.p / "map.csv"),
                               str(self.p / "h.csv"), "--project", project, "--units", str(self.p / "u.csv"), "--source", "system", "--status", status,
                               "--pending-out", str(self.p / "bm"), "--units-pending-out", str(self.p / "bmu")], capture_output=True, text=True)

    def test_base_and_alternates_of_a_long_name(self):
        for a in ALTS:
            o = self.check(a); self.assertEqual(o.returncode, 0, o.stdout + o.stderr)
        ids = {json.loads(f.read_text())["metrics_id"] for f in (self.p / "bm").glob("*.json")}
        self.assertEqual(len(ids), 3)
        _, rows, applied, warns = ml.merge(str(self.p / "h.csv"), str(self.p / "bm"))
        self.assertEqual((len(rows), len(applied), warns), (3, 3, []))

    def test_same_name_with_another_final_price_stops_before_it_writes(self):
        self.assertEqual(self.check("Job A").returncode, 0)
        before = {f.name: f.read_text() for d in ("bm", "bmu") for f in (self.p / d).glob("*")}
        c = synthetic(); c["totals"]["mat_total"] += 500; c["totals"]["bid_price"] += 500; (self.p / "sys.json").write_text(json.dumps(c))
        o = self.check("Job A")
        self.assertNotEqual(o.returncode, 0); self.assertIn("STOP", o.stderr)
        self.assertEqual(before, {f.name: f.read_text() for d in ("bm", "bmu") for f in (self.p / d).glob("*")})


if __name__ == "__main__":
    unittest.main()
