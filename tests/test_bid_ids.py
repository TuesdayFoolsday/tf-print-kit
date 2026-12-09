"""FX-10 (David 2026-12-08): bid IDs and records dated in December stay 2026, January on is 2027.
Run: python3 -m unittest discover tests"""
import csv
import datetime as dt
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zoneinfo import ZoneInfo

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "bidlog"))
import bid_log as bl  # noqa: E402

D = dt.date.fromisoformat
HEADER = ["bid_id", "project", "status", "invite_date", "bid_date", "gc"]


def base(d, ids):
    p = Path(d) / "Bid Log 2026.csv"
    with open(p, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(HEADER)
        for i in ids:
            w.writerow([i, "P " + i, "bidding", "", "", ""])
    return str(p)


class Ids(unittest.TestCase):
    def test_year_follows_the_date_dec_31_to_jan_2(self):
        ids = ["2026-212-acme", "2026-213-suffolk"]
        self.assertEqual(bl.next_bid_id(ids, "Suffolk", D("2026-12-31")), "2026-214-suffolk")
        self.assertEqual(bl.next_bid_id(ids, "Suffolk", D("2027-01-01")), "2027-1-suffolk")
        self.assertEqual(bl.next_bid_id(ids + ["2027-1-suffolk"], "Hunt & Sons, LLC", D("2027-01-02")), "2027-2-hunt-sons-llc")

    def test_number_counts_within_the_year_and_ignores_odd_ids(self):
        ids = ["2026-9-a", "2026-10-b", "weird", "", "2027-3-c", "2026-x-nope"]
        self.assertEqual(bl.next_bid_id(ids, "Zed", D("2026-12-01")), "2026-11-zed")
        self.assertEqual(bl.next_bid_id(ids, "Zed", D("2027-06-01")), "2027-4-zed")
        self.assertEqual(bl.next_bid_id([], "", D("2027-01-04")), "2027-1-gc")

    def test_chicago_midnight(self):
        """11:30 PM Dec 31 in Chicago is already Jan 1 in UTC; the Bid ID year is Chicago's."""
        ct = ZoneInfo("America/Chicago")
        late = dt.datetime(2027, 1, 1, 5, 30, tzinfo=dt.timezone.utc).astimezone(ct).date()
        self.assertEqual(bl.next_bid_id([], "Acme", late), "2026-1-acme")
        after = dt.datetime(2027, 1, 1, 6, 30, tzinfo=dt.timezone.utc).astimezone(ct).date()
        self.assertEqual(bl.next_bid_id([], "Acme", after), "2027-1-acme")

    def test_year_note(self):
        ok = {"bid_id": "2026-214-acme", "ts": "2026-12-31T23:30-06:00", "set": {}}
        self.assertEqual(bl.id_year_note(ok), "")
        self.assertEqual(bl.id_year_note({"bid_id": "2027-1-acme", "ts": "2027-01-02T08:00-06:00", "set": {}}), "")
        self.assertIn("starts 2027", bl.id_year_note({"bid_id": "2027-1-acme", "ts": "2026-12-31T23:30-06:00", "set": {}}))
        # invite date wins: a Dec 28 invite typed in on Jan 2 keeps a 2026 id
        late = {"bid_id": "2026-215-acme", "ts": "2027-01-02T08:00-06:00", "set": {"invite_date": "2026-12-28"}}
        self.assertEqual(bl.id_year_note(late), "")
        self.assertEqual(bl.id_year_note({"bid_id": "legacy", "ts": "2027-01-02T08:00-06:00", "set": {}}), "")


class Files(unittest.TestCase):
    def run_cli(self, *args):
        return subprocess.run([sys.executable, str(ROOT / "bidlog" / "bid_log.py"), *args], capture_output=True, text=True)

    def test_patch_merge_across_the_new_year(self):
        with tempfile.TemporaryDirectory() as tmp:
            b = base(tmp, ["2026-213-suffolk"])
            pend = Path(tmp) / "pending"
            pend.mkdir()
            def new(bid, ts, **s):
                (pend / f"{ts[:16].replace(':', '')} {bid}.json").write_text(json.dumps(
                    {"bid_id": bid, "ts": ts, "by": "t", "set": {"project": "X " + bid, "status": "invited", **s}}))
            new("2026-214-acme", "2026-12-31T22:00-06:00")
            new("2027-1-acme", "2027-01-02T08:00-06:00")
            new("2027-2-late", "2026-12-31T23:59-06:00")            # wrong year for its date -> still merged, with a note
            out = Path(tmp) / "m.csv"
            r = self.run_cli("merge", b, str(pend), "--out", str(out))
            self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
            rows = list(csv.reader(open(out, encoding="utf-8")))
            self.assertEqual([x[0] for x in rows[1:]], ["2026-213-suffolk", "2026-214-acme", "2027-2-late", "2027-1-acme"])   # patches apply oldest ts first
            self.assertIn("2027-2-late", r.stdout)
            self.assertIn("starts 2027", r.stdout)
            self.assertNotIn("2026-214-acme.json: bid_id", r.stdout)
            n = self.run_cli("next-id", b, str(pend), "--gc", "Acme Co.", "--date", "2026-12-31")
            self.assertEqual(n.stdout.strip(), "2026-215-acme-co")
            n = self.run_cli("next-id", b, str(pend), "--gc", "Acme Co.", "--date", "2027-01-02")
            self.assertEqual(n.stdout.strip(), "2027-3-acme-co")

    def test_patch_warns_but_writes(self):
        with tempfile.TemporaryDirectory() as tmp:
            b = base(tmp, [])
            r = self.run_cli("patch", b, str(Path(tmp) / "o"), "--bid-id", "2027-1-acme", "--set", "project=Y", "--set", "status=invited",
                             "--set", "invite_date=2026-12-30", "--by", "t")
            self.assertEqual(r.returncode, 0, r.stdout)
            self.assertIn("NEW row", r.stdout)
            self.assertIn("starts 2027", r.stdout)


if __name__ == "__main__":
    unittest.main()
