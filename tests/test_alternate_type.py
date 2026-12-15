"""rules_check reads the type of a system Estimate from its label, and compares each alternate price with its estimate.

Made-up job data only. Run: python3 -m unittest tests.test_alternate_type
"""
import sys, tempfile, unittest
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "checks"))
import rules_check as rc  # noqa: E402

SEP = " — separate from the base bid"
BASE = "Bid item: Base Bid: gray CMU (base)"
LIEU = "Bid item: Alternate 1: IWR block, total in lieu of the base (alternate)"
ADD = "Bid item: Alternate 2: tank wall (add)" + SEP


class Kind(unittest.TestCase):
    def test_type_in_parentheses_decides(self):
        for label, kind in ((BASE, "base"), (LIEU, "alternate_in_lieu"), (ADD, "alternate_add"),
                            ("Bid item: Alternate 2: tank wall (add)", "alternate_add"),
                            ("Bid item: wall at column base (add)", "alternate_add"),
                            ("Bid item: Alternate 4: taller wall (alternate)", "alternate"),
                            ("Bid item: Building A (breakout)" + SEP, "breakout"),
                            ("Bid item: Main building (gray) (base)", "base")):
            self.assertEqual(rc.system_kind(label), kind, label)

    def test_old_label_with_no_type(self):
        self.assertEqual(rc.system_kind("Bid item: base"), "base")
        self.assertEqual(rc.system_kind("Bid item: Alternate 1 in lieu"), "alternate_in_lieu")
        self.assertEqual(rc.system_kind("Bid item: Alternate 1"), "alternate")


class Prices(unittest.TestCase):
    def items(self, *rows):
        out = []
        with tempfile.TemporaryDirectory() as d:
            for i, (label, price) in enumerate(rows):
                wb = Workbook(); s = wb.active; s.title = "Summary"
                s.append(["Test Job — Estimate"]); s.append([label]); s.append(["BID PRICE", price])
                for t in ("Inputs", "Labor", "Material", "Equipment"):
                    wb.create_sheet(t)
                p = str(Path(d) / f"e{i}.xlsx"); wb.save(p)
                fmt, data = rc.estimate_format(p)
                out += rc.estimate_items(fmt, data, p); data.close()
        return out

    @staticmethod
    def bid(base, *alts):
        return {"bid": {"base_bid": base, "alternates": [dict({"title": "", "add": "", "delete": ""}, **a) for a in alts]}}

    def test_wrong_add_price_stops(self):
        it = self.items((BASE, 1000.4), (ADD, 200.4))
        self.assertEqual(rc.t19(self.bid(1000, {"amount": 200}), it, "system"), [])
        miss = rc.t19(self.bid(1000, {"amount": 250}), it, "system")
        self.assertEqual(len(miss), 1); self.assertIn("alternate 1 $250", miss[0])

    def test_wrong_in_lieu_price_stops(self):
        it = self.items((BASE, 1000), (LIEU, 1100))
        self.assertEqual(len(rc.t19(self.bid(1000, {"amount": 100}), it, "system")), 1)

    def test_order_of_the_estimates_does_not_hide_the_base(self):
        it = self.items((ADD, 200), (BASE, 1000))
        self.assertEqual(rc.t19(self.bid(1000, {"amount": 200}), it, "system"), [])

    def test_add_with_in_lieu_words_stops(self):
        it = self.items((BASE, 1000), (ADD, 200))
        self.assertEqual(len(rc.t30(self.bid(1000, {"amount": 200, "title": "in lieu of the Base Bid"}), it, "system")), 1)
        self.assertEqual(rc.t30(self.bid(1000, {"amount": 200, "title": "Tank wall, add"}), it, "system"), [])


if __name__ == "__main__":
    unittest.main()
