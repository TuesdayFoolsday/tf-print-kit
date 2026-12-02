"""Estimate Lines (chat_estimate.py), the Learned Rules check and the three render gates (System Rules v1.89).

Made-up job data only. Run: python3 -m unittest tests.test_gates
"""
import copy, json, os, subprocess, sys, tempfile, unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
for p in ("metrics", "checks", "render"):
    sys.path.insert(0, str(ROOT / p))
import chat_estimate as ce  # noqa: E402
import rules_check as rc  # noqa: E402
import gates  # noqa: E402
import metrics_log as ml  # noqa: E402

RULES = """# Learned Rules
## Rules
- LR 1. Loose lintels -> include install line (from Test, 2026-11-04)
- ~~LR 2. Old rule~~ (retired 2026-11-30, Test)
- LR 19. Every bid -> never round the total (from Test, 2026-11-20)
- LR 20. Every material -> round up to the full package (from Test, 2026-11-20)
- LR 22. Veneer accessories -> price from Texas Stucco Supply's Price Book lines (from Test, 2026-11-20)
- LR 27. Jobs under 1,000 SF -> 80 lb bags (from Test, 2026-12-01)
- LR 30. Alternates that change the base scope -> total price in lieu of the Base Bid (from Test, 2026-12-02)
- LR 32. CMU to full pallets; joint wire in 500 LF bundles (from Test, 2026-12-02)
- LR 33. CMU weight class -> normal weight (from Test, 2026-12-02)
"""
PRICE_BOOK = ("item,supplier,product,size_color,unit,unit_price,price_per_sf,quote_date,project,hold_until,prior_price,"
              "prior_date,change_pct,mover,notes\n"
              "anchors/ties,Texas Stucco Supply,Test Pintle HDG,,EA,0.75,,2026-01-07,Price list 2026,,,,,,\n")
COST_MAP = """class,pattern,bucket,note
CMU,trenwyth|burnish|\\bSF\\b|split|ground|glaz|scored|ivany|color,cmu_arch,
CMU,.,cmu_gray,
LIS,.,stone,
GRC,.,support:cmu,
REB,.,support:cmu,
RES,.,support:cmu,
WIR,.,support:cmu,
MOR,gray,support:cmu,
MOR,.,support:colored_mortar,
ANC,.,support:veneer,
FEE,.,support:all,
SCA,.,scaffold,
CLN,.,support:cmu,
"""


def lines_doc():
    crew = {"foreman": {"count": 1, "wage": 65}, "bricklayer": {"count": 2, "wage": 30},
            "laborer": {"count": 2, "wage": 20}, "operator": {"count": 1, "wage": 27}}
    base = {"id": "base", "kind": "base", "title": "Base Bid - test wall", "crew_days": 4, "crew": crew,
            "walls": [{"id": "w1", "label": "gray CMU", "material": "cmu_gray", "size": "8", "sf": 600, "grout": "32oc",
                       "lay_days": 3}],
            "lines": [
                {"name": "Mobilization", "class": "JOB", "qty": 1, "uom": "EA", "equip_unit": 1500, "equip_taxed": False},
                {"name": "Mixer", "class": "EQ", "qty": "crew_days", "uom": "DAYS", "equip_unit": 15, "equip_taxed": True},
                {"name": "8in gray stretchers", "class": "CMU", "qty": 650, "waste": 0.03, "package": 90, "uom": "EA",
                 "mat_unit": 2.15, "wall": "w1"},
                {"name": "Mortar Type S gray (80 lb)", "class": "MOR", "qty": 40, "package": 1, "uom": "BAG", "bag_lb": 80,
                 "mat_unit": 10.5},
                {"name": "Grout coarse (80 lb)", "class": "GRC", "qty": 60, "package": 1, "uom": "BAG", "bag_lb": 80,
                 "mat_unit": 8.6, "labor_unit": 3.2},
                {"name": "8in ladder wire", "class": "WIR", "qty": 420, "package": 500, "uom": "LF", "mat_unit": 0.27},
                {"name": "Pintle ties HDG", "class": "ANC", "qty": 10, "package": 1, "uom": "EA", "mat_unit": 0.75,
                 "price_book": {"supplier": "Texas Stucco Supply", "item": "Test Pintle HDG", "date": "2026-01-07", "price": 0.75}},
                {"name": "CMU cleaning", "class": "CLN", "qty": 600, "uom": "SF", "mat_unit": 0.03, "labor_unit": 0.35}]}
    alt = copy.deepcopy(base)
    alt.update(id="alt1", kind="alternate_in_lieu", title="Alternate 1 - taller wall", crew_days=5)
    alt["walls"][0]["sf"] = 700
    return {"format": "fb-estimate-lines/1", "project": "Test Job", "estimate_name": "Test Job - Estimate - 2026-12-02",
            "bid_date": "2026-12-02", "takeoff_source": "test", "tax": "included", "tax_rate": 0.0825, "burden": 0.19,
            "hours_per_day": 8, "markups": {"general_conditions": 0.015, "overhead": 0.10, "profit": 0.076},
            "bid_items": [base, alt]}


class Base(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.TemporaryDirectory(); self.p = Path(self.d.name)
        (self.p / "rules.md").write_text(RULES); (self.p / "pb.csv").write_text(PRICE_BOOK)
        (self.p / "map.csv").write_text(COST_MAP)
        self.write_lines(lines_doc())

    def tearDown(self):
        self.d.cleanup()

    def write_lines(self, doc):
        self.doc = doc
        (self.p / "lines.json").write_text(json.dumps(doc))
        return self.p / "lines.json"

    def bid(self, **over):
        t = ce.totals(ce.load(str(self.p / "lines.json")))
        b = {"project": {"name": "Test Job", "address": "", "arch_project_no": ""}, "gc": {"name": "All Bidding Contractors"},
             "owner": {"name": "", "address": ""}, "architect": {"name": "", "address": "", "phone": ""},
             "bid": {"date": "2026-12-02", "time": "", "plans_dated": "", "addenda": [], "divisions": "04", "rev": 0,
                     "base_bid": round(t["base"]), "sales_tax_included": True, "attach_cert": False, "price_bond": False,
                     "alternates": [{"title": "Taller wall – Total price in lieu of the Base Bid (not an add)",
                                     "amount": round(t["alt1"]), "add": "taller wall", "delete": "base wall", "qualify": ""}],
                     "breakout": []},
             "scope": {"inclusions": ["Furnish/Install – 8\" Gray CMU, Normal Weight"], "exclusions": [], "qualifications": []},
             "learned_rules_sha256": rc.sha256(self.p / "rules.md"),
             "rules_answers": {"LR 1": "n/a: no loose lintels on the drawings"}}
        b.update(over)
        (self.p / "bid.json").write_text(json.dumps(b))
        return b

    def check(self, **over):
        self.bid(**over)
        return rc.run(str(self.p / "bid.json"), str(self.p / "rules.md"), [str(self.p / "lines.json")], str(self.p / "pb.csv"))

    def failed(self, res):
        return {c["rule"] for c in res["coded"] if c["status"] == "fail"}


class EstimateLines(Base):
    def test_packages_and_markup_chain(self):
        doc = ce.load(str(self.p / "lines.json")); rows, t = ce.price(doc, doc["bid_items"][0])
        blk = next(r for r in rows if r["name"].startswith("8in gray"))
        self.assertEqual(blk["final"], 720)                      # 650 x 1.03 = 669.5 -> 8 pallets of 90
        wire = next(r for r in rows if r["class"] == "WIR")
        self.assertEqual(wire["final"], 500)
        self.assertAlmostEqual(t["total"], t["sub"] * 1.015 * 1.10 * 1.076, places=6)

    def test_compact_reconciles_and_bid_check_reads_it(self):
        c = ce.compact(ce.load(str(self.p / "lines.json")), "base", str(self.p / "lines.json"))
        T = c["totals"]
        self.assertAlmostEqual(T["mat_total"] + T["crew_total"] + T["equip_total"] + T["misc_total"], T["bid_price"], places=2)
        (self.p / "c.json").write_text(json.dumps(c))
        hist = self.p / "hist.csv"; hist.write_text("metrics_id,project\n")
        out = subprocess.run([sys.executable, str(ROOT / "metrics" / "bid_check.py"), str(self.p / "c.json"),
                              str(self.p / "map.csv"), str(hist), "--project", "Test Job", "--source", "chat",
                              "--status", "iteration", "--estimate-file", str(self.p / "lines.json"),
                              "--result-out", str(self.p / "bc.json")], capture_output=True, text=True)
        self.assertEqual(out.returncode, 0, out.stderr)
        self.assertIn("Bid Check — Test Job", out.stdout)
        r = json.loads((self.p / "bc.json").read_text())
        self.assertEqual(r["estimate_sha256"], rc.sha256(self.p / "lines.json"))
        self.assertEqual(ml.make_id("chat", "", "Test Job"), "ch-test-job")

    def test_stops(self):
        bad = lines_doc(); bad["tax"] = "maybe"
        with self.assertRaises(SystemExit):
            ce.load(str(self.write_lines(bad)))
        bad = lines_doc(); bad["bid_items"][0]["lines"][3]["bag_lb"] = None
        with self.assertRaises(SystemExit):
            ce.load(str(self.write_lines(bad)))
        bad = lines_doc(); bad["bid_items"][0]["walls"][0]["label"] = "split face CMU"
        with self.assertRaises(SystemExit):                        # gray material with an architectural label
            ce.load(str(self.write_lines(bad)))


class RulesCheck(Base):
    def test_clean_job_passes(self):
        res = self.check()
        self.assertTrue(res["ok"], rc.report(res))
        self.assertEqual({c["rule"] for c in res["coded"]}, {"LR 19", "LR 20", "LR 22", "LR 27", "LR 30", "LR 32", "LR 33"})
        self.assertNotIn("LR 2", {c["rule"] for c in res["checklist"]})     # retired rule left out

    def test_rounded_total_stops(self):
        b = self.bid(); bb = b["bid"]; bb["base_bid"] = round(bb["base_bid"], -2)
        res = self.check(bid=bb)
        self.assertIn("LR 19", self.failed(res))

    def test_difference_alternate_stops(self):
        b = self.bid(); bb = b["bid"]; bb["alternates"][0]["amount"] -= bb["base_bid"]
        bb["alternates"][0]["title"] = "Taller wall – add"
        res = self.check(bid=bb)
        self.assertTrue({"LR 19", "LR 30"} <= self.failed(res))

    def test_package_bulk_and_supplier_stops(self):
        doc = lines_doc(); ln = doc["bid_items"][0]["lines"]
        ln[2]["package"] = 1                                        # CMU not to full pallets
        ln[5]["package"] = 100                                      # wire not 500 LF bundles
        ln[3].update(uom="CY", bag_lb=None)                         # bulk mortar on a 600 SF job
        ln[6]["price_book"]["supplier"] = "India template"          # accessory not priced from TSS
        self.write_lines(doc)
        res = self.check()
        self.assertTrue({"LR 22", "LR 27", "LR 32"} <= self.failed(res), rc.report(res))

    def test_lightweight_stops_and_override(self):
        b = self.bid(); s = b["scope"]; s["inclusions"] = ["Furnish/Install – 8\" Lightweight CMU"]
        self.assertIn("LR 33", self.failed(self.check(scope=s)))
        res = self.check(scope=s, rule_overrides={"LR 33": "David 12/5: test override"})
        self.assertNotIn("LR 33", self.failed(res))
        self.assertTrue(res["ok"])
        res = self.check(scope=s, rule_overrides={"LR 33": "no name"})   # an override must carry David's word
        self.assertIn("LR 33", self.failed(res))

    def test_qualification_saying_no_lightweight_passes(self):
        b = self.bid(); s = b["scope"]; s["qualifications"] = ["CMU is normal weight (lightweight units not included)"]
        self.assertTrue(self.check(scope=s)["ok"])

    def test_checklist_needs_real_answers(self):
        for a in ({}, {"LR 1": "ok"}, {"LR 1": "yes"}):
            res = self.check(rules_answers=a)
            self.assertEqual(res["missing_answers"], ["LR 1"])
        self.assertTrue(self.check(rules_answers={"LR 1": "applied: lintel install line on page 3"})["ok"])

    def test_unreadable_estimate_stops(self):
        x = self.p / "hand.xlsx"
        from openpyxl import Workbook
        wb = Workbook(); wb.active.title = "Base - Split Face"; wb.save(x)
        self.bid()
        res = rc.run(str(self.p / "bid.json"), str(self.p / "rules.md"), [str(x)], str(self.p / "pb.csv"))
        self.assertFalse(res["ok"])
        self.assertTrue(any("not a format the Bid Check can read" in f for f in res["failures"]))


class Gates(Base):
    def result(self):
        return {"kind": "fb-bid-check-result/1", "estimate_file": "lines.json",
                "estimate_sha256": rc.sha256(self.p / "lines.json"), "source": "chat", "flags": 0, "ran_at": "x"}

    def run_gates(self, **over):
        b = self.bid(**over)
        return gates.check(b, str(self.p / "bid.json"), [str(self.p / "lines.json")], str(self.p / "rules.md"),
                           str(self.p / "pb.csv"))

    def assertGate(self, gate, **over):
        with self.assertRaises(gates.GateStop) as cm:
            self.run_gates(**over)
        self.assertIn(f"gate {gate}", str(cm.exception))

    def test_a_missing_or_stale_hash(self):
        self.assertGate("a", learned_rules_sha256="", bid_check=self.result())
        self.assertGate("a", learned_rules_sha256="0" * 64, bid_check=self.result())

    def test_b_rules_check(self):
        self.assertGate("b", rules_answers={}, bid_check=self.result())

    def test_c_bid_check(self):
        self.assertGate("c")                                           # no result
        r = self.result(); r["estimate_sha256"] = "f" * 64
        self.assertGate("c", bid_check=r)                              # result for another estimate
        self.assertGate("c", bid_check="skipped")                      # must be David's words

    def test_pass_and_skip(self):
        rec = self.run_gates(bid_check=self.result())
        self.assertEqual(rec["learned_rules_sha256"], rc.sha256(self.p / "rules.md"))
        rec = self.run_gates(bid_check="skipped by David")
        self.assertEqual(rec["bid_check"], {"skipped": "skipped by David"})

    def test_price_changed_after_check(self):
        r = self.result()
        doc = lines_doc(); doc["bid_items"][0]["lines"][2]["mat_unit"] = 2.25
        self.write_lines(doc)
        self.assertGate("c", bid_check=r)

    def test_render_cli_stops_without_gates(self):
        self.bid()
        out = subprocess.run([sys.executable, str(ROOT / "render" / "render.py"), str(self.p / "bid.json"),
                              "--out", str(self.p / "o")], capture_output=True, text=True)
        self.assertEqual(out.returncode, 3)
        self.assertIn("STOP (gate a)", out.stderr)
        self.assertFalse((self.p / "o").exists())


if __name__ == "__main__":
    unittest.main()
