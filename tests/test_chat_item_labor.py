"""Chat estimates (Estimate Lines) in the Bid Check: labor priced per unit and the wall rows (chat_estimate.py v1.2).

Found on Poly America Building 9 (2026-12-08): the compact JSON gave the crew's hours with ALL the labor dollars, so
labor at the standard wages read too low when the estimate had labor on item lines (grout, rebar, cleaning), and a
wall label that named bars ("2-#5 at 24 in.") turned the laying crew into rebar labor. Made-up job data only.
"""
import copy, json, sys, tempfile, unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
for p in ("metrics", "checks", "render", "tests"):
    sys.path.insert(0, str(ROOT / p))
import chat_estimate as ce  # noqa: E402
import bid_metrics as m  # noqa: E402
import units as U  # noqa: E402
from test_gates import lines_doc, COST_MAP  # noqa: E402

STD = m.STD_WAGES            # Bricklayer 30 / Forman 65 / Labor 20 / Operator 27


def doc(wages=(65, 30, 20, 27), label="gray CMU", item_labor=True, crew_days=4):
    d = lines_doc()
    d["bid_items"] = d["bid_items"][:1]
    it = d["bid_items"][0]
    it["crew_days"] = crew_days
    for role, w in zip(("foreman", "bricklayer", "laborer", "operator"), wages):
        it["crew"][role]["wage"] = w
    it["walls"][0]["label"] = label
    if not item_labor:
        for ln in it["lines"]:
            ln.pop("labor_unit", None)
    return d


class Case(unittest.TestCase):
    def setUp(self):
        self.t = tempfile.TemporaryDirectory(); self.p = Path(self.t.name)
        (self.p / "map.csv").write_text(COST_MAP)

    def tearDown(self):
        self.t.cleanup()

    def compact(self, d, old_format=False):
        lp = self.p / "lines.json"; lp.write_text(json.dumps(d))
        c = ce.compact(ce.load(str(lp)), "base", str(lp))
        if old_format:                                  # what chat_estimate.py v1.1 wrote
            c = copy.deepcopy(c); c.pop("crew_paid"); c["rows"] = [r[:11] for r in c["rows"]]
        cp = self.p / "c.json"; cp.write_text(json.dumps(c))
        return c, cp

    def unit_row(self, cp):
        r = m.compute(str(cp), str(self.p / "map.csv"), "Test Job", source="chat")
        raw, (lf, mf), v2 = r.pop("_units_raw"), r.pop("_factors"), r.pop("_v2", {})
        rows = U.finish(raw, "ch-test-job", "Test Job", "chat", "iteration", lf, mf, v2=v2)
        self.assertEqual(len(rows), 1)
        return rows[0], r

    def by_hand(self, c):
        """Independent of bid_metrics / units: straight from the compact rows."""
        H = c["hours"]; hours = sum(H.values())
        std = sum(H[k] * STD[k] for k in H)
        wall = [r for r in c["rows"] if r[1].endswith("-CHAT")][0]
        crew = wall[11]
        item = sum(r[7] for r in c["rows"] if r[0] in ("GRC", "CLN", "REB", "RES"))   # support:cmu lines with labor
        units = round(wall[3] * 1.15)
        return dict(units=units, crew=crew, item=item,
                    priced=(crew + item) / units,
                    std=(item + crew * std / c["crew_paid"]) / units,
                    hours=(crew * hours / c["crew_paid"] + item * hours / std) / units)

    def test_item_labor_counts_at_standard_wages(self):
        c, cp = self.compact(doc(wages=(55, 28, 19, 25)))          # crew paid below the standard wages
        u, _ = self.unit_row(cp); h = self.by_hand(c)
        self.assertGreater(h["item"], 0)
        self.assertAlmostEqual(u["labor_per_unit"], round(h["priced"], 2), places=2)
        self.assertAlmostEqual(u["labor_std_per_unit"], round(h["std"], 2), places=2)
        self.assertAlmostEqual(u["hours_per_unit"], round(h["hours"], 3), places=3)
        # wages below standard -> the standard-wage figure is ABOVE the priced one (before the fix it read below)
        self.assertGreater(u["labor_std_per_unit"], u["labor_per_unit"])

    def test_standard_wages_give_the_priced_figure(self):
        c, cp = self.compact(doc())                                 # crew at exactly the standard wages
        u, r = self.unit_row(cp)
        self.assertEqual(r["labor_std_ratio"], 1.0)
        self.assertAlmostEqual(u["labor_std_per_unit"], u["labor_per_unit"], places=2)

    def test_old_format_still_reads_low(self):
        """Proof of the defect and of no change for old files: a v1.1 compact JSON (no crew dollars) is read as before."""
        c, cp = self.compact(doc(), old_format=True)
        u, _ = self.unit_row(cp)
        self.assertLess(u["labor_std_per_unit"], u["labor_per_unit"] - 0.5)

    def test_no_item_labor_is_unchanged(self):
        d = doc(wages=(70, 34, 22, 27), item_labor=False)
        new, _ = self.unit_row(self.compact(d)[1])
        old, _ = self.unit_row(self.compact(d, old_format=True)[1])
        self.assertEqual(new, old)

    def test_wall_label_with_bars_is_still_laying(self):
        c, cp = self.compact(doc(label="CMU Omni Block insulated, 2-#5 at 24 in., grouted solid"))
        u, _ = self.unit_row(cp); h = self.by_hand(c)
        grout = sum(r[7] for r in c["rows"] if r[0] == "GRC") / h["units"]
        clean = sum(r[7] for r in c["rows"] if r[0] == "CLN") / h["units"]
        self.assertAlmostEqual(u["labor_grout"], round(grout, 2), places=2)
        self.assertAlmostEqual(u["labor_clean"], round(clean, 2), places=2)
        self.assertEqual(u["labor_rebar"], 0)
        self.assertAlmostEqual(u["labor_lay"], round(h["crew"] / h["units"], 2), delta=0.02)

    def test_small_crew_large_item_labor(self):
        """An add with little crew time and most labor on item lines: the standard-wage figure keeps the item labor."""
        c, cp = self.compact(doc(crew_days=0.25))
        u, _ = self.unit_row(cp); h = self.by_hand(c)
        self.assertGreaterEqual(u["labor_std_per_unit"], round(h["item"] / h["units"], 2))
        self.assertAlmostEqual(u["labor_std_per_unit"], round(h["std"], 2), places=2)

    def test_crew_dollars_must_add_up(self):
        c, cp = self.compact(doc())
        c["crew_paid"] = c["crew_paid"] + 500
        cp.write_text(json.dumps(c))
        with self.assertRaises(SystemExit) as cm:
            m.compute(str(cp), str(self.p / "map.csv"), "Test Job", source="chat")
        self.assertIn("STOP", str(cm.exception))

    def test_price_is_not_changed(self):
        d = doc(); lp = self.p / "lines.json"; lp.write_text(json.dumps(d))
        loaded = ce.load(str(lp))
        _, t = ce.price(loaded, loaded["bid_items"][0])
        c, _ = self.compact(d)
        self.assertAlmostEqual(c["totals"]["bid_price"], t["total"], places=2)


if __name__ == "__main__":
    unittest.main()
