"""checks/job_replay.py: replay tests for past jobs. Made-up jobs and made-up calculators only (no FB data in this repo)."""
import json, os, shutil, subprocess, sys, tempfile, unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "checks"))
import job_replay as jr  # noqa: E402

TOOL = str(ROOT / "checks" / "job_replay.py")
HAVE_SOFFICE = shutil.which("soffice") is not None

# A made-up takeoff calculator: one line per wall, qty = length x height x 1.125 x FACTOR.
TAKEOFF = r'''
import json, os, sys
from openpyxl import Workbook
VERSION = "9.1"
FACTOR = 1.0
def run(job_path, table, out):
    job = json.load(open(job_path))
    if any("LR 38" in a.get("name", "") for a in job.get("adds", [])): raise SystemExit("STOP: hand lap add")
    os.makedirs(out, exist_ok=True); wb = Workbook(); ws = wb.active; ws.title = "Takeoff"
    ws.append(["Line", "Qty", "Unit", "Rate per man-day", "Man-days", "Hours", "Note", "Crew"])
    for w in job["walls"]:
        ws.append([w["name"], w["length_ft"] * w["height_ft"] * 1.125 * FACTOR, "pieces", 130, None, None, "made up", "lay"])
    c = wb.create_sheet("Crew"); c.append(["Crew"]); c.append(["Bricklayers", job["crew"]["bricklayers"]])
    m = wb.create_sheet("Materials"); m.append(["Wall", "Units"])
    for w in job["walls"]: m.append([w["name"], w["length_ft"] * w["height_ft"] * 1.125 * FACTOR])
    base = os.path.join(out, job["job"] + " - Takeoff"); wb.save(base + ".xlsx")
    open(base + " - Read-back.md", "w").write("# read-back\n\nCalculator v" + VERSION + "\n\n| Wall |\n|---|\n" + "".join(f"| {w['name']} |\n" for w in job["walls"]))
if __name__ == "__main__":
    run(*sys.argv[1:4])
'''
# A made-up pricing calculator: $3 per piece, 10% profit.
PRICE = r'''
import json, os, sys
from openpyxl import Workbook
VERSION = "9.2"
PER = 3.0
def main():
    job = json.load(open(sys.argv[1])); out = sys.argv[5]; os.makedirs(out, exist_ok=True)
    pieces = sum(w["length_ft"] * w["height_ft"] * 1.125 for w in job["walls"])
    wb = Workbook(); s = wb.active; s.title = "Summary"
    s.append([job["job"] + " - Estimate"]); s.append(["Bid item"]); s.append(["Complete"]); s.append(["Line", "$"])
    s.append(["Material", pieces * PER]); s.append(["Profit", "=B5*0.1"]); s.append(["BID PRICE", "=B5+B6"]); s.append(["Proof: x", "abc"])
    for n in ("Labor", "Material", "Equipment", "Inputs"):
        t = wb.create_sheet(n); t.append(["Line", "$"]); t.append([n, pieces])
    wb.save(os.path.join(out, job["job"] + " - Estimate.xlsx"))
main()
'''


def write_job(folder, name="Test Job", length=40, extra=None):
    os.makedirs(folder, exist_ok=True)
    inp = {"job": name, "crew": {"bricklayers": 2, "foreman_productive": True},
           "walls": [{"name": "North", "material": "Gray CMU", "size": "8", "tier": "Normal", "length_ft": length, "height_ft": 10,
                      "note": "free text"}]}
    inp.update(extra or {})
    p = os.path.join(folder, "input.json"); json.dump(inp, open(p, "w"))
    job = {"kind": jr.KIND, "job": name, "input": "input.json", "price_date": "2026-11-25",
           "files": {"input.json": jr.sha256(p)}, "gate_e_note": "made-up job"}
    json.dump(job, open(os.path.join(folder, "job.json"), "w"))
    return p


class Case(unittest.TestCase):
    def setUp(self):
        self.t = tempfile.TemporaryDirectory(); T = Path(self.t.name)
        self.tests = T / "Tests"; self.code = T / "code"; self.code.mkdir()
        (self.tests / "data").mkdir(parents=True)
        for n in ("Lay Rate Table v9.xlsx", "Price Book 9.csv", "C8 line v9.md"):
            (self.tests / "data" / n).write_text("made up")
        (self.tests / "run_regression.py").write_text(
            'print("PASS  X.json expected 1 got 1 Complete")\nprint("STOPS  A.json STOP None")\n'
            'print("PASS  J_clean.json Complete 1")\nprint("PASS  saved calculators check passes")\n'
            'print("PASS  trial copy check refuses")\nprint("RESULT: all expected totals agree, every must_stop job stops")\n')
        (self.code / "takeoff_calc.py").write_text(TAKEOFF); (self.code / "price_takeoff.py").write_text(PRICE)
        (self.code / "check_estimate_proof.py").write_text("import sys; sys.exit(0)\n")
        (self.code / "system_metrics.py").write_text("print('ok')\n")
        self.job = self.tests / "replay" / "test"; write_job(str(self.job))

    def tearDown(self):
        self.t.cleanup()

    def tool(self, *args):
        r = subprocess.run([sys.executable, TOOL, *map(str, args)], capture_output=True, text=True)
        return r.returncode, r.stdout + r.stderr

    def freeze(self, *extra):
        return self.tool("freeze", self.tests, "--code", self.code, "--job", "test", *extra)

    # ---- pure functions
    def test_compare_finds_numbers_rows_and_keys(self):
        self.assertEqual(jr.compare({"a": 1.0, "b": [1, 2]}, {"a": 1.004, "b": [1, 2]}), [])
        self.assertTrue(jr.compare({"a": 1.0}, {"a": 1.02}))
        self.assertIn("2 rows expected, 3 got", jr.compare([1, 2], [1, 2, 3])[0])
        self.assertIn("missing", jr.compare({"a": 1}, {})[0]); self.assertIn("new", jr.compare({}, {"a": 1})[0])

    def test_measured_leaves_out_free_text_and_price_keys(self):
        m = jr.measured({"walls": [{"name": "North", "tier": "Slow", "note": "x"}], "crew": {"bricklayers": 2, "note": "y"},
                         "equipment": [{"item": "6K"}], "prices": {"a": 1}})
        self.assertEqual(m["walls"], {"north": {"name": "North", "tier": "Slow"}}); self.assertEqual(m["crew"], {"bricklayers": 2})
        self.assertNotIn("equipment", m); self.assertNotIn("prices", m)

    # ---- diff (the code half of the dictation replay)
    def test_diff_same_measured_fields_is_zero(self):
        a = write_job(str(Path(self.t.name) / "a")); b = write_job(str(Path(self.t.name) / "b"), extra={"equipment": [{"item": "8K"}]})
        code, out = self.tool("diff", a, b)
        self.assertEqual(code, 0, out); self.assertIn("RESULT: 0 difference(s)", out)

    def test_diff_finds_a_changed_wall_and_a_missing_wall(self):
        a = write_job(str(Path(self.t.name) / "a")); b = write_job(str(Path(self.t.name) / "b"), length=41)
        code, out = self.tool("diff", a, b); self.assertEqual(code, 1); self.assertIn("length_ft: expected 40, got 41", out)
        j = json.load(open(b)); j["walls"][0]["name"] = "South"; json.dump(j, open(b, "w"))
        code, out = self.tool("diff", a, b); self.assertIn("'north': in the approved input, not in the new one", out)

    # ---- freeze
    def test_freeze_needs_davids_words_and_never_writes_over(self):
        code, out = self.freeze(); self.assertEqual(code, 1); self.assertIn("needs --approved", out)
        if not HAVE_SOFFICE:
            self.skipTest("LibreOffice is not installed")
        self.assertEqual(self.freeze("--approved", "David: yes")[0], 0)
        code, out = self.freeze("--approved", "again"); self.assertEqual(code, 1); self.assertIn("exists", out)
        self.assertEqual(self.freeze("--replace", "David 2026-12-14: yes, new price")[0], 0)
        self.assertEqual(json.load(open(self.job / "expected.json"))["approved"], "David 2026-12-14: yes, new price")

    def test_freeze_stops_when_a_fixture_changed(self):
        (self.job / "input.json").write_text((self.job / "input.json").read_text().replace("40", "44"))
        code, out = self.freeze("--approved", "x"); self.assertEqual(code, 1); self.assertIn("changed", out)

    # ---- run
    @unittest.skipUnless(HAVE_SOFFICE, "LibreOffice is not installed")
    def test_run_passes_on_the_frozen_job(self):
        self.freeze("--approved", "David: yes")
        code, out = self.tool("run", self.tests, "--code", self.code)
        self.assertEqual(code, 0, out); self.assertIn("RESULT: PASS", out)
        self.assertIn("test set: prices 1 PASS / 0 FAIL; must_stop 1 stop / 0 do not; control 1 PASS / 0 FAIL; proof check 2 of 2", out)
        self.assertIn("price: Complete 1,485.00 to the cent", out); self.assertIn("gate e: not replayed (made-up job)", out)

    @unittest.skipUnless(HAVE_SOFFICE, "LibreOffice is not installed")
    def test_run_fails_when_the_takeoff_changes_and_when_the_price_changes(self):
        self.freeze("--approved", "David: yes")
        (self.code / "takeoff_calc.py").write_text(TAKEOFF.replace("FACTOR = 1.0", "FACTOR = 1.01"))
        code, out = self.tool("run", self.tests, "--code", self.code)
        self.assertEqual(code, 1); self.assertIn("FAIL takeoff:", out); self.assertIn("RESULT: FAIL", out)
        (self.code / "takeoff_calc.py").write_text(TAKEOFF); (self.code / "price_takeoff.py").write_text(PRICE.replace("PER = 3.0", "PER = 3.01"))
        code, out = self.tool("run", self.tests, "--code", self.code)
        self.assertEqual(code, 1); self.assertIn("FAIL price:", out); self.assertIn("BID PRICE: expected 1485.0, got 1489.95", out)

    @unittest.skipUnless(HAVE_SOFFICE, "LibreOffice is not installed")
    def test_run_fails_when_the_calculator_stops(self):
        self.freeze("--approved", "David: yes")
        j = json.load(open(self.job / "input.json")); j["adds"] = [{"name": "Rebar: LR 38 laps", "amount": 1}]
        json.dump(j, open(self.job / "input.json", "w"))
        jj = json.load(open(self.job / "job.json")); jj["files"]["input.json"] = jr.sha256(str(self.job / "input.json"))
        json.dump(jj, open(self.job / "job.json", "w"))
        code, out = self.tool("run", self.tests, "--code", self.code)
        self.assertEqual(code, 1); self.assertIn("the calculator stopped", out)

    def test_run_fails_when_the_test_set_fails_or_a_fixture_changed(self):
        (self.tests / "run_regression.py").write_text('print("FAIL  X.json expected 1 got 2 Complete")\nprint("RESULT: 1 difference(s)")\n')
        (self.job / "input.json").write_text("{}")
        code, out = self.tool("run", self.tests, "--code", self.code)
        self.assertEqual(code, 1); self.assertIn("FAIL test set", out); self.assertIn("FAIL fixtures", out)

    def test_run_stops_without_the_four_calculators(self):
        (self.code / "system_metrics.py").unlink()
        code, out = self.tool("run", self.tests, "--code", self.code)
        self.assertEqual(code, 1); self.assertIn("STOP: system_metrics.py is not in", out)

    def test_run_fails_with_no_replay_jobs(self):
        shutil.rmtree(self.tests / "replay")
        code, out = self.tool("run", self.tests, "--code", self.code)
        self.assertEqual(code, 1); self.assertIn("no jobs", out)


if __name__ == "__main__":
    unittest.main()
