"""Gates d and e in front of a proposal from a system Estimate (render/gates.py), and checks/takeoff_checks.py.

(d) the Estimate is Complete and its proof check passed; (e) David approved the read-back of exactly the Takeoff Input
and the Lay Rate Table the price came from, the addenda were reviewed, and no drawing difference is open.
Made-up job data only.
"""
import copy, json, subprocess, sys, tempfile, unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
for p in ("metrics", "checks", "render", "tests"):
    sys.path.insert(0, str(ROOT / p))
import gates  # noqa: E402
import rules_check as rc  # noqa: E402
import takeoff_checks as tk  # noqa: E402
from openpyxl import Workbook  # noqa: E402

TOOL = str(ROOT / "checks" / "takeoff_checks.py")
H = {k: (c * 64) for k, c in (("pricing calculator", "a"), ("takeoff calculator", "b"), ("price book", "e"), ("system rules", "f"))}


class Case(unittest.TestCase):
    def setUp(self):
        self.t = tempfile.TemporaryDirectory(); self.p = Path(self.t.name)
        (self.p / "input.json").write_text(json.dumps({"job": "Test Job", "walls": []}))
        (self.p / "table.xlsx").write_bytes(b"lay rate table v1")
        (self.p / "log.md").write_text("# Dictation\n- 09:12 David: “Looks good.  I approve.”\n"
                                       "- 09:14 David: No drawing check, the plan set is over 100 MB.\n")
        (self.p / "dc.md").write_text("# Drawing check\n- A-201: 3 doors dictated, 3 on the plan.\n\nOpen differences: 0\n")
        (self.p / "addenda").mkdir()
        (self.p / "addenda" / "Addendum 01.pdf").write_bytes(b"x"); (self.p / "addenda" / "Addendum 02.pdf").write_bytes(b"y")
        (self.p / "review.md").write_text("Addendum 01.pdf: no masonry change.\nAddendum 02: section 04 22 00 changed, grout 3000 psi.\n")
        self.in_sha = rc.sha256(str(self.p / "input.json")); self.tb_sha = rc.sha256(str(self.p / "table.xlsx"))

    def tearDown(self):
        self.t.cleanup()

    # ---- helpers
    def estimate(self, status="Complete", proof=True, name="Test Job - Estimate - 2026-12-14.xlsx"):
        wb = Workbook(); S = wb.active; S.title = "Summary"
        for n in ("Inputs", "Labor", "Material", "Equipment"):
            wb.create_sheet(n)
        S.append(["Test Job — pricing calculator v1.21, takeoff calculator v1.14"]); S.append(["Bid item: base"]); S.append([status])
        S.append(["BID PRICE", 15324.06])
        if proof:
            for k, v in dict(H, **{"takeoff input": self.in_sha, "lay rate table": self.tb_sha}).items():
                S.append([f"Proof: {k}", v, "", ""])
        path = self.p / name; wb.save(path)
        return {"file": name, "sha256": rc.sha256(str(path)), "format": "system"}, str(path)

    def proof(self, est, **over):
        r = {"checked_by": "check_estimate_proof.py v1.0", "estimate": est["file"], "estimate_sha256": est["sha256"],
             "takeoff_input": {"sha256": self.in_sha, "checked_against": "input.json"},
             "lay_rate_table": {"sha256": self.tb_sha}, "result": "PASS"}
        r.update(over); return r

    def make(self, *extra, approval="looks good. I approve.", out="checks.json", expect=0):
        base = ["make", "--input", str(self.p / "input.json"), "--table", str(self.p / "table.xlsx"), "--dictation", str(self.p / "log.md"),
                "--approval", approval, "--approval-time", "2026-12-14 09:12 CT", "--out", str(self.p / out)]
        if not any(x in extra for x in ("--addenda-folder", "--no-addenda")):
            base += ["--addenda-folder", str(self.p / "addenda"), "--addenda-review", str(self.p / "review.md")]
        if not any(x in extra for x in ("--drawing-check", "--no-drawing-check")):
            base += ["--drawing-check", str(self.p / "dc.md")]
        r = subprocess.run([sys.executable, TOOL] + base + list(extra), capture_output=True, text=True)
        self.assertEqual(r.returncode != 0, bool(expect), r.stdout + r.stderr)
        return r.stdout + r.stderr

    def record(self):
        self.make(); return json.loads((self.p / "checks.json").read_text())

    def stops(self, gate, fn, *a):
        with self.assertRaises(gates.GateStop) as cm:
            fn(*a)
        self.assertIn(f"STOP (gate {gate})", str(cm.exception)); return str(cm.exception)

    # ---- gate d
    def test_d_passes_and_returns_the_hashes(self):
        est, path = self.estimate()
        pr = gates.gate_d({"estimate_proof": self.proof(est)}, est, path)
        self.assertEqual((pr["takeoff_input_sha256"], pr["lay_rate_table_sha256"], pr["result"]), (self.in_sha, self.tb_sha, "PASS"))

    def test_d_a_draft_is_never_a_bid(self):
        est, path = self.estimate(status="DRAFT — not a bid. Items are missing: see the list below.")
        self.assertIn("DRAFT", self.stops("d", gates.gate_d, {"estimate_proof": self.proof(est)}, est, path))

    def test_d_no_proof_block(self):
        est, path = self.estimate(proof=False)
        self.assertIn("no proof hash", self.stops("d", gates.gate_d, {"estimate_proof": self.proof(est)}, est, path))

    def test_d_no_result_or_result_for_another_estimate(self):
        est, path = self.estimate()
        self.assertIn("no proof check result", self.stops("d", gates.gate_d, {}, est, path))
        other = self.proof(est, estimate_sha256="0" * 64)
        self.assertIn("no proof check result", self.stops("d", gates.gate_d, {"estimate_proof": [other]}, est, path))

    def test_d_result_must_pass_with_the_input_compared(self):
        est, path = self.estimate()
        self.stops("d", gates.gate_d, {"estimate_proof": self.proof(est, result="STOP")}, est, path)
        self.assertIn("--input", self.stops("d", gates.gate_d, {"estimate_proof": self.proof(est, takeoff_input={"sha256": self.in_sha})}, est, path))
        self.assertIn("different takeoff input", self.stops(
            "d", gates.gate_d, {"estimate_proof": self.proof(est, takeoff_input={"sha256": "1" * 64, "checked_against": "x"})}, est, path))

    # ---- the tool
    def test_tool_makes_a_record(self):
        r = self.record()
        self.assertEqual(r["kind"], "fb-takeoff-checks/1")
        self.assertEqual((r["takeoff_input_sha256"], r["lay_rate_table_sha256"]), (self.in_sha, self.tb_sha))
        self.assertEqual(r["addenda"]["reviewed"], ["Addendum 01.pdf", "Addendum 02.pdf"])
        self.assertEqual(r["drawing_check"]["open_differences"], 0)

    def test_tool_approval_must_be_in_the_dictation_log(self):
        self.assertIn("not in the dictation log", self.make(approval="approved, send it", expect=1))
        self.assertFalse((self.p / "checks.json").exists())

    def test_tool_every_addendum_must_be_reviewed(self):
        (self.p / "addenda" / "Addendum 03.pdf").write_bytes(b"z")
        self.assertIn("Addendum 03.pdf", self.make(expect=1))

    def test_tool_no_addenda_needs_an_empty_folder(self):
        self.assertIn("has files", self.make("--no-addenda", str(self.p / "addenda"), expect=1))
        (self.p / "empty").mkdir()
        self.make("--no-addenda", str(self.p / "empty"), out="c2.json")
        self.assertTrue(json.loads((self.p / "c2.json").read_text())["addenda"]["none"])
        (self.p / "listing.json").write_text(json.dumps({"entries": [{"name": "Addendum 01.pdf", "is_folder": False}]}))
        self.assertIn("has files", self.make("--no-addenda", str(self.p / "listing.json"), out="c3.json", expect=1))

    def test_tool_open_drawing_differences_stop(self):
        (self.p / "dc.md").write_text("# Drawing check\n- North wall: 2 corners dictated, 4 on the plan.\nOpen differences: 1\n")
        self.assertIn("1 open difference", self.make(expect=1))
        (self.p / "dc.md").write_text("# Drawing check\nall good\n")
        self.assertIn("Open differences", self.make(expect=1))

    def test_tool_no_drawing_check_needs_davids_words(self):
        self.assertIn("not in the dictation log", self.make("--no-drawing-check", "skip the drawings", expect=1))
        self.make("--no-drawing-check", "No drawing check, the plan set is over 100 MB.", out="c4.json")
        self.assertIn("100 MB", json.loads((self.p / "c4.json").read_text())["drawing_check"]["not_done"])

    def test_tool_never_writes_over_a_record(self):
        self.make(); self.assertIn("never written over", self.make(expect=1))

    # ---- gate e
    def pr(self):
        return {"takeoff_input_sha256": self.in_sha, "lay_rate_table_sha256": self.tb_sha}

    def test_e_passes(self):
        est, _ = self.estimate()
        out = gates.gate_e({"takeoff_checks": self.record()}, est, self.pr())
        self.assertEqual(out["addenda_reviewed"], 2); self.assertIn("approve", out["approval"]["words"])

    def test_e_missing_record(self):
        est, _ = self.estimate()
        self.assertIn("no Takeoff Checks record", self.stops("e", gates.gate_e, {}, est, self.pr()))

    def test_e_input_changed_after_approval(self):
        est, _ = self.estimate(); rec = self.record()
        pr = dict(self.pr(), takeoff_input_sha256="2" * 64)          # the price came from a later input
        self.assertIn("changed after David approved", self.stops("e", gates.gate_e, {"takeoff_checks": rec}, est, pr))

    def test_e_rate_table_changed_after_approval(self):
        est, _ = self.estimate(); rec = self.record()
        pr = dict(self.pr(), lay_rate_table_sha256="3" * 64)         # the price used a newer Lay Rate Table
        self.assertIn("rates changed after David approved", self.stops("e", gates.gate_e, {"takeoff_checks": rec}, est, pr))

    def test_e_bad_records_stop(self):
        est, _ = self.estimate(); rec = self.record()
        for change, word in ((lambda r: r["approval"].update(words=" "), "no approval words"),
                             (lambda r: r["addenda"].update(folder_files=["Addendum 01.pdf", "Addendum 09.pdf"]), "Addendum 09.pdf"),
                             (lambda r: r["drawing_check"].update(open_differences=2), "2 open difference"),
                             (lambda r: r.update(drawing_check={}), "no Drawing Check file")):
            r = copy.deepcopy(rec); change(r)
            self.assertIn(word, self.stops("e", gates.gate_e, {"takeoff_checks": r}, est, self.pr()))

    def test_e_skipped_only_in_davids_words(self):
        est, _ = self.estimate()
        self.assertIn("skipped", gates.gate_e({"takeoff_checks": "skipped by David 2026-12-14: budget number only"}, est, self.pr()))
        self.stops("e", gates.gate_e, {"takeoff_checks": "skip"}, est, self.pr())

    # ---- the whole gate chain on a system Estimate
    def test_check_runs_d_and_e_for_a_system_estimate(self):
        est, path = self.estimate()
        (self.p / "rules.md").write_text("# Learned Rules\n## Rules\n- LR 1. Loose lintels -> include install (from Test, 2026-11-04)\n")
        bid = {"project": {"name": "Test Job"}, "gc": {"name": "All Bidding Contractors"},
               "bid": {"date": "2026-12-14", "base_bid": 15324.06, "sales_tax_included": True, "alternates": [], "breakout": []},
               "scope": {"inclusions": [], "exclusions": [], "qualifications": []},
               "learned_rules_sha256": rc.sha256(str(self.p / "rules.md")), "rules_answers": {"LR 1": "n/a: no loose lintels"},
               "bid_check": "skipped by David 2026-12-14 (test)"}
        bp = self.p / "bid.json"

        def run(b):
            bp.write_text(json.dumps(b)); return gates.check(b, str(bp), [path], str(self.p / "rules.md"))
        res = rc.run((bp.write_text(json.dumps(bid)), str(bp))[1], str(self.p / "rules.md"), [path])
        self.assertTrue(res["ok"], rc.report(res))
        self.assertIn("STOP (gate d)", self._stop(run, bid))
        bid["estimate_proof"] = self.proof(est)
        self.assertIn("STOP (gate e)", self._stop(run, bid))
        bid["takeoff_checks"] = self.record()
        rec = run(bid)
        self.assertEqual(rec["estimate_proof"][0]["result"], "PASS")
        self.assertEqual(rec["takeoff_checks"][0]["takeoff_input_sha256"], self.in_sha)

    def _stop(self, run, bid):
        try:
            run(dict(bid))
        except gates.GateStop as e:
            return str(e)
        self.fail("the gate did not stop")


if __name__ == "__main__":
    unittest.main()
