"""Part 7 of the /job and /takeoff rebuild (David 2026-12-14 9:52 pm CT): the read-back fingerprint in
checks/takeoff_checks.py v1.1 and render/gates.py gate e, and the skill version check in checks/job_start.py v1.3.
Made-up job data only."""
import json, subprocess, sys, tempfile, unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
for p in ("checks", "render", "tests"):
    sys.path.insert(0, str(ROOT / p))
import gates  # noqa: E402
import job_start as js  # noqa: E402
import takeoff_checks as tk  # noqa: E402

TOOL = str(ROOT / "checks" / "takeoff_checks.py")
JOB = {"job": "Test Job", "bid_item": {"type": "base", "name": "Base bid"},
       "crew": {"bricklayers": 2, "laborers": 2, "operators": 1, "foreman_productive": True},
       "walls": [{"name": "W1", "material": "Gray CMU", "size": "8", "tier": "Normal", "length_ft": 100, "height_ft": 8,
                  "grout": {"spacing_in": 32}, "note": "from A-201"}]}


class Fingerprint(unittest.TestCase):
    def setUp(self):
        self.t = tempfile.TemporaryDirectory(); self.p = Path(self.t.name)
        (self.p / "input.json").write_text(json.dumps(JOB)); (self.p / "table.xlsx").write_bytes(b"t")
        (self.p / "dc.md").write_text("Open differences: 0\n"); (self.p / "addenda").mkdir()
        self.fp = tk.fingerprint_of(JOB)

    def tearDown(self):
        self.t.cleanup()

    def log(self, text):
        (self.p / "log.md").write_text(text)

    def make(self, when="2026-12-16 09:12 CT", out="c.json"):
        r = subprocess.run([sys.executable, TOOL, "make", "--input", str(self.p / "input.json"), "--table", str(self.p / "table.xlsx"),
                            "--dictation", str(self.p / "log.md"), "--approval", "I approve", "--approval-time", when,
                            "--no-addenda", str(self.p / "addenda"), "--drawing-check", str(self.p / "dc.md"),
                            "--no-pre-read", str(self.p / "addenda"), "--out", str(self.p / out)],
                           capture_output=True, text=True)
        return r.returncode, r.stdout + r.stderr

    def test_fingerprint_ignores_notes_and_sees_walls(self):
        j2 = json.loads(json.dumps(JOB)); j2["walls"][0]["note"] = "another note"; j2["sources"] = ["x"]
        self.assertEqual(tk.fingerprint_of(j2), self.fp)
        j3 = json.loads(json.dumps(JOB)); j3["walls"][0]["length_ft"] = 101
        self.assertNotEqual(tk.fingerprint_of(j3), self.fp)
        j4 = json.loads(json.dumps(JOB)); j4["walls"][0]["tier"] = "Slow"
        self.assertNotEqual(tk.fingerprint_of(j4), self.fp)
        self.assertRegex(self.fp, r"^TF-[0-9a-f]{12}$")

    def test_tool_prints_the_line(self):
        r = subprocess.run([sys.executable, TOOL, "fingerprint", "--input", str(self.p / "input.json")], capture_output=True, text=True)
        self.assertEqual(r.stdout.strip(), f"Read-back fingerprint: {self.fp}")

    def test_make_passes_with_the_right_fingerprint_above_the_approval(self):
        self.log(f"# Dictation\nRead-back ...\nRead-back fingerprint: {self.fp}\n- 09:12 David: I approve\n")
        rc, out = self.make(); self.assertEqual(rc, 0, out)
        self.assertEqual(json.loads((self.p / "c.json").read_text())["approval"]["fingerprint"], self.fp)

    def test_make_stops_when_the_input_changed_after_the_approval(self):
        self.log("Read-back fingerprint: TF-000000000000\n- 09:12 David: I approve\n")
        rc, out = self.make(); self.assertEqual(rc, 1); self.assertIn("changed after he approved", out)

    def test_the_last_fingerprint_above_the_approval_counts(self):
        self.log(f"Read-back fingerprint: TF-000000000000\n- 09:00 David: no, fix W1\nRead-back fingerprint: {self.fp}\n"
                 "- 09:12 David: I approve\nRead-back fingerprint: TF-111111111111\n")
        rc, out = self.make(); self.assertEqual(rc, 0, out)

    def test_a_fingerprint_after_the_approval_does_not_count(self):
        self.log(f"Read-back fingerprint: TF-000000000000\n- 09:12 David: I approve\nRead-back fingerprint: {self.fp}\n")
        rc, out = self.make(); self.assertEqual(rc, 1)

    def test_no_fingerprint_stops_from_dec_15_and_is_valid_before(self):
        self.log("- 09:12 David: I approve\n")
        rc, out = self.make(); self.assertEqual(rc, 1); self.assertIn("no line `Read-back fingerprint", out)
        rc, out = self.make(when="2026-12-14 11:58 CT", out="old.json"); self.assertEqual(rc, 0, out)
        self.assertIsNone(json.loads((self.p / "old.json").read_text())["approval"]["fingerprint"])

    def test_gate_e_needs_the_fingerprint_from_dec_15(self):
        self.log(f"Read-back fingerprint: {self.fp}\n- 09:12 David: I approve\n"); self.make()
        rec = json.loads((self.p / "c.json").read_text())
        pr = {"takeoff_input_sha256": rec["takeoff_input_sha256"], "lay_rate_table_sha256": rec["lay_rate_table_sha256"]}
        est = {"file": "e.xlsx"}
        self.assertEqual(gates.gate_e({"takeoff_checks": rec}, est, pr)["approval"]["fingerprint"], self.fp)
        rec["approval"].pop("fingerprint")
        with self.assertRaises(gates.GateStop) as cm:
            gates.gate_e({"takeoff_checks": rec}, est, pr)
        self.assertIn("no read-back fingerprint", str(cm.exception))
        rec["approval"]["time"] = "2026-12-14 11:58 CT"            # a record from before Part 7 stays valid
        gates.gate_e({"takeoff_checks": rec}, est, pr)


class SkillVersion(unittest.TestCase):
    def test_reads_the_line(self):
        self.assertEqual(js.skill_versions("**A37 x**\n*Skill versions (v2.17):* job 2026-12-15, takeoff 2026-12-15b.\n"),
                         {"job": "2026-12-15", "takeoff": "2026-12-15b"})
        self.assertEqual(js.skill_versions("no line"), {})


if __name__ == "__main__":
    unittest.main()
