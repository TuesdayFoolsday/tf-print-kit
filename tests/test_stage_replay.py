"""checks/stage_replay.py: the replay runs on made-up briefs and fails when a rule is not in a brief."""
import json, subprocess, sys, tempfile, unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TOOL = str(ROOT / "checks" / "stage_replay.py")
STAGES = ("start", "takeoff", "price", "proposal", "done")


def source():
    return (ROOT / "checks" / "stage_replay.py").read_text(encoding="utf-8")


def events():
    ns = {}
    src = source()
    exec(src[src.index("E = ["):src.index("TRMAP")], ns)       # the event list only
    return ns["E"]


class Case(unittest.TestCase):
    def test_event_list_is_well_formed(self):
        ev = events()
        self.assertEqual(len(ev), 85)
        for jobs, stage, what, refs, phrase in ev:
            self.assertTrue(set(jobs) <= set("ALS") and jobs, what)
            self.assertIn(stage, STAGES, what)
            self.assertTrue(refs and all(isinstance(r, str) for r in refs), what)
            self.assertTrue(phrase is None or len(phrase) >= 3, what)
            self.assertFalse(any(r.startswith("SKILL:") for r in refs), f"a rule that is only in a skill: {what}")

    def make(self, d, leave_out=None):
        """Made-up briefs that hold every rule and phrase the events need (or all but one rule)."""
        ev = events()
        for s in STAGES:
            mine = [e for e in ev if e[1] == s]
            rules = sorted({r for e in mine for r in e[3] if r[0] in "ABC" and r != leave_out})
            text = "Standing limits\n## Learned Rules (in full)\n" + "".join(f"\n## {n}. x\n" for n in range(1, 14))
            text += "\n".join(e[4] for e in ev if e[4])
            (d / s).mkdir()
            (d / s / f"Stage Brief - {s}.md").write_text(text, encoding="utf-8")
            (d / s / "start.json").write_text(json.dumps({"brief": {"rules": rules, "not_included": []}}))

    def test_passes_when_every_rule_is_in_a_brief(self):
        with tempfile.TemporaryDirectory() as t:
            self.make(Path(t))
            r = subprocess.run([sys.executable, TOOL, t], capture_output=True, text=True)
            self.assertEqual(r.returncode, 0, r.stdout + r.stderr); self.assertIn("rule in the brief 85", r.stdout)

    def test_fails_when_a_rule_is_left_out(self):
        with tempfile.TemporaryDirectory() as t:
            self.make(Path(t), leave_out="B8")
            r = subprocess.run([sys.executable, TOOL, t], capture_output=True, text=True)
            self.assertEqual(r.returncode, 1, r.stdout + r.stderr); self.assertIn("B8", r.stdout)


if __name__ == "__main__":
    unittest.main()
