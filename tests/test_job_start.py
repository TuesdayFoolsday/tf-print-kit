"""checks/job_start.py: the start check and the Stage Brief for a /job or /takeoff chat. Made-up rules only."""
import json, subprocess, sys, tempfile, unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "checks"))
import job_start as js  # noqa: E402
from openpyxl import Workbook  # noqa: E402

TOOL = str(ROOT / "checks" / "job_start.py")
IDS_A = ["A0", "A10a", "A11", "A14", "A15", "A17", "A33", "A34", "A35", "A36", "A37", "A38", "A39", "A40"]
IDS_B = ["B1a", "B2", "B5", "B6", "B7", "B8", "B9", "B13", "B14", "B16", "B17"]
IDS_C = ["C1", "C2", "C4", "C6", "C7", "C8"]
LIMITS = ("**Standing limits (David; made-up).** These win over every other rule in this file.\n"
          "- *Drafts only.* Nothing sends on its own (B5).\n- *No deleting.* Only the exceptions of A23.\n")


def rule(rid, extra=""):
    if rid == "C8":
        return f"**C8 Pricing constants for `/takeoff` estimates.** general conditions 1.5%; overhead 10%; profit 7.6%; sales tax 8.25%.{extra}\n"
    return f"**{rid} Title of {rid} (LIVE).** Text of rule {rid}. See B16 and C2.{extra}\n- a sub line of {rid}\n"


def system_rules(drop=(), c8=None, limits=LIMITS):
    s = "# System Rules v9.01 — FB Preconstruction\n*Intro line.*\n\n## Part A — Live rules\n\n" + limits + "\n"
    s += "\n".join(rule(r) for r in IDS_A if r not in drop)
    s += "\n## Part B — Phase rules\nA line under the Part B header that belongs to no rule.\n\n" + "\n".join(rule(r) for r in IDS_B if r not in drop)
    s += "\n## Part C — Constants\n\n" + "\n".join((c8 if (r == "C8" and c8) else rule(r)) for r in IDS_C if r not in drop)
    return s + "\n## Change log\n- v9.01 · a long history line that a bid chat does not need. A35 B7.\n"


def takeoff_rules(calc="1.14", price="1.21"):
    s = "# FB Takeoff Rules v7.07 — talk-to-price process\n\nDec 14, 2026. Source of truth for `/takeoff`.\n\n"
    s += "".join(f"## {n}. Section {n}\n- rule text of section {n}\n\n" for n in range(1, 14))
    return s + f"## Change log\n- v7.07 · takeoff calculator v{calc}, pricing calculator v{price}. HISTORY-ONLY-WORDS\n- v7.06 · takeoff calculator v1.00\n"


def table(path, normal=130):
    wb = Workbook(); rm = wb.active; rm.title = "Read Me"; rm.append(["FB Lay Rate Table — v1.15"])
    w = wb.create_sheet("Wall Rates"); w.append(["Material", "Size", "Unit", "Worst", "Slow", "Normal", "Fast", "Best"])
    w.append(["Gray CMU", '8"', "block", 100, 100, normal, 155, 155]); wb.save(path)


class Case(unittest.TestCase):
    def setUp(self):
        self.t = tempfile.TemporaryDirectory(); self.k = Path(self.t.name) / "kit"; self.o = Path(self.t.name) / "out"
        (self.k / "Takeoff Calculator").mkdir(parents=True)
        (self.k / "System Rules.md").write_text(system_rules()); (self.k / "Takeoff Rules.md").write_text(takeoff_rules())
        (self.k / "Learned Rules.md").write_text("# Learned Rules\n## Rules\n- LR 1. When X → do Y (from Test, 2026-11-04)\n- LR 2. When A → do B\n")
        (self.k / "Scope Library.md").write_text("# Scope Library\n"); (self.k / "Quote Defaults.md").write_text("# Quote Defaults\n")
        table(self.k / "Lay Rate Table.xlsx")
        for n, v in (("takeoff_calc.py.txt", "1.14"), ("price_takeoff.py.txt", "1.21"), ("check_estimate_proof.py.txt", "1.0"), ("system_metrics.py.txt", "1.6")):
            (self.k / "Takeoff Calculator" / n).write_text(f'"""made-up tool"""\nVERSION = "{v}"\nprint("ok")\n')

    def tearDown(self):
        self.t.cleanup()

    def run_tool(self, stage, *extra):
        r = subprocess.run([sys.executable, TOOL, str(self.k), "--stage", stage, "--out", str(self.o), *extra], capture_output=True, text=True)
        return r.returncode, r.stdout + r.stderr

    def brief(self, stage):
        return (self.o / f"Stage Brief - {stage}.md").read_text()

    def test_every_stage_is_ready(self):
        for st in js.STAGES:
            code, out = self.run_tool(st)
            self.assertEqual(code, 0, out); self.assertIn(f"RESULT: ready for the {st} stage", out)

    def test_rules_are_cut_word_for_word_and_nothing_else(self):
        self.assertEqual(self.run_tool("price")[0], 0)
        b = self.brief("price")
        for r in js.STAGES["price"]:
            self.assertIn(rule(r), b)                       # the whole rule, sub lines too
        for r in ("A33", "B8", "B16", "C1"):
            self.assertNotIn(f"Text of rule {r}.", b)
        self.assertNotIn("long history line", b); self.assertNotIn("belongs to no rule", b); self.assertNotIn("## Part B", b)
        self.assertIn("## 13. Section 13", b); self.assertNotIn("## 12. Section 12", b); self.assertNotIn("HISTORY-ONLY-WORDS", b)
        self.assertIn("## 10. Section 10", b)              # v1.1: a change after the approval needs a new read-back
        self.assertNotIn("Intro line", b)

    def test_takeoff_brief_has_sections_1_to_12(self):
        self.assertEqual(self.run_tool("takeoff")[0], 0)
        b = self.brief("takeoff")
        self.assertIn("## 1. Section 1", b); self.assertIn("## 12. Section 12", b); self.assertNotIn("## 13. Section 13", b)
        self.assertTrue((self.o / "code" / "takeoff_calc.py").exists())

    def test_named_rules_that_are_left_out_are_listed(self):
        self.run_tool("takeoff")
        tail = self.brief("takeoff").split("## Rules named above that are NOT in this brief")[1]
        self.assertIn("- B16: Title of B16 (LIVE)", tail); self.assertIn("- C2: Title of C2 (LIVE)", tail); self.assertNotIn("- A0:", tail)

    def test_proposal_brief_holds_learned_rules_in_full(self):
        self.run_tool("proposal")
        self.assertIn("- LR 2. When A → do B", self.brief("proposal"))

    def test_price_brief_holds_learned_rules_in_full_and_other_stages_do_not(self):      # v1.1
        self.run_tool("price")
        self.assertIn("- LR 2. When A → do B", self.brief("price"))
        for st in ("start", "takeoff", "done"):
            self.run_tool(st)
            self.assertNotIn("- LR 2.", self.brief(st), st)

    def test_standing_limits_are_in_every_brief_word_for_word(self):                     # v1.1
        for st in js.STAGES:
            self.assertEqual(self.run_tool(st)[0], 0)
            b = self.brief(st)
            self.assertIn(LIMITS, b, st)
            self.assertLess(b.index("**Standing limits"), b.index("## System Rules for this stage"), st)
            self.assertTrue(json.loads((self.o / "start.json").read_text())["brief"]["standing_limits"])

    def test_a_rule_named_only_in_the_standing_limits_is_listed(self):                   # v1.1
        self.run_tool("takeoff")
        tail = self.brief("takeoff").split("## Rules named above that are NOT in this brief")[1]
        self.assertIn("- B5: Title of B5 (LIVE)", tail)

    def test_stage_lists_hold_the_rules_the_replay_found(self):                          # v1.1, David 2026-12-14
        need = {"start": ["A37", "A38", "A40", "C7", "C1", "B2", "C4", "A17", "A14", "A33", "A34", "A10a", "A11"], "takeoff": ["A15", "A35"],
                "price": ["A15"], "proposal": ["B9"], "done": ["A39", "A35", "B7", "B9", "A14", "A10a", "A11"]}
        for st, rules in need.items():
            self.assertEqual(self.run_tool(st)[0], 0)
            b = self.brief(st)
            for r in rules:
                self.assertIn(rule(r), b, f"{st} {r}")
        for st in js.STAGES:                                                             # A0 leads every stage
            self.assertEqual(js.STAGES[st][0], "A0")

    def test_start_json_has_versions_and_hashes(self):
        self.run_tool("price")
        rec = json.loads((self.o / "start.json").read_text())
        self.assertEqual(rec["files"]["System Rules.md"]["version"], "9.01"); self.assertEqual(rec["files"]["Takeoff Rules.md"]["version"], "7.07")
        self.assertEqual(rec["files"]["Lay Rate Table.xlsx"]["version"], "1.15"); self.assertEqual(rec["files"]["Takeoff Calculator/price_takeoff.py.txt"]["version"], "1.21")
        self.assertEqual(rec["learned_rules_sha256"], js.sha256(str(self.k / "Learned Rules.md")))
        self.assertEqual(rec["files"]["System Rules.md"]["sha256"], js.sha256(str(self.k / "System Rules.md")))

    def test_extra_rule_and_print_rule(self):
        self.assertEqual(self.run_tool("takeoff", "--rule", "B16")[0], 0)
        self.assertIn(rule("B16"), self.brief("takeoff"))
        r = subprocess.run([sys.executable, TOOL, str(self.k), "--rule", "C2"], capture_output=True, text=True)
        self.assertEqual(r.stdout.strip(), rule("C2").strip())

    def stops(self, stage, word):
        code, out = self.run_tool(stage)
        self.assertEqual(code, 1, out); self.assertIn("STOP", out); self.assertIn(word, out)
        self.assertFalse(self.o.exists(), "a STOP must write nothing")

    def test_stop_missing_file(self):
        (self.k / "Lay Rate Table.xlsx").unlink(); self.stops("takeoff", "Lay Rate Table.xlsx is not in the kit folder")

    def test_stop_missing_calculator(self):
        (self.k / "Takeoff Calculator" / "check_estimate_proof.py.txt").unlink(); self.stops("price", "check_estimate_proof.py.txt")

    def test_stop_no_standing_limits(self):                                             # v1.1
        (self.k / "System Rules.md").write_text(system_rules(limits="")); self.stops("start", "Standing limits")

    def test_stop_rules_file_older_than_the_skill_rules(self):                          # v1.1: no A37 = an old System Rules
        (self.k / "System Rules.md").write_text(system_rules(drop=("A37",))); self.stops("start", "no rule A37")

    def test_stop_rules_file_older_than_the_bid_room(self):                             # v1.4: no A40 = System Rules v2.23 or older
        (self.k / "System Rules.md").write_text(system_rules(drop=("A40",))); self.stops("start", "no rule A40")

    def test_stop_missing_rule(self):
        (self.k / "System Rules.md").write_text(system_rules(drop=("A35",))); self.stops("price", "no rule A35")

    def test_stop_c8_cannot_be_read(self):
        (self.k / "System Rules.md").write_text(system_rules(c8="**C8 Pricing constants.** overhead 10%; profit 7.6%.\n")); self.stops("price", "rule C8")

    def test_stop_table_saved_without_calculation(self):
        table(self.k / "Lay Rate Table.xlsx", normal=None); self.stops("takeoff", "no calculated Normal rate")

    def test_stop_rules_and_code_are_not_the_same_release(self):
        (self.k / "Takeoff Rules.md").write_text(takeoff_rules(price="1.22")); self.stops("price", "not the same release")

    def test_stop_damaged_calculator(self):
        (self.k / "Takeoff Calculator" / "takeoff_calc.py.txt").write_text('VERSION = "1.14"\ndef broken(:\n'); self.stops("takeoff", "not valid code")

    def test_stop_learned_rules_empty(self):
        (self.k / "Learned Rules.md").write_text("# Learned Rules\n(none yet)\n"); self.stops("proposal", "has no rules")

    # ---- v1.2 (Part 6): a code folder for each stage that runs a calculator; compare_tradesmen at price
    FOUR = {"takeoff_calc.py", "price_takeoff.py", "check_estimate_proof.py", "system_metrics.py"}

    def code(self):
        d = self.o / "code"
        return {p.name for p in d.iterdir()} if d.exists() else None

    def test_proposal_and_done_have_their_own_code_folder(self):
        for st in ("price", "proposal", "done"):
            self.assertEqual(self.run_tool(st)[0], 0, st)
            self.assertEqual(self.code(), self.FOUR, st)
            for n in self.FOUR:                                   # byte for byte, .txt dropped
                self.assertEqual((self.o / "code" / n).read_bytes(), (self.k / "Takeoff Calculator" / (n + ".txt")).read_bytes())
            import shutil; shutil.rmtree(self.o)

    def test_stages_with_no_calculator_make_no_code_folder(self):
        self.assertEqual(self.run_tool("start")[0], 0)
        self.assertIsNone(self.code())

    def test_price_copies_compare_tradesmen_when_it_is_in_the_kit(self):
        self.assertEqual(self.run_tool("price")[0], 0); self.assertNotIn("compare_tradesmen.py", self.code())
        import shutil; shutil.rmtree(self.o)
        (self.k / "Takeoff Calculator" / "compare_tradesmen.py.txt").write_text('"""made-up"""\nVERSION = "1.2"\n')
        for st in ("takeoff", "price"):
            self.assertEqual(self.run_tool(st)[0], 0, st); self.assertIn("compare_tradesmen.py", self.code(), st); shutil.rmtree(self.o)
        self.assertEqual(self.run_tool("proposal")[0], 0); self.assertNotIn("compare_tradesmen.py", self.code())

    def test_proposal_and_done_brief_hold_no_takeoff_rules_section(self):
        for st in ("proposal", "done"):
            self.assertEqual(self.run_tool(st)[0], 0)
            b = self.brief(st)
            self.assertNotIn("## Takeoff Rules for this stage", b); self.assertNotIn("## 1. Section 1", b)
            self.assertNotIn("Takeoff Rules v", b.split("\n")[1])

    def test_stop_proposal_and_done_when_rules_and_code_are_not_the_same_release(self):
        (self.k / "Takeoff Rules.md").write_text(takeoff_rules(price="1.22"))
        for st in ("proposal", "done"):
            self.stops(st, "not the same release")

    def test_stop_done_without_takeoff_rules_or_table(self):
        (self.k / "Takeoff Rules.md").unlink(); self.stops("done", "Takeoff Rules.md is not in the kit folder")


if __name__ == "__main__":
    unittest.main()
