"""checks/citation_check.py: a Pre-read quote must be on the PDF page it cites (Bid Room build step 4). Made-up text."""
import json, subprocess, sys, tempfile, unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TOOL = str(ROOT / "checks" / "citation_check.py")


class Case(unittest.TestCase):
    def setUp(self):
        self.t = tempfile.TemporaryDirectory(); self.p = Path(self.t.name)
        (self.p / "pages").mkdir()
        (self.p / "pages" / "spec-151.txt").write_text("2.1 MANUFACTURERS\nA. Manufacturer: Materials\nMarketing, LLC.\nB. Substitutions:  Not Permitted.\n")
        (self.p / "pages" / "spec-161.txt").write_text("Anchors: 14 gauge vee ties (DW-10).\n")

    def tearDown(self):
        self.t.cleanup()

    def run_tool(self, cites):
        (self.p / "citations.json").write_text(json.dumps(cites))
        r = subprocess.run([sys.executable, TOOL, str(self.p)], capture_output=True, text=True)
        return r.returncode, r.stdout + r.stderr

    def test_all_found(self):
        code, out = self.run_tool([{"id": "C1", "doc": "spec", "page": 151, "quote": "Manufacturer: Materials Marketing, LLC"},
                                   {"id": "C2", "doc": "spec", "page": 151, "quote": "substitutions: not permitted"}])
        self.assertEqual(code, 0, out); self.assertIn("2 of 2 sources verified", out)

    def test_quote_on_another_page_fails(self):
        code, out = self.run_tool([{"id": "C1", "doc": "spec", "page": 161, "quote": "Substitutions: Not Permitted"}])
        self.assertEqual(code, 1); self.assertIn("NOT ON THIS PAGE", out)

    def test_no_page_text_fails(self):
        code, out = self.run_tool([{"id": "C1", "doc": "spec", "page": 99, "quote": "DW-10"}])
        self.assertEqual(code, 1); self.assertIn("NO PAGE TEXT", out)

    def test_bad_citation_stops(self):
        code, out = self.run_tool([{"id": "C1", "doc": "spec", "page": 151, "quote": "  "}])
        self.assertEqual(code, 1); self.assertIn("STOP", out)


if __name__ == "__main__":
    unittest.main()
