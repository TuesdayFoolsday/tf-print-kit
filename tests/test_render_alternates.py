"""Alternates in the bid JSON: add / delete / qualify are optional (render.py, found on Poly America Building 9,
2026-12-11: an alternate with no 'delete' key stopped the render with a template error). No browser is used: the
tests stop at the HTML."""
import copy, json, sys, unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "render"))
try:
    import render as R  # noqa: E402
except ImportError as e:      # jinja2 / playwright / pypdf not installed here
    R = None
    WHY = str(e)

SAMPLE = json.loads((ROOT / "samples" / "sample.json").read_text(encoding="utf-8"))


def html(alternates):
    raw = copy.deepcopy(SAMPLE)
    raw["bid"]["alternates"] = alternates
    ctx = R.prepare(raw)
    ctx.update(page_total=3, scope_pages=1)
    return R.render_html(ctx)


@unittest.skipIf(R is None, "render.py cannot be imported here")
class Alternates(unittest.TestCase):
    def test_no_scope_keys_renders(self):
        h = html([{"title": "Extra heavy joint reinforcement in lieu of standard", "amount": 751008}])
        self.assertIn("ALT 1", h)
        self.assertIn("Extra heavy joint reinforcement in lieu of standard", h)
        self.assertIn("751,008", h)
        for label in (">Add<", ">Delete<", ">Qualify<"):
            self.assertNotIn(label, h)

    def test_one_scope_key_only(self):
        h = html([{"title": "Alt A", "amount": 1000, "add": "Stucco on the yard wall, both faces."}])
        self.assertIn(">Add<", h)
        self.assertIn("Stucco on the yard wall, both faces.", h)
        self.assertNotIn(">Delete<", h)
        self.assertNotIn(">Qualify<", h)

    def test_empty_lists_and_none_are_empty(self):
        h = html([{"title": "Alt A", "amount": 1000, "add": [], "delete": None, "qualify": ""}])
        self.assertIn("ALT 1", h)
        for label in (">Add<", ">Delete<", ">Qualify<"):
            self.assertNotIn(label, h)

    def test_all_three_still_print(self):
        h = html([{"title": "Alt A", "amount": -2500, "add": "A1", "delete": "D1", "qualify": "Q1"}])
        for label, text in ((">Add<", "A1"), (">Delete<", "D1"), (">Qualify<", "Q1")):
            self.assertIn(label, h)
            self.assertIn(text, h)
        self.assertIn("2,500", h)

    def test_numbers_follow_the_order(self):
        ctx = R.prepare({**copy.deepcopy(SAMPLE), "bid": {**SAMPLE["bid"], "alternates": [
            {"title": "First", "amount": 1}, {"title": "Second", "amount": 2}]}})
        self.assertEqual([(a["no"], a["title"]) for a in ctx["bid"]["alternates"]], [(1, "First"), (2, "Second")])

    def test_plain_stops(self):
        for bad, word in (([{"amount": 1000}], "no title"),
                          ([{"title": "Alt A"}], "no amount"),
                          ([{"title": "Alt A", "amount": "1,000"}], "no amount"),
                          ([{"title": "Alt A", "amount": True}], "no amount"),
                          ([{"title": "Alt A", "amount": 1000, "add": ["line 1", "line 2"]}], "must be text"),
                          (["Alt A"], "not an object")):
            with self.assertRaises(SystemExit) as cm:
                html(bad)
            self.assertIn("STOP: alternate 1", str(cm.exception))
            self.assertIn(word, str(cm.exception))

    def test_no_alternates_unchanged(self):
        h = html([])
        self.assertNotIn("ALT 1", h)
        self.assertNotIn("<h2>Alternates</h2>", h)


if __name__ == "__main__":
    unittest.main()
