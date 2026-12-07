"""chat_estimate.py markup limits (v1.1, David 2026-12-07)."""
import json, os, subprocess, sys, tempfile
TOOL = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "metrics", "chat_estimate.py")


def lines(gc=0.0, oh=0.10, pr=0.40):
    return {"format": "fb-estimate-lines/1", "project": "Test", "estimate_name": "t", "bid_date": "2026-12-07",
            "takeoff_source": "test", "tax": "excluded", "tax_rate": 0.0825, "burden": 0.19, "hours_per_day": 8,
            "markups": {"general_conditions": gc, "overhead": oh, "profit": pr},
            "bid_items": [{"id": "base", "kind": "base", "title": "Base", "crew_days": 1, "crew": {}, "walls": [],
                           "lines": [{"name": "Material", "class": "JOB", "qty": 1, "uom": "LS", "mat_unit": 1000}]}]}


def run(d):
    with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False) as f:
        json.dump(d, f)
    r = subprocess.run([sys.executable, TOOL, f.name, "--totals"], capture_output=True, text=True)
    os.unlink(f.name)
    return r


def test_profit_40_ok():
    r = run(lines(pr=0.40))
    assert r.returncode == 0, r.stdout + r.stderr
    assert "1540" in (r.stdout + r.stderr).replace(",", "")


def test_profit_above_50_stops():
    r = run(lines(pr=0.51))
    assert r.returncode != 0 and "profit" in (r.stdout + r.stderr)


def test_overhead_above_30_still_stops():
    r = run(lines(oh=0.31))
    assert r.returncode != 0 and "overhead" in (r.stdout + r.stderr)
