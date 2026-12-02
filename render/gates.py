"""The three gates in front of every proposal render (System Rules B8 step 1a, v1.89; David 2026-12-02).

A proposal is not built when a step before it was skipped:
  (a) Learned Rules read  — the bid JSON's "learned_rules_sha256" is the SHA-256 of the current Learned Rules.md.
  (b) Rules check passed  — render runs checks/rules_check.py itself on the estimate(s) and the bid JSON: no coded
                            rule missed, every checklist rule answered.
  (c) Bid Check seen      — the bid JSON's "bid_check" holds the Bid Check result (bid_check.py / india_metrics.py
                            --result-out) for each estimate given, matched by SHA-256, or the words "skipped by David".
There is no switch to turn a gate off. A stop is reported to David; the fix is the missing step, never a way round it.
"""
import json, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "checks"))
import rules_check as rc  # noqa: E402

SKIP = re.compile(r"^\s*skipped by david\b", re.I)


class GateStop(SystemExit):
    pass


def stop(gate, msg):
    raise GateStop(f"STOP (gate {gate}): {msg}\nThe proposal was not built. Do the missing step; never work around a gate.")


def check(bid, bid_path, estimates, rules_path, price_book=None):
    """Run gates a, b, c in order. Returns a record of what passed (saved beside the PDF)."""
    if not rules_path or not os.path.exists(rules_path):
        stop("a", "no Learned Rules.md given (--learned-rules). Fetch the current file from SharePoint _Knowledge.")
    cur = rc.sha256(rules_path)
    got = str(bid.get("learned_rules_sha256") or "").strip().lower()
    if not got:
        stop("a", "the bid JSON has no learned_rules_sha256: Learned Rules.md was not read for this bid. "
                  "Read it, then put `python3 checks/rules_check.py hash \"Learned Rules.md\"` in the bid JSON.")
    if got != cur:
        stop("a", f"learned_rules_sha256 {got[:12]}… is not the current Learned Rules.md ({cur[:12]}…): the rules "
                  "changed after this bid was checked. Read them again, apply any new rule, then update the hash.")
    if not estimates:
        stop("b", "no estimate given (--estimate): the proposal needs the estimate whose price goes on it.")
    for e in estimates:
        if not os.path.exists(e):
            stop("b", f"estimate file not found: {e}")
    res = rc.run(bid_path, rules_path, estimates, price_book)
    if not res["ok"]:
        stop("b", "the Learned Rules check did not pass:\n" + rc.report(res))
    bc = bid.get("bid_check")
    hashes = {x["sha256"]: x["file"] for x in res["estimates"]}
    if isinstance(bc, str) and SKIP.match(bc):
        bc_rec = {"skipped": bc.strip()}
    else:
        recs = bc if isinstance(bc, list) else ([bc] if isinstance(bc, dict) else [])
        recs = [r for r in recs if isinstance(r, dict) and r.get("kind") == "fb-bid-check-result/1"]
        if not recs:
            stop("c", "the bid JSON has no Bid Check result (bid_check). Run the Bid Check with --result-out on the "
                      "estimate whose price goes on this proposal and put the result in the bid JSON, or write "
                      "\"skipped by David\" only when David said to skip it.")
        seen = {r.get("estimate_sha256") for r in recs}
        missing = [f for h, f in hashes.items() if h not in seen]
        if missing:
            stop("c", f"the Bid Check result is for a different estimate than {', '.join(missing)} (SHA-256 does not "
                      "match): the price changed after the check. Run the Bid Check again on this estimate.")
        bc_rec = [{k: r.get(k) for k in ("estimate_file", "estimate_sha256", "source", "flags", "ran_at")} for r in recs]
    return {"kind": "fb-render-gates/1", "learned_rules_sha256": cur, "estimates": res["estimates"],
            "rules_check": {"coded": [{"rule": c["rule"], "status": c["status"]} for c in res["coded"]],
                            "checklist_answered": len(res["checklist"]), "overridden": res["overridden"]},
            "bid_check": bc_rec, "rules_check_tool": res["tool"]}
