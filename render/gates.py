"""The gates in front of every proposal render (System Rules B8 step 1a, v1.89; David 2026-12-02; gates d and e:
David 2026-12-14, "I approve" to the plan).

A proposal is not built when a step before it was skipped:
  (a) Learned Rules read  — the bid JSON's "learned_rules_sha256" is the SHA-256 of the current Learned Rules.md.
  (b) Rules check passed  — render runs checks/rules_check.py itself on the estimate(s) and the bid JSON: no coded
                            rule missed, every checklist rule answered.
  (c) Bid Check seen      — the bid JSON's "bid_check" holds the Bid Check result (bid_check.py / india_metrics.py
                            --result-out) for each estimate given, matched by SHA-256, or the words "skipped by David".
For each system Estimate (.xlsx from the /takeoff pricing calculator) two more gates run:
  (d) Estimate proven     — the Estimate says "Complete" (a DRAFT is never a bid), and the bid JSON's "estimate_proof"
                            holds the PASS result of check_estimate_proof.py (--input ... --json) for this Estimate,
                            matched by SHA-256. A price from a trial calculator, or from a changed input, has no PASS.
  (e) Takeoff checked     — the bid JSON's "takeoff_checks" holds the Takeoff Checks record (checks/takeoff_checks.py
                            make) for the SAME Takeoff Input and the SAME Lay Rate Table the Estimate was priced
                            from (both SHA-256 in the Estimate's proof block): David's approval words for the
                            read-back, every addendum in the folder reviewed, and no open drawing difference
                            (or David's words that no drawing check was made). If the input or the table changed
                            after David approved, the hashes do not match: a new read-back and approval first.
                            Or the words "skipped by David", only when David said to skip it.
                            Part 7 (David 2026-12-14): a record with an approval from 2026-12-15 must hold the read-back
                            fingerprint (takeoff_checks.py v1.1): David approved THIS measured input, not an older one.
There is no switch to turn a gate off. A stop is reported to David; the fix is the missing step, never a way round it.
"""
import json, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "checks"))
import rules_check as rc  # noqa: E402
import takeoff_checks as tch  # noqa: E402  (v1.1: the read-back fingerprint, Part 7)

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
    paths = {os.path.basename(e): e for e in estimates}
    system = [(x, paths[x["file"]]) for x in res["estimates"] if x.get("format") == "system"]
    proof_rec = [gate_d(bid, x, p) for x, p in system]
    checks_rec = [gate_e(bid, x, pr) for (x, _), pr in zip(system, proof_rec)]
    return {"kind": "fb-render-gates/1", "learned_rules_sha256": cur, "estimates": res["estimates"],
            "rules_check": {"coded": [{"rule": c["rule"], "status": c["status"]} for c in res["coded"]],
                            "checklist_answered": len(res["checklist"]), "overridden": res["overridden"]},
            "bid_check": bc_rec, "estimate_proof": proof_rec, "takeoff_checks": checks_rec,
            "rules_check_tool": res["tool"]}


# ---- gates d and e: system Estimates only (David 2026-12-14) ---------------------------------------------------
HEX64 = re.compile(r"^[0-9a-f]{64}$")


def _summary(path):
    """(status line, {proof kind: sha256}) from a system Estimate's Summary tab."""
    from openpyxl import load_workbook
    rows = [r for r in load_workbook(path, read_only=True)["Summary"].iter_rows(values_only=True)]
    status = str(rows[2][0] or "") if len(rows) > 2 and rows[2] else ""
    proof = {str(r[0])[7:].strip(): str(r[1] or "").strip().lower()
             for r in rows if r and isinstance(r[0], str) and r[0].startswith("Proof: ")}
    return status, proof


def _records(v, kind=None):
    recs = v if isinstance(v, list) else ([v] if isinstance(v, dict) else [])
    return [r for r in recs if isinstance(r, dict) and (kind is None or r.get("kind") == kind)]


def gate_d(bid, est, path):
    """The Estimate is Complete and its proof check passed. Returns the proof hashes for gate e."""
    name, sha = est["file"], est["sha256"]
    status, proof = _summary(path)
    if status.strip().upper().startswith("DRAFT"):
        stop("d", f"{name} is a DRAFT: something is missing from the price (see its Summary tab). A DRAFT is never "
                  "a bid. Fill in what is missing, price it again, then run the Bid Check and the proof check again.")
    if not status.strip().startswith("Complete"):
        stop("d", f"{name}: the Summary tab does not say \"Complete\" (it says {status[:40]!r}). Price it again with "
                  "the saved pricing calculator.")
    for k in ("takeoff input", "lay rate table", "pricing calculator", "takeoff calculator"):
        if not HEX64.match(proof.get(k, "")):
            stop("d", f"{name} has no proof hash for the {k}: it was not made by pricing calculator v1.19 or later. "
                      "Price it again with the saved calculators in _Knowledge/Takeoff Calculator.")
    recs = [r for r in _records(bid.get("estimate_proof")) if str(r.get("estimate_sha256") or "").lower() == sha]
    if not recs:
        stop("d", f"the bid JSON has no proof check result (estimate_proof) for {name}. Run "
                  "`check_estimate_proof.py \"<Estimate>.xlsx\" <_Knowledge folder> --input \"<Takeoff Input>.json\" "
                  "--json proof.json` and put proof.json in the bid JSON. A STOP from that check is reported to David.")
    r = recs[-1]
    if r.get("result") != "PASS":
        stop("d", f"the proof check result for {name} is not PASS.")
    ti = r.get("takeoff_input") or {}
    if not ti.get("checked_against"):
        stop("d", f"the proof check for {name} ran without --input: it did not compare the job's Takeoff Input. "
                  "Run it again with --input.")
    for k, key in (("takeoff input", "takeoff_input"), ("lay rate table", "lay_rate_table")):
        if str((r.get(key) or {}).get("sha256") or "").lower() != proof[k]:
            stop("d", f"the proof check result for {name} names a different {k} than the Estimate. Run it again.")
    return {"estimate_file": name, "estimate_sha256": sha, "result": "PASS", "checked_by": r.get("checked_by"),
            "takeoff_input_sha256": proof["takeoff input"], "lay_rate_table_sha256": proof["lay rate table"]}


def gate_e(bid, est, pr):
    """David approved the read-back of exactly this input with exactly this rate table; addenda and drawings checked."""
    name = est["file"]
    tc = bid.get("takeoff_checks")
    if isinstance(tc, str) and SKIP.match(tc):
        return {"estimate_file": name, "skipped": tc.strip()}
    recs = _records(tc, "fb-takeoff-checks/1")
    if not recs:
        stop("e", f"the bid JSON has no Takeoff Checks record (takeoff_checks) for {name}. Make it with "
                  "`checks/takeoff_checks.py make` (David's approval words, the addenda review, the drawing check) "
                  "and put it in the bid JSON, or write \"skipped by David\" only when David said to skip it.")
    hit = [r for r in recs if str(r.get("takeoff_input_sha256") or "").lower() == pr["takeoff_input_sha256"]]
    if not hit:
        stop("e", f"the Takeoff Checks record is for a different Takeoff Input than the one {name} was priced from "
                  "(SHA-256 does not match): the input changed after David approved the read-back. Show David a new "
                  "read-back, get his approval, and make the record again.")
    r = hit[-1]
    if str(r.get("lay_rate_table_sha256") or "").lower() != pr["lay_rate_table_sha256"]:
        stop("e", f"the Takeoff Checks record for {name} was made with a different Lay Rate Table than the one the "
                  "price used: the rates changed after David approved the read-back. Show David a new read-back with "
                  "the current table, get his approval, and make the record again.")
    ap = r.get("approval") or {}
    if not str(ap.get("words") or "").strip() or not str(ap.get("time") or "").strip():
        stop("e", f"the Takeoff Checks record for {name} has no approval words and time from David.")
    if str(ap.get("time") or "")[:10] >= tch.FINGERPRINT_FROM and not str(ap.get("fingerprint") or "").startswith("TF-"):
        stop("e", f"the Takeoff Checks record for {name} has no read-back fingerprint (approval from {tch.FINGERPRINT_FROM}: "
                  "Part 7). Make the record again with checks/takeoff_checks.py v1.1 or later, after a read-back that ends "
                  "with its `Read-back fingerprint:` line.")
    ad = r.get("addenda") or {}
    folder, reviewed = ad.get("folder_files"), ad.get("reviewed")
    if not isinstance(folder, list) or not isinstance(reviewed, list):
        stop("e", f"the Takeoff Checks record for {name} has no addenda list (the files in 04 Addenda and the files reviewed).")
    missing = [f for f in folder if f not in reviewed]
    if missing:
        stop("e", f"addenda in the job folder that were not reviewed for {name}: {', '.join(map(str, missing))}. "
                  "Review each one for masonry changes, tell David, and make the record again.")
    dc = r.get("drawing_check") or {}
    if dc.get("not_done"):
        if not str(dc["not_done"]).strip():
            stop("e", f"the Takeoff Checks record for {name} says the drawing check was not done, with no words from David.")
    else:
        if not dc.get("file"):
            stop("e", f"the Takeoff Checks record for {name} names no Drawing Check file.")
        if dc.get("open_differences") != 0:
            stop("e", f"the drawing check for {name} has {dc.get('open_differences')} open difference(s). David decides "
                      "each one before the price goes out.")
    return {"estimate_file": name, "takeoff_input_sha256": r["takeoff_input_sha256"],
            "lay_rate_table_sha256": r["lay_rate_table_sha256"], "approval": {"words": ap["words"], "time": ap["time"], "fingerprint": ap.get("fingerprint")},
            "addenda_reviewed": len(reviewed), "drawing_check": dc, "made_by": r.get("made_by")}
