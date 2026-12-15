#!/usr/bin/env python3
"""Takeoff Checks record for the proposal gate (render/gates.py, gate e; David 2026-12-14).

A written instruction to do the drawing check, the addenda review and the read-back was not enough. This tool makes
one small record that proves the three steps for ONE Takeoff Input and ONE Lay Rate Table (both by SHA-256). The
render step refuses a proposal when the record is missing, or when it is for another input or another table (the
input or the rates changed after David approved: a new read-back and approval are needed).

    python3 checks/takeoff_checks.py make \\
        --input "<Job> - Takeoff Input.json" --table "Lay Rate Table.xlsx" \\
        --dictation "<Job> - Takeoff Dictation <date>.md" \\
        --approval "<David's exact words that approve the read-back>" --approval-time "2026-12-14 09:12 CT" \\
        ( --addenda-folder "<local copy of 04 Addenda>" --addenda-review "<Job> - Addenda Review - <date>.md"
          | --no-addenda "<listing.json of 04 Addenda, or the local empty folder>" ) \\
        ( --drawing-check "<Job> - Drawing Check - <date>.md"
          | --no-drawing-check "<David's exact words>" ) \\
        --out "<Job> - Takeoff Checks.json"
    python3 checks/takeoff_checks.py show "<Job> - Takeoff Checks.json"
    python3 checks/takeoff_checks.py fingerprint --input "<Job> - Takeoff Input.json"

What it checks before it writes (a STOP writes nothing; tell David, never work around it):
  - Approval: David's words must be in the dictation log, word for word (spaces, case and quote marks may differ).
    The log is where each of David's answers is written with its time (Takeoff Rules, section 1 step 4).
  - Addenda: every file in the job's `04 Addenda` must be named in the Addenda Review file. No addenda = an empty
    folder (or a listing with no files); the record then says so.
  - Drawing check: the Drawing Check file must have a line `Open differences: 0`. A number above 0 is a STOP: David
    decides each difference first. If no drawing check was made, give David's words; they must be in the dictation log.
The record goes in the bid JSON as "takeoff_checks" and is saved in `07 Estimate`.

v1.1 (Part 7 of the /job and /takeoff rebuild; David 2026-12-14 9:52 pm CT: "Can you just do all this now?"): the
approval fingerprint. v1.0 found David's words in the log, but it could not prove that he said them after the last
change to a wall. `fingerprint` prints one line for the measured part of the Takeoff Input (walls with their
openings, grout, speed words and every other wall fact, job items, crew, bid item; notes and sources left out):
    Read-back fingerprint: TF-<12 hex>
/takeoff ends each read-back with that line and writes it in the dictation log with the read-back. `make` then finds
the last fingerprint line ABOVE David's approval words in the log, and it must be the fingerprint of --input: a
change to a wall after the approval gives another fingerprint, and `make` stops (a new read-back and approval first).
An approval dated before 2026-12-15 (FINGERPRINT_FROM) may have no fingerprint line: those records stay valid.
The record keeps the fingerprint in approval.fingerprint.
"""
import argparse, datetime, hashlib, json, os, re, sys

VERSION = "1.1"
FINGERPRINT_FROM = "2026-12-15"   # approvals from this date need the fingerprint line (v1.1)
FP_LINE = re.compile(r"(?i)read-back fingerprint:\s*(TF-[0-9a-f]{12})")
RECORD = re.compile(r"^(note|notes|source|sources|dictation|status|notes_for_job|source_drawings|rebar_lap)$|_(note|notes|source)$")
KIND = "fb-takeoff-checks/1"


def stop(msg):
    raise SystemExit("STOP: " + msg + "\nNo record was written. Tell David; never work around a stop.")


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def norm(s):
    """Lower case, straight quotes, single spaces: so a copied sentence still matches the log."""
    s = str(s).replace("‘", "'").replace("’", "'").replace("“", '"').replace("”", '"')
    return re.sub(r"\s+", " ", s).strip().lower()


def said_in(words, log_text, what):
    w = norm(words)
    if len(w) < 2:
        stop(f"{what}: give David's exact words.")
    if w not in norm(log_text):
        stop(f"{what}: the words {words!r} are not in the dictation log. Write each of David's answers in the log "
             "with its time (Takeoff Rules, section 1 step 4), then make the record again with his exact words.")


def _measured(x):
    """The input without notes and sources (the record keys of takeoff_calc.py): only what the takeoff measures."""
    if isinstance(x, dict):
        return {k: _measured(v) for k, v in x.items() if not RECORD.search(str(k))}
    if isinstance(x, list):
        return [_measured(v) for v in x]
    return x


def fingerprint_of(job):
    part = {k: _measured(job.get(k)) for k in ("walls", "items", "crew", "bid_item")}
    blob = json.dumps(part, sort_keys=True, separators=(",", ":"), ensure_ascii=False)
    return "TF-" + hashlib.sha256(blob.encode("utf-8")).hexdigest()[:12]


def check_fingerprint(job, log, words, when):
    """v1.1: the last fingerprint line above David's approval words must be the fingerprint of this input."""
    want = fingerprint_of(job)
    w = norm(words); end = norm(log).rfind(w) + len(w)    # the end of David's last approval in the log
    seen, acc = None, ""
    for ln in log.splitlines():
        acc = (acc + " " + ln) if acc else ln
        if len(norm(acc)) >= end:                         # this line holds the approval words: stop looking
            break
        m = FP_LINE.search(ln)
        if m:
            seen = "TF-" + m.group(1)[3:].lower()
    if seen is None:
        if (when or "")[:10] < FINGERPRINT_FROM:
            return None                                   # approved before the fingerprint rule: the record stays valid
        stop("the dictation log has no line `Read-back fingerprint: TF-...` above David's approval words. /takeoff ends "
             "each read-back with that line (`takeoff_checks.py fingerprint --input ...`) and writes it in the log. Show "
             f"David the read-back with the line (this input: {want}), get his approval, and make the record again.")
    if seen != want:
        stop(f"David approved the read-back with fingerprint {seen}, but this Takeoff Input has fingerprint {want}: the "
             f"input changed after he approved it. Show David a new read-back (ending with `Read-back fingerprint: {want}`), "
             "get his approval, and make the record again.")
    return want


def folder_files(path):
    """File names in 04 Addenda: from a local folder, or from a courier `list` JSON (entries[name, is_folder])."""
    if os.path.isdir(path):
        return sorted(n for n in os.listdir(path) if os.path.isfile(os.path.join(path, n)) and not n.startswith("."))
    try:
        d = json.load(open(path, encoding="utf-8"))
    except (OSError, ValueError):
        stop(f"cannot read the addenda folder or listing: {path}")
    ent = d.get("entries") if isinstance(d, dict) else d
    if not isinstance(ent, list):
        stop(f"the addenda listing {os.path.basename(path)} has no entries list.")
    return sorted(str(e["name"]) for e in ent if isinstance(e, dict) and e.get("name") and not e.get("is_folder"))


def make(a):
    for p, what in ((a.input, "Takeoff Input"), (a.table, "Lay Rate Table"), (a.dictation, "dictation log")):
        if not p or not os.path.isfile(p):
            stop(f"{what} file not found: {p}")
    try:
        job = json.load(open(a.input, encoding="utf-8"))
    except ValueError:
        stop("the Takeoff Input is not a JSON file.")
    log = open(a.dictation, encoding="utf-8", errors="replace").read()
    said_in(a.approval, log, "Approval")
    if not re.search(r"\d{4}-\d{2}-\d{2}", a.approval_time or ""):
        stop("give --approval-time with the date and time David approved (for example 2026-12-14 09:12 CT).")
    fp = check_fingerprint(job, log, a.approval, (re.search(r"\d{4}-\d{2}-\d{2}", a.approval_time).group(0)))
    # addenda
    if a.no_addenda:
        files = folder_files(a.no_addenda)
        if files:
            stop("--no-addenda was given, but 04 Addenda has files: " + ", ".join(files) + ". Review each one.")
        addenda = {"folder_files": [], "reviewed": [], "none": True}
    else:
        if not a.addenda_folder or not a.addenda_review:
            stop("give --addenda-folder and --addenda-review, or --no-addenda when 04 Addenda is empty.")
        if not os.path.isfile(a.addenda_review):
            stop(f"Addenda Review file not found: {a.addenda_review}")
        files = folder_files(a.addenda_folder)
        if not files:
            stop("04 Addenda is empty: use --no-addenda with the folder or its listing.")
        review = norm(open(a.addenda_review, encoding="utf-8", errors="replace").read())
        missing = [f for f in files if norm(f) not in review and norm(os.path.splitext(f)[0]) not in review]
        if missing:
            stop("these addenda are in the folder and are not named in the Addenda Review file: " + ", ".join(missing)
                 + ". Review each one for masonry changes (Takeoff Rules, section 10) and list it in the file.")
        addenda = {"folder_files": files, "reviewed": files, "review_file": os.path.basename(a.addenda_review),
                   "review_sha256": sha256(a.addenda_review)}
    # drawing check
    if a.no_drawing_check:
        said_in(a.no_drawing_check, log, "No drawing check")
        dc = {"not_done": a.no_drawing_check.strip()}
    else:
        if not a.drawing_check or not os.path.isfile(a.drawing_check):
            stop("give --drawing-check <the Drawing Check file>, or --no-drawing-check with David's words.")
        m = re.findall(r"(?im)^\W*open differences\W*(\d+)\s*$", open(a.drawing_check, encoding="utf-8", errors="replace").read())
        if not m:
            stop(f"{os.path.basename(a.drawing_check)} has no line `Open differences: <number>`. Close the drawing "
                 "check with that line: the number of differences David has not decided yet.")
        n = int(m[-1])
        if n != 0:
            stop(f"the drawing check has {n} open difference(s). David decides each one before the record is made.")
        dc = {"file": os.path.basename(a.drawing_check), "sha256": sha256(a.drawing_check), "open_differences": 0}
    rec = {"kind": KIND, "job": job.get("job"), "made_by": f"takeoff_checks.py v{VERSION}",
           "made_at": datetime.datetime.now().astimezone().isoformat(timespec="minutes"),
           "takeoff_input_file": os.path.basename(a.input), "takeoff_input_sha256": sha256(a.input),
           "lay_rate_table_sha256": sha256(a.table),
           "approval": {"words": a.approval.strip(), "time": a.approval_time.strip(),
                        "dictation_file": os.path.basename(a.dictation), "dictation_sha256": sha256(a.dictation),
                        "fingerprint": fp},
           "addenda": addenda, "drawing_check": dc}
    if os.path.exists(a.out):
        stop(f"{a.out} exists. A record is never written over: give a new name (add the date and time).")
    with open(a.out, "w", encoding="utf-8") as f:
        json.dump(rec, f, indent=1, ensure_ascii=False); f.write("\n")
    print(f"written: {a.out} ({os.path.getsize(a.out)} bytes)")
    print(f"  input {rec['takeoff_input_sha256'][:12]}…  table {rec['lay_rate_table_sha256'][:12]}…  "
          f"addenda reviewed {len(addenda['reviewed'])}  drawing check "
          + ("not done (David)" if dc.get("not_done") else "0 open differences"))
    print('Put it in the bid JSON as "takeoff_checks". If the input or the table changes, make it again after a new read-back.')
    return 0


def show(a):
    r = json.load(open(a.file, encoding="utf-8"))
    if r.get("kind") != KIND:
        stop("this file is not a Takeoff Checks record.")
    print(f"{r.get('job')}: approved {r['approval']['time']} — {r['approval']['words']!r}")
    print(f"  input {r['takeoff_input_file']} {r['takeoff_input_sha256'][:12]}…  table {r['lay_rate_table_sha256'][:12]}…")
    print(f"  addenda: {len(r['addenda']['reviewed'])} reviewed" + (" (none in the folder)" if r['addenda'].get('none') else ""))
    dc = r["drawing_check"]
    print("  drawing check: " + (f"not done — {dc['not_done']!r}" if dc.get("not_done") else f"{dc['file']}, 0 open differences"))
    return 0


def fingerprint(a):
    if not os.path.isfile(a.input):
        stop(f"Takeoff Input file not found: {a.input}")
    try:
        job = json.load(open(a.input, encoding="utf-8"))
    except ValueError:
        stop("the Takeoff Input is not a JSON file.")
    print(f"Read-back fingerprint: {fingerprint_of(job)}")
    return 0


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sp = ap.add_subparsers(dest="cmd", required=True)
    m = sp.add_parser("make")
    for flag in ("--input", "--table", "--dictation", "--approval", "--approval-time", "--out"):
        m.add_argument(flag, required=True)
    for flag in ("--addenda-folder", "--addenda-review", "--no-addenda", "--drawing-check", "--no-drawing-check"):
        m.add_argument(flag)
    m.set_defaults(f=make)
    s = sp.add_parser("show"); s.add_argument("file"); s.set_defaults(f=show)
    g = sp.add_parser("fingerprint"); g.add_argument("--input", required=True); g.set_defaults(f=fingerprint)
    a = ap.parse_args()
    sys.exit(a.f(a) or 0)


if __name__ == "__main__":
    main()
