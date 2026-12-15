#!/usr/bin/env python3
"""Replay tests for past jobs (Part 6 of the /job and /takeoff rebuild, David 2026-12-14: "Yeah, sure, go ahead").

Before each change to a skill, a rule file or a calculator, code proves that past jobs give the same takeoff and the
same price. One command runs every check and gives one RESULT line:

    python3 checks/job_replay.py run  "<Tests folder>" --code <folder with takeoff_calc.py, price_takeoff.py,
                                      check_estimate_proof.py, system_metrics.py> [--kit "<kit folder>"] [--out <folder>]
    python3 checks/job_replay.py freeze "<Tests folder>" --code <code> --job <slug> --approved "<David's words, time>"
    python3 checks/job_replay.py diff "<approved Takeoff Input>" "<new Takeoff Input>"

`run` does, in order:
  1. the test set: `<Tests>/run_regression.py <code>` must end "RESULT: all expected totals agree ...";
  2. for each job in `<Tests>/replay/<slug>/job.json`:
     a. every fixture file still has the SHA-256 that job.json names (nobody changed a saved dictation or input);
     b. takeoff replay: the takeoff calculator on the replay input gives the same takeoff, line by line (line, quantity,
        unit, rate, crew tag), the same Materials tab, the same crew and the same read-back table, as `expected.json`;
     c. price replay: the pricing calculator (Tests/data: Lay Rate Table, Price Book, C8 line; the job's price date)
        gives the same status, Summary lines to the cent, and the same Labor, Material and Equipment tabs;
     d. the proof check passes on that Estimate (the calculators in --code);
     e. gate e, when job.json has `gate_e`: `takeoff_checks.py make` passes on the job's own dictation log, approval
        words, Addenda Review and Drawing Check, for the input David approved;
  3. with --kit: the five Stage Briefs are made from the kit and `stage_replay.py` gives every step its rule.
Exit 0 = PASS; exit 1 = a difference or a STOP (each one printed). A difference is never fixed by a new freeze without
David's OK: `freeze` refuses to write over an expected.json unless `--replace` gives his words.

`diff` is the code half of the dictation replay. A chat that has NOT seen the job's input reads the saved dictation
and writes a new Takeoff Input; `diff` compares it, wall by wall, with the input David approved at the time. It
compares what the takeoff measures (walls, openings, grout, speed words, crew, job items) and leaves out what the
price stage adds (prices, wages, equipment, markups, adds, tax) and free text (notes, sources). 0 differences = PASS.
Only a chat can do the reading; only code can say the two inputs are the same.

The job data (inputs, dictation, prices) lives in SharePoint `_Knowledge/Takeoff Calculator/Tests/replay`, never in
this public repo. The tests in tests/test_job_replay.py use made-up data only.
"""
import argparse, glob, hashlib, json, os, re, shutil, subprocess, sys, tempfile

VERSION = "1.1"   # v1.1 (Part 7, Dec 14 2026): the start stage gets the current --skill version from System Rules
KIND = "fb-job-replay/1"
HERE = os.path.dirname(os.path.abspath(__file__))
CALCS = ("takeoff_calc.py", "price_takeoff.py", "check_estimate_proof.py", "system_metrics.py")
FREE_TEXT = {"note", "notes", "source", "sources", "as_dictated", "rates_note", "dictation", "status", "source_drawings",
             "notes_for_job", "base_bid_note"}
PRICE_KEYS = {"prices", "wages", "equipment", "mobilizations", "markups", "markups_note", "adds", "material_adds", "tax",
              "cast_stone", "cast_stone_note", "brick"}


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def rnd(v):
    if isinstance(v, bool) or v is None:
        return v
    if isinstance(v, (int, float)):
        return round(float(v), 4)
    return str(v)


def data_files(tests):
    d = os.path.join(tests, "data")
    pick = lambda pat: (sorted(glob.glob(os.path.join(d, pat))) or [None])[0]
    table, book, c8 = pick("Lay Rate Table*.xlsx"), pick("Price Book*.csv"), pick("C8 line*.md")
    if not (table and book and c8):
        raise SystemExit(f"STOP: {d} must hold the Lay Rate Table, the Price Book and the C8 line (see the Tests README).")
    return table, book, c8


def recalc(xlsx, d):
    """Formulas are calculated by LibreOffice, as run_regression.py does."""
    out = os.path.join(d, "rc")
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", out, xlsx],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    got = glob.glob(os.path.join(out, "*.xlsx"))
    if not got:
        raise SystemExit("STOP: LibreOffice (soffice) did not calculate the workbook. It must be installed.")
    return got[0]


def rows(ws, upto=None):
    from itertools import islice
    return [list(r[:upto] if upto else r) for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)]


# ---------------------------------------------------------------- the takeoff and the price, as plain data
def takeoff_record(code, inp, table, work):
    p = subprocess.run([sys.executable, os.path.join(code, "takeoff_calc.py"), inp, table, work], capture_output=True, text=True)
    x = [f for f in glob.glob(os.path.join(work, "*.xlsx")) if not f.endswith("Estimate.xlsx")]
    if p.returncode != 0 or not x:
        return None, (p.stdout + p.stderr).strip()[-300:]
    from openpyxl import load_workbook
    wb = load_workbook(x[0])                                   # the calculator writes values; man-days are qty/rate
    lines = []
    for r in list(wb["Takeoff"].iter_rows(min_row=2, values_only=True)):
        if not r[0] or r[0] == "TOTAL" or str(r[0]).startswith("Calculator v"):
            continue
        md = r[4] if isinstance(r[4], (int, float)) else (r[1] / r[3] if r[3] else None)
        lines.append([str(r[0]), rnd(r[1]), r[2], rnd(r[3]), rnd(md), r[7] or ""])
    crew = [[str(r[0]), rnd(r[1])] for r in wb["Crew"].iter_rows(min_row=2, max_row=5, values_only=True) if r[0]]
    mats = [[rnd(v) for v in r] for r in wb["Materials"].iter_rows(min_row=1, values_only=True) if any(v is not None for v in r)]
    rb = glob.glob(os.path.join(work, "*Read-back.md"))
    table_rows = [l for l in open(rb[0], encoding="utf-8").read().splitlines() if l.startswith("|") or l.startswith("Crew:")] if rb else []
    return {"lines": lines, "crew": crew, "materials": mats, "readback": table_rows}, None


def price_record(code, inp, table, book, c8, date, work):
    p = subprocess.run([sys.executable, os.path.join(code, "price_takeoff.py"), inp, table, book, c8, work, "--date", date],
                       capture_output=True, text=True)
    x = glob.glob(os.path.join(work, "*.xlsx"))
    if not x:
        return None, None, (p.stdout + p.stderr).strip()[-300:]
    from openpyxl import load_workbook
    wb = load_workbook(recalc(x[0], work), data_only=True)
    S = wb["Summary"]; summ, notes = {}, []
    for r in S.iter_rows(min_row=2, values_only=True):
        a = r[0]
        if a is None or str(a).startswith("Proof") or a == "Line":
            continue
        if isinstance(r[1], (int, float)):
            summ[str(a)] = round(float(r[1]), 2)
        elif str(a) not in ("Complete",) and not str(a).startswith("DRAFT"):
            notes.append(str(a))
    status = "DRAFT" if str(S["A3"].value).startswith("DRAFT") else "Complete"
    tab = lambda n: [[rnd(v) for v in r] for r in rows(wb[n])] if n in wb.sheetnames else []
    return {"status": status, "summary": summ, "notes": notes, "labor": tab("Labor"), "material": tab("Material"),
            "equipment": tab("Equipment"), "inputs": tab("Inputs")}, x[0], None


def compare(want, got, path="", out=None, limit=12):
    out = [] if out is None else out
    if len(out) >= limit:
        return out
    if isinstance(want, dict) and isinstance(got, dict):
        for k in sorted(set(want) | set(got)):
            if k not in got:
                out.append(f"{path}/{k}: missing (expected {str(want[k])[:80]})")
            elif k not in want:
                out.append(f"{path}/{k}: new (got {str(got[k])[:80]})")
            else:
                compare(want[k], got[k], f"{path}/{k}", out, limit)
    elif isinstance(want, list) and isinstance(got, list):
        if len(want) != len(got):
            out.append(f"{path}: {len(want)} rows expected, {len(got)} got")
        for i, (a, b) in enumerate(zip(want, got)):
            compare(a, b, f"{path}[{i}]", out, limit)
    elif all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in (want, got)):
        if abs(want - got) > 0.0051:
            out.append(f"{path}: expected {want}, got {got}")
    elif want != got:
        out.append(f"{path}: expected {str(want)[:80]!r}, got {str(got)[:80]!r}")
    return out


# ---------------------------------------------------------------- jobs
def load_job(folder):
    jp = os.path.join(folder, "job.json")
    try:
        job = json.load(open(jp, encoding="utf-8"))
    except (OSError, ValueError):
        raise SystemExit(f"STOP: {jp} cannot be read.")
    if job.get("kind") != KIND:
        raise SystemExit(f"STOP: {jp} is not a replay job ({KIND}).")
    return job


def fpath(folder, rel):
    return os.path.normpath(os.path.join(folder, rel))


def check_fixtures(folder, job):
    bad = []
    for rel, h in job.get("files", {}).items():
        p = fpath(folder, rel)
        if not os.path.isfile(p):
            bad.append(f"missing fixture file {rel}")
        elif sha256(p) != h:
            bad.append(f"fixture file {rel} changed (SHA-256 {sha256(p)[:12]}…, job.json has {h[:12]}…)")
    if job.get("input") not in job.get("files", {}):
        bad.append("job.json `files` must name the replay input with its SHA-256")
    return bad


def replay_one(tests, folder, code, work, proof=True):
    job = load_job(folder); exp_p = os.path.join(folder, "expected.json")
    res = {"job": job["job"], "fails": [], "passes": []}
    F, P = res["fails"].append, res["passes"].append
    bad = check_fixtures(folder, job)
    if bad:
        for b in bad: F("fixtures: " + b)
        return res
    P(f"fixtures: {len(job['files'])} files, SHA-256 as saved")
    if not os.path.isfile(exp_p):
        F("no expected.json: freeze it first, with David's OK"); return res
    exp = json.load(open(exp_p, encoding="utf-8"))
    table, book, c8 = data_files(tests); inp = fpath(folder, job["input"])
    t, err = takeoff_record(code, inp, table, os.path.join(work, "takeoff"))
    if err:
        F(f"takeoff: the calculator stopped: {err}")
    else:
        d = compare(exp["takeoff"], t, "takeoff")
        (F("takeoff: " + "; ".join(d)) if d else P(f"takeoff: {len(t['lines'])} lines, crew, materials and read-back the same"))
    pr, est, err = price_record(code, inp, table, book, c8, job["price_date"], os.path.join(work, "price"))
    if err:
        F(f"price: the calculator stopped: {err}")
    else:
        d = compare(exp["price"], pr, "price")
        (F("price: " + "; ".join(d)) if d else
         P(f"price: {pr['status']} {pr['summary'].get('BID PRICE'):,.2f} to the cent, Labor/Material/Equipment tabs the same"))
        if proof and os.path.isfile(os.path.join(code, "check_estimate_proof.py")):
            k = os.path.join(work, "kit"); os.makedirs(os.path.join(k, "Takeoff Calculator")); os.makedirs(os.path.join(k, "_Archive"))
            for n in ("price_takeoff.py", "takeoff_calc.py"):
                shutil.copy(os.path.join(code, n), os.path.join(k, "Takeoff Calculator", n + ".txt"))
            shutil.copy(table, os.path.join(k, "Lay Rate Table.xlsx"))
            q = subprocess.run([sys.executable, os.path.join(code, "check_estimate_proof.py"), est, k, "--input", inp],
                               capture_output=True, text=True)
            (P("proof check: PASS") if q.returncode == 0 else F("proof check: " + (q.stdout + q.stderr).strip()[-200:]))
    g = job.get("gate_e")
    if g:
        tc = os.path.join(HERE, "takeoff_checks.py"); args = [sys.executable, tc, "make"]
        for flag, key in (("--input", "input"), ("--table", "table"), ("--dictation", "dictation"), ("--addenda-folder", "addenda_folder"),
                          ("--addenda-review", "addenda_review"), ("--no-addenda", "no_addenda"), ("--drawing-check", "drawing_check")):
            if g.get(key):
                args += [flag, fpath(folder, g[key])]
        for flag, key in (("--approval", "approval"), ("--approval-time", "approval_time"), ("--no-drawing-check", "no_drawing_check")):
            if g.get(key):
                args += [flag, g[key]]
        rec = os.path.join(work, "takeoff_checks.json"); q = subprocess.run(args + ["--out", rec], capture_output=True, text=True)
        if q.returncode != 0:
            F("gate e: " + (q.stdout + q.stderr).strip()[-300:])
        else:
            r = json.load(open(rec, encoding="utf-8")); want = g.get("record_sha256s", {})
            d = [k for k, v in want.items() if (r.get(k) if k != "dictation_sha256" else r["approval"]["dictation_sha256"]) != v]
            (F("gate e: the record differs from the saved one in " + ", ".join(d)) if d else P("gate e: takeoff_checks make passes; record = the saved one"))
    elif job.get("gate_e_note"):
        P("gate e: not replayed (" + job["gate_e_note"] + ")")
    return res


def run(a):
    tests = os.path.abspath(a.tests); code = os.path.abspath(a.code); fails = 0
    for n in CALCS:
        if not os.path.isfile(os.path.join(code, n)):
            raise SystemExit(f"STOP: {n} is not in {code}. Copy the four calculators there (the .txt files from SharePoint, saved as .py).")
    work = a.out or tempfile.mkdtemp(prefix="replay_"); os.makedirs(work, exist_ok=True)
    print(f"job_replay.py v{VERSION}: calculators in {code}")
    # 1. the test set
    reg = os.path.join(tests, "run_regression.py")
    if not os.path.isfile(reg):
        raise SystemExit(f"STOP: {reg} not found.")
    q = subprocess.run([sys.executable, reg, code], capture_output=True, text=True); out = q.stdout + q.stderr
    n = lambda pat: len(re.findall(pat, out, re.M))
    print(f"test set: prices {n(r'^PASS  .*expected')} PASS / {n(r'^FAIL  .*expected')} FAIL; must_stop {n(r'^STOPS ')} stop / "
          f"{n(r'^NO STOP ')} do not; control {n(r'^PASS  [A-Z]+_')} PASS / {n(r'^FAIL  [A-Z]+_')} FAIL; proof check {n(r'^PASS  (saved|trial)')} of 2")
    if "RESULT: all expected totals agree" not in out:
        fails += 1; print("FAIL test set:\n" + "\n".join(l for l in out.splitlines() if l.startswith(("FAIL", "NO STOP", "RESULT"))))
    # 2. the replay jobs
    jobs = sorted(glob.glob(os.path.join(tests, "replay", "*", "job.json")))
    if not jobs:
        fails += 1; print(f"FAIL replay: no jobs in {os.path.join(tests, 'replay')}")
    for jp in jobs:
        folder = os.path.dirname(jp); w = os.path.join(work, os.path.basename(folder))
        shutil.rmtree(w, ignore_errors=True); os.makedirs(w)
        r = replay_one(tests, folder, code, w)
        print(f"--- {r['job']}")
        for p in r["passes"]: print("  PASS " + p)
        for f in r["fails"]: print("  FAIL " + f)
        fails += len(r["fails"])
    # 3. stage briefs
    if a.kit:
        b = os.path.join(work, "briefs"); shutil.rmtree(b, ignore_errors=True); ready = 0
        for s in ("start", "takeoff", "price", "proposal", "done"):
            sk = []                                       # v1.1: the start stage checks the skill version (job_start v1.3)
            if s == "start":
                sys.path.insert(0, HERE); import job_start as _js
                cur = _js.skill_versions(open(os.path.join(a.kit, "System Rules.md"), encoding="utf-8", errors="replace").read())
                if cur.get("job"): sk = ["--skill", "job=" + cur["job"]]
            q = subprocess.run([sys.executable, os.path.join(HERE, "job_start.py"), a.kit, "--stage", s, "--out", os.path.join(b, s)] + sk,
                               capture_output=True, text=True)
            ready += q.returncode == 0
            if q.returncode:
                fails += 1; print(f"FAIL stage {s}: " + (q.stdout + q.stderr).strip()[-300:])
        if ready == 5:
            q = subprocess.run([sys.executable, os.path.join(HERE, "stage_replay.py"), b], capture_output=True, text=True)
            m = re.search(r"TOTAL events (\d+): rule in the brief (\d+)", q.stdout)
            print(f"stage briefs: 5 of 5 ready; stage_replay {m.group(2)} of {m.group(1)}" if m else "stage_replay: no total")
            fails += q.returncode != 0
    print("RESULT:", "PASS — the same takeoff and the same price on every replayed job" if not fails
          else f"FAIL — {fails} difference(s). Show David each one; never freeze over a difference without his OK.")
    return 1 if fails else 0


def freeze(a):
    tests = os.path.abspath(a.tests); folder = os.path.join(tests, "replay", a.job); job = load_job(folder)
    exp_p = os.path.join(folder, "expected.json")
    if os.path.exists(exp_p) and not a.replace:
        raise SystemExit(f"STOP: {exp_p} exists. A new expected result needs David's OK: give --replace \"<his words, time>\".")
    bad = check_fixtures(folder, job)
    if bad:
        raise SystemExit("STOP: " + "; ".join(bad))
    table, book, c8 = data_files(tests); inp = fpath(folder, job["input"]); w = tempfile.mkdtemp(prefix="freeze_")
    t, err = takeoff_record(a.code, inp, table, os.path.join(w, "t"))
    if err: raise SystemExit("STOP: the takeoff calculator stopped: " + err)
    pr, _, err = price_record(a.code, inp, table, book, c8, job["price_date"], os.path.join(w, "p"))
    if err: raise SystemExit("STOP: the pricing calculator stopped: " + err)
    vers = {}
    for n in ("takeoff_calc.py", "price_takeoff.py"):
        m = re.search(r'(?m)^VERSION = "([^"]+)"', open(os.path.join(a.code, n), encoding="utf-8").read()); vers[n] = m.group(1) if m else None
    rec = {"kind": "fb-job-replay-expected/1", "job": job["job"], "approved": a.approved or a.replace,
           "made_with": {"calculators": vers, "lay_rate_table_sha256": sha256(table), "price_book_sha256": sha256(book),
                         "c8_sha256": sha256(c8), "price_date": job["price_date"]},
           "takeoff": t, "price": pr}
    with open(exp_p, "w", encoding="utf-8") as f:
        json.dump(rec, f, indent=1, ensure_ascii=False); f.write("\n")
    print(f"written: {exp_p}: {pr['status']} BID PRICE {pr['summary'].get('BID PRICE'):,.2f}; {len(t['lines'])} takeoff lines")
    return 0


# ---------------------------------------------------------------- the dictation replay, code half
def measured(job):
    def clean(v):
        if isinstance(v, dict):
            return {k: clean(x) for k, x in v.items() if k not in FREE_TEXT}
        if isinstance(v, list):
            return [clean(x) for x in v]
        return v
    walls = {}
    for w in job.get("walls", []):
        walls[str(w.get("name", "")).strip().lower()] = clean(w)
    return {"walls": walls, "crew": clean(job.get("crew", {})), "items": clean(job.get("items", [])),
            "bid_item": clean({k: v for k, v in (job.get("bid_item") or {}).items() if k in ("type", "separate_from_base")})}


def diff(a):
    A, B = (json.load(open(p, encoding="utf-8")) for p in (a.approved, a.new))
    ma, mb = measured(A), measured(B); out = []
    for name in sorted(set(ma["walls"]) | set(mb["walls"])):
        if name not in mb["walls"]:
            out.append(f"wall '{name}': in the approved input, not in the new one")
        elif name not in ma["walls"]:
            out.append(f"wall '{name}': in the new input, not in the approved one")
        else:
            out += [f"wall '{name}'" + d for d in compare(ma["walls"][name], mb["walls"][name], "", limit=50)]
    for k in ("crew", "items", "bid_item"):
        out += [k + d for d in compare(ma[k], mb[k], "", limit=50)]
    for d in out:
        print("DIFFERENCE " + d)
    print(f"RESULT: {len(out)} difference(s) in the measured fields "
          f"({len(ma['walls'])} walls approved, {len(mb['walls'])} new; prices, equipment and notes are not compared)")
    return 1 if out else 0


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sp = ap.add_subparsers(dest="cmd", required=True)
    r = sp.add_parser("run"); r.add_argument("tests"); r.add_argument("--code", required=True); r.add_argument("--kit"); r.add_argument("--out")
    r.set_defaults(f=run)
    f = sp.add_parser("freeze"); f.add_argument("tests"); f.add_argument("--code", required=True); f.add_argument("--job", required=True)
    f.add_argument("--approved"); f.add_argument("--replace"); f.set_defaults(f=freeze)
    d = sp.add_parser("diff"); d.add_argument("approved"); d.add_argument("new"); d.set_defaults(f=diff)
    a = ap.parse_args()
    if a.cmd == "freeze" and not (a.approved or a.replace):
        raise SystemExit("STOP: freeze needs --approved \"<David's words, time>\" (first freeze) or --replace (a new one).")
    sys.exit(a.f(a) or 0)


if __name__ == "__main__":
    main()
