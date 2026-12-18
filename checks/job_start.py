#!/usr/bin/env python3
"""Start check and Stage Brief for a /job or /takeoff chat (David 2026-12-14: "I approve" to the plan, Part 2).

One command in place of a list of written start steps. The chat downloads the current `_Knowledge` files into one
folder under their real names (sub-folder `Takeoff Calculator` kept), then runs:

    python3 checks/job_start.py <kit folder> --stage takeoff|price|proposal|done|start --out <work folder>
    python3 checks/job_start.py <kit folder> --rule B16 [--rule C2]        # print one or more rules, word for word

It answers with one green list, or with STOP lines (exit 1) and nothing written. For the stage it:
  1. checks that every file the stage needs is there and can be used (versions, a calculated rate table, the C8 line);
  2. copies the calculators to `<out>/code/*.py` (SharePoint holds them as .txt) and checks that each one compiles;
  3. writes `<out>/Stage Brief - <stage>.md`: the Standing limits of System Rules (they win over every other rule and
     have no rule number; v1.1: in every brief), the System Rules sections this stage needs, cut word for word by rule
     number, the Takeoff Rules method sections (no change log), and Learned Rules in full for pricing and for a
     proposal. The brief lists every rule it names but does not hold, with its title, so nothing is hidden: `--rule`
     prints any of them;
  4. writes `<out>/start.json`: versions and SHA-256 of each file (the Learned Rules hash is the one the bid JSON needs).
System Rules.md stays ONE file and the only source of truth: the pricing calculator reads C8 from it and the proof
check hashes it. The brief is a cut of it for the chat to read, never a second copy to edit.
A STOP is reported to David and never worked around.

v1.1 (David 2026-12-14, "Yes" to corrections 1 and 2 after the replay of ACC Fort Worth 60%, Lennar Ranchland WTP and
Project Lone Star: 25 of 85 replayed steps needed a rule that no brief held). The stage lists below now hold those
rules; the Standing limits are in every brief; Learned Rules are in the price brief; Takeoff Rules section 10 is in
the price brief. Each chat runs the `start` stage first, so a rule in `start` is read in every chat. The rule text that
was only in the /job and /takeoff skills is now System Rules A37, A38, A39 (v2.04) and Takeoff Rules section 1 (v1.35):
A37 and A38 are in `start`, A39 in `done`. With System Rules v2.03 or older, `start` and `done` STOP ("no rule A37").

v1.2 (David 2026-12-14, Part 6 of the rebuild): each stage that runs a calculator has its own `<out>/code`. `proposal`
(proof check) and `done` (proof check, Bid Metrics row) copy the same four calculators as `price`, and they also need
Takeoff Rules.md and the Lay Rate Table, so the rules-and-code release check runs there too (no Takeoff Rules section
goes in their briefs). `price` also copies `compare_tradesmen` when it is in the kit folder. A stage with no calculator
makes no `code` folder.

v1.3 (David 2026-12-14 9:52 pm CT: the skill version check "in code"): a skill change reaches only a NEW chat (Building 15,
Dec 14: /job typed again in an open chat used the old skill copy). System Rules A37 names the current skill versions
("Skill versions: job <v>, takeoff <v>"). The `start` stage needs `--skill job=<v>` or `--skill takeoff=<v>`, the version
written in the chat's own skill copy. No --skill, or another version, is a STOP: open a new chat and type the command
again. With no such line in System Rules there is no check (System Rules v2.16 or older).

v1.4 (Bid Room build step 4; System Rules v2.24, David 2026-12-18): A40 (the Bid Room page and sweep, the Pre-read and
the Addenda Review David cells) is in `start`, so every /job and /takeoff chat reads it. With System Rules v2.23 or
older, `start` STOPs ("no rule A40").
"""
import argparse, ast, hashlib, json, os, re, shutil, sys

VERSION = "1.4"
SKILL_LINE = re.compile(r"(?i)skill versions[^:\n]*:\**\s*([^\n]+)")
# System Rules sections for each chat stage. A0 (chat first) is in every stage.
STAGES = {
    # start: lock, folder, prices, the upload paths (C2) + connect the kit and courier (C7), IDs (C1), filing and names
    # (B2, C4), addenda (A17), the Bids task (A14), the handoff file and the /takeoff lock (A33), tasks: create, close,
    # words, no duplicate (A34, A10a, A11)
    # A37 = the /job start steps and the session rules, A38 = /job check and /job pause (System Rules v2.04: the rule
    # text that was only in the /job skill)
    # A40 = the Bid Room: the Pre-read and the Addenda Review David cells that /job reads and writes (v1.4)
    "start":    ["A0", "A37", "A38", "A40", "B1a", "B13", "C2", "C7", "C1", "B2", "C4", "A17", "A14", "A33", "A34", "A10a", "A11"],
    # takeoff: + the Conditions note at approval (A15 f) and saved code only / input keys (A35 a, d, e)
    "takeoff":  ["A0", "A33", "A15", "A35"],
    # price: + the Conditions note when David adds conditions in /job (A15 f)
    "price":    ["A0", "A35", "A36", "B7", "B14", "B17", "C8", "A15"],
    # proposal: + the Snapshot (B9); proposal names (C4) are in start
    "proposal": ["A0", "A36", "B6", "B8", "C6", "B9"],
    # done: + the final Bid Metrics row (A35 step 7, B7), the Snapshot (B9, A35 f), the stage tag (A14), task words
    # A39 = /job done: the closing summary, the write order, the special cases (System Rules v2.04)
    "done":     ["A0", "A39", "A15", "B1a", "B5", "B16", "C1", "C6", "A35", "B7", "B9", "A14", "A10a", "A11"],
}
# Takeoff Rules "## N." sections. price: section 10 holds "a change after the approval needs a new read-back".
TAKEOFF_SECTIONS = {"takeoff": [str(n) for n in range(1, 13)], "price": ["10", "13"]}
LEARNED_IN_BRIEF = ("price", "proposal")                # Learned Rules in full (v1.0: proposal only)
STANDING = re.compile(r"(?m)^\*\*Standing limits\b")
PRICE_CALCS = ["takeoff_calc.py.txt", "price_takeoff.py.txt", "check_estimate_proof.py.txt", "system_metrics.py.txt"]
# v1.2: proposal (proof check) and done (proof check, Bid Metrics row) get their own copy, the same four as price
CALCS = {"takeoff": ["takeoff_calc.py.txt"], "price": PRICE_CALCS, "proposal": PRICE_CALCS, "done": PRICE_CALCS}
# used only when a Tradesmen export of the job exists (v1.2: price too, A35 step 6)
OPTIONAL = {"takeoff": ["compare_tradesmen.py.txt"], "price": ["compare_tradesmen.py.txt"]}
NEEDS = {"start": ["System Rules.md", "Learned Rules.md"],
         "takeoff": ["System Rules.md", "Takeoff Rules.md", "Lay Rate Table.xlsx"],
         "price": ["System Rules.md", "Takeoff Rules.md", "Lay Rate Table.xlsx", "Learned Rules.md"],
         "proposal": ["System Rules.md", "Learned Rules.md", "Scope Library.md", "Quote Defaults.md", "Takeoff Rules.md", "Lay Rate Table.xlsx"],
         "done": ["System Rules.md", "Learned Rules.md", "Takeoff Rules.md", "Lay Rate Table.xlsx"]}
RULE = re.compile(r"(?m)^\*\*([ABC]\d+[a-z]?) ([^*\n]*)")


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def read(path):
    return open(path, encoding="utf-8").read()


def system_rules(text):
    """({rule id: its text, word for word}, {rule id: title}, version). A rule runs to the next rule or the next '## ' header."""
    m = re.match(r"# System Rules v(\d+\.\d+)", text)
    marks = [(x.start(), x.group(1), x.group(2).strip()) for x in RULE.finditer(text)]
    body, title = {}, {}
    for i, (pos, rid, ttl) in enumerate(marks):
        end = marks[i + 1][0] if i + 1 < len(marks) else len(text)
        nxt = text.find("\n## ", pos)
        if nxt != -1 and nxt < end:
            end = nxt + 1
        if rid in body:
            raise SystemExit(f"STOP: System Rules has rule {rid} two times. Ask David.")
        body[rid] = text[pos:end].rstrip("\n") + "\n"; title[rid] = ttl.rstrip(". ")
    return body, title, (m.group(1) if m else None)


def standing_limits(text):
    """The Standing limits block of System Rules, word for word, or None. It has no rule number: it starts at the
    line `**Standing limits` and runs to the first numbered rule."""
    m = STANDING.search(text)
    first = RULE.search(text, m.end()) if m else None
    if not m or not first:
        return None
    return text[m.start():first.start()].rstrip("\n") + "\n"


def takeoff_rules(text):
    """({section number: text}, version). The change log is left out."""
    m = re.match(r"# FB Takeoff Rules v(\d+\.\d+)", text)
    cut = text.find("\n## Change log")
    main = text[:cut] if cut != -1 else text
    parts = re.split(r"(?m)^(?=## \d+\. )", main)
    sec = {re.match(r"## (\d+)\. ", p).group(1): p.rstrip("\n") + "\n" for p in parts if re.match(r"## \d+\. ", p)}
    return sec, (m.group(1) if m else None), parts[0]


def table_facts(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True, read_only=True)
    if "Read Me" not in wb.sheetnames or "Wall Rates" not in wb.sheetnames:
        return None, "it has no Read Me or Wall Rates tab"
    a1 = str(next(wb["Read Me"].iter_rows(min_row=1, max_row=1, values_only=True))[0] or "")
    v = re.search(r"v(\d+\.\d+)", a1)
    rows = list(wb["Wall Rates"].iter_rows(values_only=True)); head = [str(c) for c in rows[0]]
    if "Normal" not in head:
        return None, "the Wall Rates tab has no Normal column"
    n = head.index("Normal")
    empty = [f"{r[0]} {r[1]}" for r in rows[1:] if r and r[0] and r[1] and not isinstance(r[n], (int, float))]
    if empty:
        return None, "these Wall Rates rows have no calculated Normal rate (the file was saved without a recalculation): " + ", ".join(empty[:4])
    return (v.group(1) if v else None), None


def skill_versions(text):
    """{"job": "2026-12-15", "takeoff": "2026-12-15"} from the line "Skill versions: job <v>, takeoff <v>" (v1.3)."""
    m = SKILL_LINE.search(text or "")
    return dict(re.findall(r"/?\b(job|takeoff)\b\W{0,3}(\d{4}-\d{2}-\d{2}[a-z]?)", m.group(1))) if m else {}


def run(kit, stage, out, extra_rules, skill=None):
    stops, ok, rec = [], [], {"kind": "fb-job-start/1", "tool": f"print kit checks/job_start.py v{VERSION}", "stage": stage, "files": {}}
    P = lambda *n: os.path.join(kit, *n)
    for n in NEEDS[stage]:
        if not os.path.isfile(P(n)):
            stops.append(f"STOP: {n} is not in the kit folder. Download the current file from SharePoint _Knowledge.")
    calcs = list(CALCS.get(stage, []))
    for n in calcs:
        if not os.path.isfile(P("Takeoff Calculator", n)):
            stops.append(f"STOP: Takeoff Calculator/{n} is not in the kit folder.")
    calcs += [n for n in OPTIONAL.get(stage, []) if os.path.isfile(P("Takeoff Calculator", n))]
    if stops:
        return stops, ok, rec, None
    for n in NEEDS[stage]:
        rec["files"][n] = {"sha256": sha256(P(n)), "bytes": os.path.getsize(P(n))}
    # System Rules
    sr = read(P("System Rules.md")); body, title, srv = system_rules(sr)
    if not srv:
        stops.append("STOP: System Rules.md does not start with '# System Rules v<number>'.")
    limits = standing_limits(sr)
    if not limits:
        stops.append("STOP: System Rules has no 'Standing limits' block before its first numbered rule. Every brief needs it. Ask David.")
    want = list(dict.fromkeys(STAGES[stage] + list(extra_rules)))
    for r in want:
        if r not in body:
            stops.append(f"STOP: System Rules has no rule {r} (the {stage} stage needs it). Ask David.")
    rec["files"]["System Rules.md"]["version"] = srv
    cur = skill_versions(sr)
    if stage == "start" and cur:                          # v1.3: an old skill copy in an open chat stops here
        name, _, ver = (skill or "").partition("=")
        name = name.strip().lstrip("/").lower(); ver = ver.strip()
        if not skill:
            stops.append("STOP: this chat's skill copy gave no --skill version, so it is older than the current skill "
                         f"(System Rules: {', '.join(f'{k} {v}' for k, v in sorted(cur.items()))}). Open a NEW chat and type "
                         "the command again. A skill change reaches only a new chat.")
        elif name not in cur or ver != cur[name]:
            stops.append(f"STOP: this chat uses the {name or '?'} skill version {ver or '?'}, and the current one is "
                         f"{cur.get(name, '(no such skill)')} (System Rules A37). Open a NEW chat and type the command again. "
                         "A skill change reaches only a new chat.")
        else:
            rec["skill"] = {"name": name, "version": ver}
    if stage == "price":
        c8 = body.get("C8", "").lower()
        if not all(k in c8 for k in ("general conditions", "overhead", "profit", "sales tax")):
            stops.append("STOP: rule C8 does not name general conditions, overhead, profit and sales tax. The pricing calculator cannot read it. Ask David.")
    # Takeoff Rules
    tsec, trv, thead = {}, None, ""
    if "Takeoff Rules.md" in NEEDS[stage]:
        tr = read(P("Takeoff Rules.md")); tsec, trv, thead = takeoff_rules(tr)
        if not trv:
            stops.append("STOP: Takeoff Rules.md does not start with '# FB Takeoff Rules v<number>'.")
        for s in TAKEOFF_SECTIONS.get(stage, []):
            if s not in tsec:
                stops.append(f"STOP: Takeoff Rules has no section {s}.")
        rec["files"]["Takeoff Rules.md"]["version"] = trv
    # Lay Rate Table
    if "Lay Rate Table.xlsx" in NEEDS[stage]:
        tv, why = table_facts(P("Lay Rate Table.xlsx"))
        if why:
            stops.append(f"STOP: Lay Rate Table.xlsx cannot be used: {why}. Ask David.")
        rec["files"]["Lay Rate Table.xlsx"]["version"] = tv
    # Learned Rules
    if "Learned Rules.md" in NEEDS[stage]:
        lr = read(P("Learned Rules.md")); n = len(re.findall(r"(?m)^- LR \d+\.", lr))
        if not n:
            stops.append("STOP: Learned Rules.md has no rules (lines that start '- LR <n>.').")
        rec["learned_rules_sha256"] = rec["files"]["Learned Rules.md"]["sha256"]; rec["files"]["Learned Rules.md"]["rules"] = n
    # calculators
    vers = {}
    for n in calcs:
        src = read(P("Takeoff Calculator", n)); m = re.search(r'(?m)^VERSION = "([^"]+)"', src)
        try:
            ast.parse(src)
        except SyntaxError as e:
            stops.append(f"STOP: Takeoff Calculator/{n} is not valid code (line {e.lineno}). The download is damaged: get it again.")
        if not m:
            stops.append(f"STOP: Takeoff Calculator/{n} has no VERSION line.")
        vers[n] = m.group(1) if m else None
        rec["files"]["Takeoff Calculator/" + n] = {"sha256": sha256(P("Takeoff Calculator", n)), "version": vers[n]}
    if tsec and calcs:                                   # the rules and the code must be the same release
        log = read(P("Takeoff Rules.md")); cut = log.find("\n## Change log")
        for label, fn in (("takeoff calculator", "takeoff_calc.py.txt"), ("pricing calculator", "price_takeoff.py.txt")):
            said = re.search(label + r" v(\d+\.\d+)", log[cut:], re.I) if cut != -1 else None
            if fn in vers and said and vers[fn] and said.group(1) != vers[fn]:
                stops.append(f"STOP: Takeoff Rules (newest change-log entry that names it) says {label} v{said.group(1)}, "
                             f"but Takeoff Calculator/{fn} is v{vers[fn]}. The rules and the code are not the same release. Ask David.")
    if stops:
        return stops, ok, rec, None
    # ---- write
    os.makedirs(out, exist_ok=True)
    if calcs:
        os.makedirs(os.path.join(out, "code"), exist_ok=True)
    for n in calcs:
        shutil.copyfile(P("Takeoff Calculator", n), os.path.join(out, "code", n[:-4]))
    parts = [f"# Stage Brief: {stage}\n",
             f"Cut by print kit checks/job_start.py v{VERSION} from System Rules v{srv}"
             + (f" and Takeoff Rules v{trv}" if tsec and TAKEOFF_SECTIONS.get(stage) else "")
             + ". Word for word. System Rules.md is the source of truth: if this brief and the file differ, the file wins. Never edit this brief.\n"]
    named = set(re.findall(r"\b([ABC]\d+[a-z]?)\b", limits))
    parts.append("\n## Standing limits (in every brief; they win over every other rule)\n\n" + limits)
    parts.append("\n## System Rules for this stage\n")
    for r in want:
        parts.append("\n" + body[r]); named |= set(re.findall(r"\b([ABC]\d+[a-z]?)\b", body[r]))
    if tsec and TAKEOFF_SECTIONS.get(stage):
        parts.append("\n## Takeoff Rules for this stage\n\n" + thead.split("\n", 1)[1].strip() + "\n")
        for s in TAKEOFF_SECTIONS[stage]:
            parts.append("\n" + tsec[s])
    if stage in LEARNED_IN_BRIEF:
        parts.append("\n## Learned Rules (in full)\n\n" + read(P("Learned Rules.md")))
    others = sorted((named & set(body)) - set(want), key=lambda x: (x[0], int(re.sub(r"\D", "", x)), x))
    parts.append("\n## Rules named above that are NOT in this brief\nRead one with `job_start.py <kit> --rule <id>` when the work touches it.\n"
                 + "".join(f"- {r}: {title[r]}\n" for r in others))
    brief = "".join(parts); bp = os.path.join(out, f"Stage Brief - {stage}.md")
    with open(bp, "w", encoding="utf-8") as f:
        f.write(brief)
    rec["brief"] = {"file": os.path.basename(bp), "bytes": len(brief.encode()), "rules": want, "not_included": others,
                    "standing_limits": True, "learned_rules_in_full": stage in LEARNED_IN_BRIEF,
                    "takeoff_sections": TAKEOFF_SECTIONS.get(stage, []) if tsec else []}
    with open(os.path.join(out, "start.json"), "w", encoding="utf-8") as f:
        json.dump(rec, f, indent=1, ensure_ascii=False); f.write("\n")
    for n, d in rec["files"].items():
        ok.append(f"OK: {n}" + (f" v{d['version']}" if d.get("version") else "") + f"  {d['sha256'][:12]}…"
                  + (f"  ({d['rules']} rules)" if d.get("rules") else ""))
    full = sum(os.path.getsize(P(n)) for n in NEEDS[stage] if n.endswith(".md"))
    ok.append(f"OK: {os.path.basename(bp)}  {len(brief.encode()):,} bytes to read (the files are {full:,} bytes)  rules: {', '.join(want)}")
    if calcs:
        ok.append("OK: calculators copied to " + os.path.join(out, "code") + " and each one compiles")
    if "learned_rules_sha256" in rec:
        ok.append(f"learned_rules_sha256 for the bid JSON: {rec['learned_rules_sha256']}")
    return stops, ok, rec, bp


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("kit"); ap.add_argument("--stage", choices=sorted(STAGES)); ap.add_argument("--out")
    ap.add_argument("--rule", action="append", default=[], help="with --stage: add this rule to the brief; alone: print it")
    ap.add_argument("--skill", help="start stage: <skill>=<version> from the chat's own skill copy (v1.3), e.g. job=2026-12-15")
    a = ap.parse_args()
    if not os.path.isdir(a.kit):
        sys.exit(f"STOP: kit folder not found: {a.kit}")
    if not a.stage:
        if not a.rule:
            sys.exit("give --stage, or --rule <id> to print a rule")
        p = os.path.join(a.kit, "System Rules.md")
        if not os.path.isfile(p):
            sys.exit("STOP: System Rules.md is not in the kit folder.")
        body, _, _ = system_rules(read(p))
        for r in a.rule:
            if r not in body:
                sys.exit(f"STOP: System Rules has no rule {r}.")
            print(body[r])
        return 0
    if not a.out:
        sys.exit("give --out <work folder>")
    stops, ok, rec, _ = run(a.kit, a.stage, a.out, a.rule, a.skill)
    if stops:
        for s in stops:
            print(s)
        print("RESULT: STOP — nothing was written. Tell David; never work around a stop.")
        return 1
    for line in ok:
        print(line)
    print(f"RESULT: ready for the {a.stage} stage")
    return 0


if __name__ == "__main__":
    sys.exit(main())
