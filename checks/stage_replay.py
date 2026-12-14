#!/usr/bin/env python3
"""Rule-coverage replay of 3 past jobs against the Stage Briefs (Part 5 of the /job and /takeoff rebuild, David 2026-12-14).

    for s in start takeoff price proposal done; do python3 checks/job_start.py <kit folder> --stage $s --out <out>/$s; done
    python3 checks/stage_replay.py <out>

Each event = something the chat did or decided on ACC Fort Worth 60% (A), Lennar Ranchland WTP (L) or Project Lone
Star (S), taken from the saved job files and the Todoist comments, with the stage it belongs to and the rule(s) it
needs. The tool marks each rule: IN (in the stage brief), START (in the start brief, read at the start of every
chat), NAMED (only listed by title), MISSING (not in a brief). A phrase check proves each IN / START mark against the
brief text. Exit code 1 when a rule is NAMED or MISSING, or a phrase is not found.
Result on System Rules v2.03 with job_start.py v1.0: 54 of 85 steps had their rule in the brief (25 needed a rule that no
brief held, 6 a rule that was only in a skill). On System Rules v2.04, Takeoff Rules v1.35 and job_start.py v1.1: 85 of 85.
Run it before a change to a stage list (job_start.py STAGES) or to the rules the /job and /takeoff skills point to.
Add events when a new job shows a step that is not here."""
import json, os, re, sys

OUT = sys.argv[1]
JOBS = {"A": "ACC Fort Worth 60%", "L": "Lennar Ranchland WTP", "S": "Project Lone Star"}
# (jobs, stage, event, refs, phrase that must be in the brief when the mark is IN or START)
E = [
 # ---- start
 ("ALS", "start", "Find the Bids task and the job folder", ["C1", "B1a"], "all four status folders"),
 ("ALS", "start", "Lock the job: inchat label and comment", ["A0"], "In-chat flag"),
 ("ALS", "start", "Connect the print kit and the courier with no question", ["C7"], "connects both at the start without asking"),
 ("LS", "start", "Read the pause note and the Takeoff Handoff before other work", ["A33", "A37"], "Paused in chat"),
 ("ALS", "start", "File new drawings and addenda from the Drop Box; names per the naming rule", ["B2", "C4"], "Rename per C4"),
 ("L", "start", "Addendum 1: new bid date and the Acknowledge Addendum subtask", ["A17"], "Acknowledge Addendum"),
 ("L", "start", "Duplicate files moved to a holding folder; nothing deleted", ["STANDING"], "No deleting"),
 ("LS", "start", "Newest supplier prices for the job's materials", ["B13"], "Lookups"),
 # ---- takeoff
 ("ALS", "takeoff", "Ask what the price is for (base or alternate) before the first wall", ["TR1", "A33"], "asks what the price is for"),
 ("A", "takeoff", "Alternate: ask if it is separate from the base bid or overlaps it", ["TR1"], "separate from the base or overlaps it"),
 ("ALS", "takeoff", "Ask the crew before the first run", ["TR12"], "Before the first run, Claude asks: how many bricklayers"),
 ("ALS", "takeoff", "Speed words, gray CMU default, Normal when no word is said", ["TR2", "TR10"], "gets Normal"),
 ("ALS", "takeoff", "Corners, T's and wall ends at Worst; jambs, heads and sills at Slow", ["TR3", "TR4"], "at Worst"),
 ("ALS", "takeoff", "Grout cells, bars, laps, positioners, joint reinforcement", ["TR6", "TR7"], "Rebar positioners"),
 ("LS", "takeoff", "Bond beam bars, corner bars, jamb cells and lintels from the drawings", ["TR4", "TR7"], "Bond beam bars are specific to every job"),
 ("L", "takeoff", "Roof dowels (concrete lid), course speeds, IWR mark", ["TR7", "TR3", "TR5"], "Roof dowels"),
 ("LS", "takeoff", "Control joints counted from the maximum spacing; David confirms", ["TR7"], "maximum spacing"),
 ("ALS", "takeoff", "Scaffold and equipment (Clark lift, 5K, 6K telehandler)", ["TR9"], "Clark forklift"),
 ("ALS", "takeoff", "Calculator does the math; a STOP = ask David", ["A33"], "never guesses"),
 ("LS", "takeoff", "Calculator changed for the job: change, test, David's OK, archive, save, then run", ["A35", "STANDING"], "change, test (the test set), get David's OK, save"),
 ("ALS", "takeoff", "New standing rule from David: rules file and table changed in the same session", ["A33"], "change in the same session"),
 ("ALS", "takeoff", "Rule file change: archive copy first, Blueprint and board lane updated", ["STANDING"], "companions kept current"),
 ("ALS", "takeoff", "Rule file change goes through the courier (fetch, edit, send)", ["C2"], "send.py fetch"),
 ("ALS", "takeoff", "Save drafts after each run; each answer in the dictation log with the time; Handoff file", ["TR1", "A33"], "A chat that stops early loses nothing"),
 ("ALS", "takeoff", "Input file keys and value types exactly as the calculator reads them", ["A35", "TR1"], "length_ft, height_ft"),
 ("ALS", "takeoff", "Drawing check; David decides each difference; close with 'Open differences: 0'", ["TR10"], "Open differences: <number>"),
 ("AL", "takeoff", "Addenda review and the Addenda Review file", ["TR10"], "Addenda Review file"),
 ("S", "takeoff", "No addenda in the folder: record says so", ["TR10"], "An empty `04 Addenda` needs no file"),
 ("A", "takeoff", "Tradesmen check on the takeoff", ["A33", "TR1"], "compare_tradesmen"),
 ("ALS", "takeoff", "David's approval words in the dictation log, with the time", ["TR10"], "approval words in the dictation log"),
 ("ALS", "takeoff", "Conditions note at approval: name, Fields, no overwrite", ["A15"], "Wall Conditions.md"),
 ("S", "takeoff", "/takeoff pause: drafts saved, lock removed, pause comment", ["A0", "TR1"], "Paused in /takeoff"),
 ("ALS", "takeoff", "Takeoff approved: files saved, lock removed, close comment", ["A33", "A0", "TR1"], "/takeoff closed <date time CT>"),
 ("S", "takeoff", "RFI item for David as a Todoist task in plain words", ["A0", "A10a"], "Todoist close-out"),
 # ---- price
 ("ALS", "price", "Price only with the pricing calculator, from the saved code", ["A35"], "Claude never prices by hand"),
 ("S", "price", "Never price with a trial copy (Lone Star was priced with one)", ["A35"], "Never from a trial copy"),
 ("ALS", "price", "Equipment and mobilization written in the input file and shown to David", ["A35", "TR13"], "Equipment in the input file"),
 ("A", "price", "Wages for one job in the input file", ["A35"], "per-job override David gave"),
 ("AL", "price", "Profit for one job (10%, 11%)", ["C8"], "David can set another profit for one job"),
 ("L", "price", "Tax exempt job", ["C8", "A35"], "exempt"),
 ("L", "price", "Learned Rule 7 (tax always included) set aside for the job; LR 18 control joints", ["LR"], "LR 7."),
 ("S", "price", "Learned Rules at pricing: LR 9, 10, 17 (embeds, caulk, bullnose)", ["LR"], "LR 17."),
 ("ALS", "price", "Default prices marked 'default, not a quote'", ["A35"], "default, not a quote"),
 ("S", "price", "3 lines with no price: STOP, David gives the prices for the job", ["A35"], "A missing price stops the step"),
 ("L", "price", "IWR block add and IWR mortar; price for one job in the input file", ["A35", "TR13"], "IWR"),
 ("L", "price", "Lump sum from David (fiberglass frames) and added material (control joint rubber)", ["A35", "TR13"], "material_adds"),
 ("ALS", "price", "Packages and trucks counted one time for the job", ["A35"], "Never round up for each wall"),
 ("S", "price", "Part-day foreman (4 of 8 hours)", ["A35"], "Part-day foreman"),
 ("LS", "price", "Speed word or crew changed after approval: new read-back and approval", ["TR10"], "David approves again before a new record is made"),
 ("ALS", "price", "Estimate is a new file each time; never written over", ["A35"], "An Estimate file is never written over"),
 ("ALS", "price", "Proof check before the proposal", ["A35"], "check_estimate_proof.py"),
 ("ALS", "price", "Bid Check before the proposal; David sees it", ["B7"], "Before the proposal, in chat"),
 ("ALS", "price", "Production check: 3 lines against past jobs", ["B14"], "Hours per 100 block"),
 ("S", "price", "Tradesmen or system row: only one final row", ["B7"], "Wrong price source"),
 ("LS", "price", "New conditions said in /job: a new, complete Conditions note", ["A15"], "the newest note is always complete"),
 ("A", "price", "Tradesmen comparison with the estimate", ["A35"], "compare_tradesmen.py.txt"),
 ("ALS", "price", "Estimate workbook to 07 Estimate through the courier", ["A35", "C2"], "through the courier to `07 Estimate`"),
 # ---- proposal
 ("ALS", "proposal", "Scope from the chat: inclusions, exclusions, qualifications", ["B8", "LR"], "Chat-built scope wins"),
 ("ALS", "proposal", "Learned Rules read; hash in the bid JSON; each rule answered", ["B8", "LR"], "learned_rules_sha256"),
 ("A", "proposal", "Alternate on the proposal; base bid not changed", ["B8", "LR"], "alternates"),
 ("LS", "proposal", "One copy for one GC; revision number", ["B8", "LR"], "previous rev + 1"),
 ("ALS", "proposal", "Proposal file name", ["C4"], "MASONRY - FENIMORE"),
 ("L", "proposal", "Tax-exempt statement; no bond line; addendum on the proposal", ["B8", "LR"], "price_bond"),
 ("ALS", "proposal", "Bid Check result in the bid JSON (gate c)", ["B8"], "bid_check"),
 ("ALS", "proposal", "Proof check result in the bid JSON (gate d)", ["B8"], "estimate_proof"),
 ("ALS", "proposal", "Takeoff Checks record made and put in the bid JSON (gate e)", ["B8"], "takeoff_checks.py make"),
 ("ALS", "proposal", "Render the PDF; gates file kept", ["B8"], "gates.json"),
 ("ALS", "proposal", "Deliver the PDF with the courier; bid JSON saved", ["B8"], "Deliver the PDFs with the courier"),
 ("A", "proposal", "Snapshot 'proposal built'", ["B9"], "proposal built, submitted"),
 # ---- done
 ("ALS", "done", "Show one closing summary; write nothing before David's OK", ["A39"], "Closing summary (write nothing yet)"),
 ("ALS", "done", "Submitted = final; resubmission asks replace or add", ["C6", "A15"], "Submitted = final"),
 ("ALS", "done", "Final Bid Metrics row from the system Estimate (tool and commands)", ["A35", "B7"], "system_metrics.py.txt"),
 ("ALS", "done", "Bid Log change as a pending file", ["B16", "C6"], "bid_log.py patch"),
 ("ALS", "done", "Proof check again, then the 'submitted' Snapshot with its content", ["A35", "B9"], "Lennar Ranchland WTP Snapshot"),
 ("ALS", "done", "Conditions note saved", ["A15"], "Conditions note"),
 ("ALS", "done", "Folder moved to _Submitted; link on the task", ["B1a"], "_Submitted"),
 ("ALS", "done", "Task: Submitted title, follow-up and check-in subtasks, Submitted project", ["A15", "C1"], "Follow-up subtask"),
 ("ALS", "done", "Stage tag; no generic step subtasks", ["A14"], "Stage tag"),
 ("S", "done", "New tasks for David (RFI, phone number): plain words, no duplicate", ["A10a", "A11", "A0"], "Todoist close-out"),
 ("LS", "done", "Learning list: new Learned Rules with David's OK; overridden rule asked", ["A0", "A39"], "Learned this session"),
 ("S", "done", "Learned Rules file changed through the courier", ["C2", "STANDING"], "send.py fetch"),
 ("LS", "done", "Calculator fix approved at close: rules, Blueprint and board updated", ["A35", "STANDING"], "Saved code only"),
 ("S", "done", "After a bid is sent: no write to its Estimate, input or proposal", ["A35"], "After a bid is sent"),
 ("A", "done", "Outbox draft request for the GC (David sends)", ["B5", "STANDING"], "Claude never sends"),
 ("ALS", "done", "Lock removed; close comment", ["A0", "A39"], "Job chat closed <date time CT>"),
]
TRMAP = {"takeoff": [str(n) for n in range(1, 13)], "price": ["13"]}


def load(stage):
    d = os.path.join(OUT, stage)
    rec = json.load(open(os.path.join(d, "start.json")))
    txt = open(os.path.join(d, f"Stage Brief - {stage}.md"), encoding="utf-8").read()
    return set(rec["brief"]["rules"]), set(rec["brief"]["not_included"]), txt

B = {s: load(s) for s in ("start", "takeoff", "price", "proposal", "done")}
LR_IN = {s for s in B if "## Learned Rules (in full)" in B[s][2]}
STANDING_IN = {s for s in B if "Standing limits" in B[s][2]}


def mark(stage, ref):
    rules, named, _ = B[stage]
    if ref.startswith("SKILL:"):
        return "SKILL"
    if ref == "STANDING":
        return "IN" if stage in STANDING_IN else ("START" if "start" in STANDING_IN else "MISSING")
    if ref == "LR":
        return "IN" if stage in LR_IN else ("START" if "start" in LR_IN else "MISSING")
    if ref.startswith("TR"):
        n = ref[2:]
        if n in TRMAP.get(stage, []) or f"\n## {n}. " in B[stage][2]:
            return "IN"
        return "MISSING"
    if ref in rules:
        return "IN"
    if stage != "start" and ref in B["start"][0]:
        return "START"
    if ref in named or ref in B["start"][1]:
        return "NAMED"
    return "MISSING"


rows, bad_phrase = [], []
for jobs, stage, ev, refs, phrase in E:
    marks = {r: mark(stage, r) for r in refs}
    if phrase and any(m in ("IN", "START") for m in marks.values()):
        hay = B[stage][2] + B["start"][2]
        if phrase not in hay:
            bad_phrase.append((stage, ev, phrase))
    rows.append({"jobs": jobs, "stage": stage, "event": ev, "marks": marks})

print("events:", len(rows), "| phrase checks that failed:", len(bad_phrase))
for b in bad_phrase:
    print("  PHRASE NOT FOUND:", b)
order = ["start", "takeoff", "price", "proposal", "done"]
for j, name in JOBS.items():
    mine = [r for r in rows if j in r["jobs"]]
    print(f"\n=== {name}: {len(mine)} events")
    for s in order:
        ss = [r for r in mine if r["stage"] == s]
        ok = [r for r in ss if all(m in ("IN", "START") for m in r["marks"].values())]
        print(f"  {s:9s} {len(ss):2d} events, fully covered {len(ok):2d}, with a gap {len(ss)-len(ok):2d}")
gaps = {}
for r in rows:
    for ref, m in r["marks"].items():
        if m not in ("IN", "START"):
            gaps.setdefault((r["stage"], ref, m), []).append((r["jobs"], r["event"]))
print("\n=== gaps (stage, rule, mark): jobs")
for (s, ref, m), evs in sorted(gaps.items(), key=lambda x: (order.index(x[0][0]), x[0][2], x[0][1])):
    js = "".join(sorted(set("".join(e[0] for e in evs))))
    print(f"  {s:9s} {ref:28s} {m:8s} jobs {js:3s}  e.g. {evs[0][1][:70]}")
full = [r for r in rows if all(m in ("IN", "START") for m in r["marks"].values())]
skill = [r for r in rows if r not in full and all(m in ("IN", "START", "SKILL") for m in r["marks"].values())]
print(f"\nTOTAL events {len(rows)}: rule in the brief {len(full)}; gap is a skill-only rule {len(skill)}; gap in the brief {len(rows)-len(full)-len(skill)}")
distinct = sorted({ref for r in rows for ref, m in r["marks"].items() if m in ("NAMED", "MISSING")})
print("distinct rules not in the briefs:", distinct)
sys.exit(1 if (bad_phrase or len(full) != len(rows)) else 0)
