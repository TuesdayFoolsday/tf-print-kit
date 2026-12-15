# print kit

Renders a bid JSON to a PDF (the only proposal format; the .docx was dropped Nov 1 2026).

    pip install -r requirements.txt   # Playwright + Chromium must already be available
    python3 render/render.py <bid.json> --estimate <estimate> --learned-rules "Learned Rules.md" \
        --price-book "Price Book Latest.csv" [--out DIR]

Output goes to `out/`, with `<name>.gates.json` beside the PDF.

## Proposal gates (System Rules B8 step 1a, v1.89)

Render stops (exit 3, no PDF) unless all three pass — there is no switch to turn them off:

- **(a)** the bid JSON's `learned_rules_sha256` = SHA-256 of the current Learned Rules.md (`checks/rules_check.py hash`);
- **(b)** `checks/rules_check.py` passes on the estimate and the bid JSON: no coded Learned Rule missed (LR 19, 20, 22,
  27, 30, 32, 33) and every other rule answered in `rules_answers` ("applied: …" / "n/a: …");
- **(c)** the bid JSON's `bid_check` holds the Bid Check result for the same estimate (`bid_check.py … --result-out`,
  matched by SHA-256), or the words "skipped by David".

## Start check and Stage Brief (`/job`, `/takeoff`)

    python3 checks/job_start.py <kit folder> --stage start|takeoff|price|proposal|done --out <work folder>
    python3 checks/job_start.py <kit folder> --rule B16                      # print one rule, word for word
    python3 checks/job_start.py <kit folder> --stage start --skill job=<v> --out <work folder>   # v1.3: the skill version check (System Rules A37)
    python3 checks/takeoff_checks.py fingerprint --input "<Takeoff Input>"      # v1.1: the last line of each read-back (gate e, Part 7)

The kit folder holds the current `_Knowledge` files under their real names. The tool checks them (versions, a
calculated rate table, rule C8), copies the calculators to `<out>/code`, and writes `Stage Brief - <stage>.md` and
`start.json` (hashes; the Learned Rules hash for the bid JSON). A brief is a word-for-word cut of System Rules for one
stage: the Standing limits (every brief), the rules of the stage (`STAGES` in the tool), the Takeoff Rules sections,
and Learned Rules in full for `price` and `proposal`. A chat runs `start` first, then the stage it works in.
A STOP writes nothing. The stage lists were proven by a replay of 3 past jobs (v1.1, 2026-12-14): change them only
with a new replay: make the five briefs, then `python3 checks/stage_replay.py <out folder>` (85 steps, each with the
rule it needs; exit 1 when a rule is not in a brief).

From v1.2 each stage that runs a calculator has its own `<out>/code`: `takeoff` (takeoff calculator), `price`,
`proposal` and `done` (the four calculators). `takeoff` and `price` also copy `compare_tradesmen` when it is in the kit
folder. `proposal` and `done` also need Takeoff Rules.md and the Lay Rate Table, for the rules-and-code release check.

## Replay tests (before each change to a skill, a rule file or a calculator)

    python3 checks/job_replay.py run "<Tests folder>" --code <code folder> --kit "<kit folder>"     # one PASS or FAIL
    python3 checks/job_replay.py diff "<approved Takeoff Input>" "<Takeoff Input a fresh chat wrote from the dictation>"
    python3 checks/job_replay.py freeze "<Tests folder>" --code <code> --job <slug> --approved "<David's words, time>"

`run` = the test set (`run_regression.py`), then for each job in `<Tests>/replay/<slug>/`: the fixture files are
unchanged (SHA-256), the same takeoff line by line, the same price to the cent with the same Labor, Material and
Equipment tabs, the proof check, and gate e when the job has its files; with `--kit` also the five Stage Briefs and
`stage_replay.py`. `diff` is the code half of the dictation replay: only a chat can read the dictation, so a chat that
has not seen the input writes one, and `diff` lists each measured difference (walls, openings, grout, speed words,
crew, job items). The job data is in SharePoint `_Knowledge/Takeoff Calculator/Tests/replay`, never in this public repo.
`freeze` never writes over an expected result without `--replace "<David's words>"`.

## Estimate Lines (a price built in chat)

    python3 metrics/chat_estimate.py "<Project> - Estimate Lines - <date HHMM> CT.json" --xlsx "<Project> - Estimate - <date HHMM> CT.xlsx"
    python3 metrics/chat_estimate.py "<Estimate Lines>.json" --compact c.json --item base
    python3 metrics/bid_check.py c.json "Cost Map.csv" "Merged Bid Metrics.csv" --source chat --status iteration \
        --units "Merged Bid Metrics Units.csv" --estimate-file "<Estimate Lines>.json" --result-out bc.json

The Lines file is the estimate of record (System Rules A36): Bid Metrics rows are `ch-<project slug>`, source `chat`.

## Price book

    python3 pricebook/price_book.py append quotes.json "Price Book/"           # supplier quotes -> monthly files
    python3 pricebook/price_book.py latest "Price Book/" --item brick
    python3 pricebook/price_book.py movers "Price Book/" --days 90

Input format and item vocabulary: docstring at the top of `pricebook/price_book.py`.

## Dashboard

    python3 pricebook/price_book.py export "Price Book/" "Price Book Latest.csv"   # Friday: also writes Price Movers.csv
    python3 dashboard/build_dashboard.py --bid-log "Bid Log 2026.csv" --bid-metrics "Bid Metrics 2026.csv" \
        --prices "Price Movers.csv" --job-cost "Job Cost History.csv" --out Dashboard.xlsx --data "Dashboard Data.txt" [--previous <dir>]

`Dashboard.xlsx` (Excel tables + live formulas) is placed in SharePoint once. Each night the data goes up as five
text parts, `Dashboard Data 1.txt` … `5.txt` (each ≤ 18 KB; unchanged parts are skipped with `--previous <dir>`);
Power Automate (Flow 3) passes all five (`part1` … `part5`) to `dashboard/load_dashboard_data.ts` (Office Script), which joins them,
refuses a mix of nights, and loads the workbook's tables. The build recalculates a copy in LibreOffice, scans every formula and cross-checks the
headline numbers before saying "Upload: yes". If the data ever outgrows the parts the build says "add a part": raise `PARTS` in `build_dashboard.py`, add `partN` to the Office Script, Flow 3 and the courier. Never drop a table or column.
Flow 3 setup for the 5th part: see [dashboard/FLOW3.md](dashboard/FLOW3.md).

**Year change (FX-10, David 2026-12-08).** The Period picker (`Dashboard!C4`) offers All, YTD, Quarter to date, Previous
quarter, Trailing 12 months and Previous year, with From (`C5`) and To (`C6`) shown under it. Only the view is cut by
period; every year stays in the data tables, so nothing from 2026 is dropped when 2027 starts. `--period` sets the
choice the nightly build opens with. Default `auto` (David 2026-12-08): the workbook opens on Trailing 12 months in
January and on YTD in every other month (a formula on today's date, so it switches on Jan 1 and Feb 1 by itself). Pass
`--period YTD` (or any period) to fix it.
`--as-of YYYY-MM-DD` is for tests. Bid IDs are `<year>-<number>-<gc slug>`: December stays 2026, January on is 2027
(`python3 bidlog/bid_log.py next-id ... --gc <name>` makes the next one; the number counts within the year).

## Bid Metrics v2 backfill (existing estimates)

    python3 metrics/backfill_v2.py "Merged Bid Metrics.csv" "Merged Units.csv" "Cost Map.csv" sources.json --out <dir> [--write]

Rebuilds each listed estimate from its source file and writes pending changes for the v2 columns only, and only when the
rebuild matches what is stored (bid price, labor by unit type, same Units rows, each within $2). Dry run without --write.
Run it after the v2 code is merged (the merge must know the new columns). Tests: `python3 -m unittest discover tests`.

**Staging (optional, switched off until a deployment turns it on):**

    python3 courier/send.py staging mkdir --repo <courier clone> --drive <driveId> --parent <folderId> --name "<name>" [--branch main]
    python3 courier/send.py staging move  --repo <courier clone> --drive <driveId> --item <itemId> --dest <folderId> [--name "<new name>"]
    python3 courier/send.py staging delete --repo <courier clone> --drive <driveId> --purpose pass|cleanup --item <itemId> [--item <itemId> ...]

Creates a folder, moves an item, or deletes items, through the courier's `staging` Action (`courier/staging-workflow.yml` →
`courier/staging.py`). A deployment points this at one staging root folder (by name). Delete is refused unless the item
sits inside that root; the root itself is never deleted. Nothing is replaced. Switched off by default. `--out` writes the
result JSON (item ids only, no names). Exit 0 ok · 1 failed · 2 no result yet.


## Job cost history

    python3 jobcost/job_cost.py template <dir>          # blank intake files
    python3 jobcost/job_cost.py add actuals.csv "Bid Metrics 2026.csv" "Job Cost History.csv" [--splits splits.csv]

Intake columns and rules: docstring at the top of `jobcost/job_cost.py`.

## Open jobs vs estimate (draft, System Rules B19 / v1.37 — not live)

    python3 jobcost/jc_detail_multi.py "JC Detail 2026-11-13.xls" "Open Job Actuals.csv" [--foremen roster.txt]
    python3 jobcost/open_jobs.py --actuals "Open Job Actuals.csv" --jobs Jobs.csv --bid-metrics "Merged Bid Metrics.csv" \
        --billing "JC Cost and Revenue.xls" [--contracts "JC Contracts.xlsx"] [--laid "Job Progress - Jobs.csv"] \
        [--pm "PM Percent Complete.csv"] [--pct-source billed|pm|laid] --out "Open Jobs.csv" --summary open_jobs.json
    python3 dashboard/build_dashboard.py ... --open-jobs "Open Jobs.csv"                         # adds the Open Jobs tab

The reader checks every Vista subtotal and applies the B14 mapping exactly as `vista_jc_detail.py` does (tested
line for line). Foreman classification uses a roster file passed at runtime (`--foremen`); this public repo has no employee names. Every open job on the Jobs list gets a row; no linked estimate → "no estimate entered". The Open
Jobs table lives in the workbook only (never in the Dashboard Data parts). The courier builds it nightly only when
`open_jobs.enabled` is true in its `dashboard_config.json`.

## Pending files (unattended runs never rewrite a large file)

    python3 bidlog/bid_log.py patch "Bid Log 2026.csv" <out_dir> --bid-id <id> --set status=lost --by "hourly 11:52"
    python3 bidlog/bid_log.py merge "Bid Log 2026.csv" <pending_dir> --out "Merged Bid Log.csv"   # readers merge first
    python3 pricebook/price_book.py pending quotes.json <out_dir>                                  # one small file per quote
    python3 pricebook/price_book.py latest "Price Book/" --pending "Price Book/Pending" --item brick
    python3 pricebook/price_book.py merge "Price Book/" "Price Book/Pending"                       # consolidation, in chat

Runs upload each pending file as a new small file; nothing existing is retyped. Consolidation folds them into the
base files and moves them to `Merged/`.

## Courier (binary files into SharePoint without typing their bytes)

    python3 courier/send.py send --repo <courier clone> --drive <driveId> --folder <folderItemId> [--replace] <pdf>=<name>
    python3 courier/send.py wait --repo <courier clone> <id> [--timeout 300]     # 0 ok · 1 failed · 2 no result yet

The file is sealed (`courier/box.py`: X25519 + AES-GCM) into the private courier repo's `inbox/`; that repo's
GitHub Action (`courier/workflow.yml`) runs `courier/receive.py`: opens it, uploads through Microsoft Graph,
downloads it back, compares SHA-256, writes `results/<id>.json` (sizes, fingerprints, item ids — no names) and
empties the inbox. Keys: `send.py keygen` (private key → the repo secret COURIER_PRIVATE_KEY).

**Fetch (exact copies out of SharePoint, for editing in chat):**

    python3 courier/send.py fetch --repo <courier clone> --drive <driveId> --item <itemId> --out <local file>
    python3 courier/send.py fetch --repo <courier clone> --drive <driveId> --path "_Knowledge/Run Notes.md" --out <local file>
    python3 courier/send.py send --repo <courier clone> --drive <driveId> --folder <folderId> --replace \
        --if-unchanged <sha256 from fetch> <local file>=<name>                     # send the edit back

`fetch` makes a one-time key and pushes a sealed request to the courier repo's `fetch/`; its `fetch` Action
(`courier/fetch-workflow.yml` → `courier/fetch.py`) downloads the file twice, checks both copies agree, seals it with
the one-time key into `pickup/` and writes `results/fetch-<id>.json` (size, fingerprint, item id — no names).
`fetch` opens it, checks the fingerprint, saves the exact bytes, deletes the pickup and throws the key away (so the
sealed copy left in git history can't be opened by anyone), then prints the `send` command for the way back.
`--if-unchanged` makes the courier refuse the replace if the file in SharePoint changed since the fetch. Uncollected
pickups are deleted after 24 hours.

**List (what is in a SharePoint folder):**

    python3 courier/send.py list --repo <courier clone> --drive <driveId> (--item <folderId> | --path "<path>") \
        [--depth 2] [--branch main] --out <listing.json>

Same route as `fetch` (the `fetch` Action, request kind `list`): the folder's children, plus those of each sub-folder
down to `--depth` more levels (0 … 4, at most 5000 entries), sealed with a one-time key. `--out` gets
`{id, drive_id, root_id, entries[path, name, id, size, is_folder, quickxor, sha256, modified]}` (never overwrites);
the pickup is deleted from the repo and the key thrown away.

**Upload (big files: the bytes never go through git):**

    python3 courier/send.py upload --repo <courier clone> --drive <driveId> --folder <folderId> [--branch main] \
        [--timeout 3600] [--chunk-mb 10] [--summary <file.json>] <local file>[=<SharePoint name>] ...
    python3 courier/send.py upload-wait --repo <courier clone> [--branch main] [--timeout 3600] <id>   # after exit 2

Any size from 1 byte (SharePoint's own limit is 250 GB). `upload` prints the id, hashes each file (SHA-256 and
`courier/quickxor.py`'s QuickXorHash), pushes a sealed `session` request; the `upload` Action
(`courier/upload-workflow.yml` → `courier/upload.py`, only to folders on its allow-list; a deployment can also allow job subfolders by name, e.g. a plans folder inside an existing job folder) creates a Graph upload session per
file and seals the upload URLs for the box; the box PUTs the bytes straight to SharePoint in chunks (multiples of
320 KiB, default 10 MiB; resumes after errors with the session's `nextExpectedRanges`; the URLs are pre-authenticated, so no token is sent, and they are
never printed); then a sealed `verify` request makes the Action stream each file back and compare size, SHA-256 and
quickXorHash. One line per file (index, bytes, sha256, item id, ✓/✗). Exit 0 all verified · 1 any failed · 2 no result in
time (`upload-wait`). A name that already exists in the folder fails that file; nothing is replaced. `--branch` is where the
requests are pushed (the clone must have it checked out unless it is `main`). Tests: `python3 -m unittest discover tests`.
