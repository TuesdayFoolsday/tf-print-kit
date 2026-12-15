"""Learned Rules check on an estimate and its bid JSON (System Rules B8 step 1a, v1.89; David 2026-12-02).

    python3 checks/rules_check.py hash <Learned Rules.md>                     # SHA-256 to put in the bid JSON
    python3 checks/rules_check.py checklist <Learned Rules.md> [--estimate E]  # the rules that need a written answer
    python3 checks/rules_check.py check <bid.json> <Learned Rules.md> --estimate <E> [--estimate <E2>]
        --price-book "<Price Book Latest.csv>" [--json result.json]

The render step (render/gates.py) runs this check itself; a chat runs it first to see what to fix.

Code tests these rules and stops on a miss (exit 1):
  LR 19  no rounded totals: the base bid and each alternate equal their estimate total, rounded to the dollar only
  LR 20  full packages (box, roll, pail, bag, pallet; brick to the next 500)
  LR 22  veneer accessories priced from a Texas Stucco Supply Price Book line
  LR 27  under 1,000 SF of CMU or of brick/stone: mortar and grout in 80 lb bags
  LR 30  an alternate that changes the base scope is the total price in lieu of the Base Bid, not the difference
  LR 32  CMU to full pallets; joint reinforcement in 500 LF bundles
  LR 33  normal weight CMU (no lightweight; heavyweight only with David's note)
Every other active rule (and a coded rule the code cannot test on this estimate format) is a checklist line. The
bid JSON must answer each one in "rules_answers": {"LR 1": "n/a: no loose lintels", "LR 9": "applied: ..."}.
An answer starts with "applied:", "n/a:" or "done:" and says why. A missing answer stops the render (exit 2).
A coded rule David sets aside for one job: "rule_overrides": {"LR 33": "David 12/5: spec 04 22 00 calls heavyweight"}.

Estimate formats: an Estimate Lines .json (chat_estimate.py) gets every coded test. A system Estimate .xlsx
(/takeoff pricing calculator), a Tradesmen .xml export and an India workbook .xlsx get the tests their data allows;
the rest go on the checklist with "code cannot test this on a <format> estimate".
"""
import argparse, csv, hashlib, json, math, os, re, sys

VERSION = "1.1"
CODED = {19, 20, 22, 27, 30, 32, 33}
ANSWER = re.compile(r"^\s*(applied|n/a|done)\s*:\s*\S.{2,}", re.I | re.S)
LIGHT = re.compile(r"light\s*-?\s*weight|\bL\.?W\.?\b", re.I)
HEAVY = re.compile(r"heavy\s*-?\s*weight|\bH\.?W\.?\b", re.I)
ACCESSORY = re.compile(r"anchor|pintle|\bties?\b|x-?seal|flash|drip|termination|term bar|mortar trap|\bweeps?\b|quadro|primer", re.I)
FEE = re.compile(r"fee|charge|set-?up|checkoff|deliver|freight", re.I)
BY_PIECE = re.compile(r"corner|return|bullnose|special|half|sill|cap\b|coping|lintel|jamb", re.I)
PACKAGED_UOM = {"BAG", "BOX", "ROLL", "PAIL", "EA", "PCS", "PIECES", "BDL", "BUNDLE"}


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(1 << 16), b""):
            h.update(b)
    return h.hexdigest()


def read_rules(path):
    """Active Learned Rules: {n: text}. Struck-through or retired lines are left out."""
    out = {}
    with open(path, encoding="utf-8") as f:
        text = f.read().splitlines()
    for ln in text:
        m = re.match(r"\s*-\s*(~~)?\s*LR\s*(\d+)\.\s*(.*)", ln)
        if not m:
            continue
        txt = m.group(3).strip()
        if m.group(1) or "~~" in ln or re.search(r"\(retired\b", txt, re.I):
            continue
        out[int(m.group(2))] = txt
    if not out:
        raise SystemExit(f"STOP: no Learned Rules found in {path}.")
    return out


# ---- estimate formats -------------------------------------------------------------------------------------
def estimate_format(path):
    low = path.lower()
    if low.endswith(".json"):
        try:
            with open(path, encoding="utf-8") as f:
                d = json.load(f)
        except ValueError:
            return "unknown", None
        return ("lines", d) if d.get("format") == "fb-estimate-lines/1" else ("unknown", None)
    if low.endswith(".xml"):
        return "tradesmen", None
    if low.endswith(".xlsx"):
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True, read_only=True)
        names = set(wb.sheetnames)
        if {"Summary", "Inputs", "Labor", "Material", "Equipment"} <= names:
            return "system", wb
        if any(n.lower().endswith("proposal") for n in names):
            return "india", wb
        return "unknown", None
    return "unknown", None


# The pricing calculator writes "Bid item: <name> (<type>)", plus " — separate from the base bid" on some items.
BID_ITEM_TYPE = re.compile(r"\((base|alternate|add|breakout)\)\s*(?:—\s*separate from the base bid\s*)?$", re.I)


def system_kind(item):
    """Kind of a system Estimate's bid item. The type in parentheses decides: the name of an alternate can hold the
    word "base" ("total in lieu of the base", "separate from the base bid"). An old label with no type is read by its words."""
    m = BID_ITEM_TYPE.search(item.strip())
    typ = m.group(1).lower() if m else ("base" if re.search(r"base", item, re.I) else "alternate")
    if typ == "alternate":
        return "alternate_in_lieu" if re.search(r"in lieu", item, re.I) else "alternate"
    return {"base": "base", "add": "alternate_add", "breakout": "breakout"}[typ]


def estimate_items(fmt, data, path):
    """[(kind, title, total)] for the bid items the file holds, as far as the format tells."""
    if fmt == "lines":
        sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "metrics"))
        import chat_estimate as ce
        d = ce.load(path)
        return [(it["kind"], it["title"], ce.price(d, it)[1]["total"]) for it in d["bid_items"]]
    if fmt == "system":
        S = [r for r in data["Summary"].iter_rows(values_only=True)]
        price = next((r[1] for r in S if r and str(r[0] or "") == "BID PRICE" and isinstance(r[1], (int, float))), None)
        item = next((str(r[0]) for r in S if r and str(r[0] or "").startswith("Bid item:")), "Bid item: base")
        return [(system_kind(item), item, price)] if price is not None else []
    if fmt == "tradesmen":
        sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "metrics"))
        import bid_metrics as bm
        _, g = bm.load(path)
        return [("base", "Tradesmen export", g.get("bid_price"))]
    return []


# ---- the coded tests (each returns a list of misses) ------------------------------------------------------
def t19(bid, items, fmt):
    miss = []
    base = [t for k, _, t in items if k == "base"]
    if not base:
        return None
    if round(base[0]) != int(round(float(bid["bid"]["base_bid"]))):
        miss.append(f"base bid ${float(bid['bid']['base_bid']):,.0f} is not the estimate total ${base[0]:,.2f} "
                    f"rounded to the dollar (${round(base[0]):,})")
    alts = [(k, ti, t) for k, ti, t in items if k.startswith("alternate")]
    if fmt == "lines" or alts:
        ba = bid["bid"].get("alternates") or []
        if fmt == "lines" and len(alts) != len(ba):
            miss.append(f"the estimate has {len(alts)} alternate(s), the bid JSON has {len(ba)}")
        for i, ((k, ti, t), a) in enumerate(zip(alts, ba), 1):
            if round(t) != int(round(float(a.get("amount") or 0))):
                miss.append(f"alternate {i} ${float(a.get('amount') or 0):,.0f} is not its estimate total ${t:,.2f} "
                            f"rounded to the dollar (${round(t):,})")
    return miss


def t30(bid, items, fmt):
    miss = []
    kinds = [k for k, _, _ in items if k.startswith("alternate")]
    for i, a in enumerate(bid["bid"].get("alternates") or [], 1):
        txt = f"{a.get('title', '')} {a.get('add', '')} {a.get('qualify', '')}"
        swap = bool(str(a.get("delete") or "").strip()) or (i <= len(kinds) and kinds[i - 1] == "alternate_in_lieu")
        if swap:
            if not re.search(r"in\s+lieu\s+of\s+the\s+base\s+bid", txt, re.I) or not re.search(r"not\s+an\s+add", txt, re.I):
                miss.append(f"alternate {i} changes the base scope but does not say "
                            "\"Total price in lieu of the Base Bid (not an add)\"")
            if float(a.get("amount") or 0) <= 0:
                miss.append(f"alternate {i} changes the base scope: show its full total, not a difference")
        if i <= len(kinds) and kinds[i - 1] == "alternate_add" and re.search(r"in\s+lieu", txt, re.I):
            miss.append(f"alternate {i} is priced as an add but its text says in lieu")
    return miss


def t33(bid, lines_doc):
    miss = []
    texts = [("inclusion", s) for s in (bid.get("scope") or {}).get("inclusions", [])]
    for i, a in enumerate(bid["bid"].get("alternates") or [], 1):
        texts.append((f"alternate {i}", f"{a.get('title', '')} {a.get('add', '')}"))
    if lines_doc:
        for it in lines_doc["bid_items"]:
            for w in it.get("walls", []):
                if w["material"].startswith("cmu"):
                    texts.append((f"{it['id']} wall", w["label"]))
            for ln in it["lines"]:
                if ln.get("class") == "CMU":
                    texts.append((f"{it['id']} line", ln["name"]))
    for where, s in texts:
        if LIGHT.search(s) and re.search(r"cmu|block|concrete masonry", s, re.I) or (where.endswith(("wall", "line")) and LIGHT.search(s)):
            miss.append(f"{where} names lightweight CMU: {s[:90]!r} (price normal weight)")
        if HEAVY.search(s) and (re.search(r"cmu|block|concrete masonry", s, re.I) or where.endswith(("wall", "line"))):
            miss.append(f"{where} names heavyweight CMU: {s[:90]!r} (only when the spec calls for it, with David's note)")
    return miss


def t20_32(d):
    miss20, miss32 = [], []
    for it in d["bid_items"]:
        for ln in it["lines"]:
            c, u, p = ln["class"], str(ln["uom"]).upper(), ln.get("package")
            if c in ("EQ", "JOB", "FEE") or FEE.search(ln["name"]) or not (ln.get("mat_unit") or 0):
                continue
            tag = f"{it['id']}: {ln['name']}"
            if c == "WIR":
                if p != 500:
                    miss32.append(f"{tag}: joint reinforcement must be 500 LF bundles (package 500, got {p})")
                continue
            if c == "CMU" and u in ("EA", "PCS", "PIECES"):
                if not BY_PIECE.search(ln["name"]) and not (p and p >= 30):
                    miss32.append(f"{tag}: CMU must round up to full pallets (package = units per pallet, got {p})")
                continue
            if c == "BRI" and u in ("EA", "PCS", "PIECES", "M"):
                if not p or (u != "M" and p % 500):
                    miss20.append(f"{tag}: brick rounds up to the next 500 (package 500, got {p})")
                continue
            if (u in PACKAGED_UOM or c in ("RES",)) and not p:
                miss20.append(f"{tag}: bought by the {u.lower()}, so round up to a whole package (no package set)")
    return miss20, miss32


def t22(d, pb_path):
    miss = []
    book = []
    if pb_path:
        with open(pb_path, newline="", encoding="utf-8") as f:
            book = list(csv.DictReader(f))
    for it in d["bid_items"]:
        for ln in it["lines"]:
            if not ACCESSORY.search(ln["name"]) or not (ln.get("mat_unit") or 0):
                continue
            tag = f"{it['id']}: {ln['name']}"
            pr = ln.get("price_book") or {}
            if pr.get("supplier") != "Texas Stucco Supply":
                miss.append(f"{tag}: veneer accessory not priced from a Texas Stucco Supply Price Book line")
                continue
            if abs(float(pr.get("price") or 0) - float(ln["mat_unit"])) > 0.005 * max(1.0, float(ln["mat_unit"])):
                miss.append(f"{tag}: unit price ${ln['mat_unit']} is not the Price Book price ${pr.get('price')}")
                continue
            if not book:
                miss.append(f"{tag}: no Price Book given to confirm the line (--price-book)")
                continue
            hit = [b for b in book if b.get("supplier") == "Texas Stucco Supply" and b.get("product", "").strip().lower() == str(pr.get("item", "")).strip().lower()
                   and abs(float(b.get("unit_price") or 0) - float(pr["price"])) <= 0.005 * max(1.0, float(pr["price"]))]
            if not hit:
                miss.append(f"{tag}: Price Book has no Texas Stucco Supply line {pr.get('item')!r} at ${pr.get('price')}")
    return miss


def t27(d):
    miss = []
    for it in d["bid_items"]:
        cmu = sum(float(w["sf"]) for w in it.get("walls", []) if w["material"].startswith("cmu"))
        ven = sum(float(w["sf"]) for w in it.get("walls", []) if w["material"] in ("brick", "stone", "cast_stone"))
        small_cmu, small_ven = 0 < cmu < 1000, 0 < ven < 1000
        for ln in it["lines"]:
            if ln["class"] not in ("MOR", "GRC"):
                continue
            veneer = ln["class"] == "MOR" and re.search(r"type\s*n|stone|brick|veneer|pcln", ln["name"], re.I)
            small = small_ven if veneer else small_cmu
            if small and not (str(ln["uom"]).upper() == "BAG" and ln.get("bag_lb") == 80):
                what = "brick/stone" if veneer else "CMU"
                miss.append(f"{it['id']}: {ln['name']}: {what} under 1,000 SF ({ven if veneer else cmu:,.0f} SF) "
                            "must be 80 lb bags (uom BAG, bag_lb 80)")
    return miss


# ---- the check --------------------------------------------------------------------------------------------
def run(bid_path, rules_path, estimates, price_book=None):
    with open(bid_path, encoding="utf-8") as f:
        bid = json.load(f)
    rules = read_rules(rules_path)
    res = {"kind": "fb-rules-check/1", "tool": f"print kit checks/rules_check.py v{VERSION}",
           "learned_rules_sha256": sha256(rules_path), "estimates": [], "coded": [], "checklist": [],
           "missing_answers": [], "failures": [], "overridden": []}
    if not estimates:
        res["failures"].append("no estimate given: a proposal needs the estimate whose price goes on it")
        return res
    items, lines_doc, fmts = [], None, set()
    for e in estimates:
        fmt, data = estimate_format(e)
        res["estimates"].append({"file": os.path.basename(e), "sha256": sha256(e), "format": fmt})
        if fmt == "unknown":
            res["failures"].append(f"{os.path.basename(e)} is not a format the Bid Check can read (Tradesmen .xml, "
                                   "system Estimate .xlsx, India workbook .xlsx, Estimate Lines .json). Build the price "
                                   "with metrics/chat_estimate.py (System Rules A36)")
            continue
        fmts.add(fmt)
        items += estimate_items(fmt, data, e)
        if fmt == "lines":
            with open(e, encoding="utf-8") as f:
                lines_doc = json.load(f)
    fmt = "lines" if lines_doc else (next(iter(fmts)) if len(fmts) == 1 else "mixed")
    over = bid.get("rule_overrides") or {}
    tests = {19: lambda: t19(bid, items, fmt), 30: lambda: t30(bid, items, fmt), 33: lambda: t33(bid, lines_doc)}
    if lines_doc:
        m20, m32 = t20_32(lines_doc)
        tests.update({20: lambda: m20, 32: lambda: m32, 22: lambda: t22(lines_doc, price_book), 27: lambda: t27(lines_doc)})
    if fmt == "tradesmen" and bid["bid"].get("alternates"):
        tests.pop(19)            # alternates sit in Misc lines of the export (Nov 3 convention): code cannot unwind them
    answers = bid.get("rules_answers") or {}
    for n, txt in sorted(rules.items()):
        key = f"LR {n}"
        if n in CODED and n in tests:
            miss = tests[n]()
            if miss is None:
                tests.pop(n)
            else:
                ov = str(over.get(key) or "").strip()
                if miss and ov and re.search(r"\bDavid\b", ov):
                    res["coded"].append({"rule": key, "status": "overridden", "override": ov, "misses": miss})
                    res["overridden"].append(f"{key}: {ov}")
                    continue
                res["coded"].append({"rule": key, "status": "fail" if miss else "pass", "misses": miss})
                res["failures"] += [f"{key}: {m}" for m in miss]
                continue
        note = f"code cannot test this on a {fmt} estimate" if n in CODED else ""
        a = answers.get(key, "")
        ok = bool(ANSWER.match(str(a)))
        res["checklist"].append({"rule": key, "text": txt, "answer": a, "answered": ok, "note": note})
        if not ok:
            res["missing_answers"].append(key)
    res["ok"] = not res["failures"] and not res["missing_answers"]
    return res


def report(res):
    out = []
    for c in res["coded"]:
        mark = {"pass": "✓", "fail": "✗ STOP", "overridden": "↷ overridden"}[c["status"]]
        out.append(f"{mark} {c['rule']}" + (f" — {c['override']}" if c.get("override") else ""))
        out += [f"    - {m}" for m in c["misses"] if c["status"] == "fail"]
    miss = [c for c in res["checklist"] if not c["answered"]]
    out.append(f"Checklist: {len(res['checklist']) - len(miss)} of {len(res['checklist'])} answered.")
    for c in miss:
        out.append(f"  ? {c['rule']}. {c['text']}" + (f"  [{c['note']}]" if c["note"] else ""))
    for f in res["failures"]:
        if not re.match(r"LR \d+:", f):
            out.append(f"✗ STOP {f}")
    out.append("RESULT: PASS" if res["ok"] else ("RESULT: STOP" if res["failures"] else "RESULT: ANSWER THE CHECKLIST"))
    return "\n".join(out)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    h = sub.add_parser("hash"); h.add_argument("rules")
    c = sub.add_parser("checklist"); c.add_argument("rules"); c.add_argument("--estimate", action="append", default=[])
    k = sub.add_parser("check"); k.add_argument("bid"); k.add_argument("rules")
    k.add_argument("--estimate", action="append", default=[]); k.add_argument("--price-book", default="")
    k.add_argument("--json", default="")
    a = ap.parse_args()
    if a.cmd == "hash":
        print(sha256(a.rules)); return
    if a.cmd == "checklist":
        fmt = estimate_format(a.estimate[0])[0] if a.estimate else "lines"
        coded = CODED if fmt == "lines" else {19, 30, 33}
        for n, txt in sorted(read_rules(a.rules).items()):
            print(f"{'[code] ' if n in coded else ''}LR {n}. {txt}")
        return
    res = run(a.bid, a.rules, a.estimate, a.price_book or None)
    if a.json:
        json.dump(res, open(a.json, "w", encoding="utf-8"), indent=1, ensure_ascii=False)
    print(report(res))
    sys.exit(0 if res["ok"] else (1 if res["failures"] else 2))


if __name__ == "__main__":
    main()
