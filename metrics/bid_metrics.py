"""Turn an estimating export (Excel 2003 XML: sheets Material + Grand Totals) into one bid-metrics row.

    python3 metrics/bid_metrics.py <export.XML | compact.json> <cost_map.csv> [--project NAME] [--bid-id ID] [--json]
    python3 metrics/bid_metrics.py <export.XML> - --compact      # export -> compact JSON

Buckets labor/material by unit type using the cost map, spreads support items (grout, rebar, mortar,
anchors, flashing...) onto the units they serve, loads labor and material to selling price using the
export's own burden, tax and OH&P, and reconciles the bucketed total to the export's bid price.
"""
import argparse, csv, json, os, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import units as U
import xml.etree.ElementTree as ET

SS = "urn:schemas-microsoft-com:office:spreadsheet"
STD_WAGES = {"Bricklayer": 30.0, "Forman": 65.0, "Labor": 20.0, "Operator": 27.0}   # $/hr, the house standard
UNIT_TYPES = ["cmu_gray", "cmu_arch", "brick", "stone", "cast_stone"]
OTHER = ["insulation", "scaffold", "other_items"]


def sheets(path):
    try:
        root = ET.parse(path).getroot()
    except ET.ParseError:
        # Some exports carry a stray Windows-1252 byte in free-text notes ("Hotel – Waco"); the numbers are
        # unaffected, so read those bytes as cp1252 and parse the text.
        raw = open(path, "rb").read()
        text = "".join(ch if not 0xDC80 <= ord(ch) <= 0xDCFF else bytes([ord(ch) - 0xDC00]).decode("cp1252", "replace")
                       for ch in raw.decode("utf-8", errors="surrogateescape"))
        text = re.sub(r"^<\?xml[^>]*\?>", "", text.lstrip("\ufeff"))
        root = ET.fromstring(text)
    out = {}
    for ws in root.findall(f"{{{SS}}}Worksheet"):
        rows = []
        for r in ws.iter(f"{{{SS}}}Row"):
            row, ci = [], 0
            for c in r.findall(f"{{{SS}}}Cell"):
                idx = c.get(f"{{{SS}}}Index")
                if idx:
                    ci = int(idx) - 1
                while len(row) < ci:
                    row.append("")
                d = c.find(f"{{{SS}}}Data")
                row.append(d.text if d is not None and d.text else "")
                ci += 1
            rows.append(row)
        out[ws.get(f"{{{SS}}}Name")] = rows
    return out


def num(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return 0.0


def load_map(path):
    rules = []
    with open(path, newline="", encoding="utf-8") as f:
        for r in csv.DictReader(f):
            rules.append((r["class"].strip(), re.compile(r["pattern"], re.I), r["bucket"].strip()))
    return rules


def bucket_for(rules, cls, mid, desc):
    text = f"{mid} {desc}"
    for c, pat, b in rules:
        if c == cls and pat.search(text):
            return b
    return None


def material_rows(wb):
    """Material-sheet line items. A 'by wall' export carries a wall name row before each wall's lines."""
    rows, wall = [], ""
    for r in wb["Material"]:
        cells = [c.strip() for c in r if c and c.strip()]
        if len(cells) == 1 and cells[0] not in ("Lay-Rate", "Labor", "Material") and not num(cells[0]):
            wall = cells[0]
            continue
        if len(r) > 17 and r[1] and r[1] != "Class" and (num(r[4]) or num(r[16]) or num(r[12])):
            rows.append(dict(cls=r[1].strip(), id=r[2].strip(), desc=r[3].strip(), amount=num(r[4]), units=r[5],
                             qty=num(r[6]), qty_units=r[7], labor=num(r[12]), material=num(r[16]), mandays=num(r[17]),
                             wall=wall))
    return rows


def grand_totals(wb):
    g = {"misc_items": {}}
    for r in wb["Grand Totals"]:
        cells = [c.strip() for c in r]
        label = next((c for c in cells if c), "")
        if label == "Material Costs":
            g["material"] = num(cells[4] if len(cells) > 4 else 0) or num(next((c for c in cells[1:] if num(c)), 0))
        elif label == "Misc. Taxable Costs":
            g["misc_taxable"] = num(next((c for c in cells[1:] if num(c)), 0))
        elif label == "Tax":
            # Row is: label, rate, tax amount, OH %, profit %. Read the rate by position:
            # a 0% rate (tax-exempt bid) must not fall through to the OH % cell.
            after = cells[cells.index("Tax") + 1:]
            first = next((c for c in after if c != ""), "0")
            g["tax_rate"] = num(first)
        elif label.startswith("Material + Misc"):
            vals = [num(c) for c in cells if num(c)]
            g["mat_cost_tax"], g["mat_oh"], g["mat_profit"], g["mat_ohp"], g["mat_total"] = vals[:5]
        elif label == "Base":
            vals = [num(c) for c in cells if num(c)]
            g["crew_base"] = vals[-1] if vals else 0
        elif label == "Crew Labor Cost":
            vals = [num(c) for c in cells if num(c)]
            g["crew_cost"], g["crew_oh"], g["crew_profit"], g["crew_ohp"], g["crew_total"] = vals[:5]
        elif label == "Equipment":
            vals = [num(c) for c in cells if num(c)]
            g["equip_total"] = vals[4] if len(vals) > 4 else (vals[-2] if len(vals) > 1 else 0)
            g["equip_cost"] = vals[0] if len(vals) > 4 else None
        elif label == "Misc. Sub-Total":
            vals = [num(c) for c in cells if num(c)]
            g["misc_total"] = vals[4] if len(vals) > 4 else (vals[-2] if len(vals) > 1 else 0)
        elif label == "Subbed Out":
            vals = [num(c) for c in cells if num(c)]
            g["sub_total"] = vals[4] if len(vals) > 4 else 0
        elif label == "Cleaning Cost":
            vals = [num(c) for c in cells if num(c)]
            g["clean_total"] = vals[-2] if len(vals) > 1 else 0
        elif label == "Percent of Cost":
            vals = [num(c) for c in cells if num(c)]
            g["oh_pct"], g["profit_pct"] = (vals + [0, 0])[:2]
        elif label == "Grand Totals":
            vals = [num(c) for c in cells if num(c)]
            g["bid_price"] = vals[-1] if vals else 0
        elif "Performance Bond" in " ".join(cells):
            g["bond_note"] = next(c for c in cells if "Performance Bond" in c)
    g["labor_base_total"] = g["material_sheet_total"] = 0.0
    for r in wb["Material"]:          # one "Totals:" row per wall in a by-wall export; sum them
        if len(r) > 16 and r[11].strip() == "Totals:":
            g["labor_base_total"] += num(r[12]); g["material_sheet_total"] += num(r[16])
    g["wages"], g["hours"] = {}, {}
    for r in wb.get("Crew Page", []):
        c = [x.strip() for x in r if x.strip()]
        if len(c) >= 7 and c[0] in STD_WAGES:
            g["wages"][c[0]] = round(num(c[-1]), 2)
            g["hours"][c[0]] = round(num(c[1]) or 0, 1)   # Crew Page "Totals by Labor ID" hours = the whole crew
    g["job_title"] = (wb["Grand Totals"][0] + [""] * 6)[4].strip()
    jn = [c for c in wb["Grand Totals"][0] if c.strip()]
    g["job_number"] = jn[-1] if jn else ""
    return g


COMPACT_ROW = ["cls", "id", "desc", "amount", "units", "qty", "qty_units", "labor", "material", "mandays", "wall"]
CHAT_WALL_ID = "-CHAT"      # id of a wall row made by chat_estimate.py ("12-CHAT"): the crew's laying labor
COMPACT_TOTALS = ["material", "misc_taxable", "tax_rate", "mat_total", "crew_total", "equip_total", "misc_total",
                  "sub_total", "clean_total", "oh_pct", "profit_pct", "bid_price", "labor_base_total", "crew_base",
                  "crew_cost", "equip_cost"]


def to_compact(path):
    """Export -> small JSON a run can transcribe or check: {job_title, job_number, rows:[[...]], totals:{...}}."""
    wb = sheets(path)
    g = grand_totals(wb)
    return {"job_title": g["job_title"], "job_number": g["job_number"],
            "rows": [[r[k] for k in COMPACT_ROW] for r in material_rows(wb)],
            "totals": {k: g.get(k, 0) for k in COMPACT_TOTALS}, "wages": g.get("wages", {}),
            "hours": g.get("hours", {})}


def load(path):
    if path.lower().endswith(".json"):
        c = json.load(open(path, encoding="utf-8"))
        rows = [dict(zip(COMPACT_ROW, r)) for r in c["rows"]]
        for r, src in zip(rows, c["rows"]):
            r.setdefault("wall", "")
            # 12th value (chat_estimate.py v1.2): the part of the row's labor paid by the hour (the crew).
            # Not there (Tradesmen, system, chat v1.1) = None: every labor dollar is treated as crew, as before.
            r["crew"] = num(src[11]) if len(src) > 11 else None
        for r in rows:
            for k in ("amount", "qty", "labor", "material", "mandays"):
                r[k] = num(r[k])
            r["qty_units"] = r.get("qty_units") or ""
        g = {k: num(c["totals"].get(k, 0)) for k in COMPACT_TOTALS}
        g["job_title"], g["job_number"] = c.get("job_title", ""), c.get("job_number", "")
        g["wages"] = {k: num(v) for k, v in c.get("wages", {}).items()}
        g["hours"] = {k: num(v) for k, v in c.get("hours", {}).items()}
        # chat_estimate.py v1.2: base wages of the crew lines only (what "hours" were paid). None when not given.
        g["crew_paid"] = num(c["crew_paid"]) if c.get("crew_paid") not in (None, "") else None
        return rows, g
    wb = sheets(path)
    return material_rows(wb), grand_totals(wb)


KINDS = U.KINDS
POOL_OVER = 1.15     # one size's own grout lines filling it more than 115% means the lines serve other sizes too


def qty_of(r):
    return r["qty"] or r["amount"]


def cmu_quantities(lines, keys):
    """Grout sacks, full-grout capacity and rebar LF onto CMU rows (Bid Metrics v2).

    lines: grout + rebar rows of one scope (the job, or one wall); keys: {(unit type, size, ...): sf} for CMU.
    A line labeled with a size ('3000# GROUT 8\" CMU') stays with that size, unless that size alone would read
    over 115% full: then the job's grout and rebar are pooled across every CMU size (GP City Hall: one 8" grout
    line served 8" and 6"). Unlabeled lines are always pooled. Grout spreads by capacity (so pooled sizes read the
    same fill), rebar by SF. Returns ({key: dict(grout_sacks, grout_cap, rebar_lf)}, pooled?)."""
    out = {k: dict(grout_sacks=0.0, grout_cap=0.0, rebar_lf=0.0) for k in keys}
    cap = {k: (U.capacity(k[1], sf * U.CMU_FACTOR) or 0.0) for k, sf in keys.items()}
    for k in keys:
        out[k]["grout_cap"] = cap[k]
    if not keys:
        return out, False
    sizes = {k[1] for k in keys}
    lab = lambda r: U.cmu_size(f'{r["desc"]} {r["id"]}')
    unit = lambda r: str(r.get("qty_units") or r.get("units") or "").lower().replace(".", "").strip()
    # only volume lines count as grout (CY / sacks / bags): not mixers (days) or deliveries (each)
    grout = [r for r in lines if U.labor_kind(r["cls"], f'{r["id"]} {r["desc"]}') == "grout" and "clean" not in r["desc"].lower()
             and re.match(r"(cy|cbc|cubic|yd|sack|bag)", unit(r))]
    # only rebar measured in feet (India prices rebar in TONS without a bar size: LF/SF stays blank)
    rebar = [r for r in lines if U.labor_kind(r["cls"], f'{r["id"]} {r["desc"]}') == "rebar" and r["cls"] != "RES"
             and re.match(r"(lin|lf)", unit(r))]
    for k in keys:
        if not grout:
            out[k].pop("grout_sacks"); out[k].pop("grout_cap")
        if not rebar:
            out[k].pop("rebar_lf")
    pooled = False
    for s in sizes:
        own = sum(qty_of(r) for r in grout if lab(r) == s)
        c = sum(cap[k] for k in keys if k[1] == s)
        if own and (not c or own / c > POOL_OVER):
            pooled = True

    def put(items, field, weight, targets):
        tot = sum(weight[k] for k in targets)
        if not tot or not items:
            return
        q = sum(qty_of(r) for r in items)
        for k in targets:
            out[k][field] += q * weight[k] / tot

    allk, sfw = list(keys), dict(keys)
    if pooled:
        put(grout, "grout_sacks", cap, allk); put(rebar, "rebar_lf", sfw, allk)
    else:
        for items, field, w in ((grout, "grout_sacks", cap), (rebar, "rebar_lf", sfw)):
            loose = [r for r in items if lab(r) not in sizes]
            put(loose, field, w, allk)
            for s in sizes:
                put([r for r in items if lab(r) == s], field, w, [k for k in keys if k[1] == s])
    return out, pooled


def compute(path, map_path, project="", bid_id="", wall_grout=None, source="tradesmen"):
    rules = load_map(map_path)
    rows, g = load(path)
    B = {b: dict(sf=0.0, pieces=0.0, labor=0.0, material=0.0, mandays=0.0, **{f"labor_{k}": 0.0 for k in KINDS})
         for b in UNIT_TYPES + OTHER}
    for r in rows:
        r["kind"] = U.labor_kind(r["cls"], f'{r["id"]} {r["desc"]}')
        if source == "chat" and str(r["id"]).endswith(CHAT_WALL_ID):
            # One row per wall from chat_estimate.py: the crew's laying labor. Its text is the wall label David
            # gave ("2-#5 at 24 in.", "grouted solid"), which must not turn the laying crew into rebar or grout labor.
            r["kind"] = "lay"
    crew_split = source == "chat" and bool(g.get("crew_paid"))     # chat v1.2: crew dollars are known for each row
    D = {b: {} for b in UNIT_TYPES}      # direct line items per unit type and size (Bid Metrics Units)
    support = {"cmu": [], "veneer": [], "colored_mortar": [], "all": []}
    for r in rows:
        b = bucket_for(rules, r["cls"], r["id"], r["desc"]) or "other_items"
        if b in B:
            x = B[b]
            if b in UNIT_TYPES:
                x["sf"] += r["amount"]
                x["pieces"] += r["qty"] if r["qty_units"].lower().startswith("piece") else 0
                sz = U.size_of(b, f'{r["id"]} {r["desc"]}')
                d = D[b].setdefault(sz, dict(sf=0.0, labor=0.0, material=0.0, mandays=0.0, crew=0.0,
                                             **{f"labor_{k}": 0.0 for k in KINDS}))
                d["sf"] += r["amount"]; d["labor"] += r["labor"]; d["material"] += r["material"]; d["mandays"] += r["mandays"]
                d[f'labor_{r["kind"]}'] += r["labor"]
                d["crew"] += r.get("crew") or 0.0
            elif b == "insulation":
                x["sf"] += r["amount"]
            x["labor"] += r["labor"]; x["material"] += r["material"]; x["mandays"] += r["mandays"]
            x[f'labor_{r["kind"]}'] += r["labor"]
        else:  # support:<target>
            support.setdefault(b.split(":", 1)[1], []).append(r)

    def spread(items, targets):
        weights = {t: B[t]["sf"] for t in targets if B[t]["sf"] > 0}
        tot = sum(weights.values())
        if not tot:
            weights = {"other_items": 1.0}; tot = 1.0
        for r in items:
            for t, w in weights.items():
                B[t]["labor"] += r["labor"] * w / tot
                B[t]["material"] += r["material"] * w / tot
                B[t]["mandays"] += r["mandays"] * w / tot
                B[t][f'labor_{r["kind"]}'] += r["labor"] * w / tot

    spread(support.get("cmu", []), ["cmu_gray", "cmu_arch"])
    spread(support.get("veneer", []), ["brick", "stone", "cast_stone"])
    veneer_present = any(B[t]["sf"] > 0 for t in ("brick", "stone", "cast_stone"))
    spread(support.get("colored_mortar", []), ["brick", "stone", "cast_stone"] if veneer_present else ["cmu_arch", "cmu_gray"])
    spread(support.get("all", []), UNIT_TYPES)
    # support:<unit type> — e.g. a cleaning crew named for its material: labor/material onto that unit type
    # (no SF), or the sister type when the job has none of it.
    fam = {"cmu_gray": ["cmu_gray", "cmu_arch"], "cmu_arch": ["cmu_arch", "cmu_gray"],
           "brick": ["brick", "stone", "cast_stone"], "stone": ["stone", "brick", "cast_stone"],
           "cast_stone": ["cast_stone", "stone", "brick"]}
    for u in UNIT_TYPES:
        if support.get(u):
            tgt = next((t for t in fam[u] if B[t]["sf"] > 0), None)
            spread(support[u], [tgt] if tgt else [])

    lab_sum = sum(r["labor"] for r in rows)
    mat_sum = sum(r["material"] for r in rows)
    labor_factor = g.get("crew_total", 0) / lab_sum if lab_sum else 0          # base labor -> burdened + OH&P
    # The price carries Crew Page labor, not the sum of item labor. Priced labor = item labor scaled to the
    # Crew Page base wage, so labor $/SF reflects what is actually in the bid.
    crew_ratio = g["crew_base"] / lab_sum if lab_sum and g.get("crew_base") else 1.0
    mat_factor = (g.get("mat_total", 0) * (g.get("material", mat_sum) / (g.get("material", mat_sum) + g.get("misc_taxable", 0)))) / mat_sum if mat_sum else 0
    misc_taxable_sell = g.get("mat_total", 0) - mat_sum * mat_factor

    row = {"bid_id": bid_id, "project": project or g["job_title"], "job_number": g["job_number"], "source": source,
           "bid_price": round(g.get("bid_price", 0)), "oh_pct": g.get("oh_pct", 0), "profit_pct": g.get("profit_pct", 0),
           "tax_rate": g.get("tax_rate", 0), "labor_load_factor": round(labor_factor, 4), "material_load_factor": round(mat_factor, 4),
           "equipment_sell": round(g.get("equip_total", 0)), "misc_sell": round(g.get("misc_total", 0) + misc_taxable_sell),
           "subs_sell": round(g.get("sub_total", 0)), "cleaning_sell": round(g.get("clean_total", 0))}
    sold = 0.0
    for b in UNIT_TYPES + OTHER:
        x = B[b]
        lab_sell, mat_sell = x["labor"] * labor_factor, x["material"] * mat_factor
        sold += lab_sell + mat_sell
        row[f"{b}_sf"] = round(x["sf"], 1)
        if b in UNIT_TYPES:
            row[f"{b}_pieces"] = round(x["pieces"])
        row[f"{b}_labor_base"] = round(x["labor"] * crew_ratio)
        row[f"{b}_labor_takeoff"] = round(x["labor"])
        row[f"{b}_material_base"] = round(x["material"])
        row[f"{b}_mandays"] = round(x["mandays"], 1)
        row[f"{b}_sell"] = round(lab_sell + mat_sell)
        if b in UNIT_TYPES and x["sf"] > 0:
            row[f"{b}_labor_per_sf"] = round(x["labor"] * crew_ratio / x["sf"], 2)
            row[f"{b}_labor_takeoff_per_sf"] = round(x["labor"] / x["sf"], 2)
            row[f"{b}_material_per_sf"] = round(x["material"] / x["sf"], 2)
            row[f"{b}_sell_per_sf"] = round((lab_sell + mat_sell) / x["sf"], 2)
            row[f"{b}_sf_per_manday"] = round(x["sf"] / x["mandays"], 1) if x["mandays"] else None
            if x["pieces"]:
                row[f"{b}_labor_per_piece"] = round(x["labor"] * crew_ratio / x["pieces"], 2)
                row[f"{b}_pieces_per_manday"] = round(x["pieces"] / x["mandays"], 1) if x["mandays"] else None
    total = sold + row["equipment_sell"] + row["misc_sell"] + row["subs_sell"] + row["cleaning_sell"]
    row["bucketed_total"] = round(total)
    row["crew_vs_takeoff_labor"] = round(crew_ratio, 3)
    w = g.get("wages", {})
    row["wages"] = " / ".join(f"{k} {w[k]:g}" for k in STD_WAGES if k in w)
    diffs = [w[k] / STD_WAGES[k] - 1 for k in STD_WAGES if w.get(k)]
    row["wages_vs_standard"] = round(sum(diffs) / len(diffs), 3) if diffs else None
    # Three checks catch a bad transcription or a misread export: rows sum to the sheet totals, and the
    # Grand Totals parts sum to the bid price. Buckets themselves always sum by construction.
    parts = sum(g.get(k, 0) for k in ("mat_total", "crew_total", "equip_total", "misc_total", "sub_total", "clean_total"))
    problems = []
    if abs(lab_sum - g.get("labor_base_total", lab_sum)) > 1:
        problems.append(f"labor rows {lab_sum:,.0f} vs sheet total {g['labor_base_total']:,.0f}")
    if abs(mat_sum - g.get("material", mat_sum)) > 1:
        problems.append(f"material rows {mat_sum:,.0f} vs Material Costs {g['material']:,.0f}")
    if abs(parts - g.get("bid_price", 0)) > 2:
        problems.append(f"Grand Totals parts {parts:,.0f} vs bid price {g.get('bid_price', 0):,.0f}")
    row["reconciles"] = "n" if problems else "y"
    row["reconcile_notes"] = "; ".join(problems)
    row["mandays_total"] = round(sum(r["mandays"] for r in rows), 1)   # production man-days (Tradesmen: production-mason days; system: same, plus task crews)
    # Whole-crew hours from the Crew Page (what job cost compares against: Vista hours are the whole crew)
    h = g.get("hours", {})
    for k, col in (("Bricklayer", "bricklayer"), ("Forman", "foreman"), ("Labor", "laborer"), ("Operator", "operator")):
        row[f"crew_hours_{col}"] = h.get(k) if h else None
    row["crew_hours"] = round(sum(v or 0 for v in h.values()), 1) if h else None
    # Before OH&P: crew labor with burden, and equipment (what a labor subcontract replaces)
    row["crew_cost"] = round(g["crew_cost"]) if g.get("crew_cost") else None
    row["equipment_cost"] = round(g["equip_cost"]) if g.get("equip_cost") else None
    row["wall_sf_total"] = round(sum(B[b]["sf"] for b in UNIT_TYPES), 1)
    row["sell_per_wall_sf"] = round(g.get("bid_price", 0) / row["wall_sf_total"], 2) if row["wall_sf_total"] else None
    unmapped = sorted({f'{r["cls"]}:{r["id"]}' for r in rows if bucket_for(rules, r["cls"], r["id"], r["desc"]) is None})
    row["unmapped_items"] = "; ".join(unmapped)
    # Bid Metrics Units: each unit type split by size. Direct lines go to their own size; support spread onto
    # the type (grout, rebar, joint reinforcement, flashing...) follows each size's SF share.
    raw = {}
    for b in UNIT_TYPES:
        dsum = {k: sum(d[k] for d in D[b].values()) for k in ("labor", "material", "mandays") + tuple(f"labor_{k}" for k in KINDS)}
        sup = {k: B[b][k] - dsum[k] for k in dsum}
        sft = sum(d["sf"] for d in D[b].values())
        for sz, d in D[b].items():
            sh = d["sf"] / sft if sft else 0
            lab = (d["labor"] + sup["labor"] * sh)
            mat = d["material"] + sup["material"] * sh
            raw[(b, sz)] = dict(sf=d["sf"], labor=lab * crew_ratio, material=mat, mandays=d["mandays"] + sup["mandays"] * sh,
                                sell=lab * labor_factor + mat * mat_factor,
                                **{f"labor_{k}": (d[f"labor_{k}"] + sup[f"labor_{k}"] * sh) * crew_ratio for k in KINDS})
            if crew_split:
                # Only the crew is paid by the hour. Item labor (grout, rebar, cleaning priced per unit) is not
                # priced again at the standard wages, and its hours count at the standard crew rate (units.hours_fields).
                raw[(b, sz)]["crew_labor"] = d["crew"] * crew_ratio
    q, pooled = cmu_quantities(rows, {k: v["sf"] for k, v in raw.items() if k[0].startswith("cmu") and v["sf"] > 0})
    for k, v in q.items():
        raw[k].update(v)
    qnote = "grout + rebar pooled across CMU sizes" if pooled else ""
    walls = sorted({r.get("wall", "") for r in rows} - {""})
    if walls:
        # By-wall export: each wall's support lines (grout, rebar, ...) stay on that wall's own units, and the
        # wall's grout (David's per-wall note) labels its CMU rows: (unit type, size, grout).
        wg = {k.strip().lower(): v for k, v in (wall_grout or {}).items()}
        raw = {}
        for w in walls:
            wr = [r for r in rows if r.get("wall") == w]
            Dw, sup = {}, {}
            for r in wr:
                b = bucket_for(rules, r["cls"], r["id"], r["desc"]) or "other_items"
                if b in UNIT_TYPES:
                    sz = U.size_of(b, f'{r["id"]} {r["desc"]}')
                    d = Dw.setdefault((b, sz), dict(sf=0.0, labor=0.0, material=0.0, mandays=0.0, **{f"labor_{k}": 0.0 for k in KINDS}))
                    d["sf"] += r["amount"]; d["labor"] += r["labor"]; d["material"] += r["material"]; d["mandays"] += r["mandays"]
                    d[f'labor_{r["kind"]}'] += r["labor"]
                elif b.startswith("support:"):
                    sup.setdefault(b.split(":", 1)[1], []).append(r)
            fam = {"cmu": ["cmu_gray", "cmu_arch"], "veneer": ["brick", "stone", "cast_stone"], "all": UNIT_TYPES,
                   "colored_mortar": ["brick", "stone", "cast_stone"]}
            for tgt, items in sup.items():
                targets = fam.get(tgt, [tgt])
                keys = [k for k in Dw if k[0] in targets and Dw[k]["sf"] > 0] or [k for k in Dw if Dw[k]["sf"] > 0]
                tot = sum(Dw[k]["sf"] for k in keys)
                for it in items:
                    for k in keys:
                        f = Dw[k]["sf"] / tot
                        Dw[k]["labor"] += it["labor"] * f; Dw[k]["material"] += it["material"] * f; Dw[k]["mandays"] += it["mandays"] * f
                        Dw[k][f'labor_{it["kind"]}'] += it["labor"] * f
            wgr = wg.get(w.strip().lower(), "unknown")      # not 'g': that name holds the export's totals
            qw, pw = cmu_quantities(wr, {k: d["sf"] for k, d in Dw.items() if k[0].startswith("cmu") and d["sf"] > 0})
            pooled = pooled or pw
            for (b, sz), d in Dw.items():
                key = (b, sz, wgr if b.startswith("cmu") else "n/a")
                x = raw.setdefault(key, dict(sf=0.0, labor=0.0, material=0.0, mandays=0.0, sell=0.0,
                                             **{f"labor_{k}": 0.0 for k in KINDS}))
                x["sf"] += d["sf"]; x["labor"] += d["labor"] * crew_ratio; x["material"] += d["material"]
                x["mandays"] += d["mandays"]; x["sell"] += d["labor"] * labor_factor + d["material"] * mat_factor
                for k in KINDS:
                    x[f"labor_{k}"] += d[f"labor_{k}"] * crew_ratio
                for f_, v in qw.get((b, sz), {}).items():
                    x[f_] = x.get(f_, 0.0) + v
        row["walls"] = len(walls)
        qnote = "grout + rebar pooled across CMU sizes (some walls)" if pooled else ""
    row["_units_raw"] = raw
    row["_qty_note"] = qnote
    # Conditions measured from the export (Bid Metrics v2). The Wall Conditions file can fill or override these.
    df = sum(r["qty"] or r["amount"] for r in rows if r["cls"].upper() == "DF")
    row["openings_per_100sf"] = round(100 * df / row["wall_sf_total"], 2) if row["wall_sf_total"] and df else None
    row["wages_bumped"] = ("y" if row["wages_vs_standard"] > 0.01 else "n") if row.get("wages_vs_standard") is not None else None
    row["_factors"] = (labor_factor / crew_ratio if crew_ratio else 0, mat_factor)
    if crew_split:
        if abs(sum(r.get("crew") or 0.0 for r in rows) - g["crew_paid"]) > 1:
            sys.exit("STOP: the compact JSON's crew dollars on the rows do not add up to crew_paid "
                     "(make it again with chat_estimate.py --compact)")
        row["_v2"] = v2_factors(g.get("hours", {}), g["crew_paid"], item_labor=True)
    else:
        row["_v2"] = v2_factors(g.get("hours", {}), g.get("crew_base"))
    row["labor_std_ratio"] = row["_v2"].get("std_ratio") or ""
    return row


def v2_factors(hours, crew_base, item_labor=False):
    """From the Crew Page: whole-crew hours per $ of base labor, and standard-wage labor / priced labor.
    Both come from the same hours, so a wage bump moves the dollars but not the hours (David, Nov 5 2026).
    hours: {Bricklayer, Forman, Labor, Operator: hours}; crew_base: Crew Page base wages $. {} when either is missing.
    item_labor (chat estimates, v1.2): crew_base is the crew lines only and the estimate also has labor priced per unit
    (grout, rebar, cleaning). Adds hours_per_std_dollar, so that labor counts hours at the standard crew rate, the
    same rule as for India's workbooks (india_metrics.py v2b)."""
    H = sum(v or 0 for v in (hours or {}).values())
    if not H or not crew_base:
        return {}
    std = sum((hours.get(k) or 0) * STD_WAGES[k] for k in STD_WAGES)
    f = {"hours_per_labor": H / crew_base, "std_ratio": round(std / crew_base, 4) if std else None}
    if item_labor:
        f["hours_per_std_dollar"] = H / std if std else 0.0
    return f


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("export"); ap.add_argument("cost_map")
    ap.add_argument("--project", default=""); ap.add_argument("--bid-id", default="")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--compact", action="store_true", help="print the export as compact JSON and exit")
    a = ap.parse_args()
    if a.compact:
        print(json.dumps(to_compact(a.export), separators=(",", ":"))); sys.exit()
    r = compute(a.export, a.cost_map, a.project, a.bid_id)
    r.pop("_units_raw", None); r.pop("_factors", None); r.pop("walls", None); r.pop("_qty_note", None); r.pop("_v2", None)
    if a.json:
        print(json.dumps(r, indent=1))
    else:
        w = csv.DictWriter(sys.stdout, fieldnames=list(r)); w.writeheader(); w.writerow(r)
