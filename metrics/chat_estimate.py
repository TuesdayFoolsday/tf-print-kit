"""Estimate Lines -> Estimate workbook + Bid Check compact JSON (System Rules A36, v1.89; David 2026-12-02).

A price built in a chat (for example India's takeoff corrected and priced again in /job) is written as one
"Estimate Lines" JSON file. This tool is the only way such a price becomes an Estimate:

    python3 metrics/chat_estimate.py <Estimate Lines.json> --xlsx <Estimate.xlsx>        # the workbook (working formulas)
    python3 metrics/chat_estimate.py <Estimate Lines.json> --compact <out.json> --item base   # for bid_check.py --source chat
    python3 metrics/chat_estimate.py <Estimate Lines.json> --totals                         # print each bid item's total

The Lines file is the estimate of record: the gates (render/gates.py) and the rules check hash it. The workbook is
its printout; its Summary carries the Lines file's SHA-256.

Lines file (format "fb-estimate-lines/1"):
  project, estimate_name, bid_date (YYYY-MM-DD), takeoff_source (who measured: "India takeoff ...", "Tradesmen ..."),
  tax ("included" | "exempt" | "excluded"), tax_rate, burden, hours_per_day,
  markups {general_conditions, overhead, profit},
  bid_items: [{
    id ("base", "alt1", ...), kind ("base" | "alternate_in_lieu" | "alternate_add" | "breakout"), title,
    crew_days, crew {foreman|bricklayer|laborer|operator: {count, wage}}, foreman_lays (true/false),
    walls: [{id, label, material (cmu_gray|cmu_arch|brick|stone|cast_stone), size, sf, grout, lay_days}],
    lines: [{name, class (Cost Map class: CMU BRI LIS CST GRC MOR REB RES WIR FEE SCA CLN ANC FLA DRI MN INR DF CON CLK,
             or EQ = equipment rent, JOB = mobilization / trucking / mock-up / fees),
             qty (a number, or "crew_days"), waste, package (whole package size, or null for a quantity that is
             not bought in packages: tons, SF, LS, days), min_qty, uom, bag_lb (80 or 3000 for BAG lines of mortar
             and grout), mat_unit, labor_unit, equip_unit, equip_taxed, wall (wall id, for unit material and unit
             cleaning), supplier, source, price_book {supplier, item, date, price}}]
  }]
Final quantity = max(min_qty, qty x (1 + waste) rounded UP to the package) when package is set, else qty x (1 + waste).
Cost (same as India's costing tab): material + tax, labor + burden, equipment + tax (equip_taxed lines);
general conditions on cost; overhead on cost + GC; profit on cost + GC + overhead.
Stops (exit 1, "STOP: ...") on a missing or wrong field. Never guesses.
"""
import argparse, hashlib, json, math, os, re, sys

VERSION = "1.2"
# v1.1 (David 2026-12-07, Lockheed B020; approved in chat): profit may go to 0.50 (specialty work such as
# Lockheed at 40%). General conditions and overhead stay at 0 to 0.30.
# v1.2 (found on Poly America Building 9, 2026-12-08; David 2026-12-13, 10:38 PM CT, chat: "ok" to fixing it; goes
# live only when David merges it): the compact JSON for the Bid Check names the CREW part of the labor. Before, it
# gave the crew's hours with ALL the labor dollars (crew + item labor on grout, rebar, cleaning lines), so labor at
# the standard wages read too low. Now, as for India's workbooks (india_metrics.py v2b): the hours and the
# standard-wage ratio are measured on the crew lines only ("crew_paid"), each row carries its crew dollars (12th
# value), and item labor is not priced again; its hours count at the standard crew rate. bid_metrics.py reads both.
# A wall row (id "<size>-CHAT") is always laying labor, whatever the wall label says. No price changes.
MARKUP_MAX = {"general_conditions": 0.30, "overhead": 0.30, "profit": 0.50}
FORMAT = "fb-estimate-lines/1"
UNIT_CLASSES = {"cmu_gray": "CMU", "cmu_arch": "CMU", "brick": "BRI", "stone": "LIS", "cast_stone": "CST"}
CLASSES = {"CMU", "BRI", "LIS", "CST", "GRC", "MOR", "REB", "RES", "WIR", "FEE", "SCA", "CLN", "ANC", "FLA", "DRI",
           "MN", "INR", "DF", "CON", "CLK", "EQ", "JOB", "SCR", "MES", "AIR", "GLB", "LIL"}
ROLES = ("foreman", "bricklayer", "laborer", "operator")
ROLE_KEY = {"foreman": "Forman", "bricklayer": "Bricklayer", "laborer": "Labor", "operator": "Operator"}
KINDS = {"base", "alternate_in_lieu", "alternate_add", "breakout"}
ARCH = re.compile(r"trenwyth|burnish|\bSF\b|split|ground|glaz|scored|ivany|color", re.I)   # Cost Map CMU -> cmu_arch


def stop(msg):
    raise SystemExit(f"STOP: {msg}")


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(1 << 16), b""):
            h.update(b)
    return h.hexdigest()


def num(x, what):
    if isinstance(x, bool) or not isinstance(x, (int, float)):
        stop(f"{what} must be a number (got {x!r}).")
    return float(x)


def load(path):
    try:
        with open(path, encoding="utf-8") as f:
            d = json.load(f)
    except (OSError, ValueError) as e:
        stop(f"cannot read {path}: {e}")
    if d.get("format") != FORMAT:
        stop(f"{os.path.basename(path)} is not an Estimate Lines file (format must be {FORMAT!r}).")
    for k in ("project", "estimate_name", "bid_date", "takeoff_source", "tax", "tax_rate", "burden", "hours_per_day",
              "markups", "bid_items"):
        if k not in d or d[k] in ("", None, []):
            stop(f"Estimate Lines has no {k!r}.")
    if d["tax"] not in ("included", "exempt", "excluded"):
        stop(f"tax must be included, exempt or excluded (got {d['tax']!r}).")
    for k in ("general_conditions", "overhead", "profit"):
        v = num(d["markups"].get(k), f"markups.{k}")
        hi = MARKUP_MAX[k]
        if not 0 <= v <= hi:
            stop(f"markups.{k} {v} is outside 0 to {hi:.2f}.")
    ids = set()
    for it in d["bid_items"]:
        if it.get("id") in ids or not it.get("id"):
            stop(f"bid item id {it.get('id')!r} is missing or used twice.")
        ids.add(it["id"])
        if it.get("kind") not in KINDS:
            stop(f"bid item {it['id']}: kind must be one of {sorted(KINDS)}.")
        if not it.get("title"):
            stop(f"bid item {it['id']} has no title.")
        num(it.get("crew_days"), f"{it['id']}.crew_days")
        crew = it.get("crew") or {}
        for r, c in crew.items():
            if r not in ROLES:
                stop(f"{it['id']}: unknown crew role {r!r} (use {', '.join(ROLES)}).")
            num(c.get("count"), f"{it['id']}.crew.{r}.count")
            w = num(c.get("wage"), f"{it['id']}.crew.{r}.wage")
            if not 10 <= w <= 100:
                stop(f"{it['id']}: {r} wage ${w}/hr is outside $10 to $100.")
        walls = {}
        for w in it.get("walls", []):
            if w.get("material") not in UNIT_CLASSES:
                stop(f"{it['id']} wall {w.get('id')!r}: material must be one of {sorted(UNIT_CLASSES)}.")
            for k in ("id", "label") + (() if w["material"] in ("stone", "cast_stone") else ("size",)):
                if w.get(k) in (None, ""):
                    stop(f"{it['id']} wall has no {k!r}.")
            num(w.get("sf"), f"{it['id']}.{w['id']}.sf"); num(w.get("lay_days"), f"{it['id']}.{w['id']}.lay_days")
            if w["material"] == "cmu_arch" and not ARCH.search(w["label"]):
                stop(f"{it['id']} wall {w['id']}: architectural CMU label must name the block (split face, burnished ...).")
            if w["material"] == "cmu_gray" and ARCH.search(w["label"]):
                stop(f"{it['id']} wall {w['id']}: label {w['label']!r} reads as architectural CMU but material is cmu_gray.")
            walls[w["id"]] = w
        if not it.get("lines"):
            stop(f"bid item {it['id']} has no lines.")
        for ln in it["lines"]:
            nm = ln.get("name") or stop(f"{it['id']}: a line has no name.")
            if ln.get("class") not in CLASSES:
                stop(f"{it['id']} line {nm!r}: class {ln.get('class')!r} is not a known class ({', '.join(sorted(CLASSES))}).")
            if ln.get("qty") != "crew_days":
                num(ln.get("qty"), f"line {nm!r} qty")
            for k in ("waste", "mat_unit", "labor_unit", "equip_unit"):
                ln.setdefault(k, 0)
                num(ln[k], f"line {nm!r} {k}")
            if not ln.get("uom"):
                stop(f"line {nm!r} has no uom.")
            if ln.get("package") is not None and (num(ln["package"], f"line {nm!r} package") <= 0):
                stop(f"line {nm!r}: package must be above 0.")
            if ln.get("wall") and ln["wall"] not in walls:
                stop(f"line {nm!r}: wall {ln['wall']!r} is not a wall of bid item {it['id']}.")
            if ln["class"] in ("MOR", "GRC") and str(ln["uom"]).upper() == "BAG" and ln.get("bag_lb") not in (80, 3000):
                stop(f"line {nm!r}: a BAG line of mortar or grout needs bag_lb 80 or 3000.")
            if ln["equip_unit"] and "equip_taxed" not in ln:
                stop(f"line {nm!r}: equipment price with no equip_taxed (true for rent, false for mobilization).")
    return d


def final_qty(ln, crew_days):
    q = crew_days if ln["qty"] == "crew_days" else float(ln["qty"])
    q = q * (1 + float(ln.get("waste") or 0))
    p = ln.get("package")
    if p:
        q = math.ceil(round(q / p, 9)) * p
    if ln.get("min_qty"):
        q = max(q, float(ln["min_qty"]))
    return q


def crew_lines(d, it):
    hrs = float(d["hours_per_day"])
    out = []
    for r in ROLES:
        c = (it.get("crew") or {}).get(r)
        if c and c["count"]:
            out.append({"name": f"{r.title()}s ({c['count']:g})" if r != "foreman" else f"Foreman ({c['count']:g})",
                        "class": "CREW", "role": r, "qty": "crew_days", "waste": 0, "uom": "DAYS", "mat_unit": 0,
                        "labor_unit": c["wage"] * hrs * c["count"], "equip_unit": 0,
                        "source": f"${c['wage']:g}/hr x {hrs:g} x {c['count']:g}"})
    return out


def price(d, it):
    """Every line with its final quantity and cost parts; the bid item's totals."""
    rate = float(d["tax_rate"]) if d["tax"] == "included" else 0.0
    bur = float(d["burden"])
    cd = float(it["crew_days"])
    rows = []
    for ln in list(it["lines"]) + crew_lines(d, it):
        fq = final_qty(ln, cd)
        mat = fq * (ln.get("mat_unit") or 0); lab = fq * (ln.get("labor_unit") or 0); eq = fq * (ln.get("equip_unit") or 0)
        rows.append(dict(ln, final=fq, mat=mat, mat_tax=mat * rate, lab=lab, burden=lab * bur, eq=eq,
                         eq_tax=eq * rate if ln.get("equip_taxed") else 0.0))
    sub = sum(r["mat"] + r["mat_tax"] + r["lab"] + r["burden"] + r["eq"] + r["eq_tax"] for r in rows)
    m = d["markups"]
    gc = sub * m["general_conditions"]; oh = (sub + gc) * m["overhead"]; pr = (sub + gc + oh) * m["profit"]
    return rows, dict(sub=sub, gc=gc, oh=oh, profit=pr, total=sub + gc + oh + pr)


def totals(d):
    return {it["id"]: price(d, it)[1]["total"] for it in d["bid_items"]}


# ---- workbook -----------------------------------------------------------------------------------------------
def write_xlsx(d, lines_path, out):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    blue, bold = Font(color="0000FF"), Font(bold=True)
    wb = Workbook()
    S = wb.active; S.title = "Summary"
    S["A1"] = f"{d['project']} | {d['estimate_name']}"; S["A1"].font = bold
    rate = d["tax_rate"] if d["tax"] == "included" else 0
    tabs = []
    for it in d["bid_items"]:
        title = re.sub(r"[\[\]:*?/\\]", "-", f"{it['id']} - {it['title']}")[:31]
        ws = wb.create_sheet(title); tabs.append((it, title))
        ws["A1"] = f"{d['project']} | {it['title']}"; ws["A1"].font = bold
        ws["A2"], ws["B2"], ws["C2"], ws["D2"], ws["E2"], ws["F2"] = "Sales tax", rate, "Labor burden", d["burden"], "Crew days", it["crew_days"]
        for c in ("B2", "D2", "F2"):
            ws[c].font = blue
        hdr = ["Item", "Qty", "Waste %", "Final Qty", "UOM", "Mat Unit", "Mat Tax", "Mat Subtotal", "Labor Unit", "Burden",
               "Labor Subtotal", "Equip Unit", "Equip Tax", "Equip Subtotal", "Source / note"]
        for i, h in enumerate(hdr):
            ws.cell(4, i + 1, h).font = bold
        r = 5
        for ln in list(it["lines"]) + crew_lines(d, it):
            q = "=$F$2" if ln["qty"] == "crew_days" else ln["qty"]
            p, mn = ln.get("package"), ln.get("min_qty")
            fq = f"=CEILING(B{r}*(1+C{r}),{p:g})" if p else f"=B{r}*(1+C{r})"
            if mn:
                fq = f"=MAX({mn:g},{fq[1:]})"
            vals = [ln["name"], q, ln.get("waste", 0), fq, ln["uom"], ln["mat_unit"] or None,
                    f"=F{r}*$B$2" if ln["mat_unit"] else None, f"=D{r}*(F{r}+G{r})" if ln["mat_unit"] else None,
                    ln["labor_unit"] or None, f"=I{r}*$D$2" if ln["labor_unit"] else None,
                    f"=D{r}*(I{r}+J{r})" if ln["labor_unit"] else None, ln["equip_unit"] or None,
                    (f"=L{r}*$B$2" if ln.get("equip_taxed") else 0) if ln["equip_unit"] else None,
                    f"=D{r}*(L{r}+M{r})" if ln["equip_unit"] else None,
                    "; ".join(x for x in (ln.get("class", ""), ln.get("supplier", ""), ln.get("source", "")) if x)]
            for i, v in enumerate(vals):
                if v is not None:
                    c = ws.cell(r, i + 1, v)
                    if i in (1, 2, 5, 8, 11) and not str(v).startswith("="):
                        c.font = blue
            r += 1
        last = r - 1; r += 1
        ws.cell(r, 1, "Column Totals").font = bold
        for col in "HKN":
            ws[f"{col}{r}"] = f"=SUM({col}5:{col}{last})"
        ct = r; r += 1
        ws.cell(r, 1, "Sub-Total"); ws[f"N{r}"] = f"=H{ct}+K{ct}+N{ct}"; sub = r; r += 1
        m = d["markups"]
        ws.cell(r, 1, "General Conditions"); ws[f"M{r}"] = m["general_conditions"]; ws[f"N{r}"] = f"=N{sub}*M{r}"; g = r; r += 1
        ws.cell(r, 1, "Overhead"); ws[f"M{r}"] = m["overhead"]; ws[f"N{r}"] = f"=(N{sub}+N{g})*M{r}"; o = r; r += 1
        ws.cell(r, 1, "Profit"); ws[f"M{r}"] = m["profit"]; ws[f"N{r}"] = f"=(N{sub}+N{g}+N{o})*M{r}"; p_ = r; r += 1
        ws.cell(r, 1, "Estimate Total").font = bold; ws[f"N{r}"] = f"=N{sub}+N{g}+N{o}+N{p_}"
        it["_total_cell"] = f"'{title}'!N{r}"
        ws.column_dimensions["A"].width = 52; ws.column_dimensions["O"].width = 60
    row = 3
    for it, title in tabs:
        lab = {"base": "Base Bid", "alternate_in_lieu": "Total price in lieu of the Base Bid",
               "alternate_add": "Add to the Base Bid", "breakout": "Included in the Base Bid"}[it["kind"]]
        S.cell(row, 1, f"{it['title']} ({lab}) — whole dollars"); S.cell(row, 2, f"=ROUND({it['_total_cell']},0)")
        S.cell(row, 3, "exact:"); S.cell(row, 4, f"={it['_total_cell']}")
        row += 1
    row += 1
    for k, v in (("Takeoff source", d["takeoff_source"]), ("Tax", d["tax"]),
                 ("Markups", "general conditions {general_conditions:.1%} · overhead {overhead:.0%} · profit {profit:.1%}".format(**d["markups"])),
                 ("Built by", f"print kit metrics/chat_estimate.py v{VERSION} (System Rules A36)"),
                 ("Estimate Lines file", os.path.basename(lines_path)),
                 ("Estimate Lines SHA-256", sha256(lines_path))):
        S.cell(row, 1, k); S.cell(row, 2, v); row += 1
    S.column_dimensions["A"].width = 60; S.column_dimensions["B"].width = 70
    for it in d["bid_items"]:
        it.pop("_total_cell", None)
    wb.save(out)


# ---- Bid Check compact JSON ---------------------------------------------------------------------------------
def compact(d, item_id, lines_path):
    it = next((x for x in d["bid_items"] if x["id"] == item_id), None) or stop(f"no bid item {item_id!r}.")
    if not it.get("walls"):
        stop(f"bid item {item_id} has no walls: the Bid Check needs the wall SF and lay days.")
    rows_p, T0 = price(d, it)
    rate = float(d["tax_rate"]) if d["tax"] == "included" else 0.0
    hrs = float(d["hours_per_day"]); cd = float(it["crew_days"])
    crew = [r for r in rows_p if r["class"] == "CREW"]
    crew_base = sum(r["lab"] for r in crew)
    lay_tot = sum(float(w["lay_days"]) for w in it["walls"])
    if not lay_tot:
        stop("the walls have no lay days.")
    masons = sum(c["count"] for r_, c in (it.get("crew") or {}).items() if r_ == "bricklayer")
    if it.get("foreman_lays"):
        masons += (it["crew"].get("foreman") or {}).get("count", 0)
    rows = []
    unit_of = {w["id"]: dict(lab=0.0, mat=0.0, pcs=0.0) for w in it["walls"]}
    for r in rows_p:
        if r["class"] in UNIT_CLASSES.values() and r.get("wall"):
            u = unit_of[r["wall"]]
            u["lab"] += r["lab"]; u["mat"] += r["mat"] + r["eq"]
            if str(r["uom"]).upper() in ("EA", "PCS", "PIECES") and r["mat_unit"]:
                u["pcs"] += r["final"]
        elif r["class"] in UNIT_CLASSES.values():
            stop(f"line {r['name']!r} is unit material ({r['class']}) with no wall.")
    for w in it["walls"]:
        share = float(w["lay_days"]) / lay_tot
        u = unit_of[w["id"]]
        cls = UNIT_CLASSES[w["material"]]
        desc = f'{w["size"]}" {w["label"]}' if w["material"].startswith("cmu") else w["label"]
        stone = w["material"] in ("stone", "cast_stone")
        rows.append([cls, f'{w["size"]}-CHAT', desc, float(w["sf"]), "SF", float(w["sf"]) if stone else u["pcs"],
                     "SF" if stone else "Pieces", crew_base * share + u["lab"], u["mat"], cd * masons * share, "",
                     crew_base * share])               # 12th value: the crew (paid by the hour) part of the labor
    for r in rows_p:
        c = r["class"]
        if c in ("CREW", "EQ", "JOB") or (c in UNIT_CLASSES.values() and r.get("wall")):
            continue
        q, qu = r["final"], str(r["uom"])
        if c == "GRC" and qu.upper() == "BAG":                 # grout volume in CY (an 80 lb bag = 1/42 CY)
            q, qu = (r["final"] / 42.0 if r.get("bag_lb") == 80 else r["final"] * r["bag_lb"] / 3000.0), "CbcYds"
        elif qu.upper() == "LF":
            qu = "LinFt"
        rows.append([c, r["name"][:24], r["name"], q, qu, q, qu, r["lab"], r["mat"] + r["eq"], 0, "", 0.0])   # item labor: no crew dollars
    mk = (1 + d["markups"]["general_conditions"]) * (1 + d["markups"]["overhead"]) * (1 + d["markups"]["profit"])
    matl = [r for r in rows_p if r["class"] not in ("CREW", "EQ", "JOB")]
    material = sum(r["mat"] + r["eq"] for r in matl); mtax = sum(r["mat_tax"] + r["eq_tax"] for r in matl)
    labor_cost = sum(r["lab"] + r["burden"] for r in rows_p)
    eqp = sum(r["mat"] + r["mat_tax"] + r["eq"] + r["eq_tax"] for r in rows_p if r["class"] == "EQ")
    job = sum(r["mat"] + r["mat_tax"] + r["eq"] + r["eq_tax"] for r in rows_p if r["class"] == "JOB")
    labor_base = sum(r["lab"] for r in rows_p)
    if abs(sum(x[7] for x in rows) - labor_base) > 0.01 or abs(sum(x[8] for x in rows) - material) > 0.01:
        stop("internal: compact rows do not carry every labor and material dollar.")
    if abs(sum(x[11] for x in rows) - crew_base) > 0.01:
        stop("internal: compact rows do not carry every crew dollar.")
    T = {"material": material, "misc_taxable": 0, "tax_rate": rate, "mat_total": (material + mtax) * mk,
         "crew_total": labor_cost * mk, "equip_total": eqp * mk, "misc_total": job * mk, "sub_total": 0, "clean_total": 0,
         "oh_pct": d["markups"]["overhead"], "profit_pct": round(d["markups"]["profit"] * (1 + d["markups"]["overhead"]), 4),
         "bid_price": T0["total"], "labor_base_total": labor_base, "crew_base": labor_base, "crew_cost": labor_cost,
         "equip_cost": eqp}
    parts = T["mat_total"] + T["crew_total"] + T["equip_total"] + T["misc_total"]
    if abs(parts - T["bid_price"]) > 0.5:
        stop(f"internal: parts {parts:,.2f} do not add up to the price {T['bid_price']:,.2f}.")
    W = {ROLE_KEY[r_]: float(c["wage"]) for r_, c in (it.get("crew") or {}).items() if c["count"]}
    H = {ROLE_KEY[r_]: cd * c["count"] * hrs for r_, c in (it.get("crew") or {}).items() if c["count"]}
    detail = (f"chat estimate {os.path.basename(lines_path)} (sha256 {sha256(lines_path)[:12]}), bid item {it['id']}: "
              f"{it['title']}; takeoff: {d['takeoff_source']}; chat_estimate.py v{VERSION}")
    return {"job_title": d["project"], "job_number": "",
            "rows": [[round(x, 4) if isinstance(x, float) else x for x in r] for r in rows],
            "totals": {k: round(v, 4) if isinstance(v, float) else v for k, v in T.items()},
            "wages": W, "hours": {k: round(v, 1) for k, v in H.items()},
            "crew_paid": round(crew_base, 4),          # base wages of the crew lines only: what "hours" were paid
            "source": "chat", "chat_estimate_version": VERSION, "bid_item": it["id"],
            "estimate_sha256": sha256(lines_path), "source_detail": detail}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("lines")
    ap.add_argument("--xlsx"); ap.add_argument("--compact"); ap.add_argument("--item", default="base")
    ap.add_argument("--totals", action="store_true")
    a = ap.parse_args()
    d = load(a.lines)
    if a.totals or not (a.xlsx or a.compact):
        for it in d["bid_items"]:
            t = price(d, it)[1]
            print(f"{it['id']}: {it['title']} — total ${t['total']:,.2f} (whole dollars ${round(t['total']):,})")
    if a.xlsx:
        if os.path.exists(a.xlsx):
            stop(f"{a.xlsx} exists. An Estimate is never written over: use a new name (<date> <HHMM> CT).")
        write_xlsx(d, a.lines, a.xlsx)
        print(f"written: {a.xlsx}")
    if a.compact:
        c = compact(d, a.item, a.lines)
        json.dump(c, open(a.compact, "w", encoding="utf-8"), indent=1, ensure_ascii=False)
        print(f"written: {a.compact} ({len(c['rows'])} lines, bid ${c['totals']['bid_price']:,.2f})")


if __name__ == "__main__":
    main()
