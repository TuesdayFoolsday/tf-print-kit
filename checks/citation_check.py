#!/usr/bin/env python3
"""Citation check for a Pre-read (Bid Room build; System Rules A40, Takeoff Rules section 10; David 2026-12-18).

Is each quoted spec source really on the PDF page it cites? The quote is found by a text match on the text of that one
page (letters and digits only, case and punctuation ignored).

    python3 checks/citation_check.py <folder>

<folder> holds:
  citations.json   [{"id": "C1", "doc": "spec", "page": 151, "quote": "Substitutions: Not Permitted"}, ...]
  pages/<doc>-<page>.txt   the text of that ONE page (Microsoft connector read_resource with startPage = endPage =
                           the page; a range read has no page marks, so read one page for each source)
Output: one line per source: VERIFIED, NOT ON THIS PAGE, or NO PAGE TEXT, then "<n> of <m> sources verified".
Exit 1 when any source is not VERIFIED: mark that source `not verified` in the Pre-read. A drawing source is not
checked here: it is marked `check by eye`.

v1.0 (Bid Room build step 4): from the step 1 trial script (Dec 18, 2026: 38 of 38 quotes found on the cited page).
"""
import json, os, re, sys

VERSION = "1.0"


def norm(s):
    return re.sub(r"[^a-z0-9]+", " ", str(s).lower()).strip()


def check(folder):
    """List of (status, citation). status is VERIFIED, NOT ON THIS PAGE or NO PAGE TEXT."""
    try:
        cites = json.load(open(os.path.join(folder, "citations.json"), encoding="utf-8"))
    except (OSError, ValueError) as e:
        raise SystemExit(f"STOP: cannot read citations.json in {folder}: {e}")
    if not isinstance(cites, list):
        raise SystemExit("STOP: citations.json must be a list of {id, doc, page, quote}.")
    out = []
    for c in cites:
        for k in ("id", "doc", "page", "quote"):
            if k not in c or str(c[k]).strip() == "":
                raise SystemExit(f"STOP: a citation has no {k}: {c}")
        if not norm(c["quote"]):
            raise SystemExit(f"STOP: citation {c['id']} has a quote with no letters or digits.")
        p = os.path.join(folder, "pages", f"{c['doc']}-{c['page']}.txt")
        if not os.path.isfile(p):
            out.append(("NO PAGE TEXT", c)); continue
        ok = norm(c["quote"]) in norm(open(p, encoding="utf-8", errors="replace").read())
        out.append(("VERIFIED" if ok else "NOT ON THIS PAGE", c))
    return out


def main():
    if len(sys.argv) != 2 or sys.argv[1] in ("-h", "--help"):
        print(__doc__); return 2
    res = check(sys.argv[1])
    for st, c in res:
        print(f"{st:<17} {c['id']:<5} {c['doc']} p.{c['page']}  \"{str(c['quote'])[:70]}\"")
    good = sum(1 for st, _ in res if st == "VERIFIED")
    print(f"{good} of {len(res)} sources verified")
    return 0 if good == len(res) else 1


if __name__ == "__main__":
    sys.exit(main())
