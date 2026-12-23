"""Put the team's deck and SAA-format workbook on ADV MOPO = SYZ SAA weights (no comparison to the SAA).

usage: python3 saa_exact_deck.py saa_model.json deck_in.pptx deck_out.pptx grids_in.xlsx grids_out.xlsx

Deck:
* grid slides: the MOPO/SAA table is replaced, at the same place and width, by one column per profile
  (same colours, fonts and FX rows); the subtitle says the weights are the SAA's;
* Investment Ideas slides: every holding row gets the new weights; the reference column is the USD
  Balanced (= SAA USD Balanced); lines at 0 in every profile are removed; 'vehicle to be selected' lines
  are added for SAA buckets with no fund, in bucket order; table height is kept; the quanto note is kept
  only where a structured-products line remains.
Workbook: as sync_model_outputs.sync_xlsx (bucket rows, typed subtotals, FX rows).
"""
import copy
import json
import os
import sys

import openpyxl

from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu

import build_grid_pptx as G
import mopo_model as mm
from apply_quanto_sp import replace_text
from build_pptx import AC_FILL, INK, NAVY, ORANGE, pct, set_cell, table
from mopo_saa import AC_OF, ASSET_CLASSES, BUCKETS, HOME, LABEL, PROFILES
from move_sp_global import grid_ccy
from sync_model_outputs import ideas_ccy, sync_xlsx


def same(txt, n):
    """Deck holding text vs model line name (the deck may append an ISIN to the name)."""
    return txt == n or (txt.startswith(n) and not txt[len(n):len(n) + 2].strip(" (").isalpha())


def best(txt, cands):
    """Longest model name matching a deck holding (so a longer name wins over its prefix)."""
    ok = [m for m in cands if same(txt, m)]
    return max(ok, key=len) if ok else None


def row_of(t, n):
    for k, r in enumerate(t.rows):
        if best(r.cells[0].text.strip(), NAMES) == n:
            return k
    return None

SRC = os.environ.get("MOPO_SRC", "SAA")  # SAA or TAA: the grid the weights come from
STRICT = os.environ.get("MOPO_STRICT") == "1"  # every bucket = the grid (no carve-out for the ADV ideas)
BN = [b for _, b, _ in BUCKETS]
NAMES = []
# Display names asked by the team: hedge funds shown as Alternatives, gold merged into Commodities
DISPLAY = {"Hedge Funds": "Alternatives", "Gold": "Commodities"}


def shown(b):
    return DISPLAY.get(b, b)
EMU_IN = 914400


def rebuild_grid(s, model, c, log, i):
    old = [sh for sh in s.shapes if sh.has_table][0]
    x, y, w, h = (old.left / EMU_IN, old.top / EMU_IN, old.width / EMU_IN, old.height / EMU_IN)
    res = model["res"][c]
    rows = []
    disp = {p: {} for p in PROFILES}
    for p in PROFILES:
        for b in BN:
            disp[p][shown(b)] = disp[p].get(shown(b), 0.0) + res[p]["buckets"][b]
    for ac in ASSET_CLASSES:
        rows.append((ac, True))
        for b in BN:
            lab = shown(b)
            if (AC_OF[b] == ac and ac != "CASH" and (lab, False) not in rows
                    and any(disp[p][lab] for p in PROFILES)):
                rows.append((lab, False))
    n = 1 + len(rows) + 1 + 2
    cw = (w - 1.45) / len(PROFILES)
    colw = [1.45] + [cw] * len(PROFILES)
    t = table(s, x, y, sum(colw), min(h, 0.2 * n), n, len(colw), colw)
    set_cell(t.cell(0, 0), "", fillc=ORANGE)
    for j, p in enumerate(PROFILES):
        set_cell(t.cell(0, 1 + j), p, bold=True, color="FFFFFF", fillc=ORANGE, align=PP_ALIGN.CENTER, size=7.5)
    r = 1
    for lab, isac in rows:
        fc = AC_FILL[lab] if isac else None
        set_cell(t.cell(r, 0), lab if isac else "   " + lab, bold=isac, fillc=fc, align=PP_ALIGN.LEFT, size=7)
        for j, p in enumerate(PROFILES):
            v = res[p]["ac"][lab] if isac else disp[p][lab]
            set_cell(t.cell(r, 1 + j), pct(v) if v else "-", bold=isac, fillc=fc, size=7, color=INK,
                     align=PP_ALIGN.CENTER)
        r += 1
    set_cell(t.cell(r, 0), "TOTAL", bold=True, color="FFFFFF", fillc=NAVY, align=PP_ALIGN.LEFT, size=7)
    for j, p in enumerate(PROFILES):
        set_cell(t.cell(r, 1 + j), pct(sum(res[p]["buckets"].values())), bold=True, color="FFFFFF", fillc=NAVY,
                 size=7, align=PP_ALIGN.CENTER)
    r += 1
    lab_usd = "FX: USD net" if HOME[c] != "USD" else "FX: USD (home)"
    for lab, k in ((lab_usd, 0), ("FX: hedged (overlay)", 1)):
        set_cell(t.cell(r, 0), lab, align=PP_ALIGN.LEFT, size=7, italic=True)
        for j, p in enumerate(PROFILES):
            set_cell(t.cell(r, 1 + j), pct(G.fx(model, c, p)[k]), size=7, align=PP_ALIGN.CENTER, italic=True)
        r += 1
    new = s.shapes[-1]
    old._element.addprevious(new._element)  # keep the z-order of the replaced table
    old._element.getparent().remove(old._element)
    for sh in s.shapes:
        if sh.has_text_frame and sh.text_frame.text.startswith("MOPO vs SYZ SAA"):
            replace_text_frame(sh, (f"Weights in % of portfolio by profile · bucket weights = SYZ {SRC} {LABEL[c]} · a {SRC} "
                                    "bucket with no ADV line is shared out within its asset class") if STRICT else
                               f"Weights in % of portfolio by profile · asset-class weights = SYZ {SRC} {LABEL[c]}, adapted to the ADV ideas")
    log.append((i, c, "grid rebuilt", len(rows), "rows"))


def replace_text_frame(sh, txt):
    replace_text(sh, txt)
    for extra in sh.text_frame.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def sync_ideas(s, model, c, log, i):
    t = [sh for sh in s.shapes if sh.has_table][0].table
    gf = [sh for sh in s.shapes if sh.has_table][0]
    res = model["res"][c]
    names = []
    for p in PROFILES:
        for l in res[p]["lines"]:
            if l["name"] not in names and any(x["name"] == l["name"] and x["w"] for q in PROFILES
                                                for x in res[q]["lines"]):
                names.append(l["name"])
    info = {l["name"]: l for p in PROFILES for l in res[p]["lines"]}
    w = {p: {l["name"]: l["w"] for l in res[p]["lines"]} for p in PROFILES}
    ref = {l["name"]: l["w"] for l in model["res"]["USD"]["Balanced"]["lines"]}
    NAMES[:] = list(info)
    total_h = sum(r.height for r in t.rows)
    # drop rows of lines that are 0 everywhere
    for r in list(t.rows)[1:-1]:
        txt = r.cells[0].text.strip()
        if not any(same(txt, n) for n in names):
            log.append((i, c, "row removed", txt))
            r._tr.getparent().remove(r._tr)
    # add missing lines after the last row of an earlier-or-same bucket
    order = {b: k for k, b in enumerate(BN)}
    for n in names:
        if row_of(t, n) is not None:
            continue
        l = info[n]
        rows = list(t.rows)
        after = 0
        for k, r in enumerate(rows[1:-1], start=1):
            nm = best(r.cells[0].text.strip(), info)
            if nm and order[info[nm]["bucket"]] <= order[l["bucket"]]:
                after = k
        src = rows[after if after else 1]._tr
        new = copy.deepcopy(src)
        rows[after]._tr.addnext(new)
        row = t.rows[after + 1]
        replace_text(row.cells[0], n)
        replace_text(row.cells[1], l["bucket"])
        replace_text(row.cells[9], mm.share_class(l["listed"], l["bucket"], G.KEY[c], l["type"]).replace(" (issue ccy may vary)", ""))
        for k in (0,):
            for run in row.cells[k].text_frame.paragraphs[0].runs:
                run.font.italic = l["placeholder"]
        log.append((i, c, "row added", n))
    for r in t.rows:
        r.height = int(total_h / len(t.rows))
    for r in list(t.rows)[1:-1]:
        txt = r.cells[0].text.strip()
        n = best(txt, names)
        v = ref.get(n, 0.0)
        replace_text(r.cells[2], pct(v) if v else "-")
        for j, p in enumerate(PROFILES):
            x = w[p].get(n, 0.0)
            replace_text(r.cells[3 + j], pct(x) if x else "-")
    tot = t.rows[len(t.rows) - 1]
    for j, p in enumerate(PROFILES):
        replace_text(tot.cells[3 + j], pct(sum(w[p].values())))
    for r in list(t.rows)[1:-1]:
        b = r.cells[1].text.strip()
        if b in DISPLAY:
            replace_text(r.cells[1], DISPLAY[b])
    has_sp = any(info[n]["type"] in mm.QUANTO_TYPES for n in names)
    for sh in list(s.shapes):
        if sh.has_text_frame and sh.text_frame.text.startswith("Structured products are issued quanto"):
            if not has_sp:
                sh._element.getparent().remove(sh._element)
                log.append((i, c, "quanto note removed"))
            else:
                sh.top = gf.top + gf.height + Emu(int(0.03 * EMU_IN))


def main(model_path, deck_in, deck_out, xl_in, xl_out):
    model = json.load(open(model_path))
    prs = Presentation(deck_in)
    log = []
    for i, s in enumerate(prs.slides, 1):
        if not any(sh.has_table for sh in s.shapes):
            continue
        t = [sh for sh in s.shapes if sh.has_table][0].table
        c = ideas_ccy(s)
        if c and t.cell(0, 0).text.strip() == "Holding":
            sync_ideas(s, model, c, log, i)
            continue
        c = grid_ccy(s)
        if c:
            rebuild_grid(s, model, c, log, i)
    prs.save(deck_out)
    log += [("xlsx",) + x for x in sync_xlsx(model, model_path, xl_in, xl_out)]
    rename_xlsx(xl_out)
    return log


def rename_xlsx(path):
    """SAA-format rows: 'Hedge Funds' (21) -> 'Alternatives'; 'Gold' (25) + 'Commodities' (26) -> one
    'Commodities' row (25), row 26 left empty, so the asset-class SUM formulas still hold."""
    wb = openpyxl.load_workbook(path)
    for ws in wb:
        if ws.cell(21, 2).value == "Hedge Funds":
            ws.cell(21, 2).value = "Alternatives"
        if ws.cell(25, 2).value == "Gold" and ws.cell(26, 2).value == "Commodities":
            ws.cell(25, 2).value = "Commodities"
            for col in range(3, ws.max_column + 1):
                a, b = ws.cell(25, col).value, ws.cell(26, col).value
                if isinstance(a, (int, float)) or isinstance(b, (int, float)):
                    ws.cell(25, col).value = round((a or 0) + (b or 0), 6)
                    ws.cell(26, col).value = None
            ws.cell(26, 2).value = None
    wb.save(path)


if __name__ == "__main__":
    for l in main(*sys.argv[1:6]):
        print(*l)
