"""Bring the team's deck and SAA-format workbook in line with saa_model.json, keeping their edits.

usage: python3 sync_model_outputs.py saa_model.json deck_in.pptx deck_out.pptx grids_in.xlsx grids_out.xlsx

Deck (edited by the team, so cells are rewritten in place with their own formatting):
* Investment Ideas slides: every holding row gets the model weights; a model line missing from the
  table (e.g. a new fund) is inserted after the line that precedes it in the model, keeping the
  table height;
* grid slides: every asset-class and bucket row (MOPO and SAA), colours by the grid rule, and the two
  FX rows.
Workbook: bucket rows, typed subtotals (CHF-Glob) and the FX rows, as build_grid_saa_format.py and
add_fx_rows_grids.py write them. Formulas, styles and everything else are kept.
Prints every cell that changes.
"""
import copy
import json
import sys

import openpyxl
from pptx import Presentation

import add_fx_rows_grids
import build_grid_pptx as G
import mopo_model as mm
from apply_quanto_sp import replace_text
from build_grid_saa_format import fill_column
from build_pptx import INK, ORANGE, pct, r1
from move_sp_global import RED, grid_ccy, put
from mopo_saa import AC_OF, ASSET_CLASSES, BUCKETS, CCYS, HOME, PROFILES, SAA_SHEET

BN = [b for _, b, _ in BUCKETS]


def ideas_ccy(slide):
    t = slide.shapes.title.text if slide.shapes.title is not None else ""
    if "Investment Ideas" not in t:
        return None
    for c in CCYS:
        if t.startswith(f"ADV MOPO {c}"):
            return c
    return None


def row_of(t, name):
    for k, r in enumerate(t.rows):
        txt = r.cells[0].text.strip()
        if txt == name or txt.startswith(name) or name.startswith(txt) and len(txt) > 12:
            return k
    return None


def setv(cell, txt, log, where):
    if cell.text != txt:
        log.append((*where, cell.text, txt))
        replace_text(cell, txt)


def sync_ideas(t, model, c, log, i):
    res = model["res"][c]
    lines = res["Balanced"]["lines"]
    w = {p: {l["name"]: l["w"] for l in res[p]["lines"]} for p in PROFILES}
    for k, l in enumerate(lines):
        r = row_of(t, l["name"])
        if r is None:
            prev = row_of(t, lines[k - 1]["name"])
            total = sum(x.height for x in t.rows)
            tr = t.rows[prev]._tr
            new = copy.deepcopy(tr)
            tr.addnext(new)
            for x in t.rows:
                x.height = int(total / len(t.rows))
            r = prev + 1
            row = t.rows[r]
            replace_text(row.cells[0], l["name"])
            replace_text(row.cells[1], "Multizone" if l["type"] in mm.QUANTO_TYPES else l["bucket"])
            replace_text(row.cells[9], mm.share_class(l["listed"], l["bucket"], G.KEY[c], l["type"]))
            log.append((i, c, "row added", l["name"], "after", lines[k - 1]["name"]))
        row = t.rows[r]
        setv(row.cells[2], pct(l["ref"]) if l["ref"] else "-", log, (i, c, l["name"], "USD Bal."))
        for j, p in enumerate(PROFILES):
            x = w[p].get(l["name"], 0.0)
            setv(row.cells[3 + j], pct(x) if x else "-", log, (i, c, l["name"], p))
    tot = t.rows[len(t.rows) - 1]
    for j, p in enumerate(PROFILES):
        setv(tot.cells[3 + j], pct(sum(w[p].values())), log, (i, c, "TOTAL", p))


def sync_grid(t, model, c, log, i):
    res, saa = model["res"][c], model["saa"][c]
    labels = [r.cells[0].text.strip() for r in t.rows]
    for b in BN:
        m_any = any(res[p]["buckets"][b] for p in PROFILES)
        if b not in labels and m_any and b != "Cash":
            log.append((i, c, "MISSING ROW", b))
    for k, lab in enumerate(labels):
        row = t.rows[k]
        if lab in ASSET_CLASSES:
            for j, p in enumerate(PROFILES):
                m = res[p]["ac"][lab]
                sv = sum(saa[p][b] for b in BN if AC_OF[b] == lab)
                setv(row.cells[1 + 2 * j], pct(m) if (m or sv) else "-", log, (i, c, lab, p))
        elif lab in BN:
            for j, p in enumerate(PROFILES):
                m, sv = res[p]["buckets"][lab], saa[p][lab]
                unf = lab in res[p]["unfilled"]
                col = RED if unf else (ORANGE if abs(r1(m) - r1(sv)) >= 2.0 else INK)
                cell = row.cells[1 + 2 * j]
                txt = pct(m) if (m or sv) else "-"
                if cell.text != txt:
                    log.append((i, c, lab, p, cell.text, txt))
                put(cell, txt, col)
                setv(row.cells[2 + 2 * j], pct(sv) if (m or sv) else "-", log, (i, c, lab, p, "SAA"))
        elif lab.startswith("FX:"):
            kfx = 1 if "hedged" in lab else 0
            for j, p in enumerate(PROFILES):
                setv(row.cells[1 + 2 * j], pct(G.fx(model, c, p)[kfx]), log, (i, c, lab, p))


def sync_deck(model, src, dst):
    prs = Presentation(src)
    log = []
    for i, s in enumerate(prs.slides, 1):
        tabs = [sh.table for sh in s.shapes if sh.has_table]
        if not tabs:
            continue
        c = ideas_ccy(s)
        if c and tabs[0].cell(0, 0).text.strip() == "Holding":
            sync_ideas(tabs[0], model, c, log, i)
            continue
        c = grid_ccy(s)
        if c:
            sync_grid(tabs[0], model, c, log, i)
    prs.save(dst)
    return log


def sync_xlsx(model, model_path, src, dst):
    wb = openpyxl.load_workbook(src)
    before = {(ws.title, c.coordinate): c.value for ws in wb for row in ws.iter_rows() for c in row}
    for c in CCYS:
        for j, p in enumerate(PROFILES):
            fill_column(wb[SAA_SHEET[c]], 3 + j, model["res"][c][p])
            fill_column(wb[f"{SAA_SHEET[c]} {p}"], 3, model["res"][c][p])
    wb.save(dst)
    add_fx_rows_grids.main(model_path, dst, dst)
    wb = openpyxl.load_workbook(dst)
    return [(k[0], k[1], v, wb[k[0]][k[1]].value) for k, v in before.items() if wb[k[0]][k[1]].value != v]


if __name__ == "__main__":
    model = json.load(open(sys.argv[1]))
    for l in sync_deck(model, sys.argv[2], sys.argv[3]):
        print("deck", *l)
    for l in sync_xlsx(model, sys.argv[1], sys.argv[4], sys.argv[5]):
        print("xlsx", *l)
