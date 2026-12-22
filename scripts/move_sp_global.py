"""Show the structured products in the Global equity row of the grids (deck already edited by the team).

usage: python3 move_sp_global.py saa_model.json deck_in.pptx deck_out.pptx grids_in.xlsx grids_out.xlsx

The model (mopo_saa.py) sizes structured products like US equity but reports them in the Global bucket
(multizone underlyings). This script rewrites only the US and Global rows:
* deck: grid slides (MOPO/SAA by profile); a Global row is inserted after China where the grid has none,
  keeping the table height; colours follow the grid rule (orange: 2% or more from the SAA, red: unfilled);
* workbook in the SAA format: US (row 12) and Global (row 19) of every sheet.
Every other cell is left as it is.
"""
import copy
import json
import sys

import openpyxl
from pptx import Presentation
from pptx.dml.color import RGBColor

from apply_quanto_sp import replace_text
from build_pptx import INK, ORANGE, pct, r1
from mopo_saa import LABEL, PROFILES, SAA_SHEET

RED = "C62828"
ROWS_XL = {"US": 12, "Global": 19}


def grid_ccy(slide):
    for sh in slide.shapes:
        if sh.has_text_frame:
            for c, lab in LABEL.items():
                if f"MOPO vs SYZ SAA {lab} by profile" in sh.text_frame.text:
                    return c
    return None


def put(cell, txt, color):
    replace_text(cell, txt)
    cell.text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor.from_string(color)


def patch_deck(model, src, dst):
    prs = Presentation(src)
    log = []
    for i, s in enumerate(prs.slides, 1):
        c = grid_ccy(s)
        tabs = [sh for sh in s.shapes if sh.has_table]
        if c is None or not tabs:
            continue
        gf = tabs[0]
        t = gf.table
        labels = [r.cells[0].text.strip() for r in t.rows]
        if "Global" not in labels:
            china = t.rows[labels.index("China")]._tr
            new = copy.deepcopy(china)
            china.addnext(new)
            h = sum(r.height for r in t.rows)
            n = len(t.rows)
            total = gf.height
            for r in t.rows:
                r.height = int(total / n)
            replace_text(t.rows[labels.index("China") + 1].cells[0], "   Global")
            log.append((i, c, "row added", "Global", h, total))
            labels = [r.cells[0].text.strip() for r in t.rows]
        res, saa = model["res"][c], model["saa"][c]
        for b in ("US", "Global"):
            row = t.rows[labels.index(b)]
            for j, p in enumerate(PROFILES):
                m, sv = res[p]["buckets"][b], saa[p][b]
                unf = b in res[p]["unfilled"]
                col = RED if unf else (ORANGE if abs(r1(m) - r1(sv)) >= 2.0 else INK)
                old = row.cells[1 + 2 * j].text
                put(row.cells[1 + 2 * j], pct(m) if (m or sv) else "-", col)
                replace_text(row.cells[2 + 2 * j], pct(sv) if (m or sv) else "-")
                log.append((i, c, b, p, old, row.cells[1 + 2 * j].text, row.cells[2 + 2 * j].text))
    prs.save(dst)
    return log


def patch_xlsx(model, src, dst):
    wb = openpyxl.load_workbook(src)
    sheet_ccy = {v: k for k, v in SAA_SHEET.items()}
    log = []
    for ws in wb:
        base, _, prof = ws.title.partition(" ")
        c = sheet_ccy.get(base)
        if c is None:
            continue
        for j, p in enumerate([prof] if prof else PROFILES):
            for b, r in ROWS_XL.items():
                assert ws.cell(r, 2).value.startswith(b), (ws.title, r, ws.cell(r, 2).value)
                old = ws.cell(r, 3 + j).value
                ws.cell(r, 3 + j).value = round(model["res"][c][p]["buckets"][b] / 100, 6)
                log.append((ws.title, b, p, old, ws.cell(r, 3 + j).value))
    wb.save(dst)
    return log


if __name__ == "__main__":
    model = json.load(open(sys.argv[1]))
    for l in patch_deck(model, sys.argv[2], sys.argv[3]):
        print(*l)
    for l in patch_xlsx(model, sys.argv[4], sys.argv[5]):
        print(*l)
