"""Add the FX rows of the deck under every grid of the SAA-format workbook (ADV_MOPO_Grids.xlsx).

usage: python3 add_fx_rows_grids.py saa_model.json grids_in.xlsx grids_out.xlsx

Rows added below TOTAL (row 27), styled like the bucket rows:
  29  FX: USD net (EUR, GBP, CHF) or FX: USD (home) (USD)
  30  FX: hedged (overlay)
  32-34  note: structured products are quanto (no FX exposure, issue currency may vary)
Values come from the same rule as the deck (build_grid_pptx.fx, structured products quanto).
Nothing else in the workbook is changed.
"""
import copy
import json
import sys

import openpyxl
from openpyxl.styles import Font

import build_grid_pptx as G
from mopo_saa import PROFILES, SAA_SHEET

SHEET_CCY = {v: k for k, v in SAA_SHEET.items()}
NOTE = ["FX: USD exposure after hedging; share hedged by FX overlay.",
        "Structured products are quanto in the portfolio currency:",
        "no FX exposure, no hedge; the issue currency can vary."]


def main(model_path, src, dst):
    model = json.load(open(model_path))
    wb = openpyxl.load_workbook(src)
    out = []
    for ws in wb:
        base, _, prof = ws.title.partition(" ")
        c = SHEET_CCY.get(base)
        if c is None:
            continue
        profiles = [prof] if prof else PROFILES
        lab_style, val_style = ws.cell(26, 2), ws.cell(26, 3)
        labels = ("FX: USD (home)" if c == "USD" else "FX: USD net", "FX: hedged (overlay)")
        for k, (r, lab) in enumerate(zip((29, 30), labels)):
            x = ws.cell(r, 2, lab)
            lf = lab_style.font
            x.font = Font(name=lf.name, size=lf.sz, italic=True, color=copy.copy(lf.color))
            for j, p in enumerate(profiles):
                v = round(G.fx(model, c, p)[k] / 100, 6)
                y = ws.cell(r, 3 + j, v)
                y.number_format = val_style.number_format
                y.alignment = copy.copy(val_style.alignment)
                y.font = copy.copy(x.font)
                out.append((ws.title, lab, p, v))
        for i, line in enumerate(NOTE):
            n = ws.cell(32 + i, 1, line)
            n.font = Font(name=lab_style.font.name, size=8, italic=True, color="7F7F7F")
    wb.save(dst)
    return out


if __name__ == "__main__":
    res = main(*sys.argv[1:4])
    print(len(res), "values written")
