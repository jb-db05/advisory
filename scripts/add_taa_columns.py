"""Grids workbook, TAA version: asset-class rows (grey) as values, and the SYZ TAA weight and the
gap (MOPO - TAA) next to every grid.

usage: python3 add_taa_columns.py taa_model.json in.xlsx out.xlsx
Main sheets (USD, EUR, GBP, CHF-Glob): MOPO in C:H, TAA in J:O, gap in Q:V.
Profile sheets ('USD Balanced', ...): MOPO in C, TAA in D, gap in E.
Display rows: 21 'Alternatives' = hedge funds, 25 'Commodities' = gold + other commodities.
"""
import json
import sys
from copy import copy

import openpyxl
from openpyxl.utils import get_column_letter as L

from mopo_saa import BUCKETS, CCYS, PROFILES, SAA_SHEET

AC_ROW = {"CASH": 2, "FIXED INCOME": 4, "EQUITY": 11, "ALTERNATIVES": 20, "COMMODITIES": 24}
TOTAL_ROW = 27
ROW_OF = {b: (25 if b in ("Gold", "Commodities") else r) for r, b, _ in BUCKETS}
GAP_FMT = '+0.0%;-0.0%;"-"'


def bucket_rows():
    rows = {}
    for r, b, a in BUCKETS:
        rows.setdefault(ROW_OF[b], a)
    return rows  # display row -> asset class


def taa_col(taa):
    """display row -> TAA weight (fraction)"""
    out = {}
    for _, b, _ in BUCKETS:
        out[ROW_OF[b]] = out.get(ROW_OF[b], 0.0) + taa[b] / 100
    return out


def style_like(dst, src, fmt=None):
    dst.font, dst.fill, dst.border, dst.alignment = copy(src.font), copy(src.fill), copy(src.border), copy(src.alignment)
    dst.number_format = fmt or src.number_format


def fill(ws, mcol, tcol, gcol, taa, head):
    rows = bucket_rows()
    tv = taa_col(taa)
    mopo = {r: float(ws.cell(r, mcol).value or 0) for r in rows}
    for ac, ar in AC_ROW.items():  # grey asset-class rows: values, all buckets of the class
        ws.cell(ar, mcol).value = round(sum(v for r, v in mopo.items() if rows[r] == ac), 6)
    ws.cell(TOTAL_ROW, mcol).value = round(sum(mopo.values()), 6)
    style_like(ws.cell(1, tcol), ws.cell(1, mcol)); ws.cell(1, tcol).value = f"TAA {head}".strip()
    style_like(ws.cell(1, gcol), ws.cell(1, mcol)); ws.cell(1, gcol).value = f"Gap {head}".strip()
    for r in list(rows) + list(AC_ROW.values()) + [TOTAL_ROW]:
        if r in rows:
            t = tv[r]
        elif r == TOTAL_ROW:
            t = sum(tv.values())
        else:
            ac = next(a for a, x in AC_ROW.items() if x == r)
            t = sum(v for x, v in tv.items() if rows[x] == ac)
        m = float(ws.cell(r, mcol).value or 0)
        style_like(ws.cell(r, tcol), ws.cell(r, mcol)); ws.cell(r, tcol).value = round(t, 6)
        style_like(ws.cell(r, gcol), ws.cell(r, mcol), GAP_FMT); ws.cell(r, gcol).value = round(m - t, 6)
    for r in (2, 4, 11, 20, 24, TOTAL_ROW):  # the label cells of the grey rows stay as they are
        pass


def main(model, src, dst):
    taa = json.load(open(model))["saa"]
    wb = openpyxl.load_workbook(src)
    for c in CCYS:
        ws = wb[SAA_SHEET[c]]
        for j, p in enumerate(PROFILES):
            fill(ws, 3 + j, 10 + j, 17 + j, taa[c][p], p)
        for k in list(range(10, 16)) + list(range(17, 23)):
            ws.column_dimensions[L(k)].width = 16
        for p in PROFILES:
            ws = wb[f"{SAA_SHEET[c]} {p}"]
            fill(ws, 3, 4, 5, taa[c][p], "")
            ws.column_dimensions["D"].width = ws.column_dimensions["E"].width = 13
    wb.save(dst)


if __name__ == "__main__":
    main(*sys.argv[1:4])
