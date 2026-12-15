"""Write the ADV MOPO grid into a copy of SAA_Grids.xlsx, keeping its exact format.

Same sheets (minus CHF-Dom), same rows, columns, styles and formulas; only the weights change.
Bucket cells get the MOPO weights; subtotal and total cells keep their SUM formulas where the SAA file
has formulas and get the recomputed value where it has typed values (CHF-Glob).

usage: python3 build_grid_saa_format.py SAA_Grids.xlsx saa_model.json out.xlsx
"""
import json
import sys

import openpyxl

from mopo_saa import ASSET_CLASSES, BUCKETS, CCYS, PROFILES, SAA_SHEET

AC_ROW = {"CASH": 2, "FIXED INCOME": 4, "EQUITY": 11, "ALTERNATIVES": 20, "COMMODITIES": 24}
TOTAL_ROW = 27
DROP = "CHF-Dom"


def put(ws, r, col, value):
    """Write a weight; keep an existing formula in subtotal/total cells."""
    cell = ws.cell(row=r, column=col)
    if isinstance(cell.value, str) and cell.value.startswith("="):
        return
    cell.value = round(value / 100, 6)


def fill_column(ws, col, res):
    buckets, acs = res["buckets"], res["ac"]
    for r, b, _ in BUCKETS:
        ws.cell(row=r, column=col).value = round(buckets[b] / 100, 6)
    for a in ASSET_CLASSES:
        put(ws, AC_ROW[a], col, acs[a])
    put(ws, TOTAL_ROW, col, sum(acs.values()))


def main():
    wb = openpyxl.load_workbook(sys.argv[1])
    model = json.load(open(sys.argv[2]))
    for name in [n for n in wb.sheetnames if n == DROP or n.startswith(DROP + " ")]:
        del wb[name]
    for c in CCYS:
        grid = wb[SAA_SHEET[c]]
        for j, p in enumerate(PROFILES):
            assert grid.cell(1, 3 + j).value == p
            res = model["res"][c][p]
            fill_column(grid, 3 + j, res)
            one = wb[f"{SAA_SHEET[c]} {p}"]
            assert one.cell(1, 3).value == p
            fill_column(one, 3, res)
    wb.calculation.fullCalcOnLoad = True
    wb.active = 0
    wb.save(sys.argv[3])
    print("saved", sys.argv[3], len(wb.sheetnames), "sheets:", wb.sheetnames)


if __name__ == "__main__":
    main()
