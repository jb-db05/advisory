"""Excel grid: ADV MOPO in USD / EUR / GBP / CHF (Global) x 6 risk profiles, by rule of three on the SAA.

usage: python3 build_grid_excel.py saa_model.json out.xlsx
"""
import json
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

import mopo_model as mm
from build_excel import AC_FILL, F_B, F_H, F_IN, F_N, F_NOTE, F_T, NAVY, ORANGE, PCT, fill, hdr, setw
from mopo_saa import AC_OF, ASSET_CLASSES, BUCKETS, CCYS, HOME, LABEL, PROFILES, REF

KEY = {"USD": "USD", "EUR": "EUR", "GBP": "GBP", "CHF": "CHF-GLOBAL"}  # FX-rule keys in mopo_model
FX = ["USD", "EUR", "GBP", "CHF", "JPY", "Other"]
SAA_R0, SAA_R1 = 6, 6 + len(BUCKETS) - 1
LINE_R0 = 8
FIN_C0 = 12                 # L: final weights, 6 columns L..Q
CALC_C0 = 19                # S: calc blocks, 7 columns per profile
DPCT = "+0.0%;-0.0%;\"-\""


def q(s):
    return "'" + s + "'"


def saa_col(c, p):
    return 3 + CCYS.index(c) * 6 + PROFILES.index(p)


def sheet_method(wb, model):
    ws = wb.active
    ws.title = "Method"
    ws.sheet_view.showGridLines = False
    setw(ws, {"A": 2, "B": 26, "C": 125})
    ws["B2"] = "ADV MOPO grid - USD Balanced adapted to every currency and profile by rule of three on the SAA"
    ws["B2"].font = F_T
    rows = [
        ("REFERENCE", ""),
        ("USD Balanced", "The ADV MOPO USD Balanced (Model Portfolio, Aug-26) is the reference and is not changed. "
                         "Its weights are the blue cells of 'Lines USD', column H."),
        ("Benchmark", "SYZ SAA grids (SAA_Grids.xlsx): USD, EUR, GBP and CHF-Global, six profiles each. "
                      "CHF-Domestic is not used: one CHF (non-domestic) portfolio only."),
        ("", ""),
        ("RULE OF THREE", ""),
        ("Step 1 - scale", "For every line in SAA bucket b, for currency c and profile p:  "
                           "raw weight = USD Balanced weight x SAA[c, p][b] / SAA[USD, Balanced][b]."),
        ("Step 2 - rescale", "The raw weights are divided by their sum so each portfolio totals 100%."),
        ("Step 3 - round", "Weights are rounded to 0.5% by largest remainder: every line is rounded down, then the "
                           "missing 0.5% steps go to the lines with the largest remainders (ties: first line first)."),
        ("Result", "USD Balanced is unchanged (every ratio = 1). Each portfolio keeps the USD MOPO's relative bets "
                   "(e.g. high yield at 3.6x the SAA weight) and follows the SAA's currency and profile structure."),
        ("", ""),
        ("EXCEPTIONS", ""),
        ("E1 - no SAA in USD", "The MOPO holds China (2%) and other commodities (3%), which have 0% in the USD SAA: these "
                               "lines use the ratio of their asset class (equity, commodities)."),
        ("E2 - not in the MOPO", "The CHF SAA has Convertibles, Global equity, Real Estate and Structured Products buckets, "
                                 "all 0% in the USD SAA and absent from the MOPO. Nothing to scale: they stay at 0% and "
                                 "their SAA weight is spread over the other lines by step 2 (see 'Overview')."),
        ("E3 - home market", "The USD MOPO has no UK equity. In GBP a 'UK equity - vehicle to be selected' line is added "
                             "at the SAA weight before step 2."),
        ("", ""),
        ("FX", "Share classes follow the TAA convention: cash and bonds in the home currency or home-hedged class; US "
               "equity, EM debt and alternatives in their currency with a 50% overlay; gold, commodities and other "
               "regions unhedged. The FX rows of each grid apply this convention."),
        ("Mapping", "Global thematic funds, JPM Global Select and the 10% structured products are in the US bucket; "
                    "Axiom Obligataire in Corporate IG; alternatives in Hedge Funds."),
        ("", ""),
        ("SHEETS", ""),
        ("MOPO <ccy>", "The grid, in the SAA_Grids layout: MOPO by profile, SAA, difference, FX exposure."),
        ("Lines <ccy>", "Holding-level weights by profile with the full calculation (ratio, raw, rescaled, rounding)."),
        ("Overview", "All 24 portfolios: asset classes, checks, SAA buckets not covered."),
        ("SAA", "SAA grids used (inputs, blue). Edit them and every portfolio updates."),
        ("Conventions", "Blue = input, black = formula. Weights in % of the portfolio."),
    ]
    r = 4
    for a, b in rows:
        ca = ws.cell(row=r, column=2, value=a)
        ca.font = Font(bold=True, color=ORANGE, size=11) if a.isupper() and a else F_B
        ca.alignment = Alignment(vertical="top")
        cb = ws.cell(row=r, column=3, value=b)
        cb.font, cb.alignment = F_N, Alignment(wrap_text=True, vertical="top")
        if len(b) > 125:
            ws.row_dimensions[r].height = 15 * (len(b) // 125 + 1)
        r += 1


def sheet_saa(wb, model):
    saa = model["saa"]
    ws = wb.create_sheet("SAA")
    ws.sheet_view.showGridLines = False
    setw(ws, {"A": 14, "B": 18})
    ws["A1"] = "SYZ SAA grids (inputs)"
    ws["A1"].font = F_T
    ws["A2"] = "Reference key"
    ws["B2"] = f"{REF[0]}|{REF[1]}"
    ws["B2"].font = F_B
    hdr(ws, 5, 1, ["Asset class", "Bucket"])
    for c in CCYS:
        for p in PROFILES:
            col = saa_col(c, p)
            ws.column_dimensions[L(col)].width = 10
            ws.cell(row=3, column=col, value=f"{c}|{p}").font = F_NOTE
            ws.cell(row=4, column=col, value=LABEL[c]).font = F_B
            hdr(ws, 5, col, [p])
            for i, (_, b, a) in enumerate(BUCKETS):
                cell = ws.cell(row=SAA_R0 + i, column=col, value=saa[c][p][b] / 100)
                cell.font, cell.number_format = F_IN, PCT
            tc = ws.cell(row=SAA_R1 + 1, column=col, value=f"=SUM({L(col)}{SAA_R0}:{L(col)}{SAA_R1})")
            tc.number_format, tc.font = PCT, F_H
            tc.fill = fill(NAVY)
    for i, (_, b, a) in enumerate(BUCKETS):
        ws.cell(row=SAA_R0 + i, column=1, value=a).font = F_NOTE
        ws.cell(row=SAA_R0 + i, column=2, value=b).fill = fill(AC_FILL[a])
    ws.cell(row=SAA_R1 + 1, column=2, value="TOTAL").font = F_H
    ws.cell(row=SAA_R1 + 1, column=2).fill = fill(NAVY)
    ws.freeze_panes = "C6"


def saa_lookup(bucket_ref, key_ref):
    return (f"INDEX(SAA!$C${SAA_R0}:$Z${SAA_R1},MATCH({bucket_ref},SAA!$B${SAA_R0}:$B${SAA_R1},0),"
            f"MATCH({key_ref},SAA!$C$3:$Z$3,0))")


def saa_ac(ac_ref, key_ref):
    return (f"SUMIFS(INDEX(SAA!$C${SAA_R0}:$Z${SAA_R1},0,MATCH({key_ref},SAA!$C$3:$Z$3,0)),"
            f"SAA!$A${SAA_R0}:$A${SAA_R1},{ac_ref})")


def sheet_lines(wb, model, c, usd_rows):
    res = model["res"][c]
    lines = res["Balanced"]["lines"]
    ws = wb.create_sheet(f"Lines {c}")
    ws.sheet_view.showGridLines = False
    setw(ws, {"A": 2, "B": 14, "C": 44, "D": 9, "E": 7, "F": 13, "G": 13, "H": 9, "I": 21, "J": 8, "K": 7, "R": 3})
    for j in range(6):
        ws.column_dimensions[L(FIN_C0 + j)].width = 9.5
    ws["B2"] = f"ADV MOPO {LABEL[c]} - holdings by profile"
    ws["B2"].font = F_T
    ws["B3"] = ("Reference: USD Balanced (blue, column H). Weight = USD Balanced x SAA ratio, rescaled to 100% and "
                "rounded to 0.5% by largest remainder. Calculation to the right of column R.")
    ws["B3"].font = F_NOTE
    ws["B4"], ws["C4"] = "Home currency", HOME[c]
    ws["C4"].font = F_B
    ws["B5"], ws["C5"] = "Rounding step", 0.005
    ws["C5"].font, ws["C5"].number_format = F_IN, "0.0%"
    n = len(lines)
    r0, r1 = LINE_R0, LINE_R0 + n - 1
    tr = r1 + 1
    hdr(ws, LINE_R0 - 1, 2, ["ISIN", "Name", "Type", "Listed ccy", "SAA bucket", "Asset class", "USD Balanced",
                             "Share class / FX", "Exposure", "Hedge"])
    ws.merge_cells(start_row=LINE_R0 - 2, start_column=FIN_C0, end_row=LINE_R0 - 2, end_column=FIN_C0 + 5)
    ws.cell(row=LINE_R0 - 2, column=FIN_C0, value=f"Weights - {LABEL[c]}").font = F_H
    ws.cell(row=LINE_R0 - 2, column=FIN_C0).fill = fill(NAVY)
    ws.cell(row=LINE_R0 - 2, column=FIN_C0).alignment = Alignment(horizontal="center")
    hdr(ws, LINE_R0 - 1, FIN_C0, PROFILES)
    ws.row_dimensions[LINE_R0 - 1].height = 28
    rows_out = {}
    for i, ln in enumerate(lines):
        r = r0 + i
        rows_out[ln["name"]] = r
        ws.cell(row=r, column=2, value=ln["isin"])
        ws.cell(row=r, column=3, value=ln["name"]).font = Font(italic=ln["placeholder"], size=10)
        ws.cell(row=r, column=4, value=ln["type"])
        ws.cell(row=r, column=5, value=ln["listed"]).font = F_IN
        ws.cell(row=r, column=6, value=ln["bucket"]).font = F_IN
        ws.cell(row=r, column=7, value=f"=INDEX(SAA!$A${SAA_R0}:$A${SAA_R1},MATCH(F{r},SAA!$B${SAA_R0}:$B${SAA_R1},0))").font = F_NOTE
        if c == "USD":
            h = ws.cell(row=r, column=8, value=ln["ref"] / 100)
            h.font = F_IN
        else:
            h = ws.cell(row=r, column=8, value=0 if ln["placeholder"] else f"='Lines USD'!H{usd_rows[ln['name']]}")
        h.number_format = PCT
        ws.cell(row=r, column=9, value=mm.share_class(ln["listed"], ln["bucket"], KEY[c], ln["type"]) if ln["bucket"] in dict(mm.BUCKETS)
                else HOME[c])
        exp = mm.exposure_ccy(ln["listed"], ln["bucket"], KEY[c], ln["type"])
        ws.cell(row=r, column=10, value=exp).font = F_IN
        hc = ws.cell(row=r, column=11, value=mm.hedge_ratio(ln["bucket"], KEY[c]) if exp != HOME[c] else 0.0)
        hc.font, hc.number_format = F_IN, "0%"
        if ln["placeholder"]:
            for col in range(2, 12):
                ws.cell(row=r, column=col).fill = fill("FFF2CC")
        for col in range(2, 12):
            ws.cell(row=r, column=col).border = Border(bottom=Side(style="hair", color="BFBFBF"))

    # calc blocks
    for j, p in enumerate(PROFILES):
        b0 = CALC_C0 + 7 * j
        C = lambda k: L(b0 + k)
        ws.merge_cells(start_row=LINE_R0 - 2, start_column=b0, end_row=LINE_R0 - 2, end_column=b0 + 5)
        kc = ws.cell(row=LINE_R0 - 2, column=b0, value=f"{c}|{p}")
        kc.font, kc.fill, kc.alignment = F_H, fill("4B5F80"), Alignment(horizontal="center")
        hdr(ws, LINE_R0 - 1, b0, ["Ratio", "Raw", "Rescaled", "Floor", "Remainder", "Rank"], color="4B5F80")
        for k in range(6):
            ws.column_dimensions[C(k)].width = 9
        ws.column_dimensions[C(6)].width = 2
        key = f"{C(0)}${LINE_R0 - 2}"
        key = f"${L(b0)}${LINE_R0 - 2}"
        for i, ln in enumerate(lines):
            r = r0 + i
            refS, cpS = saa_lookup(f"$F{r}", "SAA!$B$2"), saa_lookup(f"$F{r}", key)
            refA, cpA = saa_ac(f"$G{r}", "SAA!$B$2"), saa_ac(f"$G{r}", key)
            if ln["placeholder"]:
                ws.cell(row=r, column=b0, value="SAA wt").font = F_NOTE
                ws.cell(row=r, column=b0 + 1, value=f"={cpS}")
            else:
                ws.cell(row=r, column=b0, value=f"=IF({refS}>0,{cpS}/{refS},IF({refA}>0,{cpA}/{refA},0))").number_format = "0.000"
                ws.cell(row=r, column=b0 + 1, value=f"=$H{r}*{C(0)}{r}")
            ws.cell(row=r, column=b0 + 2, value=f"=IF({C(1)}${tr}=0,0,{C(1)}{r}/{C(1)}${tr})")
            ws.cell(row=r, column=b0 + 3, value=f"=ROUNDDOWN({C(2)}{r}/$C$5+0.0000001,0)*$C$5")
            ws.cell(row=r, column=b0 + 4, value=f"=ROUND({C(2)}{r}-{C(3)}{r},10)")
            ws.cell(row=r, column=b0 + 5, value=(f"=IF({C(2)}{r}<=0,9999,RANK({C(4)}{r},{C(4)}${r0}:{C(4)}${r1},0)"
                                                 f"+COUNTIF({C(4)}${r0}:{C(4)}{r},{C(4)}{r})-1)"))
            for k in (1, 2, 3, 4):
                ws.cell(row=r, column=b0 + k).number_format = "0.00%" if k != 4 else "0.000%"
            fcell = ws.cell(row=r, column=FIN_C0 + j, value=f"={C(3)}{r}+IF({C(5)}{r}<={C(5)}${tr},$C$5,0)")
            fcell.number_format = "0.0%;-0.0%;\"-\""
        for k in (1, 2, 3):
            t = ws.cell(row=tr, column=b0 + k, value=f"=SUM({C(k)}{r0}:{C(k)}{r1})")
            t.number_format, t.font = "0.00%", F_B
        kk = ws.cell(row=tr, column=b0 + 5, value=f"=ROUND((1-{C(3)}{tr})/$C$5,0)")
        kk.font = F_B
        ws.cell(row=tr, column=b0 + 4, value="steps:").font = F_NOTE
        tf = ws.cell(row=tr, column=FIN_C0 + j, value=f"=SUM({L(FIN_C0 + j)}{r0}:{L(FIN_C0 + j)}{r1})")
        tf.number_format, tf.font = PCT, F_H
    ws.cell(row=tr, column=3, value="TOTAL").font = F_H
    th = ws.cell(row=tr, column=8, value=f"=SUM(H{r0}:H{r1})")
    th.number_format, th.font = PCT, F_H
    for col in range(2, FIN_C0 + 6):
        ws.cell(row=tr, column=col).fill = fill(NAVY)
    if c == "USD":
        ws.cell(row=tr + 2, column=3, value="Check: USD Balanced = reference").font = F_B
        ws.cell(row=tr + 2, column=FIN_C0 + 3,
                value=f'=IF(SUMPRODUCT(ABS({L(FIN_C0 + 3)}{r0}:{L(FIN_C0 + 3)}{r1}-H{r0}:H{r1}))<0.00001,"ok","CHECK")').font = F_B
    ws.freeze_panes = f"D{LINE_R0}"
    return rows_out, (r0, r1)


def sheet_grid(wb, model, c, rng):
    r0, r1 = rng
    ws = wb.create_sheet(f"MOPO {c}")
    ws.sheet_view.showGridLines = False
    setw(ws, {"A": 15, "B": 32, "I": 3, "P": 3})
    for col in list(range(3, 9)) + list(range(10, 16)) + list(range(17, 23)):
        ws.column_dimensions[L(col)].width = 10.5
    lsh = q(f"Lines {c}")
    blocks = [("MOPO", 3), ("SAA", 10), ("MOPO - SAA", 17)]
    for name, c0 in blocks:
        hdr(ws, 1, c0, PROFILES, color=ORANGE if name != "SAA" else "4B5F80")
    ws.cell(row=1, column=1, value=f"ADV MOPO {LABEL[c]}").font = Font(bold=True, color=ORANGE, size=12)
    # rows exactly as in SAA_Grids: AC header rows 2/4/11/20/24, buckets, total 27
    ac_row = {"CASH": 2, "FIXED INCOME": 4, "EQUITY": 11, "ALTERNATIVES": 20, "COMMODITIES": 24}
    b_row = {b: r for r, b, _ in BUCKETS}
    for ac, r in ac_row.items():
        ws.cell(row=r, column=1, value=ac).font = F_B
        kids = [b_row[b] for _, b, a in BUCKETS if a == ac]
        for name, c0 in blocks:
            for j in range(6):
                col = c0 + j
                cell = ws.cell(row=r, column=col, value=f"=SUM({L(col)}{kids[0]}:{L(col)}{kids[-1]})")
                cell.number_format = PCT if name != "MOPO - SAA" else DPCT
                cell.font, cell.fill = F_B, fill(AC_FILL[ac])
        for col in (1, 2):
            ws.cell(row=r, column=col).fill = fill(AC_FILL[ac])
    for r, b, a in BUCKETS:
        ws.cell(row=r, column=2, value=b)
        for j, p in enumerate(PROFILES):
            m = ws.cell(row=r, column=3 + j, value=f"=SUMIFS({lsh}!${L(FIN_C0 + j)}${r0}:${L(FIN_C0 + j)}${r1},{lsh}!$F${r0}:$F${r1},$B{r})")
            s = ws.cell(row=r, column=10 + j, value=f"=INDEX(SAA!$C${SAA_R0}:$Z${SAA_R1},MATCH($B{r},SAA!$B${SAA_R0}:$B${SAA_R1},0),"
                                                   f"MATCH(\"{c}|{p}\",SAA!$C$3:$Z$3,0))")
            d = ws.cell(row=r, column=17 + j, value=f"={L(3 + j)}{r}-{L(10 + j)}{r}")
            m.number_format, s.number_format, d.number_format = PCT, PCT, DPCT
    ws.cell(row=27, column=1, value="TOTAL")
    for name, c0 in blocks:
        for j in range(6):
            col = c0 + j
            t = ws.cell(row=27, column=col, value="=" + "+".join(f"{L(col)}{ac_row[a]}" for a in ASSET_CLASSES))
            t.number_format = PCT if name != "MOPO - SAA" else DPCT
    for col in list(range(1, 9)) + list(range(10, 16)) + list(range(17, 23)):
        ws.cell(row=27, column=col).fill = fill(NAVY)
        ws.cell(row=27, column=col).font = F_H
    # FX block
    ws.cell(row=29, column=1, value="FX Net Exposure (MOPO)").font = Font(bold=True, color=ORANGE, size=12)
    hdr(ws, 30, 3, PROFILES)
    order = [HOME[c]] + [k for k in FX if k != HOME[c]]
    fin = lambda j: f"{lsh}!${L(FIN_C0 + j)}${r0}:${L(FIN_C0 + j)}${r1}"
    expr, hedr = f"{lsh}!$J${r0}:$J${r1}", f"{lsh}!$K${r0}:$K${r1}"
    for i, k in enumerate(order):
        r = 31 + i
        ws.cell(row=r, column=2, value=k)
        for j in range(6):
            col = 3 + j
            if k == HOME[c]:
                f = f"=1-SUM({L(col)}{r + 1}:{L(col)}{r + len(order) - 1})"
            else:
                f = f'=SUMPRODUCT(({expr}="{k}")*{fin(j)}*(1-{hedr}))'
            ws.cell(row=r, column=col, value=f).number_format = PCT
    rh = 31 + len(order)
    ws.cell(row=rh, column=2, value="FX hedged (overlay)").font = F_B
    for j in range(6):
        ws.cell(row=rh, column=3 + j, value=f"=SUMPRODUCT({fin(j)}*{hedr})").number_format = PCT
    ws.cell(row=rh + 2, column=1, value="SAA buckets with weight but no MOPO line (exception E2): see 'Overview'.").font = F_NOTE
    ws.freeze_panes = "C2"
    return ac_row, b_row


def sheet_overview(wb, model, grid_rows):
    ws = wb.create_sheet("Overview", 1)
    ws.sheet_view.showGridLines = False
    setw(ws, {"A": 2, "B": 14, "C": 14})
    ws["B2"] = "ADV MOPO grid - all portfolios"
    ws["B2"].font = F_T
    ws["B3"] = "Asset-class mix of each portfolio versus its SAA, and checks."
    ws["B3"].font = F_NOTE
    heads = ["Currency", "Profile"] + [f"{a.title()}" for a in ASSET_CLASSES] + [f"SAA {a.title()}" for a in ASSET_CLASSES] + \
            ["Total", "USD net FX", "SAA not covered", "Check"]
    hdr(ws, 5, 2, heads)
    ws.row_dimensions[5].height = 30
    for col in range(4, 4 + len(heads)):
        ws.column_dimensions[L(col)].width = 11
    ws.column_dimensions[L(2 + len(heads) - 2)].width = 40
    r = 6
    for c in CCYS:
        ac_row, b_row = grid_rows[c]
        sh = q(f"MOPO {c}")
        for j, p in enumerate(PROFILES):
            ws.cell(row=r, column=2, value=LABEL[c]).font = F_B
            ws.cell(row=r, column=3, value=p)
            for k, a in enumerate(ASSET_CLASSES):
                ws.cell(row=r, column=4 + k, value=f"={sh}!{L(3 + j)}{ac_row[a]}").number_format = PCT
                ws.cell(row=r, column=9 + k, value=f"={sh}!{L(10 + j)}{ac_row[a]}").number_format = PCT
                ws.cell(row=r, column=4 + k).fill = fill(AC_FILL[a])
            ws.cell(row=r, column=14, value=f"={sh}!{L(3 + j)}27").number_format = PCT
            usd_r = 31 + ([HOME[c]] + [k for k in FX if k != HOME[c]]).index("USD")
            ws.cell(row=r, column=15, value=f"={sh}!{L(3 + j)}{usd_r}").number_format = PCT
            unf = model["res"][c][p]["unfilled"]
            tot = sum(model["saa"][c][p][b] for b in unf)
            ws.cell(row=r, column=16, value=(", ".join(unf) + f" ({tot:.1f}%)") if unf else "-").font = F_NOTE
            ws.cell(row=r, column=17, value=f'=IF(ABS(N{r}-1)<0.00001,"ok","CHECK")')
            r += 1
        r += 1
    ws.freeze_panes = "D6"


def main():
    model = json.load(open(sys.argv[1]))
    wb = Workbook()
    sheet_method(wb, model)
    grid_rows, usd_rows = {}, None
    sheet_saa(wb, model)
    lines_rng = {}
    for c in CCYS:
        rows, rng = sheet_lines(wb, model, c, usd_rows)
        if c == "USD":
            usd_rows = rows
        lines_rng[c] = rng
    for i, c in enumerate(CCYS):
        grid_rows[c] = sheet_grid(wb, model, c, lines_rng[c])
    sheet_overview(wb, model, grid_rows)
    order = ["Method", "Overview"] + [f"MOPO {c}" for c in CCYS] + [f"Lines {c}" for c in CCYS] + ["SAA"]
    wb._sheets = [wb[n] for n in order]
    for ws in wb.worksheets:
        ws.sheet_properties.tabColor = ORANGE if ws.title.startswith("MOPO") else ("FFA400" if ws.title.startswith("Lines") else "4B5F80")
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.active = 1
    wb.calculation.fullCalcOnLoad = True
    wb.save(sys.argv[2])
    print("saved", sys.argv[2], [w.title for w in wb.worksheets])


if __name__ == "__main__":
    main()
