"""Build the formula-driven multi-currency ADV MOPO workbook.

usage: python3 build_excel.py taa_lib.json model.json out.xlsx
"""
import json
import sys

from openpyxl import Workbook
from openpyxl.chart import DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

from mopo_model import (ASSET_CLASSES, BUCKETS, CCYS, FX_ORDER, HOME, LABEL, MOPO_USD, REGION_CCY, USD_TAA_NOTE,
                        FI_HOME, hedge_ratio)

ORANGE, NAVY, INK = "FF6C0E", "002060", "202945"
AC_FILL = {"CASH": "9DD8DF", "FIXED INCOME": "C6E0B4", "EQUITY": "FFE699", "ALTERNATIVES": "F8CBAD",
           "COMMODITIES": "DDB8E6"}
PCT = "0.0%;-0.0%;0.0%"
F_IN = Font(name="Calibri", size=10, color="0000FF")
F_N = Font(name="Calibri", size=10, color="000000")
F_B = Font(name="Calibri", size=10, bold=True)
F_H = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
F_T = Font(name="Calibri", size=16, bold=True, color=ORANGE, underline="single")
F_NOTE = Font(name="Calibri", size=9, italic=True, color="595959")
THIN = Side(style="thin", color="000000")
SHEET = {c: f"MOPO {LABEL[c]}" for c in CCYS}


def fill(hexc):
    return PatternFill("solid", fgColor=hexc)


def hdr(ws, row, col, labels, color=ORANGE):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=t)
        c.font, c.fill = F_H, fill(color)
        c.alignment = Alignment(horizontal="center" if i else "left", vertical="center", wrap_text=True)


def setw(ws, widths):
    for k, v in widths.items():
        ws.column_dimensions[k].width = v


def q(s):
    return "'" + s + "'"


# ------------------------------------------------------------------------------------------------
def sheet_method(wb):
    ws = wb.active
    ws.title = "Method"
    ws.sheet_view.showGridLines = False
    setw(ws, {"A": 2, "B": 34, "C": 120})
    ws["B2"] = "ADV MOPO Balanced - multi-currency transposition of the USD model portfolio"
    ws["B2"].font = F_T
    rows = [
        ("Purpose", "Replicate the logic of the SYZ TAA across reference currencies and apply it to the USD ADV MOPO "
                    "(Balanced, Aug-26) to obtain EUR, GBP, CHF-Global and CHF-Domestic versions, each compared with its "
                    "own currency TAA (USD with USD, EUR with EUR, ...)."),
        ("", ""),
        ("TAA LOGIC (decoded)", ""),
        ("1. Asset classes", "Equity, Alternatives and Gold TAA are the same in every currency (Balanced: 47 / 10 / 3). "
                             "CHF moves 1% from fixed income to cash (5 / 35 vs 4 / 36) and tilts FI: fewer govies 1-10, more IG and HY."),
        ("2. Equity regions", "US, Japan and EM are fixed. The European sleeve (Eurozone + UK + Switzerland = 12.5%) is tilted to "
                              "the home market (EUR: EZ 10; GBP: UK 7; CHF: CH 9). CHF-Domestic also moves about half of US "
                              "equity into Swiss equity (US 14, CH 24)."),
        ("3. FX exposure", "Govies, IG and HY are held in the home currency (hedged share classes). USD exposure = US equity + "
                           "hedge funds + EM debt + gold. 50% of US equity, EM debt and hedge funds is hedged; gold, GBP, CHF, "
                           "JPY and EM ('Other') equity exposure is unhedged. Home currency = 100% minus the rest."),
        ("   check", "This rule reproduces the FX Net Exposure of all 24 TAA pages (4 currencies x 6 profiles) to 0.1%."),
        ("   CHF-Domestic", "Net exposure treats hedge funds as fully hedged, but the PDF's 'FX Hedging' line still shows 50% "
                           "of them (13.8% shown vs 18.8% implied). The workbook follows the net exposure (100% hedge)."),
        ("4. USD TAA", USD_TAA_NOTE + " Edit the blue cells in 'TAA Balanced' if an official USD TAA is available."),
        ("", ""),
        ("MOPO TRANSPOSITION", ""),
        ("Rule", "For every TAA bucket b and currency c:  MOPO_c[b] = MOPO_USD[b] + (TAA_c[b] - TAA_USD[b]). "
                 "The MOPO therefore keeps exactly the same active bets versus its TAA in every currency."),
        ("Lines in a bucket", "Scaled pro rata (bucket factor), rounded to 0.5%. One anchor line per bucket absorbs the rounding "
                              "so the bucket hits its target. A bucket empty in USD but required by the home TAA gets a "
                              "'vehicle to be selected' line (GBP: UK equity)."),
        ("Currency matching", "Cash and govies / IG / HY: home currency or home-hedged share class. US-bucket equities, EM debt "
                              "and alternatives: listed currency plus a 50% FX overlay (100% for alternatives in CHF-Domestic). "
                              "Gold, commodities and non-USD equity regions: unhedged."),
        ("", ""),
        ("SHEETS", ""),
        ("TAA Balanced", "Balanced TAA / SAA per currency (from the PDFs; USD derived), shifts vs USD, FX rule rebuilt with formulas."),
        ("Rules", "Exposure currency and hedge ratio per TAA bucket and currency (inputs)."),
        ("MOPO <ccy>", "Holdings with formulas, bucket targets, MOPO vs TAA table, FX net exposure, FX hedging, chart."),
        ("Overview", "All currencies side by side, with checks (total = 100%, same active bets)."),
        ("TAA Library", "All profiles of the four TAA PDFs, as extracted."),
        ("", ""),
        ("POINTS TO VALIDATE", ""),
        ("Bucket mapping", "Global / thematic equity funds (AI, nuclear, mining, infrastructure, defence, JPM Global Select) and "
                           "the 10% structured products are mapped to the US bucket. Axiom Obligataire mapped to Corporate IG."),
        ("Share classes", "Hedged share-class ISINs are not included: to be confirmed with the product team for each line."),
        ("Data", "ISIN 'CH13040563093' (Syz USD HQ Credit 2032) has 13 characters. iMGP Japan is listed in JPY but named "
                 "'USD Hedged'; the TAA logic assumes an unhedged JPY exposure."),
        ("Source", "Visible sheet 'Model Portfolio' of Model_Portfolio_Advisory_Balanced_USD_AUG26. The hidden older sheet "
                   "'Model Portfolio (2)' was not used."),
        ("Conventions", "Blue font = input; black = formula. Weights in % of portfolio."),
    ]
    r = 4
    for a, b in rows:
        ws.cell(row=r, column=2, value=a).font = F_B if a and a.isupper() or a in ("Rule",) else F_N
        if a.isupper() and a:
            ws.cell(row=r, column=2).font = Font(bold=True, color=ORANGE, size=11)
        c = ws.cell(row=r, column=3, value=b)
        c.font, c.alignment = F_N, Alignment(wrap_text=True, vertical="top")
        ws.cell(row=r, column=2).alignment = Alignment(vertical="top")
        if len(b) > 120:
            ws.row_dimensions[r].height = 15 * (len(b) // 120 + 1)
        r += 1


# ------------------------------------------------------------------------------------------------
TAA_ROW0 = 6  # first bucket row on 'TAA Balanced'
TAA_ROWS = {}  # bucket / asset class -> row


def sheet_taa(wb, model):
    taa = model["taa"]
    ws = wb.create_sheet("TAA Balanced")
    ws.sheet_view.showGridLines = False
    setw(ws, {"A": 2, "B": 16, "C": 14})
    for i in range(4, 4 + 25):
        ws.column_dimensions[L(i)].width = 11
    ws["B2"] = "SYZ TAA Balanced by reference currency"
    ws["B2"].font = F_T
    ws["B3"] = "Source: SYZ TAA PDFs (EUR, GBP, CHF-Global, CHF-Domestic). USD derived - blue cells, see Method."
    ws["B3"].font = F_NOTE
    # blocks: TAA D-H, SAA J-N, shift vs USD P-T
    blocks = [("TAA", 4), ("SAA", 10), ("TAA shift vs USD", 16)]
    for name, c0 in blocks:
        ws.cell(row=4, column=c0, value=name).font = Font(bold=True, color=ORANGE)
        hdr(ws, 5, c0, [LABEL[c] for c in CCYS])
    hdr(ws, 5, 2, ["Bucket", "Asset class"])
    # rows: asset class header row then its buckets
    r = TAA_ROW0
    for ac in ASSET_CLASSES:
        TAA_ROWS[ac] = r
        ws.cell(row=r, column=2, value=ac).font = F_B
        for col in range(2, 21):
            if col not in (9, 15):
                ws.cell(row=r, column=col).fill = fill(AC_FILL[ac])
        r += 1
        for b, a in BUCKETS:
            if a != ac:
                continue
            TAA_ROWS[b] = r
            ws.cell(row=r, column=2, value=b).font = F_N
            ws.cell(row=r, column=3, value=ac).font = F_NOTE
            r += 1
    last = r - 1
    for name, c0 in blocks:
        for j, c in enumerate(CCYS):
            col = c0 + j
            for ac in ASSET_CLASSES:
                kids = [TAA_ROWS[b] for b, a in BUCKETS if a == ac]
                cell = ws.cell(row=TAA_ROWS[ac], column=col,
                               value=f"=SUM({L(col)}{kids[0]}:{L(col)}{kids[-1]})")
                cell.font, cell.number_format = F_B, PCT
            for b, _ in BUCKETS:
                cell = ws.cell(row=TAA_ROWS[b], column=col)
                if name == "TAA shift vs USD":
                    cell.value = f"={L(4 + j)}{TAA_ROWS[b]}-$D{TAA_ROWS[b]}"
                    cell.font = F_N
                else:
                    cell.value = taa[c][name][b] / 100
                    cell.font = F_IN
                cell.number_format = PCT
    tr = last + 1
    for name, c0 in blocks:
        ws.cell(row=tr, column=2, value="TOTAL").font = F_H
        for j in range(5):
            col = c0 + j
            ws.cell(row=tr, column=col,
                    value=f"=SUM({','.join(L(col) + str(TAA_ROWS[a]) for a in ASSET_CLASSES)})").number_format = PCT
            ws.cell(row=tr, column=col).font = F_H
        for col in list(range(2, 4)) + list(range(c0, c0 + 5)):
            ws.cell(row=tr, column=col).fill = fill(NAVY)
    TAA_ROWS["TOTAL"] = tr
    for b in ("US", "Eurozone", "UK", "Switzerland"):
        ws.cell(row=TAA_ROWS[b], column=4).comment = Comment(USD_TAA_NOTE, "MOPO model")

    # FX block: PDF vs rule
    r = tr + 3
    ws.cell(row=r, column=2, value="FX Net Exposure - as published (USD derived)").font = Font(bold=True, color=ORANGE)
    ws.cell(row=r, column=10, value="FX Net Exposure - rebuilt with the decoded rule ('Rules' sheet)").font = Font(bold=True, color=ORANGE)
    ws.cell(row=r, column=16, value="Rule minus published").font = Font(bold=True, color=ORANGE)
    hdr(ws, r + 1, 4, [LABEL[c] for c in CCYS]); hdr(ws, r + 1, 10, [LABEL[c] for c in CCYS]); hdr(ws, r + 1, 16, [LABEL[c] for c in CCYS])
    hdr(ws, r + 1, 2, ["Currency", ""])
    fx_rows = {}
    b_first, b_last = TAA_ROWS[BUCKETS[0][0]], TAA_ROWS[BUCKETS[-1][0]]
    # rules sheet ranges built in sheet_rules: exposure column and hedge column per ccy, rows aligned to TAA rows
    for i, k in enumerate(FX_ORDER + ["Hedging USD"]):
        rr = r + 2 + i
        fx_rows[k] = rr
        ws.cell(row=rr, column=2, value=k).font = F_B if k.startswith("Hedging") else F_N
        for j, c in enumerate(CCYS):
            src = taa[c]["HEDGE"] if k.startswith("Hedging") else taa[c]["FX"]
            kk = "USD" if k.startswith("Hedging") else k
            cell = ws.cell(row=rr, column=4 + j, value=src.get(kk, 0.0) / 100)
            cell.font, cell.number_format = F_IN, PCT
            ec, hc = RULE_COLS[c]
            exp_rng = f"Rules!${ec}${b_first}:${ec}${b_last}"
            hed_rng = f"Rules!${hc}${b_first}:${hc}${b_last}"
            w_rng = f"${L(4 + j)}${b_first}:${L(4 + j)}${b_last}"
            if k.startswith("Hedging"):
                f = f'=SUMPRODUCT(({exp_rng}="USD")*({exp_rng}<>"{HOME[c]}")*{w_rng}*{hed_rng})'
            elif k == HOME[c]:
                others = [L(10 + j) + str(r + 2 + x) for x, kk2 in enumerate(FX_ORDER) if kk2 != k]
                f = "=1-" + "-".join(others)
            else:
                f = f'=SUMPRODUCT(({exp_rng}="{k}")*{w_rng}*(1-{hed_rng}))'
            c2 = ws.cell(row=rr, column=10 + j, value=f)
            c2.number_format, c2.font = PCT, F_N
            c3 = ws.cell(row=rr, column=16 + j, value=f"=ROUND({L(10 + j)}{rr}-{L(4 + j)}{rr},3)")
            c3.number_format, c3.font = PCT, F_N
    ws.cell(row=r + 2 + len(FX_ORDER) + 2, column=2,
            value="Differences of +/-0.1% come from the one-decimal rounding of the published figures. "
                  "CHF-Domestic hedging: the PDF shows 13.8%; with hedge funds fully hedged (as its net exposure implies) the rule gives 18.8%.").font = F_NOTE
    ws.freeze_panes = "D6"
    return fx_rows


RULE_COLS = {}


def sheet_rules(wb):
    """Exposure currency and hedge ratio per bucket and reference currency. Rows aligned with 'TAA Balanced'."""
    ws = wb.create_sheet("Rules")
    ws.sheet_view.showGridLines = False
    setw(ws, {"A": 2, "B": 16, "C": 14})
    ws["B2"] = "FX rules by TAA bucket (inputs)"
    ws["B2"].font = F_T
    ws["B3"] = ("Exposure: currency the bucket exposes the investor to. 'LINE' = currency of the holding (EM debt, "
                "alternatives, commodities). Hedge: share of non-home exposure hedged back to the home currency.")
    ws["B3"].font = F_NOTE
    for j, c in enumerate(CCYS):
        ec, hc = 4 + 2 * j, 5 + 2 * j
        RULE_COLS[c] = (L(ec), L(hc))
        ws.column_dimensions[L(ec)].width = 11
        ws.column_dimensions[L(hc)].width = 9
        ws.cell(row=4, column=ec, value=LABEL[c]).font = F_B
        hdr(ws, 5, ec, ["Exposure", "Hedge"])
    hdr(ws, 5, 2, ["Bucket", "Asset class"])
    for b, ac in BUCKETS:
        r = TAA_ROWS[b]
        ws.cell(row=r, column=2, value=b)
        ws.cell(row=r, column=3, value=ac).font = F_NOTE
        for j, c in enumerate(CCYS):
            ec, hc = 4 + 2 * j, 5 + 2 * j
            if b == "Cash" or b in FI_HOME:
                e = HOME[c]
            elif b in REGION_CCY:
                e = REGION_CCY[b]
            else:
                e = "USD"  # TAA level: EM debt, hedge funds, gold, commodities are USD
            ws.cell(row=r, column=ec, value=e).font = F_IN
            cell = ws.cell(row=r, column=hc, value=hedge_ratio(b, c))
            cell.font, cell.number_format = F_IN, "0%"
    # line-level exposure override for MOPO: 'LINE' buckets
    r0 = TAA_ROWS["COMMODITIES"] + 4
    ws.cell(row=r0, column=2, value="Buckets whose MOPO exposure follows the holding's currency (EM debt, alternatives, gold, "
                                    "commodities) use the listed currency of the line; all other buckets use the exposure above.").font = F_NOTE
    for ac in ASSET_CLASSES:
        ws.cell(row=TAA_ROWS[ac], column=2, value=ac).font = F_B
    ws.freeze_panes = "D6"


LINE_BUCKETS = {"EM Debt", "Hedge Funds", "Gold", "Commodities"}


# ------------------------------------------------------------------------------------------------
HOLD_R0 = 8          # first holdings row
SUM_C0 = 18          # bucket table start column (R)


def sheet_mopo(wb, model, c, usd_rows):
    lines = model["versions"][c]["lines"]
    ws = wb.create_sheet(SHEET[c])
    ws.sheet_view.showGridLines = False
    setw(ws, {"A": 2, "B": 15, "C": 46, "D": 10, "E": 7, "F": 13, "G": 13, "H": 7, "I": 8, "J": 8, "K": 8,
              "L": 20, "M": 8, "N": 7, "O": 8, "P": 50, "Q": 3})
    for i in range(SUM_C0, SUM_C0 + 11):
        ws.column_dimensions[L(i)].width = 11
    ws.column_dimensions[L(SUM_C0)].width = 15
    tcol = 4 + CCYS.index(c)  # column of this currency in 'TAA Balanced' TAA block
    scol = 10 + CCYS.index(c)
    ws["B2"] = f"Balanced ADV MOPO {LABEL[c]}"
    ws["B2"].font = F_T
    ws["B3"] = (f"Reference currency {HOME[c]}. Weights transposed from 'MOPO USD' with the TAA shift of each bucket "
                f"({LABEL[c]} TAA minus USD TAA)." if c != "USD" else
                "Reference portfolio (Model Portfolio, Aug-26). Edit the blue weights: every other currency follows.")
    ws["B3"].font = F_NOTE
    ws["B4"] = "Home currency"
    ws["C4"] = HOME[c]
    ws["C4"].font = F_B
    ws["B5"] = "Rounding step"
    ws["C5"] = 0.005
    ws["C5"].font, ws["C5"].number_format = F_IN, "0.0%"
    hdr(ws, HOLD_R0 - 1, 2, ["ISIN", "Name", "Type", "Listed ccy", "TAA bucket", "Asset class", "Anchor",
                             "USD weight", "Weight", "Change vs USD", "Share class / FX treatment",
                             "Exposure ccy", "Hedge", "Hedged", "Note"])
    ws.row_dimensions[HOLD_R0 - 1].height = 28
    # bucket table location
    brow0 = HOLD_R0
    brow = {b: brow0 + i for i, (b, _) in enumerate(BUCKETS)}
    n = len(lines)
    first, lastr = HOLD_R0, HOLD_R0 + n - 1
    rng = lambda col: f"${col}${first}:${col}${lastr}"
    ec, hc = RULE_COLS[c]
    rows_out = {}
    for i, ln in enumerate(lines):
        r = HOLD_R0 + i
        rows_out[ln["name"]] = r
        ws.cell(row=r, column=2, value=ln["isin"])
        ws.cell(row=r, column=3, value=ln["name"])
        ws.cell(row=r, column=4, value=ln["type"])
        ws.cell(row=r, column=5, value=ln["listed"]).font = F_IN
        ws.cell(row=r, column=6, value=ln["bucket"]).font = F_IN
        ws.cell(row=r, column=7, value=f"=VLOOKUP(F{r},Rules!$B$6:$C$40,2,FALSE)")
        ws.cell(row=r, column=8, value="Y" if ln["anchor"] else "N").font = F_IN
        if c == "USD":
            ws.cell(row=r, column=9, value=f"=J{r}")
            ws.cell(row=r, column=10, value=ln["w"] / 100).font = F_IN
        else:
            if ln["placeholder"]:
                ws.cell(row=r, column=9, value=0)
            else:
                ws.cell(row=r, column=9, value=f"={q(SHEET['USD'])}!J{usd_rows[ln['name']]}")
            fac = f"VLOOKUP(F{r},${L(SUM_C0)}${brow0}:${L(SUM_C0 + 6)}${brow0 + len(BUCKETS) - 1},7,FALSE)"
            tgt = f"VLOOKUP(F{r},${L(SUM_C0)}${brow0}:${L(SUM_C0 + 6)}${brow0 + len(BUCKETS) - 1},6,FALSE)"
            ws.cell(row=r, column=10, value=(
                f'=IF(H{r}="Y",{tgt}-SUMIFS({rng("J")},{rng("F")},F{r},{rng("H")},"N"),'
                f'ROUND(I{r}*{fac}/$C$5,0)*$C$5)'))
        ws.cell(row=r, column=11, value=f"=J{r}-I{r}")
        ws.cell(row=r, column=12, value=ln["share_class"])
        ws.cell(row=r, column=13, value=(
            f'=IF(OR(F{r}="EM Debt",F{r}="Hedge Funds",F{r}="Gold",F{r}="Commodities"),E{r},'
            f'INDEX(Rules!${ec}$1:${ec}$60,MATCH(F{r},Rules!$B$1:$B$60,0)))'))
        ws.cell(row=r, column=14, value=(
            f'=IF(M{r}=$C$4,0,INDEX(Rules!${hc}$1:${hc}$60,MATCH(F{r},Rules!$B$1:$B$60,0)))'))
        ws.cell(row=r, column=15, value=f"=J{r}*N{r}")
        ws.cell(row=r, column=16, value=ln["note"]).font = F_NOTE
        for col in (9, 10, 11, 14, 15):
            ws.cell(row=r, column=col).number_format = PCT if col != 14 else "0%"
        ws.cell(row=r, column=11).number_format = "+0.0%;-0.0%;\"-\""
        for col in range(2, 17):
            cc = ws.cell(row=r, column=col)
            if cc.font == Font() or cc.font.color is None:
                pass
            cc.border = Border(bottom=Side(style="hair", color="BFBFBF"))
            if ln["placeholder"]:
                cc.fill = fill("FFF2CC")
        ws.cell(row=r, column=7).font = F_NOTE
    tr = lastr + 1
    ws.cell(row=tr, column=3, value="TOTAL").font = F_H
    for col, f in ((9, f"=SUM(I{first}:I{lastr})"), (10, f"=SUM(J{first}:J{lastr})"), (15, f"=SUM(O{first}:O{lastr})")):
        ws.cell(row=tr, column=col, value=f).number_format = PCT
        ws.cell(row=tr, column=col).font = F_H
    for col in range(2, 17):
        ws.cell(row=tr, column=col).fill = fill(NAVY)
    dv = DataValidation(type="list", formula1='"Y,N"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(f"H{first}:H{lastr}")

    # --- bucket table -----------------------------------------------------------------------
    ws.cell(row=brow0 - 2, column=SUM_C0, value="Bucket targets").font = Font(bold=True, color=ORANGE)
    hdr(ws, brow0 - 1, SUM_C0, ["Bucket", "Asset class", "MOPO USD", f"TAA {LABEL[c]}", "TAA USD", "Target",
                                "Factor", f"MOPO {LABEL[c]}", "Diff vs TAA", f"SAA {LABEL[c]}", "Check"])
    ws.row_dimensions[brow0 - 1].height = 28
    for b, ac in BUCKETS:
        r = brow[b]
        C = lambda k: L(SUM_C0 + k)
        ws.cell(row=r, column=SUM_C0, value=b)
        ws.cell(row=r, column=SUM_C0 + 1, value=ac).font = F_NOTE
        usdsh = q(SHEET["USD"])
        ws.cell(row=r, column=SUM_C0 + 2, value=f"=SUMIFS({usdsh}!$J:$J,{usdsh}!$F:$F,{C(0)}{r})")
        ws.cell(row=r, column=SUM_C0 + 3, value=f"='TAA Balanced'!{L(tcol)}{TAA_ROWS[b]}")
        ws.cell(row=r, column=SUM_C0 + 4, value=f"='TAA Balanced'!$D{TAA_ROWS[b]}")
        ws.cell(row=r, column=SUM_C0 + 5, value=f"={C(2)}{r}+{C(3)}{r}-{C(4)}{r}")
        ws.cell(row=r, column=SUM_C0 + 6, value=f"=IF({C(2)}{r}=0,0,{C(5)}{r}/{C(2)}{r})")
        ws.cell(row=r, column=SUM_C0 + 7, value=f"=SUMIFS({rng('J')},{rng('F')},{C(0)}{r})")
        ws.cell(row=r, column=SUM_C0 + 8, value=f"={C(7)}{r}-{C(3)}{r}")
        ws.cell(row=r, column=SUM_C0 + 9, value=f"='TAA Balanced'!{L(scol)}{TAA_ROWS[b]}")
        ws.cell(row=r, column=SUM_C0 + 10, value=f'=IF(ABS({C(7)}{r}-{C(5)}{r})<0.00001,"ok","CHECK")')
        for k in range(2, 10):
            ws.cell(row=r, column=SUM_C0 + k).number_format = PCT if k != 6 else "0.000"
        ws.cell(row=r, column=SUM_C0 + 8).number_format = "+0.0%;-0.0%;0.0%"
        for k in range(0, 11):
            ws.cell(row=r, column=SUM_C0 + k).fill = fill(AC_FILL[ac]) if k < 2 else PatternFill()
    if c == "USD":
        pass

    # --- presentation block: MOPO vs TAA (asset class + bucket) -----------------------------
    p0 = brow0 + len(BUCKETS) + 3
    ws.cell(row=p0 - 1, column=SUM_C0, value=f"Balanced Asset Allocation {LABEL[c]} - MOPO vs TAA").font = Font(bold=True, color=ORANGE, size=12)
    hdr(ws, p0, SUM_C0, ["", "MOPO", "TAA", "DIFF.", "SAA"])
    r = p0 + 1
    ac_rows = {}
    for ac in ASSET_CLASSES:
        ac_rows[ac] = r
        ws.cell(row=r, column=SUM_C0, value=ac).font = F_B
        for k, src in ((1, 7), (2, 3), (4, 9)):
            ws.cell(row=r, column=SUM_C0 + k, value=(
                f"=SUMIFS(${L(SUM_C0 + src)}${brow0}:${L(SUM_C0 + src)}${brow0 + len(BUCKETS) - 1},"
                f"${L(SUM_C0 + 1)}${brow0}:${L(SUM_C0 + 1)}${brow0 + len(BUCKETS) - 1},{L(SUM_C0)}{r})"))
        ws.cell(row=r, column=SUM_C0 + 3, value=f"={L(SUM_C0 + 1)}{r}-{L(SUM_C0 + 2)}{r}")
        for k in range(0, 5):
            cc = ws.cell(row=r, column=SUM_C0 + k)
            cc.fill, cc.number_format = fill(AC_FILL[ac]), PCT
            cc.font = F_B
            cc.border = Border(bottom=THIN)
        r += 1
        for b, a in BUCKETS:
            if a != ac:
                continue
            ws.cell(row=r, column=SUM_C0, value="     " + b).font = F_N
            ws.cell(row=r, column=SUM_C0 + 1, value=f"={L(SUM_C0 + 7)}{brow[b]}")
            ws.cell(row=r, column=SUM_C0 + 2, value=f"={L(SUM_C0 + 3)}{brow[b]}")
            ws.cell(row=r, column=SUM_C0 + 3, value=f"={L(SUM_C0 + 1)}{r}-{L(SUM_C0 + 2)}{r}")
            ws.cell(row=r, column=SUM_C0 + 4, value=f"={L(SUM_C0 + 9)}{brow[b]}")
            for k in range(1, 5):
                ws.cell(row=r, column=SUM_C0 + k).number_format = PCT
            r += 1
    ws.cell(row=r, column=SUM_C0, value="TOTAL").font = F_H
    for k in (1, 2, 4):
        ws.cell(row=r, column=SUM_C0 + k,
                value="=" + "+".join(f"{L(SUM_C0 + k)}{ac_rows[a]}" for a in ASSET_CLASSES)).number_format = PCT
    for k in range(0, 5):
        ws.cell(row=r, column=SUM_C0 + k).fill = fill(NAVY)
        ws.cell(row=r, column=SUM_C0 + k).font = F_H
    total_row = r

    # FX net exposure MOPO vs TAA
    fx0 = p0
    fc = SUM_C0 + 6
    ws.cell(row=fx0 - 1, column=fc, value="FX Net Exposure").font = Font(bold=True, color=ORANGE, size=12)
    hdr(ws, fx0, fc, ["", "MOPO", "TAA", "DIFF."])
    fx_rows = {}
    for i, k in enumerate(FX_ORDER):
        fx_rows[k] = fx0 + 1 + i
    order = [HOME[c]] + [k for k in FX_ORDER if k != HOME[c]]
    for i, k in enumerate(order):
        rr = fx0 + 1 + i
        ws.cell(row=rr, column=fc, value=k)
        if k == HOME[c]:
            ws.cell(row=rr, column=fc + 1, value=f"=1-SUM({L(fc + 1)}{rr + 1}:{L(fc + 1)}{rr + len(order) - 1})")
        else:
            ws.cell(row=rr, column=fc + 1, value=f'=SUMIFS({rng("J")},{rng("M")},"{k}")-SUMIFS({rng("O")},{rng("M")},"{k}")')
        ws.cell(row=rr, column=fc + 2, value=f"=INDEX('TAA Balanced'!${L(tcol)}:${L(tcol)},MATCH(\"{k}\",'TAA Balanced'!$B:$B,0))")
        ws.cell(row=rr, column=fc + 3, value=f"={L(fc + 1)}{rr}-{L(fc + 2)}{rr}")
        for k2 in (1, 2, 3):
            ws.cell(row=rr, column=fc + k2).number_format = PCT
    h0 = fx0 + len(order) + 2
    ws.cell(row=h0 - 1, column=fc, value="FX Hedging").font = Font(bold=True, color=ORANGE, size=12)
    hdr(ws, h0, fc, ["", "MOPO", "TAA", "DIFF."])
    for i, k in enumerate(["USD", "EUR"]):
        rr = h0 + 1 + i
        ws.cell(row=rr, column=fc, value=k)
        ws.cell(row=rr, column=fc + 1, value=f'=SUMIFS({rng("O")},{rng("M")},"{k}")')
        ws.cell(row=rr, column=fc + 2, value=(f"=INDEX('TAA Balanced'!${L(tcol)}:${L(tcol)},MATCH(\"Hedging USD\",'TAA Balanced'!$B:$B,0))"
                                              if k == "USD" else 0))
        ws.cell(row=rr, column=fc + 3, value=f"={L(fc + 1)}{rr}-{L(fc + 2)}{rr}")
        for k2 in (1, 2, 3):
            ws.cell(row=rr, column=fc + k2).number_format = PCT
    if c == "CHF-DOMESTIC":
        ws.cell(row=h0 + 3, column=fc, value="TAA hedging as published (13.8%); 18.8% if hedge funds are fully hedged as in the net exposure.").font = F_NOTE

    # doughnut chart on MOPO asset classes
    ch = DoughnutChart(holeSize=60)
    ch.title = f"MOPO {LABEL[c]} by asset class"
    labels = Reference(ws, min_col=SUM_C0, min_row=p0 + 1, max_row=total_row - 1)
    # use a helper range with only asset-class rows
    hc0 = SUM_C0 + 11
    for i, ac in enumerate(ASSET_CLASSES):
        ws.cell(row=p0 + 1 + i, column=hc0, value=ac).font = F_NOTE
        ws.cell(row=p0 + 1 + i, column=hc0 + 1, value=f"={L(SUM_C0 + 1)}{ac_rows[ac]}").number_format = PCT
    data = Reference(ws, min_col=hc0 + 1, min_row=p0 + 1, max_row=p0 + 5)
    labels = Reference(ws, min_col=hc0, min_row=p0 + 1, max_row=p0 + 5)
    ch.add_data(data, titles_from_data=False)
    ch.set_categories(labels)
    s = ch.series[0]
    for i, ac in enumerate(ASSET_CLASSES):
        pt = DataPoint(idx=i)
        pt.graphicalProperties.solidFill = AC_FILL[ac]
        pt.graphicalProperties.line.solidFill = "FFFFFF"
        s.dPt.append(pt)
    s.dLbls = DataLabelList()
    s.dLbls.showPercent = False
    s.dLbls.showVal = True
    s.dLbls.showSerName = False
    s.dLbls.showCatName = False
    s.dLbls.showLeaderLines = False
    s.dLbls.numFmt = "0.0%"
    ch.legend.position = "t"
    ch.height, ch.width = 7.5, 10
    ws.add_chart(ch, f"{L(fc)}{h0 + 5}")
    ws.freeze_panes = f"D{HOLD_R0}"
    return rows_out, {"ac_rows": ac_rows, "brow": brow, "fx_rows": {k: fx0 + 1 + i for i, k in enumerate(order)},
                      "hedge_row": h0 + 1, "total": tr, "p0": p0, "fc": fc}


# ------------------------------------------------------------------------------------------------
def sheet_overview(wb, model, refs):
    ws = wb.create_sheet("Overview", 1)
    ws.sheet_view.showGridLines = False
    setw(ws, {"A": 2, "B": 18})
    for i in range(3, 3 + 16):
        ws.column_dimensions[L(i)].width = 9.5
    ws["B2"] = "ADV MOPO Balanced - all currencies"
    ws["B2"].font = F_T
    ws["B3"] = "MOPO, TAA and difference per reference currency. The DIFF columns are identical by construction (same active bets)."
    ws["B3"].font = F_NOTE
    for j, c in enumerate(CCYS):
        c0 = 3 + j * 3
        ws.merge_cells(start_row=5, start_column=c0, end_row=5, end_column=c0 + 2)
        ws.cell(row=5, column=c0, value=LABEL[c]).font = F_H
        ws.cell(row=5, column=c0).fill = fill(NAVY)
        ws.cell(row=5, column=c0).alignment = Alignment(horizontal="center")
        hdr(ws, 6, c0, ["MOPO", "TAA", "DIFF."])
    hdr(ws, 6, 2, [""])
    r = 7
    for ac in ASSET_CLASSES:
        items = [(ac, True)] + [(b, False) for b, a in BUCKETS if a == ac]
        for name, is_ac in items:
            ws.cell(row=r, column=2, value=name if is_ac else "   " + name).font = F_B if is_ac else F_N
            for j, c in enumerate(CCYS):
                c0 = 3 + j * 3
                rf = refs[c]
                sh = q(SHEET[c])
                if is_ac:
                    src = rf["ac_rows"][ac]
                    m, t = f"={sh}!{L(SUM_C0 + 1)}{src}", f"={sh}!{L(SUM_C0 + 2)}{src}"
                else:
                    src = rf["brow"][name]
                    m, t = f"={sh}!{L(SUM_C0 + 7)}{src}", f"={sh}!{L(SUM_C0 + 3)}{src}"
                ws.cell(row=r, column=c0, value=m)
                ws.cell(row=r, column=c0 + 1, value=t)
                ws.cell(row=r, column=c0 + 2, value=f"={L(c0)}{r}-{L(c0 + 1)}{r}")
                for k in range(3):
                    cc = ws.cell(row=r, column=c0 + k)
                    cc.number_format = PCT if k < 2 else "+0.0%;-0.0%;\"-\""
                    if is_ac:
                        cc.fill, cc.font = fill(AC_FILL[ac]), F_B
            if is_ac:
                ws.cell(row=r, column=2).fill = fill(AC_FILL[ac])
            r += 1
    ws.cell(row=r, column=2, value="TOTAL").font = F_H
    for j, c in enumerate(CCYS):
        c0 = 3 + j * 3
        for k in range(2):
            ws.cell(row=r, column=c0 + k, value=f"=SUMIFS({L(c0 + k)}7:{L(c0 + k)}{r - 1},$B7:$B{r - 1},\"<>   *\")").number_format = PCT
    for col in range(2, 18):
        ws.cell(row=r, column=col).fill = fill(NAVY)
        ws.cell(row=r, column=col).font = F_H
    r += 2
    ws.cell(row=r, column=2, value="FX Net Exposure").font = Font(bold=True, color=ORANGE, size=12)
    r += 1
    for k in FX_ORDER + ["Hedging USD"]:
        ws.cell(row=r, column=2, value=k).font = F_B if k.startswith("Hedg") else F_N
        for j, c in enumerate(CCYS):
            c0 = 3 + j * 3
            sh = q(SHEET[c])
            rf = refs[c]
            if k.startswith("Hedg"):
                m = f"={sh}!{L(rf['fc'] + 1)}{rf['hedge_row']}"
                t = f"={sh}!{L(rf['fc'] + 2)}{rf['hedge_row']}"
            else:
                m = f"={sh}!{L(rf['fc'] + 1)}{rf['fx_rows'][k]}"
                t = f"={sh}!{L(rf['fc'] + 2)}{rf['fx_rows'][k]}"
            ws.cell(row=r, column=c0, value=m).number_format = PCT
            ws.cell(row=r, column=c0 + 1, value=t).number_format = PCT
            ws.cell(row=r, column=c0 + 2, value=f"={L(c0)}{r}-{L(c0 + 1)}{r}").number_format = "+0.0%;-0.0%;\"-\""
        r += 1
    r += 1
    ws.cell(row=r, column=2, value="Checks").font = Font(bold=True, color=ORANGE, size=12)
    r += 1
    ws.cell(row=r, column=2, value="Total = 100%")
    ws.cell(row=r + 1, column=2, value="Buckets on target")
    for j, c in enumerate(CCYS):
        sh = q(SHEET[c])
        ws.cell(row=r, column=3 + j * 3, value=f'=IF(ABS({sh}!J{refs[c]["total"]}-1)<0.00001,"ok","CHECK")')
        b0 = min(refs[c]["brow"].values()); b1 = max(refs[c]["brow"].values())
        ws.cell(row=r + 1, column=3 + j * 3, value=f'=IF(COUNTIF({sh}!{L(SUM_C0 + 10)}{b0}:{L(SUM_C0 + 10)}{b1},"ok")={len(BUCKETS)},"ok","CHECK")')
    ws.freeze_panes = "C7"

    # line-by-line weights
    ws2 = wb.create_sheet("Weights by currency", 2)
    ws2.sheet_view.showGridLines = False
    setw(ws2, {"A": 2, "B": 15, "C": 50, "D": 13})
    for i in range(5, 5 + 10):
        ws2.column_dimensions[L(i)].width = 11
    ws2["B2"] = "ADV MOPO Balanced - line weights by reference currency"
    ws2["B2"].font = F_T
    hdr(ws2, 4, 2, ["ISIN", "Name", "TAA bucket"] + [LABEL[c] for c in CCYS])
    names = []
    for c in CCYS:
        for ln in model["versions"][c]["lines"]:
            if ln["name"] not in [n[1] for n in names]:
                names.append((ln["isin"], ln["name"], ln["bucket"]))
    order = {b: i for i, (b, _) in enumerate(BUCKETS)}
    names.sort(key=lambda x: order[x[2]])
    r = 5
    for isin, nm, b in names:
        ws2.cell(row=r, column=2, value=isin)
        ws2.cell(row=r, column=3, value=nm)
        ws2.cell(row=r, column=4, value=b).font = F_NOTE
        for j, c in enumerate(CCYS):
            sh = q(SHEET[c])
            cc = ws2.cell(row=r, column=5 + j, value=f"=SUMIFS({sh}!$J:$J,{sh}!$C:$C,$C{r})")
            cc.number_format = "0.0%;-0.0%;\"-\""
        ws2.cell(row=r, column=3).fill = fill(AC_FILL[dict(BUCKETS)[b]])
        r += 1
    ws2.cell(row=r, column=3, value="TOTAL").font = F_H
    for j in range(5):
        ws2.cell(row=r, column=5 + j, value=f"=SUM({L(5 + j)}5:{L(5 + j)}{r - 1})").number_format = PCT
    for col in range(2, 10):
        ws2.cell(row=r, column=col).fill = fill(NAVY)
        ws2.cell(row=r, column=col).font = F_H
    ws2.freeze_panes = "E5"


def sheet_library(wb, lib):
    ws = wb.create_sheet("TAA Library")
    ws.sheet_view.showGridLines = False
    ws["B2"] = "SYZ TAA - all profiles as extracted from the PDFs"
    ws["B2"].font = F_T
    setw(ws, {"A": 2, "B": 16})
    profs = ["Fixed Income", "Conservative", "Moderate", "Balanced", "Growth", "Equity"]
    rows = [b for b, _ in BUCKETS]
    acs = ASSET_CLASSES
    r = 4
    for c in lib:
        ws.cell(row=r, column=2, value=c).font = Font(bold=True, color=ORANGE, size=12)
        r += 1
        hdr(ws, r, 2, [""] + [f"{p} {k}" for p in profs for k in ("TAA", "SAA")])
        for j in range(3, 3 + 12):
            ws.column_dimensions[L(j)].width = 10
        ws.row_dimensions[r].height = 28
        r += 1
        all_rows = []
        for ac in acs:
            all_rows.append((ac, True))
            all_rows += [(b, False) for b, a in BUCKETS if a == ac]
        keymap = {"CASH": "CASH", "FIXED INCOME": "FIXED INCOME", "EQUITY": "EQUITY", "ALTERNATIVES": "ALTERNATIVES",
                  "COMMODITIES": "COMMODITIES"}
        for name, is_ac in all_rows:
            ws.cell(row=r, column=2, value=name).font = F_B if is_ac else F_N
            for i, p in enumerate(profs):
                d = lib[c][p]
                for k, kk in enumerate(("TAA", "SAA")):
                    cc = ws.cell(row=r, column=3 + 2 * i + k, value=d[kk][keymap.get(name, name)] / 100)
                    cc.number_format = PCT
                    if is_ac:
                        cc.font = F_B
            if is_ac:
                for col in range(2, 15):
                    ws.cell(row=r, column=col).fill = fill(AC_FILL[name])
            r += 1
        for fxk in FX_ORDER + ["Hedging USD"]:
            ws.cell(row=r, column=2, value=("FX " + fxk) if not fxk.startswith("Hedg") else fxk).font = F_NOTE
            for i, p in enumerate(profs):
                d = lib[c][p]
                v = d["HEDGE"].get("USD", 0) if fxk.startswith("Hedg") else d["FX"].get(fxk, 0)
                ws.cell(row=r, column=3 + 2 * i, value=v / 100).number_format = PCT
            r += 1
        r += 2


def main():
    lib = json.load(open(sys.argv[1]))
    model = json.load(open(sys.argv[2]))
    wb = Workbook()
    sheet_method(wb)
    sheet_taa_placeholder = None
    # TAA rows must exist before Rules (alignment) and Rules cols before the FX formulas: build TAA rows first
    global TAA_ROWS
    # pre-compute TAA row layout (same logic as sheet_taa) so Rules can be built first
    r = TAA_ROW0
    for ac in ASSET_CLASSES:
        TAA_ROWS[ac] = r; r += 1
        for b, a in BUCKETS:
            if a == ac:
                TAA_ROWS[b] = r; r += 1
    sheet_rules(wb)
    sheet_taa(wb, model)
    wb.move_sheet("TAA Balanced", offset=-1)
    usd_rows, refs = None, {}
    for c in CCYS:
        rows, rf = sheet_mopo(wb, model, c, usd_rows)
        if c == "USD":
            usd_rows = rows
        refs[c] = rf
    sheet_overview(wb, model, refs)
    sheet_library(wb, lib)
    wb.calculation.fullCalcOnLoad = True
    for ws in wb.worksheets:
        ws.sheet_properties.tabColor = ORANGE if ws.title.startswith("MOPO") else "4B5F80"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(sys.argv[3])
    print("saved", sys.argv[3], [ws.title for ws in wb.worksheets])


if __name__ == "__main__":
    main()
