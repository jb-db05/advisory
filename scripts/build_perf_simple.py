"""Simple Bloomberg workbook: ADV MOPO Balanced returns by currency over 3Y, 1Y and YTD (BDP only).

usage: python3 build_perf_simple.py saa_model.json out.xlsx

One sheet per currency, one row per holding:
  * share class: the home-currency class when the advisory list has one, otherwise the listed class with the
    TAA FX hedge (100% bonds/cash, 50% US equity / EM debt / hedge funds outside USD, 0% otherwise);
  * returns from BDP CUST_TRR_RETURN_HOLDING_PER (total return, dividends reinvested) in the class currency
    and in the portfolio currency; return used = h x local + (1 - h) x converted (hedging carry ignored);
  * a period counts only if the holding existed at its start (inception from FUND_INCEPT_DT, else ISSUE_DT,
    else the override column); best available period = 3Y, else 1Y, else YTD.
Portfolio: weighted return of the holdings with data for the period, reweighted to their weight (buy and
hold over the period, no rebalancing), with the weight covered shown next to it.
Excluded: illiquid alternatives and structured products (no price series); remaining lines rescaled.
"""
import json
import sys

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation

from build_perf_bbg import SEC, portfolio_lines
from build_pptx import GREY, NAVY, ORANGE
from mopo_saa import CCYS, HOME, LABEL

PERIODS = [("3Y", "Inputs!$B$5", "Inputs!$C$5"), ("1Y", "Inputs!$B$6", "Inputs!$C$6"),
           ("YTD", "Inputs!$B$7", "Inputs!$C$7")]
FIELD = "CUST_TRR_RETURN_HOLDING_PER"

HF = PatternFill("solid", fgColor=ORANGE)
NF = PatternFill("solid", fgColor=NAVY)
BF = PatternFill("solid", fgColor="DDEBF7")
INF = PatternFill("solid", fgColor="FFF2CC")
XF = PatternFill("solid", fgColor="F2F2F2")
WB = Font(name="Arial", bold=True, color="FFFFFF", size=9)
F = Font(name="Arial", size=9)
FB = Font(name="Arial", size=9, bold=True)
FG = Font(name="Arial", size=9, color=GREY, italic=True)
LINE = Border(bottom=Side(style="thin", color="D9D9D9"))
PCT = "0.0%"
DATE = "dd.mm.yyyy"


def hdr(ws, r, c0, vals, fill=HF):
    for j, v in enumerate(vals):
        x = ws.cell(r, c0 + j, v)
        x.font, x.fill = WB, fill
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def build(model, path):
    wb = openpyxl.Workbook()
    rd = wb.active
    rd.title = "Read me"
    inp = wb.create_sheet("Inputs")
    summ = wb.create_sheet("Summary")
    sheets = {c: wb.create_sheet(c if c != "CHF" else "CHF (Global)") for c in CCYS}

    for i, (t, f) in enumerate([
        ("ADV MOPO Balanced: returns by currency (Bloomberg BDP)", FB), ("", F),
        ("1. Open in Excel with the Bloomberg add-in and refresh (Bloomberg > Refresh Workbook).", F),
        ("2. Summary shows each portfolio over 3Y, 1Y and YTD with the weight covered; one sheet per currency has the detail.", F),
        ("3. Yellow cells are inputs: ISIN or Bloomberg ticker, share class, FX hedge %, inception date override.", F),
        ("   A holding with no Bloomberg data shows n.a.: enter a ticker in 'BBG ticker override'.", F),
        ("", F),
        ("Method", FB),
        ("* Weights: current ADV MOPO Balanced model of each currency (USD reference, rule of three on the SYZ SAA).", F),
        ("* Excluded*: illiquid alternatives (SPMO II, Co-investments, Themis II, Ares/Stepstone US direct lending) and", F),
        ("  structured products (no price series). The remaining holdings are rescaled to 100%.", F),
        ("* Share class: home-currency class when one is in the list; otherwise the listed class with the TAA FX hedge:", F),
        ("  100% for bonds and cash, 50% for US equity, EM debt and hedge funds outside USD, 0% for the rest.", F),
        ("* Return: Bloomberg total return (CUST_TRR_RETURN_HOLDING_PER) in the class currency (local) and in the portfolio", F),
        ("  currency (converted); used = h x local + (1 - h) x converted. Hedging carry is ignored.", F),
        ("* Period: counts only if the holding existed at the start date (if Bloomberg has no inception date the return is", F),
        ("  accepted as given: check the Inception column). Best available = 3Y, else 1Y, else YTD.", F),
        ("* Portfolio: weighted return of the holdings with data over the period, reweighted to their weight; buy and hold", F),
        ("  over the period. Coverage = share of the included weight with data. Simulated, not a track record.", F),
    ], 1):
        rd.cell(i, 1, t).font = f
    rd.column_dimensions["A"].width = 125

    inp["A1"] = "Inputs"; inp["A1"].font = FB
    hdr(inp, 3, 1, ["", "Date", "Bloomberg format"])
    rows = [("End date (last month-end)", "=EOMONTH(TODAY(),-1)"),
            ("3Y start", "=EOMONTH(B4,-36)"), ("1Y start", "=EOMONTH(B4,-12)"),
            ("YTD start (31 Dec of previous year)", "=DATE(YEAR(B4)-1,12,31)")]
    for i, (a, f) in enumerate(rows, 4):
        inp.cell(i, 1, a).font = F
        x = inp.cell(i, 2, f); x.number_format, x.font, x.fill = DATE, F, INF
        inp.cell(i, 3, f'=TEXT(YEAR(B{i})*10000+MONTH(B{i})*100+DAY(B{i}),"0")').font = F
    inp["A9"] = "Overwrite B4 to fix the end date (e.g. 30.11.2026 to match the Focus List)."
    inp["A9"].font = FG
    inp.column_dimensions["A"].width = 36
    inp.column_dimensions["B"].width = 14
    inp.column_dimensions["C"].width = 16

    # column map of a currency sheet
    vis = ["Holding", "Bucket", "Model weight", "Status", "Included weight", "Rescaled weight", "ISIN / ticker",
           "BBG ticker override", "Security used", "Class ccy", "Share class / FX", "FX hedge h", "Inception",
           "3Y", "1Y", "YTD", "Best available", "Period", "Focus List 3Y"]
    helpers = ["Expected ccy", "BDP CRNCY", "BDP FUND_INCEPT_DT", "BDP ISSUE_DT", "Inception override",
               "Local 3Y", "Local 1Y", "Local YTD", "Converted 3Y", "Converted 1Y", "Converted YTD"]
    col = {n: i + 1 for i, n in enumerate(vis)}
    h0 = len(vis) + 2
    for i, n in enumerate(helpers):
        col[n] = h0 + i
    L = {n: CL(i) for n, i in col.items()}
    R0 = 11
    out = {}
    for c in CCYS:
        ws = sheets[c]
        home = HOME[c]
        lines = portfolio_lines(model, c)
        n0, n1 = R0, R0 + len(lines) - 1
        ws["A1"] = f"ADV MOPO {LABEL[c]} Balanced: returns in {home}"
        ws["A1"].font = Font(name="Arial", bold=True, size=12, color=NAVY)
        ws["A2"] = "Portfolio currency"; ws["B2"] = home
        ws["A2"].font, ws["B2"].font = F, FB
        ws["D2"] = "Period end"; ws["E2"] = "=Inputs!B4"; ws["E2"].number_format = DATE
        ws["D2"].font = ws["E2"].font = F
        hdr(ws, 4, 1, ["Portfolio*", "Return", "Annualised", "Weight covered", "Holdings with data", "Start date"])
        E, = [f"${L['Included weight']}${n0}:${L['Included weight']}${n1}"]
        for k, (p, d, _) in enumerate(PERIODS):
            r = 5 + k
            Pc = f"${L[p]}${n0}:${L[p]}${n1}"
            cov = f"SUMPRODUCT({E},--ISNUMBER({Pc}))"
            ws.cell(r, 1, p).font = FB
            ws.cell(r, 2, f'=IF({cov}=0,"n.a.",SUMPRODUCT({E},{Pc})/{cov})')
            ws.cell(r, 3, f'=IF(ISNUMBER(B{r}),(1+B{r})^(1/3)-1,"n.a.")' if p == "3Y" else "")
            ws.cell(r, 4, f"=IF(SUM({E})=0,0,{cov}/SUM({E}))")
            ws.cell(r, 5, f"=COUNT({Pc})")
            ws.cell(r, 6, f"={d}")
            for j, nf in ((2, PCT), (3, PCT), (4, "0%"), (5, "0"), (6, DATE)):
                ws.cell(r, j).number_format = nf
                ws.cell(r, j).font = FB if j == 2 else F
                ws.cell(r, j).border = LINE
        ws["A8"] = ("*Excluding illiquid alternatives and structured products; remaining holdings rescaled to 100%. "
                    "Holdings without data for a period are left out of it and the others reweighted.")
        ws["A8"].font = FG

        hdr(ws, R0 - 1, 1, vis)
        hdr(ws, R0 - 1, h0, helpers, fill=NF)
        ws.cell(R0 - 2, h0, "Bloomberg / helper columns (do not edit except yellow)").font = FG
        dv = DataValidation(type="list", formula1='"Included,Excluded - illiquid alternative,'
                                                  'Excluded - structured products,Excluded - other"')
        ws.add_data_validation(dv)
        for i, l in enumerate(lines):
            r = n0 + i
            s = SEC.get(l["sec"]) if l["sec"] else None
            code = s[2] if s else None
            g = lambda n: f"{L[n]}{r}"
            v = {
                "Holding": l["name"], "Bucket": l["bucket"], "Model weight": l["w"] / 100, "Status": l["status"],
                "Included weight": f'=IF(LEFT({g("Status")},8)="Included",{g("Model weight")},0)',
                "Rescaled weight": f'=IF(SUM({E})=0,0,{g("Included weight")}/SUM({E}))',
                "ISIN / ticker": code or None,
                "Security used": f'=IF({g("Included weight")}=0,"",IF({g("BBG ticker override")}<>"",'
                                 f'{g("BBG ticker override")},IF({g("ISIN / ticker")}="","",'
                                 f'IF(ISNUMBER(SEARCH(" ",{g("ISIN / ticker")})),{g("ISIN / ticker")},'
                                 f'"/isin/"&{g("ISIN / ticker")}))))',
                "Class ccy": f'=IF({g("Security used")}="","",IF(ISERROR({g("BDP CRNCY")}),{g("Expected ccy")},'
                             f'IF(OR({g("BDP CRNCY")}="",LEFT({g("BDP CRNCY")},4)="#N/A"),{g("Expected ccy")},'
                             f'{g("BDP CRNCY")})))',
                "Share class / FX": f'=IF({g("Class ccy")}="","",IF(UPPER({g("Class ccy")})=$B$2,'
                                    f'"{home} class",{g("Class ccy")}&" class, "&IF({g("FX hedge h")}>=1,'
                                    f'"FX-hedged to {home}",IF({g("FX hedge h")}<=0,"unhedged",'
                                    f'TEXT({g("FX hedge h")},"0%")&" hedged to {home}"))))',
                "FX hedge h": l["h"] if l["status"] == "Included" else None,
                "Inception": f'=IF({g("Security used")}="","",IF(ISNUMBER({g("Inception override")}),'
                             f'{g("Inception override")},IF(ISNUMBER({g("BDP FUND_INCEPT_DT")}),'
                             f'{g("BDP FUND_INCEPT_DT")},IF(ISNUMBER({g("BDP ISSUE_DT")}),{g("BDP ISSUE_DT")},'
                             f'"unknown"))))',
                "Best available": f'=IF({g("Security used")}="","",IF(ISNUMBER({g("3Y")}),{g("3Y")},'
                                  f'IF(ISNUMBER({g("1Y")}),{g("1Y")},IF(ISNUMBER({g("YTD")}),{g("YTD")},"n.a."))))',
                "Period": f'=IF({g("Security used")}="",IF({g("Included weight")}=0,"","no security"),'
                          f'IF(ISNUMBER({g("3Y")}),"3Y",IF(ISNUMBER({g("1Y")}),"1Y",'
                          f'IF(ISNUMBER({g("YTD")}),"YTD","n.a."))))',
                "Focus List 3Y": s[5] if s else None,
                "Expected ccy": s[4] if s else None,
            }
            sec_ = g("Security used")
            v["BDP CRNCY"] = f'=IF({sec_}="","",BDP({sec_},"CRNCY"))'
            v["BDP FUND_INCEPT_DT"] = f'=IF({sec_}="","",BDP({sec_},"FUND_INCEPT_DT"))'
            v["BDP ISSUE_DT"] = f'=IF({sec_}="","",BDP({sec_},"ISSUE_DT"))'
            lc = f'IF({g("Class ccy")}="GBp","GBP",{g("Class ccy")})'
            for p, d, bb in PERIODS:
                for kind, cc in (("Local", lc), ("Converted", "$B$2")):
                    v[f"{kind} {p}"] = (f'=IF({sec_}="","",BDP({sec_},"{FIELD}","CUST_TRR_START_DT",{bb},'
                                        f'"CUST_TRR_END_DT",Inputs!$C$4,"CUST_TRR_CRNCY",{cc}))')
                lo, cv = g(f"Local {p}"), g(f"Converted {p}")
                v[p] = (f'=IF({sec_}="","",IF(AND(ISNUMBER({lo}),ISNUMBER({cv})),'
                        f'IF(OR({g("Inception")}="unknown",N({g("Inception")})<={d}),'
                        f'({g("FX hedge h")}*{lo}+(1-{g("FX hedge h")})*{cv})/100,"n.a."),"n.a."))')
            for n, x in v.items():
                cell = ws.cell(r, col[n], x)
                cell.font = F
                cell.border = LINE
            for n in ("Model weight", "Included weight", "Rescaled weight", "FX hedge h", "3Y", "1Y", "YTD",
                      "Best available", "Focus List 3Y"):
                ws.cell(r, col[n]).number_format = PCT if n != "FX hedge h" else "0%"
            for n in ("Inception", "BDP FUND_INCEPT_DT", "BDP ISSUE_DT", "Inception override"):
                ws.cell(r, col[n]).number_format = DATE
            for n in ("Local 3Y", "Local 1Y", "Local YTD", "Converted 3Y", "Converted 1Y", "Converted YTD"):
                ws.cell(r, col[n]).number_format = "0.00"
            for n in ("Status", "ISIN / ticker", "BBG ticker override", "FX hedge h", "Inception override",
                      "Expected ccy"):
                ws.cell(r, col[n]).fill = INF
            for n in helpers[1:4] + helpers[5:]:
                ws.cell(r, col[n]).fill = BF
            ws.cell(r, col["Best available"]).font = FB
            dv.add(ws.cell(r, col["Status"]))
        tr = n1 + 1
        ws.cell(tr, 1, "Total").font = FB
        for n in ("Model weight", "Included weight", "Rescaled weight"):
            x = ws.cell(tr, col[n], f"=SUM({L[n]}{n0}:{L[n]}{n1})")
            x.number_format, x.font = PCT, FB
        # grey out excluded rows
        ws.conditional_formatting.add(f"A{n0}:{L['Focus List 3Y']}{n1}",
                                      FormulaRule(formula=[f'LEFT($D{n0},8)<>"Included"'], fill=XF,
                                                  font=Font(color="A6A6A6")))
        widths = {"Holding": 44, "Bucket": 12, "Model weight": 8, "Status": 27, "Included weight": 9,
                  "Rescaled weight": 9, "ISIN / ticker": 15, "BBG ticker override": 13, "Security used": 19,
                  "Class ccy": 7, "Share class / FX": 26, "FX hedge h": 7, "Inception": 11, "3Y": 8, "1Y": 8,
                  "YTD": 8, "Best available": 9, "Period": 10, "Focus List 3Y": 9}
        for n, w in widths.items():
            ws.column_dimensions[L[n]].width = w
        ws.column_dimensions[CL(h0 - 1)].width = 3
        for n in helpers:
            ws.column_dimensions[L[n]].width = 12
        ws.column_dimensions["A"].width = 44
        ws.freeze_panes = ws.cell(R0, 2)
        ws.row_dimensions[R0 - 1].height = 30
        out[c] = ws.title

    # Summary
    summ["A1"] = "ADV MOPO Balanced: portfolio returns by currency*"
    summ["A1"].font = Font(name="Arial", bold=True, size=12, color=NAVY)
    summ["A2"] = "=\"Period end \"&TEXT(Inputs!B4,\"dd.mm.yyyy\")"
    summ["A2"].font = F
    hdr(summ, 4, 1, ["Portfolio", "3Y", "3Y annualised", "3Y weight covered", "1Y", "1Y weight covered", "YTD",
                     "YTD weight covered", "Excluded weight*"])
    for i, c in enumerate(CCYS):
        r = 5 + i
        t = f"'{out[c]}'"
        n0 = R0
        n1 = R0 + len(portfolio_lines(model, c)) - 1
        vals = [f"ADV MOPO {LABEL[c]} Balanced", f"={t}!B5", f"={t}!C5", f"={t}!D5", f"={t}!B6", f"={t}!D6",
                f"={t}!B7", f"={t}!D7",
                f"=SUM({t}!{L['Model weight']}{n0}:{L['Model weight']}{n1})-SUM({t}!{L['Included weight']}{n0}:"
                f"{L['Included weight']}{n1})"]
        for j, x in enumerate(vals, 1):
            cell = summ.cell(r, j, x)
            cell.font = FB if j in (2, 5, 7) else F
            cell.border = LINE
            cell.number_format = PCT if j in (2, 3, 5, 7, 9) else "0%"
    summ["A10"] = ("*Excluding illiquid alternatives (SPMO II, Co-investments, Themis II, Ares/Stepstone US direct "
                   "lending) and structured products; remaining holdings rescaled to 100%. Holdings without data for a "
                   "period are left out and the others reweighted (see weight covered). Simulated past performance of "
                   "the current model weights, net of fund fees, before advisory fees; past performance is not a "
                   "reliable indicator of future results.")
    summ["A10"].font = FG
    summ["A10"].alignment = Alignment(wrap_text=True, vertical="top")
    summ.merge_cells("A10:I12")
    summ.column_dimensions["A"].width = 32
    for j in range(2, 10):
        summ.column_dimensions[CL(j)].width = 13
    wb.move_sheet("Summary", offset=-1)
    wb.save(path)
    return col, R0


if __name__ == "__main__":
    build(json.load(open(sys.argv[1])), sys.argv[2])
