"""3-year performance of the ADV MOPO Balanced portfolio in each currency, fed by Bloomberg (BDH/BDP).

usage:
  python3 build_perf_bbg.py saa_model.json deck_in.pptx out.xlsx out.pptx [refreshed.xlsx]

out.xlsx  Bloomberg workbook: open it in Excel with the Bloomberg add-in, refresh (Bloomberg > Refresh
          Workbook), then save. Every number is a formula on the BDH output.
out.pptx  deck_in plus one 3Y performance slide per currency, inserted after each "Investment Ideas" slide.
          Without refreshed.xlsx the charts carry the 37 month-end dates and empty values. Pass the
          refreshed and saved workbook to fill charts and KPIs from its cached values.

Method
  * Balanced weights of each currency from the SAA rule-of-three model (mopo_saa.py).
  * Excluded: illiquid alternatives (SPMO II, Co-investments, Themis II, Ares/Stepstone) and structured
    products (no price series). The remaining lines are rescaled to 100%.
  * Each line is priced through a security (ISINs supplied by the advisory team, Focus List December 2026):
    home-currency class where one exists, otherwise the listed class.
  * Return in the portfolio currency: r = (1 + r_local) x (1 + (1 - h) x r_fx) - 1, h = FX hedge ratio of the
    TAA rule: 100% for cash and bonds (proxy for a home-hedged class, carry ignored), 50% for US equity,
    EM debt and hedge funds in non-USD portfolios, 0% otherwise.
  * Monthly rebalanced to the model weights; a line without a price that month is left out and the others
    reweighted (lines launched within the 3 years enter at their first month-end).
"""
import datetime as dt
import json
import sys
from copy import deepcopy

import openpyxl
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_TICK_LABEL_POSITION
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

import mopo_model as mm
from build_pptx import FONT, GREY, INK, NAVY, ORANGE, rgb, set_cell, table, text, title
from mopo_saa import CCYS, HOME, LABEL

KEY = {"USD": "USD", "EUR": "EUR", "GBP": "GBP", "CHF": "CHF-GLOBAL"}
MONTHS = 36
FL_DATE = "30.11.2026"
TR = "TOT_RETURN_INDEX_GROSS_DVDS"
PX = "PX_LAST"

# id, name, ISIN or Bloomberg ticker, field, expected ccy, Focus List 3Y (share-class ccy, 30.11.2026), note
SECURITIES = [
    ("MM_USD", "SYZ AM Liquidity Management USD", "CH0345888363", TR, "USD", 0.167, "Cash proxy"),
    ("MM_EUR", "Pictet Short-Term Money Market EUR", "LU0128494944", TR, "EUR", 0.086, "Cash proxy"),
    ("MM_CHF", "Pictet Short-Term Money Market CHF", "LU0128499588", TR, "CHF", 0.012, "Cash proxy"),
    ("MM_GBP", "GBP cash proxy - to be selected", "", TR, "GBP", None, "Enter a GBP money-market ticker to include GBP cash"),
    ("DNCA", "DNCA Invest - Alpha Bonds", "LU1694789451", TR, "EUR", 0.125, ""),
    ("SYZHQ", "Syz USD High Quality Credit 2032", "CH1378948991", TR, "USD", None, "Launched within 3Y"),
    ("AXIOM", "Axiom Lux - Axiom Obligataire", "LU1876460905", TR, "EUR", 0.241, ""),
    ("BNY_USD", "BNY Mellon Global Short-Dated HY Bond (USD)", "IE00BD5CTV53", TR, "USD", 0.221, ""),
    ("BNY_EUR", "BNY Mellon Global Short-Dated HY Bond (EUR)", "IE00BD5CV310", TR, "EUR", 0.157, ""),
    ("STORM_USD", "Storm Bond Fund (USD-hedged)", "LU3153038347", TR, "USD", None, "Class launched within 3Y"),
    ("CATBOND", "Leadenhall CAT Bond Fund (USD)", "IE00BYTQ6H57", TR, "USD", 0.357,
     "USD class; EUR/GBP/CHF hedged classes to confirm (model hedge applied)"),
    ("STORM_EUR", "Storm Bond Fund (EUR-hedged)", "LU0840158819", TR, "EUR", 0.179, ""),
    ("STORM_CHF", "Storm Bond Fund (CHF-hedged)", "LU1428000985", TR, "CHF", None, "Class launched within 3Y"),
    ("SYZEMC", "Syz Emerging Market Corporate Bond Certificate", "CH0414256021", PX, "USD", None, ""),
    ("WTAI", "WisdomTree Artificial Intelligence UCITS ETF", "IE00BDVPNG13", TR, "USD", None, "Not in the Focus List"),
    ("NUCL", "THEAM Nuclear Opportunities", "LU2967930277", TR, "USD", None, "Not in the Focus List"),
    ("GSSC", "Goldman Sachs US Small Cap CORE Equity", "LU0234576444", TR, "USD", 0.725, ""),
    ("BRWM", "BlackRock World Mining Fund", "LU0075056555", TR, "USD", 0.561, ""),
    ("JPMGS", "JPMorgan Global Select Equity Fund", "LU0088300024", TR, "USD", None, "Not in the Focus List"),
    ("SCHUS", "Schroder US Large Cap Fund", "LU0106261372", TR, "USD", 0.564, ""),
    ("POLAR", "Polar Biotechnology Fund", "IE00B3XLHR60", TR, "USD", None, "Under 3Y in the Focus List"),
    ("CBINF", "Franklin Templeton ClearBridge Value Infrastructure", "IE00BF2K4B19", TR, "USD", 0.351, ""),
    ("AEGIS", "Decalia AEGIS Defense", "LU3269411313", TR, "USD", None, "Launched within 3Y"),
    ("GURU", "THEAM Quant Equity Eurozone GURU", "LU1480590048", TR, "EUR", 0.770, ""),
    ("UBSCH", "UBS Swiss Income Equity Fund", "CH0017043958", TR, "CHF", 0.389, ""),
    ("IMGPJ", "iMGP Japan Opportunities Fund", "LU0204987902", TR, "JPY", 0.690, ""),
    ("IVZEM", "Invesco Emerging Markets Equity Fund", "LU2625060020", TR, "USD", 0.783, ""),
    ("CHINA", "SG Bernstein China Next Winners Certificate", "XS3315944077", PX, "USD", None, "Launched 01.06.2026"),
    ("SCARCE", "Scarce Assets AMC", "CH1485901073", PX, "USD", None, "Launched 01.02.2026"),
    ("GOLD", "Swiss Positive Fund - Physical Gold", "CH1137874280", TR, "USD", 0.755, ""),
    ("COPPER", "WisdomTree Copper", "GB00B15KXQ89", PX, "USD", None, "Not in the Focus List"),
    ("AGRI", "WisdomTree Agriculture", "GB00B15KYH63", PX, "USD", None, "Not in the Focus List"),
    ("UKEQ", "UK equity proxy: FTSE 100 total return", "TUKXG Index", PX, "GBP", None,
     "Proxy for the UK line still to be selected; check the ticker"),
]
FX_SECS = [("FX_EURUSD", "EURUSD", "EURUSD Curncy"), ("FX_GBPUSD", "GBPUSD", "GBPUSD Curncy"),
           ("FX_USDCHF", "USDCHF", "USDCHF Curncy"), ("FX_USDJPY", "USDJPY", "USDJPY Curncy")]
# USD value of one unit of each currency, from the FX series
FX_UNITS = [("USD", None), ("EUR", "FX_EURUSD"), ("GBP", "FX_GBPUSD"), ("GBp", "FX_GBPUSD/100"),
            ("CHF", "1/FX_USDCHF"), ("JPY", "1/FX_USDJPY")]

ILLIQUID = ["SPMO II", "Co-investments", "Themis II", "Ares/Stepstone (US direct lending)"]
LINE_SEC = {  # MOPO line name -> security id (by portfolio currency where it differs)
    "Cash": {"USD": "MM_USD", "EUR": "MM_EUR", "GBP": "MM_GBP", "CHF": "MM_CHF"},
    "DNCA Invest - Alpha Bonds": "DNCA",
    "Syz USD High Quality Credit 2032": "SYZHQ",
    "Axiom Lux - Axiom Obligataire": "AXIOM",
    "BNY Mellon Global Short-Dated High Yield Bond Fund": {"USD": "BNY_USD", "EUR": "BNY_EUR", "GBP": "BNY_USD",
                                                           "CHF": "BNY_USD"},
    "Nordic High Yield Storm Bond Fund": {"USD": "STORM_USD", "EUR": "STORM_EUR", "GBP": "STORM_EUR",
                                          "CHF": "STORM_CHF"},
    "Syz Emerging Market Corporate Bond Certificate": "SYZEMC",
    "WisdomTree Artificial Intelligence UCITS ETF": "WTAI",
    "THEAM - Nuclear Opportunities": "NUCL",
    "Goldman Sachs US Small Cap CORE Equity Portfolio": "GSSC",
    "BlackRock World Mining Fund": "BRWM",
    "THEAM - Quant Equity Eurozone": "GURU",
    "JPMorgan Global Select Equity Fund": "JPMGS",
    "Invesco Emerging Markets Equity Fund": "IVZEM",
    "Schroder US Large Cap Fund": "SCHUS",
    "iMGP Japan Opportunities (USD Hedged)": "IMGPJ",
    "Polar Biotechnology Fund": "POLAR",
    "Franklin Templeton ClearBridge Value Infrastructure Fund": "CBINF",
    "Decalia AEGIS Defense": "AEGIS",
    "China Next Winners Certificate": "CHINA",
    "Scarce Assets AMC": "SCARCE",
    "Swiss Positive Fund-Physical Gold": "GOLD",
    "Wisdomtree Copper ETF": "COPPER",
    "WisdomTree Agriculture (AIGA LN)": "AGRI",
    "UK equity - vehicle to be selected (GBP)": "UKEQ",
    "Leadenhall CAT Bond Fund": "CATBOND",
}
SEC = {s[0]: s for s in SECURITIES}
ALL_SECS = [(s[0], s[1], s[2], s[3], s[4], s[5], s[6]) for s in SECURITIES] + \
           [(i, n, t, PX, "", None, "FX") for i, n, t in FX_SECS]
NROW = MONTHS + 1


def status(line):
    if line["name"] in ILLIQUID:
        return "Excluded - illiquid alternative"
    if line["type"] == "SP":
        return "Excluded - structured products"
    if line["type"] == "DPM":
        return "Excluded - DPM portfolio (no listed security)"
    if line.get("placeholder") and LINE_SEC.get(line["name"]) is None:
        return "Excluded - vehicle to be selected"
    return "Included"


def sec_of(line, c):
    s = LINE_SEC.get(line["name"])
    return s.get(c) if isinstance(s, dict) else s


def hedge(line, c):
    if line["bucket"] == "Cash" or line["bucket"] in mm.FI_HOME:
        return 1.0
    return mm.hedge_ratio(line["bucket"], KEY[c])


def portfolio_lines(model, c):
    out = []
    for l in model["res"][c]["Balanced"]["lines"]:
        if l["w"] <= 0:
            continue
        st = status(l)
        sid = sec_of(l, c) if st == "Included" else None
        out.append({"name": l["name"], "bucket": l["bucket"], "ac": l["ac"], "w": l["w"], "status": st, "sec": sid,
                    "h": hedge(l, c)})
    inc = sum(x["w"] for x in out if x["status"] == "Included")
    for x in out:
        x["rw"] = x["w"] / inc if x["status"] == "Included" else 0.0
    return out


def month_ends(end=None):
    end = end or (dt.date.today().replace(day=1) - dt.timedelta(days=1))
    out = []
    y, m = end.year, end.month
    for _ in range(NROW):
        out.append(dt.date(y, m, 1))
        m -= 1
        if m == 0:
            y, m = y - 1, 12
    nxt = lambda d: (d.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
    return [nxt(d) for d in reversed(out)]


# ------------------------------------------------------------------------------------------------ Excel
HFILL = PatternFill("solid", fgColor=ORANGE)
NFILL = PatternFill("solid", fgColor=NAVY)
INFILL = PatternFill("solid", fgColor="FFF2CC")
BBGFILL = PatternFill("solid", fgColor="DDEBF7")
WHITE_B = Font(name="Arial", bold=True, color="FFFFFF", size=9)
F9 = Font(name="Arial", size=9)
F9B = Font(name="Arial", size=9, bold=True)
THIN = Side(style="thin", color="BFBFBF")
PCT = "0.0%"


def head(ws, r, vals, c0=1, fill=HFILL):
    for j, v in enumerate(vals):
        x = ws.cell(r, c0 + j, v)
        x.font, x.fill = WHITE_B, fill
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def style_range(ws, r1, r2, c1, c2, font=F9):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).font = font
            ws.cell(r, c).border = Border(bottom=THIN)


def build_excel(model, path):
    wb = openpyxl.Workbook()
    rd = wb.active
    rd.title = "Read me"
    inp = wb.create_sheet("Inputs")
    sec = wb.create_sheet("Securities")
    raw = wb.create_sheet("BBG_Raw")
    px = wb.create_sheet("Prices")
    ports = {c: wb.create_sheet(f"Port_{c}") for c in CCYS}
    cd = wb.create_sheet("Chart_Data")

    # Read me -----------------------------------------------------------------------------------
    notes = [
        ("ADV MOPO Balanced: 3-year performance by currency, Bloomberg-fed", F9B),
        ("", F9),
        ("How to update", F9B),
        ("1. Open in Excel with the Bloomberg add-in logged in. Inputs!B3 (end date) is the last month-end; overwrite it to fix a date.", F9),
        ("2. Bloomberg > Refresh Workbook (or Ctrl+Alt+Shift+R). BBG_Raw fills with one BDH block per security.", F9),
        ("3. Check Securities: column H (BDP CRNCY) against column G; a #N/A means the ISIN did not resolve: enter a ticker in column D.", F9),
        ("4. If a total-return field returns #N/A, change the field in Securities column F to PX_LAST.", F9),
        ("5. Port_USD/EUR/GBP/CHF and Chart_Data recalculate. Save, then rerun build_perf_bbg.py with this file to refresh the slides", F9),
        ("   (or copy Chart_Data into the slide charts: right-click chart > Edit Data).", F9),
        ("", F9),
        ("Method", F9B),
        ("* Weights: current ADV MOPO Balanced model of each currency (USD reference, rule of three on the SYZ SAA).", F9),
        ("* Excluded*: illiquid alternatives (SPMO II, Co-investments, Themis II, Ares/Stepstone US direct lending) and structured", F9),
        ("  products (no price series). The remaining holdings are rescaled to 100% (Port_x column J).", F9),
        ("* Monthly return of a line in the portfolio currency: (1 + r_local) x (1 + (1 - h) x r_fx) - 1, h = FX hedge ratio (column H):", F9),
        ("  100% for cash and bonds (proxy for a home-hedged class, hedging carry ignored), 50% for US equity, EM debt and hedge funds", F9),
        ("  in non-USD portfolios (TAA FX rule), 0% otherwise. h is an input and can be changed line by line.", F9),
        ("* Portfolio: monthly rebalanced to the weights; a line without a price that month is left out and the others reweighted,", F9),
        ("  so funds launched within the 3 years enter at their first month-end (Port_x row 'Weight with a price').", F9),
        ("* Simulated past performance of current model weights, net of fund fees, before advisory fees. Not a track record.", F9),
        ("", F9),
        ("To check", F9B),
        ("* GBP cash has no proxy: enter a GBP money-market ticker in Securities (MM_GBP) or it is left out of the GBP portfolio.", F9),
        ("* UK equity line of the GBP portfolio is proxied by the FTSE 100 total-return index (TUKXG Index).", F9),
        ("* DNCA and Axiom have only an EUR class in the list: they are used hedged (h=100%) in the USD, GBP and CHF portfolios.", F9),
        ("* Polar IE00B3VXGD32 and Scarce Assets CH1485901040 (second ISINs) are not used: IE00B3XLHR60 / CH1485901073 are priced.", F9),
        ("* Currency of each security comes from BDP CRNCY; pence (GBp) is handled.", F9),
    ]
    for i, (t, f) in enumerate(notes, 1):
        rd.cell(i, 1, t).font = f
    rd.column_dimensions["A"].width = 140

    # Inputs ------------------------------------------------------------------------------------
    inp["A1"] = "Inputs"; inp["A1"].font = F9B
    rows = [("End date (last month-end)", "=EOMONTH(TODAY(),-1)"),
            ("Start date (36 months before)", f"=EOMONTH(B3,-{MONTHS})"),
            ("BDH options", "Per=M · Days=A · Fill=P · Dts=S · Sort=A · Dir=V"),
            ("Focus List reference date", FL_DATE)]
    for i, (a, b) in enumerate(rows, 3):
        inp.cell(i, 1, a).font = F9
        x = inp.cell(i, 2, b)
        x.font, x.fill = F9, INFILL
    inp["B3"].number_format = inp["B4"].number_format = "dd.mm.yyyy"
    inp.column_dimensions["A"].width = 32
    inp.column_dimensions["B"].width = 52

    # Securities --------------------------------------------------------------------------------
    hdr = ["ID", "Name", "ISIN / ticker", "BBG ticker override", "Security used", "Field", "Expected ccy",
           "BDP CRNCY", "Ccy used", "Focus List 3Y", "Note"]
    head(sec, 1, hdr)
    for k, (sid, name, code, field, ccy, fl3, note) in enumerate(ALL_SECS):
        r = k + 2
        is_ticker = " " in code
        vals = [sid, name, code, None,
                f'=IF(D{r}<>"",D{r},IF(C{r}="","",' + ('C' + str(r) if is_ticker else f'"/isin/"&C{r}') + "))",
                field, ccy or None,
                None if sid.startswith("FX_") else f'=IF(E{r}="","",BDP(E{r},"CRNCY"))',
                None if sid.startswith("FX_") else
                f'=IF(ISERROR(H{r}),G{r},IF(OR(H{r}="",LEFT(H{r},4)="#N/A"),G{r},H{r}))',
                fl3, note]
        for j, v in enumerate(vals, 1):
            sec.cell(r, j, v)
        for col in (3, 4, 6, 7):
            sec.cell(r, col).fill = INFILL
        sec.cell(r, 8).fill = BBGFILL
        sec.cell(r, 10).number_format = PCT
    style_range(sec, 2, len(ALL_SECS) + 1, 1, len(hdr))
    for j, w in enumerate([11, 46, 16, 18, 20, 30, 9, 10, 9, 10, 52], 1):
        sec.column_dimensions[CL(j)].width = w
    sec.freeze_panes = "B2"
    srow = {s[0]: i + 2 for i, s in enumerate(ALL_SECS)}

    # BBG_Raw: one 2-column BDH block per security ---------------------------------------------
    for k, s in enumerate(ALL_SECS):
        c = 2 * k + 1
        r = srow[s[0]]
        raw.cell(1, c, s[0]).font = WHITE_B
        raw.cell(1, c).fill = NFILL
        raw.cell(1, c + 1).fill = NFILL
        raw.cell(2, c, f"=Securities!E{r}").font = F9
        raw.cell(3, c, f'=BDH(Securities!$E${r},Securities!$F${r},'
                       f'Inputs!$B$4,Inputs!$B$3,"Per=M","Days=A","Fill=P","Dts=S","Sort=A","Dir=V")')
        raw.column_dimensions[CL(c)].width = 11
        raw.column_dimensions[CL(c + 1)].width = 10
        for rr in range(3, 3 + NROW + 5):
            raw.cell(rr, c).number_format = "dd.mm.yyyy"
    raw.freeze_panes = "A3"

    # Prices: aligned to calendar month-ends ----------------------------------------------------
    px.cell(1, 1, "Month-end").font = WHITE_B
    px.cell(1, 1).fill = HFILL
    px.cell(2, 1, "=Inputs!B4")
    for i in range(1, NROW):
        px.cell(2 + i, 1, f"=EOMONTH(A{1 + i},1)")
    for i in range(NROW):
        px.cell(2 + i, 1).number_format = "dd.mm.yyyy"
    pcol = {}
    last_raw = 3 + NROW + 30
    for k, s in enumerate(ALL_SECS):
        c = k + 2
        pcol[s[0]] = c
        px.cell(1, c, s[0])
        dc, vc = CL(2 * k + 1), CL(2 * k + 2)
        D = f"BBG_Raw!${dc}$3:${dc}${last_raw}"
        V = f"BBG_Raw!${vc}$3:${vc}${last_raw}"
        for i in range(NROW):
            r = 2 + i
            m = f"MATCH($A{r},{D},1)"
            px.cell(r, c, f"=IFERROR(IF(YEAR(INDEX({D},{m}))*100+MONTH(INDEX({D},{m}))=YEAR($A{r})*100+MONTH($A{r}),"
                          f"IF(ISNUMBER(INDEX({V},{m})),INDEX({V},{m}),\"\"),\"\"),\"\")")
            px.cell(r, c).number_format = "#,##0.0000"
    c0 = len(ALL_SECS) + 2
    for j, (ccy, expr) in enumerate(FX_UNITS):
        c = c0 + j
        px.cell(1, c, "FX:" + ccy)
        for i in range(NROW):
            r = 2 + i
            if expr is None:
                f = "=1"
            else:
                ref = CL(pcol["FX_" + expr.split("FX_")[1][:6]]) + str(r)
                f = "=IFERROR(" + expr.replace("FX_" + expr.split("FX_")[1][:6], ref) + ',"")'
            px.cell(r, c, f).number_format = "0.0000"
    ncols = c0 + len(FX_UNITS) - 1
    for j in range(1, ncols + 1):
        px.cell(1, j).font, px.cell(1, j).fill = WHITE_B, HFILL
        px.column_dimensions[CL(j)].width = 11
    px.freeze_panes = "B2"
    PXR = f"Prices!$A$2:${CL(ncols)}${1 + NROW}"
    HDR = f"Prices!$A$1:${CL(ncols)}$1"

    # Portfolio sheets --------------------------------------------------------------------------
    first_ret = 16  # column P
    idx_rows = {}
    for c in CCYS:
        ws = ports[c]
        lines = portfolio_lines(model, c)
        ws["A1"] = f"ADV MOPO {LABEL[c]} Balanced: 3-year performance in {HOME[c]}"
        ws["A1"].font = Font(name="Arial", bold=True, size=12, color=NAVY)
        ws["A2"] = "Portfolio currency"; ws["B2"] = HOME[c]
        ws["A3"] = "FX column of the portfolio currency"; ws["B3"] = f'=MATCH("FX:"&B2,{HDR},0)'
        n0, n1 = 7, 7 + len(lines) - 1
        rr, rc, ri = n1 + 2, n1 + 3, n1 + 4
        last = CL(first_ret + MONTHS - 1)
        kp = [("3Y cumulative return", f"=INDEX({CL(first_ret - 1)}{ri}:{last}{ri},{MONTHS + 1})/100-1", PCT),
              ("3Y annualised return", f"=(1+D2)^(12/{MONTHS})-1", PCT),
              ("Weight with full 3Y history", f"=SUMPRODUCT($I${n0}:$I${n1},--($N${n0}:$N${n1}={MONTHS}))/SUM($I${n0}:$I${n1})", PCT)]
        for i, (a, f, nf) in enumerate(kp):
            ws.cell(2 + i, 3, a).font = F9B
            x = ws.cell(2 + i, 4, f)
            x.number_format, x.font = nf, F9B
        for a in ("A2", "A3", "B2", "B3"):
            ws[a].font = F9
        ws["F2"] = "Period"; ws["G2"] = "=Inputs!B4"; ws["H2"] = "=Inputs!B3"
        ws["G2"].number_format = ws["H2"].number_format = "dd.mm.yyyy"
        for a in ("F2", "G2", "H2"):
            ws[a].font = F9
        hdr = ["Line", "Bucket", "Asset class", "MOPO weight", "Status", "Security ID", "Ccy", "FX hedge h",
               "Included weight", "Rescaled weight", "Prices col", "FX col", "Focus List 3Y", "Months with return"]
        head(ws, 6, hdr)
        dv = DataValidation(type="list", formula1='"Included,Excluded - illiquid alternative,Excluded - structured products,Excluded - DPM portfolio (no listed security),Excluded - other"')
        ws.add_data_validation(dv)
        ws.cell(5, first_ret - 1, "t").font = F9
        for t in range(1, MONTHS + 2):
            col = first_ret - 2 + t
            ws.cell(5, col, t).font = Font(name="Arial", size=7, color=GREY)
            x = ws.cell(6, col, f"=INDEX(Prices!$A$2:$A${1 + NROW},{CL(col)}$5)")
            x.number_format = "mmm-yy"
            x.font, x.fill = WHITE_B, HFILL
            ws.column_dimensions[CL(col)].width = 7.5
        for i, l in enumerate(lines):
            r = n0 + i
            s = l["sec"]
            vals = [l["name"], l["bucket"], l["ac"], l["w"] / 100, l["status"], s, None, l["h"],
                    f'=IF(LEFT(E{r},8)="Included",D{r},0)', f"=IF(SUM($I${n0}:$I${n1})=0,0,I{r}/SUM($I${n0}:$I${n1}))",
                    f'=IFERROR(MATCH(F{r},{HDR},0),"")', f'=IFERROR(MATCH("FX:"&G{r},{HDR},0),"")',
                    f'=IFERROR(INDEX(Securities!$J:$J,MATCH(F{r},Securities!$A:$A,0)),"")',
                    f"=COUNT({CL(first_ret)}{r}:{last}{r})"]
            vals[6] = f'=IFERROR(INDEX(Securities!$I:$I,MATCH(F{r},Securities!$A:$A,0)),"")' if s else None
            for j, v in enumerate(vals, 1):
                ws.cell(r, j, v)
            dv.add(ws.cell(r, 5))
            for j in (5, 6, 8):
                ws.cell(r, j).fill = INFILL
            for j in (4, 8, 9, 10, 13):
                ws.cell(r, j).number_format = PCT
            for t in range(2, MONTHS + 2):
                col = first_ret - 2 + t
                T, P = f"{CL(col)}$5", f"{CL(col)}$5-1"
                lp = lambda tt, cc: f"INDEX({PXR},{tt},{cc})"
                fx = f"({lp(T, f'$L{r}')}/{lp(T, '$B$3')})/({lp(P, f'$L{r}')}/{lp(P, '$B$3')})-1"
                f = (f'=IF(OR($I{r}=0,$K{r}="",$L{r}=""),"",IFERROR(({lp(T, f"$K{r}")}/{lp(P, f"$K{r}")})'
                     f"*(1+(1-$H{r})*({fx}))-1,\"\"))")
                ws.cell(r, col, f).number_format = PCT
            ws.cell(r, first_ret - 1).fill = PatternFill("solid", fgColor="F2F2F2")
        style_range(ws, n0, n1, 1, first_ret + MONTHS - 1)
        for j in range(first_ret, first_ret + MONTHS):
            for r in range(n0, n1 + 1):
                ws.cell(r, j).font = Font(name="Arial", size=8)
        ws.cell(n1 + 1, 1, "Total").font = F9B
        for j, col in ((4, "D"), (9, "I"), (10, "J")):
            x = ws.cell(n1 + 1, j, f"=SUM({col}{n0}:{col}{n1})")
            x.number_format, x.font = PCT, F9B
        labels = {rr: "Portfolio monthly return", rc: "Weight with a price", ri: "Index (start = 100)"}
        for r, t in labels.items():
            ws.cell(r, 1, t).font = F9B
        ws.cell(ri, first_ret - 1, 100).number_format = "0.00"
        for t in range(2, MONTHS + 2):
            col = first_ret - 2 + t
            L = CL(col)
            W, R = f"$I${n0}:$I${n1}", f"{L}{n0}:{L}{n1}"
            den = f"SUMPRODUCT({W},--ISNUMBER({R}))"
            ws.cell(rr, col, f'=IF({den}=0,"",SUMPRODUCT({W},{R})/{den})').number_format = PCT
            ws.cell(rc, col, f"=IF(SUM({W})=0,0,{den}/SUM({W}))").number_format = "0%"
            ws.cell(ri, col, f"={CL(col - 1)}{ri}*(1+N({L}{rr}))").number_format = "0.00"
            for r in (rr, rc, ri):
                ws.cell(r, col).font = F9B if r != rc else F9
        idx_rows[c] = (ri, n0, n1)
        for j, w in enumerate([44, 13, 13, 9, 26, 11, 6, 8, 9, 9, 7, 7, 9, 8], 1):
            ws.column_dimensions[CL(j)].width = w
        ws.column_dimensions[CL(first_ret - 1)].width = 7.5
        ws.freeze_panes = ws.cell(7, 2)

    # Chart data --------------------------------------------------------------------------------
    head(cd, 1, ["Month-end"] + [f"ADV MOPO {LABEL[c]} Balanced" for c in CCYS])
    for t in range(1, NROW + 1):
        r = t + 1
        cd.cell(r, 1, f"=Prices!A{t + 1}").number_format = "dd.mm.yyyy"
        for j, c in enumerate(CCYS, 2):
            ri = idx_rows[c][0]
            cd.cell(r, j, f"=INDEX(Port_{c}!${CL(first_ret - 1)}${ri}:${CL(first_ret + MONTHS - 1)}${ri},{t})"
                    ).number_format = "0.00"
    r0 = NROW + 3
    cd.cell(r0, 1, "KPIs").font = F9B
    head(cd, r0 + 1, ["", "3Y cumulative", "3Y annualised", "Weight with full 3Y history"])
    for j, c in enumerate(CCYS):
        r = r0 + 2 + j
        cd.cell(r, 1, HOME[c] if c != "CHF" else "CHF (Global)").font = F9
        for k, a in enumerate(("D2", "D3", "D4"), 2):
            cd.cell(r, k, f"=Port_{c}!{a}").number_format = PCT
    cd.column_dimensions["A"].width = 14
    for j in range(2, 6):
        cd.column_dimensions[CL(j)].width = 26
    for j, c in enumerate(CCYS):
        ch = LineChart()
        ch.title = f"ADV MOPO {LABEL[c]} Balanced (start = 100)"
        ch.height, ch.width = 7, 14
        ch.add_data(Reference(cd, min_col=2 + j, min_row=1, max_row=NROW + 1), titles_from_data=True)
        ch.set_categories(Reference(cd, min_col=1, min_row=2, max_row=NROW + 1))
        ch.x_axis.number_format = "mmm-yy"
        ch.legend = None
        ch.series[0].graphicalProperties.line.solidFill = ORANGE
        ch.series[0].smooth = False
        cd.add_chart(ch, f"{CL(7 + (j % 2) * 9)}{2 + (j // 2) * 15}")
    wb.save(path)
    return {"first_ret": first_ret, "idx_rows": idx_rows}


# ------------------------------------------------------------------------------------------------ PowerPoint
def read_refreshed(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    cd = wb["Chart_Data"]
    dates, series = [], {c: [] for c in CCYS}
    for r in range(2, NROW + 2):
        d = cd.cell(r, 1).value
        dates.append(d.date() if isinstance(d, dt.datetime) else d)
        for j, c in enumerate(CCYS, 2):
            v = cd.cell(r, j).value
            series[c].append(v if isinstance(v, (int, float)) else None)
    kpi = {}
    for j, c in enumerate(CCYS):
        r = NROW + 5 + j
        kpi[c] = [cd.cell(r, k).value for k in (2, 3, 4)]
    return dates, series, kpi


def fmt_pct(v, sign=True):
    if not isinstance(v, (int, float)):
        return "[Bloomberg]"
    return f"{v * 100:+.1f}%" if sign else f"{v * 100:.0f}%"


def perf_slide(prs, model, c, dates, values, kpi):
    lines = portfolio_lines(model, c)
    inc = [l for l in lines if l["status"] == "Included"]
    ill = sum(l["w"] for l in lines if l["status"].endswith("illiquid alternative"))
    sp = sum(l["w"] for l in lines if l["status"].endswith("structured products"))
    s = prs.slides.add_slide(prs.slide_layouts[19])
    d0, d1 = dates[0].strftime("%d.%m.%Y"), dates[-1].strftime("%d.%m.%Y")
    title(s, f"ADV MOPO {LABEL[c]} Balanced: 3-year performance*",
          f"Simulated return in {HOME[c]} of the current Balanced weights · monthly, {d0} – {d1} · source: Bloomberg")

    # KPI strip
    labels = ["3Y cumulative", "3Y annualised", "Weight with full 3Y history"]
    vals = [fmt_pct(kpi[0]), fmt_pct(kpi[1]), fmt_pct(kpi[2], sign=False)]
    bw = 1.78
    for i, (lab, v) in enumerate(zip(labels, vals)):
        x = 0.73 + i * (bw + 0.08)
        box = s.shapes.add_shape(1, Inches(x), Inches(2.5), Inches(bw), Inches(0.62))
        box.fill.solid(); box.fill.fore_color.rgb = rgb("F2F2F2")
        box.line.fill.background()
        box.shadow.inherit = False
        tf = box.text_frame
        tf.margin_left = tf.margin_right = Inches(0.08)
        tf.margin_top = tf.margin_bottom = Inches(0.03)
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
        r = p.add_run(); r.text = lab
        r.font.name, r.font.size, r.font.color.rgb = FONT, Pt(8), rgb(GREY)
        p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.LEFT
        r2 = p2.add_run(); r2.text = v
        r2.font.name, r2.font.size, r2.font.bold = FONT, Pt(16), True
        r2.font.color.rgb = rgb(ORANGE if i < 2 else NAVY)

    # chart
    cdata = CategoryChartData(number_format="0.0")
    cdata.categories = dates
    cdata.add_series(f"ADV MOPO {LABEL[c]} Balanced (start = 100)", values)
    gf = s.shapes.add_chart(XL_CHART_TYPE.LINE, Inches(0.73), Inches(3.22), Inches(5.5), Inches(3.88), cdata)
    ch = gf.chart
    ch.has_legend = False
    ch.has_title = False
    ch.font.name, ch.font.size = FONT, Pt(8)
    ch.font.color.rgb = rgb(INK)
    ser = ch.plots[0].series[0]
    ser.format.line.color.rgb = rgb(ORANGE)
    ser.format.line.width = Pt(2)
    ser.smooth = False
    ser.marker.style = None
    from pptx.enum.chart import XL_MARKER_STYLE
    ser.marker.style = XL_MARKER_STYLE.NONE
    ca = ch.category_axis
    ca.tick_labels.font.size = Pt(7.5)
    ca.has_major_gridlines = False
    ca.format.line.color.rgb = rgb("BFBFBF")
    ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    va = ch.value_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = rgb("E3E3E3")
    va.format.line.fill.background()
    va.tick_labels.font.size = Pt(7.5)
    va.tick_labels.number_format = "0"
    va.tick_labels.number_format_is_linked = False
    if all(v is not None for v in values):
        lo, hi = min(values), max(values)
        va.minimum_scale = 5 * int(lo // 5) - (5 if lo % 5 < 1 else 0)
        va.maximum_scale = 5 * int(hi // 5 + 1)
    else:
        va.minimum_scale, va.maximum_scale = 80, 140
    # date axis labels as mmm-yy
    from lxml import etree
    cax = ca._element
    nf = cax.find("{http://schemas.openxmlformats.org/drawingml/2006/chart}numFmt")
    if nf is not None:
        nf.set("formatCode", "mmm-yy"); nf.set("sourceLinked", "0")
    for tag, val in (("baseTimeUnit", "months"), ("majorUnit", "6"), ("majorTimeUnit", "months")):
        el = cax.find("{http://schemas.openxmlformats.org/drawingml/2006/chart}" + tag)
        if el is None:
            el = etree.SubElement(cax, "{http://schemas.openxmlformats.org/drawingml/2006/chart}" + tag)
        el.set("val", val)
    # keep schema order: baseTimeUnit, majorUnit, majorTimeUnit come after lblOffset
    C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    order = ["axId", "scaling", "delete", "axPos", "majorGridlines", "minorGridlines", "title", "numFmt",
             "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx", "crosses", "crossesAt",
             "auto", "lblOffset", "baseTimeUnit", "majorUnit", "majorTimeUnit", "minorUnit", "minorTimeUnit",
             "noMultiLvlLbl", "extLst"]
    kids = sorted(list(cax), key=lambda e: order.index(e.tag.replace(C, "")) if e.tag.replace(C, "") in order else 99)
    for k in kids:
        cax.remove(k)
    for k in kids:
        cax.append(k)
    if all(v is None for v in values):
        text(s, 1.4, 4.85, 4.2, 0.5, [{"t": "Chart fills after the Bloomberg refresh (ADV_MOPO_Balanced_3Y_BBG.xlsx)",
                                         "size": 9, "color": GREY, "i": True}])

    # holdings table
    colw = [2.78, 0.55, 0.6, 0.6]
    n = len(inc) + 2
    rh = min(0.18, 4.6 / n)
    t = table(s, 6.45, 2.5, sum(colw), rh * n, n, len(colw), colw)
    for j, h in enumerate(["Holding (included*)", "Model", "Rescaled", "FL 3Y"]):
        set_cell(t.cell(0, j), h, bold=True, color="FFFFFF", fillc=ORANGE, size=7,
                 align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT)
    for i, l in enumerate(inc, 1):
        sd = SEC[l["sec"]]
        fl3 = sd[5]
        name = sd[1] if l["sec"] != "UKEQ" else "UK equity (FTSE 100 TR proxy)"
        if l["sec"] == "MM_GBP":
            name = "Cash (GBP proxy to be selected)"
        elif l["sec"].startswith("MM_"):
            name = "Cash (" + sd[1].replace(" Management", "") + ")"
        set_cell(t.cell(i, 0), name, size=6.5, align=PP_ALIGN.LEFT)
        set_cell(t.cell(i, 1), f"{l['w']:.1f}%", size=6.5, color=GREY)
        set_cell(t.cell(i, 2), f"{l['rw'] * 100:.1f}%", size=6.5, bold=True)
        set_cell(t.cell(i, 3), f"{fl3 * 100:.1f}%" if fl3 is not None else "n.a.", size=6.5, color=GREY)
    tw = sum(l["w"] for l in inc)
    for j, v in enumerate(["Total included", f"{tw:.1f}%", "100.0%", ""]):
        set_cell(t.cell(n - 1, j), v, bold=True, color="FFFFFF", fillc=NAVY, size=7,
                 align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT)

    note = (f"*Excluding illiquid alternatives (SPMO II, Co-investments, Themis II, Ares/Stepstone US direct lending: "
            f"{ill:.1f}% of the portfolio) and structured products ({sp:.1f}%), which have no regular price series; "
            f"the remaining holdings are rescaled to 100%. Simulated past performance of the current model weights, "
            f"rebalanced monthly, in {HOME[c]}, net of fund fees and before advisory fees; not a track record. "
            f"Bonds and cash in the home currency or hedged; US equity, EM debt and hedge funds "
            f"{'unhedged' if c == 'USD' else '50% hedged'}; other foreign holdings unhedged. Holdings with less than "
            f"3 years of history are included from their first month-end. FL 3Y: Focus List 3-year return in the "
            f"share-class currency as of {FL_DATE}; n.a. = under 3 years or not in the Focus List. "
            f"Past performance is not a reliable indicator of future results.")
    if c == "GBP":
        note += " UK equity line proxied by the FTSE 100 total-return index; GBP cash proxy to be selected."
    text(s, 0.73, 7.14, 10.28, 0.42, [{"t": note, "size": 6.5, "color": GREY}])
    return s


def build_pptx(model, deck_in, path, refreshed=None):
    prs = Presentation(deck_in)
    if refreshed:
        dates, series, kpis = read_refreshed(refreshed)
    else:
        dates = month_ends()
        series = {c: [None] * NROW for c in CCYS}
        kpis = {c: [None, None, None] for c in CCYS}
    titles = [s.shapes.title.text if s.shapes.title is not None else "" for s in prs.slides]
    anchors = {}
    for c in CCYS:
        tag = f"ADV MOPO {c}" if c != "CHF" else "ADV MOPO CHF"
        hits = [i for i, t in enumerate(titles) if t.startswith(tag) and "Investment Ideas" in t]
        anchors[c] = hits[-1]
    new = {}
    for c in CCYS:
        new[c] = perf_slide(prs, model, c, dates, series[c], kpis[c])
    lst = prs.slides._sldIdLst
    ids = list(lst)
    n_old = len(titles)
    old, added = ids[:n_old], ids[n_old:]
    order = []
    for i, el in enumerate(old):
        order.append(el)
        for j, c in enumerate(CCYS):
            if anchors[c] == i:
                order.append(added[j])
    for el in ids:
        lst.remove(el)
    for el in order:
        lst.append(el)
    prs.save(path)


if __name__ == "__main__":
    model = json.load(open(sys.argv[1]))
    build_excel(model, sys.argv[3])
    build_pptx(model, sys.argv[2], sys.argv[4], sys.argv[5] if len(sys.argv) > 5 else None)
    for c in CCYS:
        ls = portfolio_lines(model, c)
        print(c, "included", sum(l["w"] for l in ls if l["status"] == "Included"),
              "excluded", sum(l["w"] for l in ls if l["status"] != "Included"),
              "missing sec", [l["name"] for l in ls if l["status"] == "Included" and not l["sec"]])
