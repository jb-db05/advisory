"""Build the ADV MOPO multi-currency presentation on the SYZ template.

usage: python3 build_pptx.py template.pptx model.json out.pptx
"""
import copy
import json
import sys

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.util import Inches, Pt

from mopo_model import ASSET_CLASSES, BUCKETS, CCYS, FX_ORDER, HOME, LABEL, USD_TAA_NOTE

FONT = "Open Sans"
ORANGE, NAVY, INK, GREY = "FF6C0E", "002060", "202945", "7F7F7F"
AC_FILL = {"CASH": "9DD8DF", "FIXED INCOME": "C6E0B4", "EQUITY": "FFE699", "ALTERNATIVES": "F8CBAD",
           "COMMODITIES": "DDB8E6"}
AC_CHART = {"CASH": "5BBFCB", "FIXED INCOME": "8CC36A", "EQUITY": "FFC933", "ALTERNATIVES": "F4A06B",
            "COMMODITIES": "B784C9"}
AC_LABEL = {"CASH": "Cash", "FIXED INCOME": "Fixed income", "EQUITY": "Equity", "ALTERNATIVES": "Alternatives",
            "COMMODITIES": "Commodities"}
DATE = "December 2026"


def rgb(h):
    return RGBColor.from_string(h)


def r1(x):
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(str(round(x, 6))).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def pct(x, sign=False):
    x = r1(x)
    if sign:
        return "-" if abs(x) < 1e-9 else f"{x:+.1f}%"
    return f"{x:.1f}%"


def dpct(a, b):
    """Difference of the displayed (rounded) figures, so DIFF always equals MOPO minus TAA on the page."""
    return pct(r1(a) - r1(b), True)


def set_cell(cell, text, size=8, bold=False, color=INK, fillc=None, align=PP_ALIGN.RIGHT, italic=False):
    cell.text = ""
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text if text else " "   # an empty run falls back to the 18 pt default and inflates the row
    f = r.font
    f.name, f.size, f.bold, f.italic = FONT, Pt(size), bold, italic
    f.color.rgb = rgb(color)
    cell.margin_left = cell.margin_right = Inches(0.04)
    cell.margin_top = cell.margin_bottom = Inches(0.0)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    if fillc:
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(fillc)
    else:
        cell.fill.background()


def table(slide, x, y, w, h, nrows, ncols, colw):
    gf = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(w), Inches(h))
    t = gf.table
    tblPr = t._tbl.tblPr
    # remove the default table style banding
    tblPr.set("bandRow", "0"); tblPr.set("firstRow", "0")
    for i, cw in enumerate(colw):
        t.columns[i].width = Inches(cw)
    for r in t.rows:
        r.height = Inches(h / nrows)
    return t


def text(slide, x, y, w, h, paras, size=10, color=INK):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    first = True
    for para in paras:
        if isinstance(para, str):
            para = {"t": para}
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        runs = para["t"] if isinstance(para["t"], list) else [(para["t"], para.get("b", False))]
        if para.get("bullet"):
            runs = [("•  ", False)] + runs
        for t, b in runs:
            r = p.add_run()
            r.text = t
            r.font.name, r.font.size, r.font.bold = FONT, Pt(para.get("size", size)), b
            r.font.color.rgb = rgb(para.get("color", color))
            r.font.italic = para.get("i", False)
        p.space_after = Pt(para.get("after", 4))
    return tb


def title(slide, t, sub=None):
    slide.shapes.title.text = t
    for p in slide.shapes.title.text_frame.paragraphs:
        for r in p.runs:
            r.font.name = FONT
            r.font.size = Pt(20 if len(t) > 70 else 22)
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == 14:
            ph.text = sub or ""
            for p in ph.text_frame.paragraphs:
                for r in p.runs:
                    r.font.name, r.font.size = FONT, Pt(11)
                    r.font.color.rgb = rgb(GREY)


def section_label(slide, x, y, w, t):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(0.22))
    tf = tb.text_frame
    tf.margin_left = Inches(0.06)
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.paragraphs[0].alignment = PP_ALIGN.LEFT
    r = tf.paragraphs[0].add_run()
    r.text = t
    r.font.name, r.font.size, r.font.bold = FONT, Pt(9), True
    r.font.color.rgb = rgb("FFFFFF")
    tb.fill.solid()
    tb.fill.fore_color.rgb = rgb(ORANGE)
    return tb


# ------------------------------------------------------------------------------------------------
def alloc_table(slide, x, y, rows_data, head, colw, rowh=0.198):
    """rows_data: list of (label, [values...], kind) kind in AC|B|TOTAL; values already strings."""
    n = len(rows_data) + 1
    t = table(slide, x, y, sum(colw), rowh * n, n, len(colw), colw)
    for j, hname in enumerate(head):
        set_cell(t.cell(0, j), hname, bold=True, color="FFFFFF", fillc=ORANGE,
                 align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT)
    for i, (lab, vals, kind, acn) in enumerate(rows_data, start=1):
        if kind == "AC":
            fc, b, col = AC_FILL[acn], True, INK
        elif kind == "TOTAL":
            fc, b, col = NAVY, True, "FFFFFF"
        else:
            fc, b, col = None, False, INK
        set_cell(t.cell(i, 0), lab if kind != "B" else "     " + lab, bold=b, color=col, fillc=fc, align=PP_ALIGN.LEFT)
        for j, v in enumerate(vals, start=1):
            set_cell(t.cell(i, j), v, bold=b, color=col, fillc=fc)
    return t


def ccy_slide(prs, model, c, headline, bullets):
    taa = model["taa"][c]
    v = model["versions"][c]
    s = prs.slides.add_slide(prs.slide_layouts[19])
    title(s, headline, f"Balanced profile · reference currency {HOME[c]} · MOPO transposed from USD (Aug-26) "
                       f"vs SYZ TAA {LABEL[c]}" + (" (derived)" if c == "USD" else ""))
    tac = {a: sum(taa["TAA"][b] for b, ac in BUCKETS if ac == a) for a in ASSET_CLASSES}
    rows = []
    for ac in ASSET_CLASSES:
        m, t = v["asset_classes"][ac], tac[ac]
        rows.append((ac, [pct(m), pct(t), dpct(m, t)], "AC", ac))
        for b, a in BUCKETS:
            if a == ac:
                m, t = v["buckets"][b], taa["TAA"][b]
                rows.append((b, [pct(m), pct(t), dpct(m, t)], "B", ac))
    rows.append(("TOTAL", [pct(v["total"]), pct(sum(tac.values())), ""], "TOTAL", None))
    alloc_table(s, 0.73, 2.5, rows, [f"Balanced {LABEL[c]}", "MOPO", "TAA", "DIFF."], [1.75, 0.8, 0.8, 0.8])

    # FX net exposure
    x2 = 5.35
    order = [HOME[c]] + [k for k in FX_ORDER if k != HOME[c]]
    frows = [(k, [pct(v["fx"][k]), pct(taa["FX"].get(k, 0.0)), dpct(v["fx"][k], taa["FX"].get(k, 0.0))], "B", None)
             for k in order]
    t = alloc_table(s, x2, 2.5, [(a, b, "X", d) for a, b, _, d in frows], ["FX Net Exposure", "MOPO", "TAA", "DIFF."],
                    [1.05, 0.62, 0.62, 0.62])
    hrows = [("USD", [pct(v["hedge"].get("USD", 0)), pct(taa["HEDGE"].get("USD", 0)),
                      dpct(v["hedge"].get("USD", 0), taa["HEDGE"].get("USD", 0))], "X", None)]
    if v["hedge"].get("EUR"):
        hrows.append(("EUR", [pct(v["hedge"]["EUR"]), pct(0), pct(v["hedge"]["EUR"], True)], "X", None))
    alloc_table(s, x2, 2.5 + 0.198 * 8 + 0.15, hrows, ["FX Hedging", "MOPO", "TAA", "DIFF."], [1.05, 0.62, 0.62, 0.62])

    # doughnut
    cd = CategoryChartData()
    cd.categories = [AC_LABEL[a] for a in ASSET_CLASSES]
    cd.add_series("MOPO", [v["asset_classes"][a] / 100 for a in ASSET_CLASSES])
    gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(8.45), Inches(2.35), Inches(2.6), Inches(2.75), cd)
    ch = gf.chart
    ch.has_title = False
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.include_in_layout = False
    ch.legend.font.size, ch.legend.font.name = Pt(7), FONT
    plot = ch.plots[0]
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.number_format, dl.number_format_is_linked = "0.0%", False
    dl.show_value = True
    dl.show_category_name = False
    dl.show_series_name = False
    dl.font.size, dl.font.name = Pt(7), FONT
    dl.font.color.rgb = rgb(INK)
    for i, a in enumerate(ASSET_CLASSES):
        pt = plot.series[0].points[i]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = rgb(AC_CHART[a])
        pt.format.line.color.rgb = rgb("FFFFFF")
    # hole size
    hole = plot._element.find("{http://schemas.openxmlformats.org/drawingml/2006/chart}holeSize")
    if hole is not None:
        hole.set("val", "55")

    # key points
    section_label(s, x2, 5.25, 5.66, "What changes versus the USD reference")
    text(s, x2, 5.5, 5.7, 2.0, [{"t": b, "bullet": True, "size": 8.5, "after": 3} for b in bullets])
    return s


def change_bullets(model, c):
    if c == "USD":
        v = model["versions"]["USD"]
        return [
            "Reference portfolio: weights as in the Aug-26 Model Portfolio; every other currency is derived from it.",
            "Versus the derived USD TAA: overweight high yield (+6.5%), commodities (+3.0%) and China (+2.0%); "
            "underweight govies 1-10 (-8.0%) and long govies (-2.5%).",
            f"No FX hedge for a USD investor: USD net exposure {v['fx']['USD']:.1f}% vs {model['taa']['USD']['FX']['USD']:.1f}% "
            "in the TAA (EUR alternatives and Eurozone equity explain most of the gap).",
            "USD TAA derived from the other currencies (no USD document supplied): see the method slide.",
        ]
    v, u = model["versions"][c], model["versions"]["USD"]
    out = []
    ups = [l for l in v["lines"] if l["w"] - l["usd_w"] > 1e-9]
    downs = [l for l in v["lines"] if l["usd_w"] - l["w"] > 1e-9]
    if ups:
        out.append("Increased: " + "; ".join(f"{l['name']} {l['usd_w']:.1f}% → {l['w']:.1f}%"
                                              if not l["placeholder"] else f"new {l['name']} {l['w']:.1f}%" for l in ups) + ".")
    if downs:
        us_down = [l for l in downs if l["bucket"] == "US"]
        other = [l for l in downs if l["bucket"] != "US"]
        txt = []
        if us_down:
            txt.append(f"{len(us_down)} US-bucket lines cut pro rata (US {u['buckets']['US']:.1f}% → {v['buckets']['US']:.1f}%)")
        txt += [f"{l['name']} {l['usd_w']:.1f}% → {l['w']:.1f}%" for l in other]
        out.append("Reduced: " + "; ".join(txt) + ".")
    out.append(f"FX: fixed income in {HOME[c]}-hedged share classes; 50% overlay on US equity, EM debt and "
               f"alternatives{' (100% on alternatives)' if c == 'CHF-DOMESTIC' else ''}. USD net exposure "
               f"{v['fx']['USD']:.1f}% vs {model['taa'][c]['FX']['USD']:.1f}% in the TAA.")
    out.append("Active bets versus the TAA are identical to the USD version (DIFF. column).")
    return out


HEADLINES = {
    "USD": "ADV MOPO USD: the reference portfolio overweights high yield and commodities versus the USD TAA",
    "EUR": "ADV MOPO EUR: Eurozone equity rises to 10.5% and half of the USD exposure is hedged",
    "GBP": "ADV MOPO GBP: a 6.0% UK equity line is needed and half of the USD exposure is hedged",
    "CHF-GLOBAL": "ADV MOPO CHF-Global: Swiss equity rises to 9.5% and govies fall to 3.5% in favour of cash and credit",
    "CHF-DOMESTIC": "ADV MOPO CHF-Domestic: Swiss equity becomes the core at 24.5% and the US sleeve falls to 15.0%",
}


def method_slides(prs, model):
    taa = model["taa"]
    # --- slide: TAA logic -------------------------------------------------------------------
    s = prs.slides.add_slide(prs.slide_layouts[19])
    title(s, "The SYZ TAA keeps one asset mix in every currency; only the home bias and the FX hedge change",
          "SYZ TAA Balanced by reference currency · EUR, GBP, CHF-Global, CHF-Domestic from the TAA documents; USD derived")
    keys = [("CASH", "AC"), ("FIXED INCOME", "AC"), ("Govies 1 - 10", "B"), ("Corporate IG", "B"), ("High Yield", "B"),
            ("EQUITY", "AC"), ("US", "B"), ("Eurozone", "B"), ("UK", "B"), ("Switzerland", "B"),
            ("ALTERNATIVES", "AC"), ("COMMODITIES", "AC")]
    rows = []
    for k, kind in keys:
        vals = []
        for c in CCYS:
            T = taa[c]["TAA"]
            vals.append(pct(sum(T[b] for b, ac in BUCKETS if ac == k) if kind == "AC" else T[k]))
        rows.append((k if kind == "AC" else k, vals, kind, k if kind == "AC" else None))
    rows.append(("FX: home ccy", [pct(taa[c]["FX"][HOME[c]]) for c in CCYS], "B", None))
    rows.append(("FX: USD net", [pct(taa[c]["FX"]["USD"]) for c in CCYS], "B", None))
    rows.append(("FX: USD hedged", [pct(taa[c]["HEDGE"].get("USD", 0)) for c in CCYS], "B", None))
    fixed = []
    for lab, vals, kind, acn in rows:
        fixed.append((lab, vals, kind, acn if kind == "AC" else None))
    # bucket rows have no fill; AC rows fill
    t = alloc_table(s, 0.73, 2.5, [(a, b, k if k == "AC" else "B", d) for a, b, k, d in fixed],
                    ["Balanced TAA", "USD*", "EUR", "GBP", "CHF-G", "CHF-D"], [1.45, 0.62, 0.62, 0.62, 0.62, 0.62],
                    rowh=0.235)
    text(s, 0.73, 2.5 + 0.235 * 16 + 0.05, 4.6, 0.5,
         [{"t": "* USD " + USD_TAA_NOTE, "size": 6.5, "i": True, "color": GREY}])
    x = 5.75
    blocks = [
        ("1  Same asset classes",
         "Equity 47%, alternatives 10% and gold 3% in every currency. CHF holds 1% more cash and fewer govies "
         "(11.5% vs 14%), with more IG and high yield."),
        ("2  Home bias in equities",
         "US 29%, Japan 2.5% and EM 3% are fixed. The 12.5% European sleeve goes mainly to the home market "
         "(EUR: Eurozone 10%; GBP: UK 7%; CHF: Switzerland 9%). CHF-Domestic moves half of US equity into "
         "Swiss equity (24%)."),
        ("3  FX: hedge half of the USD",
         "Bonds are held in the home currency. USD exposure comes from US equity, EM debt, hedge funds and "
         "gold; 50% of it is hedged, gold and other currencies are not. This rule rebuilds the FX net exposure of "
         "all 24 TAA pages to within 0.1%."),
    ]
    y = 2.5
    for h, b in blocks:
        section_label(s, x, y, 5.26, h)
        text(s, x, y + 0.25, 5.3, 0.9, [{"t": b, "size": 9}])
        y += 1.3
    text(s, x, y - 0.05, 5.3, 0.6, [{"t": "CHF-Domestic: the net exposure treats hedge funds as fully hedged, while the "
                                           "'FX Hedging' line still shows 50% of them (13.8% shown, 18.8% implied).",
                                      "size": 7.5, "i": True, "color": GREY}])

    # --- slide: transposition -------------------------------------------------------------
    s = prs.slides.add_slide(prs.slide_layouts[19])
    title(s, "The ADV MOPO is transposed bucket by bucket, so its active bets are the same in every currency",
          "Rule: MOPO in currency c = MOPO USD + (TAA c − TAA USD), applied to each of the 16 TAA buckets")
    nz = [b for b, _ in BUCKETS if any(abs(taa[c]["TAA"][b] - taa["USD"]["TAA"][b]) > 1e-9 for c in CCYS)]
    rows = []
    for b in nz:
        rows.append((b, [pct(model["versions"]["USD"]["buckets"][b])] +
                     [pct(taa[c]["TAA"][b] - taa["USD"]["TAA"][b], True) for c in CCYS[1:]], "B", None))
    alloc_table(s, 0.73, 2.5, rows, ["TAA shift vs USD", "MOPO USD", "EUR", "GBP", "CHF-G", "CHF-D"],
                [1.45, 0.75, 0.62, 0.62, 0.62, 0.62], rowh=0.25)
    rows2 = []
    for b, ac in BUCKETS:
        d = model["versions"]["USD"]["buckets"][b] - taa["USD"]["TAA"][b]
        if abs(d) > 1e-9:
            rows2.append((b, [pct(d, True)], "B", None))
    paired = []
    for i in range(0, len(rows2), 2):
        right = [rows2[i + 1][0]] + list(rows2[i + 1][1]) if i + 1 < len(rows2) else ["", ""]
        paired.append((rows2[i][0], list(rows2[i][1]) + right, "B", None))
    t2 = alloc_table(s, 0.73, 2.5 + 0.25 * (len(rows) + 1) + 0.25, paired,
                ["Active bets (all ccy)", "MOPO−TAA", "Bucket", "MOPO−TAA"], [1.45, 0.85, 1.45, 0.85], rowh=0.22)
    for i, row in enumerate(t2.rows):
        for para in row.cells[2].text_frame.paragraphs:
            para.alignment = PP_ALIGN.LEFT
    x = 5.75
    steps = [
        ("Step 1  Map every line to a TAA bucket",
         "30 USD lines mapped to the 16 TAA buckets. Global thematic funds and the 10% structured products sit in "
         "the US bucket; alternatives in hedge funds."),
        ("Step 2  Move each bucket by the TAA shift",
         "Target = MOPO USD bucket + home TAA − USD TAA. Lines are scaled pro rata, rounded to 0.5%, and one "
         "anchor line per bucket absorbs the rounding. An empty bucket gets a new line (GBP: UK equity)."),
        ("Step 3  Match the share class to the currency",
         "Cash and bonds in the home currency or home-hedged class. US equity, EM debt and alternatives keep "
         "their currency with a 50% FX overlay. Gold, commodities and other regions stay unhedged."),
    ]
    y = 2.5
    for h, b in steps:
        section_label(s, x, y, 5.26, h)
        text(s, x, y + 0.25, 5.3, 0.9, [{"t": b, "size": 9}])
        y += 1.3
    text(s, x, y - 0.05, 5.3, 0.6, [{"t": "All weights are formulas in the Excel workbook: change a USD weight, a TAA "
                                           "figure or a hedge ratio and the five versions update.",
                                      "size": 8, "i": True, "color": GREY}])


def holdings_slides(prs, model):
    order = {b: i for i, (b, _) in enumerate(BUCKETS)}
    names = []
    for c in CCYS:
        for ln in model["versions"][c]["lines"]:
            if ln["name"] not in [n["name"] for n in names]:
                names.append(ln)
    names.sort(key=lambda l: order[l["bucket"]])
    w = {c: {l["name"]: l["w"] for l in model["versions"][c]["lines"]} for c in CCYS}

    def fx_note(l):
        b = l["bucket"]
        if b == "Cash":
            return "Home currency"
        if b in ("Govies 1 - 10", "Govies 10+", "Corporate IG", "High Yield"):
            return "Home-hedged class"
        if b in ("US", "EM Debt", "Hedge Funds"):
            return "Ccy + 50% overlay" + (" (CHF-D 100%)" if b == "Hedge Funds" else "")
        if l["placeholder"]:
            return "GBP (home)"
        return "Unhedged / home"

    groups = [("Fixed income, cash, alternatives and commodities: weights by reference currency",
               [l for l in names if l["ac"] != "EQUITY"]),
              ("Equities: the home-market line grows and the US sleeve shrinks in each currency",
               [l for l in names if l["ac"] == "EQUITY"])]
    for t_, lines in groups:
        s = prs.slides.add_slide(prs.slide_layouts[19])
        title(s, t_, "Weights in % of portfolio · changes versus USD in orange · FX treatment for non-USD versions")
        rows = []
        for l in lines:
            vals = []
            for c in CCYS:
                x = w[c].get(l["name"], 0.0)
                vals.append(pct(x) if x else "-")
            rows.append((l["name"], vals + [l["bucket"], fx_note(l)], "B", l["ac"]))
        n = len(rows) + 1
        rh = min(0.26, 4.95 / n)
        colw = [3.6, 0.6, 0.6, 0.6, 0.6, 0.6, 1.25, 1.75]
        t = table(s, 0.73, 2.5, sum(colw), rh * n, n, len(colw), colw)
        for j, hname in enumerate(["Holding", "USD", "EUR", "GBP", "CHF-G", "CHF-D", "TAA bucket", "FX treatment"]):
            set_cell(t.cell(0, j), hname, bold=True, color="FFFFFF", fillc=ORANGE,
                     align=PP_ALIGN.LEFT if j in (0, 6, 7) else PP_ALIGN.RIGHT, size=7.5)
        for i, (lab, vals, _, acn) in enumerate(rows, start=1):
            l = lines[i - 1]
            set_cell(t.cell(i, 0), lab, fillc=AC_FILL[acn] if False else None, align=PP_ALIGN.LEFT, size=7.5,
                     italic=l["placeholder"])
            usd = w["USD"].get(l["name"], 0.0)
            for j, c in enumerate(CCYS, start=1):
                x = w[c].get(l["name"], 0.0)
                set_cell(t.cell(i, j), vals[j - 1], size=7.5, bold=abs(x - usd) > 1e-9,
                         color=ORANGE if abs(x - usd) > 1e-9 else INK)
            set_cell(t.cell(i, 6), vals[5], size=7, align=PP_ALIGN.LEFT, fillc=AC_FILL[acn])
            set_cell(t.cell(i, 7), vals[6], size=7, align=PP_ALIGN.LEFT, color=GREY)


def validate_slide(prs):
    s = prs.slides.add_slide(prs.slide_layouts[19])
    title(s, "Five points to confirm before the currency versions go to clients",
          "Assumptions made in the transposition and data issues found in the source files")
    items = [
        ("USD TAA", "No USD TAA document was supplied. It is derived from the other four (US 35%, Eurozone 4%, no hedge). "
                    "Replace the blue cells in 'TAA Balanced' with the official figures when available."),
        ("Bucket mapping", "Global thematic funds (AI, nuclear, mining, infrastructure, defence), JPM Global Select and the "
                           "10% structured products are mapped to the US bucket; Axiom Obligataire to Corporate IG. "
                           "A different mapping changes which lines are scaled."),
        ("Share classes", "Hedged share classes (EUR, GBP, CHF) must be confirmed line by line, and a UK equity vehicle "
                          "selected for the GBP version. No ISIN has been assumed for them."),
        ("Source data", "ISIN 'CH13040563093' (Syz USD High Quality Credit 2032) has 13 characters. iMGP Japan is "
                        "listed in JPY but named 'USD Hedged'; the TAA logic assumes an unhedged JPY exposure."),
        ("CHF-Domestic hedge", "The TAA document's net exposure implies hedge funds fully hedged (18.8% hedge) but "
                               "shows 13.8% hedged. The model follows the net exposure; please confirm with the TAA team."),
    ]
    y = 2.5
    for h, b in items:
        section_label(s, 0.73, y, 2.3, h)
        text(s, 3.15, y - 0.03, 7.8, 0.9, [{"t": b, "size": 10}])
        y += 0.98


def move_to_end(prs, idx_list):
    lst = prs.slides._sldIdLst
    ids = list(lst)
    for i in idx_list:
        el = ids[i]
        lst.remove(el)
        lst.append(el)


def main():
    prs = Presentation(sys.argv[1])
    model = json.load(open(sys.argv[2]))
    cover = prs.slides[0]
    for ph in cover.placeholders:
        if ph.placeholder_format.idx == 0:
            ph.text = "ADV MOPO Balanced\nMulti-currency asset allocation"
        elif ph.placeholder_format.idx == 13:
            ph.text = f"USD · EUR · GBP · CHF-Global · CHF-Domestic\n{DATE}"
    method_slides(prs, model)
    for c in CCYS:
        ccy_slide(prs, model, c, HEADLINES[c], change_bullets(model, c))
    holdings_slides(prs, model)
    validate_slide(prs)
    move_to_end(prs, [1, 2])
    prs.save(sys.argv[3])
    print("saved", sys.argv[3], len(prs.slides), "slides")


if __name__ == "__main__":
    main()
