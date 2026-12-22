"""Presentation of the ADV MOPO grid (rule of three on the SAA) on the SYZ template.

usage: python3 build_grid_pptx.py template.pptx saa_model.json out.pptx
"""
import json
import sys

from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

import mopo_model as mm
from build_pptx import (AC_FILL, GREY, INK, NAVY, ORANGE, DATE, dpct, move_to_end, pct, r1, section_label, set_cell,
                        table, text, title)
from mopo_saa import AC_OF, ASSET_CLASSES, BUCKETS, CCYS, HOME, LABEL, PROFILES, REF

KEY = {"USD": "USD", "EUR": "EUR", "GBP": "GBP", "CHF": "CHF-GLOBAL"}
PSHORT = {"Fixed Income": "Fixed Inc.", "Conservative": "Conserv.", "Moderate": "Moderate", "Balanced": "Balanced",
          "Growth": "Growth", "Equity": "Equity"}
BN = [b for _, b, _ in BUCKETS]


def fx(model, c, p):
    lines = model["res"][c][p]["lines"]
    net_usd = hedged = 0.0
    for l in lines:
        e = mm.exposure_ccy(l["listed"], l["bucket"], KEY[c], l["type"])
        h = mm.hedge_ratio(l["bucket"], KEY[c]) if e != HOME[c] else 0.0
        if e == "USD" and HOME[c] != "USD":
            net_usd += l["w"] * (1 - h)
        hedged += l["w"] * h
    if HOME[c] == "USD":
        net_usd = 100 - sum(l["w"] for l in lines if mm.exposure_ccy(l["listed"], l["bucket"], KEY[c], l["type"]) != "USD")
    return net_usd, hedged


def grid_slide(prs, model, c, headline):
    saa, res = model["saa"][c], model["res"][c]
    s = prs.slides.add_slide(prs.slide_layouts[19])
    unf_any = any(res[p]["unfilled"] for p in PROFILES)
    title(s, headline, f"MOPO vs SYZ SAA {LABEL[c]} by profile · orange: 2% or more from the SAA"
                       + (" · red 0.0%: SAA bucket with no MOPO line" if unf_any else ""))
    rows = []
    for ac in ASSET_CLASSES:
        rows.append((ac, "AC", ac))
        for b in BN:
            if AC_OF[b] == ac and ac != "CASH" and any(res[p]["buckets"][b] or saa[p][b] for p in PROFILES):
                rows.append((b, "B", ac))
    n = len(rows) + 4  # 2 header rows, total, FX rows below handled separately
    extra = 2
    rh = min(0.2, 4.95 / (n + extra))
    colw = [1.45] + [0.58, 0.55] * 6
    t = table(s, 0.73, 2.5, sum(colw), rh * (n - 1 + extra), n - 1 + extra, len(colw), colw)
    set_cell(t.cell(0, 0), "", fillc=ORANGE)
    set_cell(t.cell(1, 0), "", fillc=ORANGE)
    for j, p in enumerate(PROFILES):
        a, b = t.cell(0, 1 + 2 * j), t.cell(0, 2 + 2 * j)
        a.merge(b)
        set_cell(a, p, bold=True, color="FFFFFF", fillc=ORANGE, align=PP_ALIGN.CENTER, size=7.5)
        set_cell(t.cell(1, 1 + 2 * j), "MOPO", bold=True, color="FFFFFF", fillc=ORANGE, size=7)
        set_cell(t.cell(1, 2 + 2 * j), "SAA", bold=True, color="FFFFFF", fillc="4B5F80", size=7)
    i = 2
    for lab, kind, ac in rows:
        isac = kind == "AC"
        fc = AC_FILL[ac] if isac else None
        set_cell(t.cell(i, 0), lab if isac else "   " + lab, bold=isac, fillc=fc, align=PP_ALIGN.LEFT, size=7)
        for j, p in enumerate(PROFILES):
            m = res[p]["ac"][lab] if isac else res[p]["buckets"][lab]
            sv = sum(saa[p][b] for b in BN if AC_OF[b] == lab) if isac else saa[p][lab]
            unf = (not isac) and lab in res[p]["unfilled"]
            set_cell(t.cell(i, 1 + 2 * j), pct(m) if (m or sv) else "-", bold=isac, fillc=fc, size=7,
                     color="C62828" if unf else (ORANGE if (not isac and abs(r1(m) - r1(sv)) >= 2.0) else INK))
            set_cell(t.cell(i, 2 + 2 * j), pct(sv) if (m or sv) else "-", bold=isac, fillc=fc or "F2F2F2", size=7,
                     color=GREY if not isac else INK)
        i += 1
    set_cell(t.cell(i, 0), "TOTAL", bold=True, color="FFFFFF", fillc=NAVY, align=PP_ALIGN.LEFT, size=7)
    for j, p in enumerate(PROFILES):
        set_cell(t.cell(i, 1 + 2 * j), pct(sum(res[p]["buckets"].values())), bold=True, color="FFFFFF", fillc=NAVY, size=7)
        set_cell(t.cell(i, 2 + 2 * j), pct(sum(saa[p].values())), bold=True, color="FFFFFF", fillc=NAVY, size=7)
    i += 1
    lab_usd = "FX: USD net" if HOME[c] != "USD" else "FX: USD (home)"
    for lab, k in ((lab_usd, 0), ("FX: hedged (overlay)", 1)):
        set_cell(t.cell(i, 0), lab, align=PP_ALIGN.LEFT, size=7, italic=True)
        for j, p in enumerate(PROFILES):
            a, b = t.cell(i, 1 + 2 * j), t.cell(i, 2 + 2 * j)
            a.merge(b)
            set_cell(a, pct(fx(model, c, p)[k]), size=7, align=PP_ALIGN.CENTER, italic=True)
        i += 1


def holdings_slide(prs, model, c):
    res = model["res"][c]
    order = {b: i for i, b in enumerate(BN)}
    lines = sorted(res["Balanced"]["lines"], key=lambda l: order[l["bucket"]])
    s = prs.slides.add_slide(prs.slide_layouts[19])
    title(s, f"ADV MOPO {LABEL[c]}: holding weights for the six profiles",
          f"Weights in % of portfolio · USD Balanced reference in the first column · share class for a {HOME[c]} investor")
    colw = [3.25, 1.05, 0.62] + [0.62] * 6 + [1.6]
    n = len(lines) + 2
    rh = min(0.2, 4.95 / n)
    t = table(s, 0.73, 2.5, sum(colw), rh * n, n, len(colw), colw)
    heads = ["Holding", "Bucket", "USD Bal."] + [PSHORT[p] for p in PROFILES] + ["Share class / FX"]
    for j, h in enumerate(heads):
        set_cell(t.cell(0, j), h, bold=True, color="FFFFFF", fillc=ORANGE if j != 2 else "4B5F80",
                 align=PP_ALIGN.LEFT if j in (0, 1, 9) else PP_ALIGN.RIGHT, size=7)
    w = {p: {l["name"]: l["w"] for l in res[p]["lines"]} for p in PROFILES}
    for i, l in enumerate(lines, start=1):
        set_cell(t.cell(i, 0), l["name"], align=PP_ALIGN.LEFT, size=6.5, italic=l["placeholder"])
        set_cell(t.cell(i, 1), "Multizone" if l["type"] in mm.QUANTO_TYPES else l["bucket"], align=PP_ALIGN.LEFT, size=6.5, fillc=AC_FILL[l["ac"]])
        set_cell(t.cell(i, 2), pct(l["ref"]) if l["ref"] else "-", size=6.5, fillc="F2F2F2", color=GREY)
        for j, p in enumerate(PROFILES):
            x = w[p].get(l["name"], 0.0)
            set_cell(t.cell(i, 3 + j), pct(x) if x else "-", size=6.5, bold=(p == "Balanced"))
        sc = mm.share_class(l["listed"], l["bucket"], KEY[c], l["type"]) if not l["placeholder"] else HOME[c]
        set_cell(t.cell(i, 9), sc, align=PP_ALIGN.LEFT, size=6, color=GREY)
    i = len(lines) + 1
    set_cell(t.cell(i, 0), "TOTAL", bold=True, color="FFFFFF", fillc=NAVY, align=PP_ALIGN.LEFT, size=7)
    set_cell(t.cell(i, 1), "", fillc=NAVY)
    set_cell(t.cell(i, 2), "100.0%", bold=True, color="FFFFFF", fillc=NAVY, size=7)
    for j, p in enumerate(PROFILES):
        set_cell(t.cell(i, 3 + j), pct(sum(w[p].values())), bold=True, color="FFFFFF", fillc=NAVY, size=7)
    set_cell(t.cell(i, 9), "", fillc=NAVY)


def method_slide(prs, model):
    s = prs.slides.add_slide(prs.slide_layouts[19])
    title(s, "Every portfolio is the USD Balanced MOPO scaled by the SAA, bucket by bucket",
          "Rule of three on the SYZ SAA grids · USD Balanced unchanged · worked example: EUR Growth")
    x = 0.73
    steps = [
        ("1  Scale each line by the SAA ratio",
         "Weight = USD Balanced weight × SAA of the target bucket ÷ SAA USD Balanced of the same bucket. "
         "All lines of a bucket move by the same ratio."),
        ("2  Rescale to 100%",
         "The scaled weights rarely add up to 100%; each one is divided by their total."),
        ("3  Round to 0.5%",
         "Largest remainder: every line is rounded down, then the missing 0.5% steps go to the largest "
         "remainders, so the total is exactly 100%."),
        ("Result",
         "USD Balanced is unchanged (all ratios = 1). Every portfolio keeps the MOPO's relative bets and takes the "
         "SAA's currency and risk structure."),
    ]
    y = 2.5
    for h, b in steps:
        section_label(s, x, y, 4.6, h)
        text(s, x, y + 0.24, 4.7, 0.8, [{"t": b, "size": 9}])
        y += 1.2
    # worked example EUR Growth
    c, p = "EUR", "Growth"
    saa = model["saa"]
    lines = model["res"][c][p]["lines"]
    show = ["Cash", "Govies 1 - 10", "Corporate IG", "High Yield", "US", "Eurozone", "China", "Hedge Funds",
            "Commodities"]
    rows = []
    for b in show:
        ls = [l for l in lines if l["bucket"] == b]
        ref = sum(l["ref"] for l in ls)
        raw = sum(l["raw"] for l in ls)
        fin = sum(l["w"] for l in ls)
        e1 = saa["USD"]["Balanced"][b] == 0
        rows.append([b + (" (E1)" if e1 else ""), pct(ref), pct(saa["USD"]["Balanced"][b]), pct(saa[c][p][b]),
                     f"{ls[0]['ratio']:.2f}", f"{raw:.2f}%", pct(fin)])
    tot_raw = sum(l["raw"] for l in lines)
    colw = [1.45, 0.72, 0.72, 0.72, 0.6, 0.72, 0.72]
    n = len(rows) + 2
    t = table(s, 5.6, 2.5, sum(colw), 0.27 * n, n, len(colw), colw)
    for j, h in enumerate(["Bucket", "MOPO USD Bal.", "SAA USD Bal.", "SAA EUR Growth", "Ratio", "Scaled", "Final"]):
        set_cell(t.cell(0, j), h, bold=True, color="FFFFFF", fillc=ORANGE, size=7.5,
                 align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT)
    for i, r in enumerate(rows, start=1):
        for j, v in enumerate(r):
            set_cell(t.cell(i, j), v, size=8, align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT,
                     bold=(j == 6), color=ORANGE if j == 6 else INK)
    i = n - 1
    vals = ["All 30 lines", "100.0%", "100.0%", "100.0%", "", f"{tot_raw:.2f}%", "100.0%"]
    for j, v in enumerate(vals):
        set_cell(t.cell(i, j), v, bold=True, color="FFFFFF", fillc=NAVY, size=8,
                 align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT)
    us = [l for l in lines if l["bucket"] == "US"]
    text(s, 5.6, 2.5 + 0.27 * n + 0.08, 5.4, 1.4, [
        {"t": [("Example: ", True), (f"US bucket 36.0% × 43 ÷ 34 = {sum(l['raw'] for l in us):.2f}%; the scaled total is "
                                     f"{tot_raw:.2f}%, so each line is divided by {tot_raw / 100:.4f} and rounded.", False)],
         "size": 8.5},
        {"t": "E1: China and other commodities have no USD SAA weight; they use the ratio of their asset class "
              "(equity 70 ÷ 47, commodities 2 ÷ 2).", "size": 8, "i": True, "color": GREY},
    ])


def overview_slide(prs, model):
    s = prs.slides.add_slide(prs.slide_layouts[19])
    title(s, "Across the 24 portfolios the asset mix tracks the SAA, with the MOPO's cash and commodity overweights",
          "Asset-class weights, MOPO versus SAA · CHF = CHF non-domestic (CHF-Global SAA) · % of portfolio")
    colw = [0.75, 1.05] + [0.62] * 5 + [0.12] + [0.62] * 5
    n = 2 + len(CCYS) * len(PROFILES)
    rh = min(0.2, 4.95 / n)
    t = table(s, 0.73, 2.5, sum(colw), rh * n, n, len(colw), colw)
    set_cell(t.cell(0, 0), "", fillc=ORANGE); set_cell(t.cell(0, 1), "", fillc=ORANGE); set_cell(t.cell(0, 7), "")
    a, b = t.cell(0, 2), t.cell(0, 6); a.merge(b)
    set_cell(a, "MOPO", bold=True, color="FFFFFF", fillc=ORANGE, align=PP_ALIGN.CENTER, size=7.5)
    a, b = t.cell(0, 8), t.cell(0, 12); a.merge(b)
    set_cell(a, "SAA", bold=True, color="FFFFFF", fillc="4B5F80", align=PP_ALIGN.CENTER, size=7.5)
    heads = ["Ccy", "Profile"] + ["Cash", "Fixed inc.", "Equity", "Altern.", "Commod."] + [""] + \
            ["Cash", "Fixed inc.", "Equity", "Altern.", "Commod."]
    for j, h in enumerate(heads):
        set_cell(t.cell(1, j), h, bold=True, color="FFFFFF" if h else INK, fillc=(ORANGE if j < 7 else "4B5F80") if h else None,
                 size=7, align=PP_ALIGN.LEFT if j < 2 else PP_ALIGN.RIGHT)
    i = 2
    for c in CCYS:
        for p in PROFILES:
            res, saa = model["res"][c][p], model["saa"][c][p]
            set_cell(t.cell(i, 0), LABEL[c] if p == PROFILES[0] else "", bold=True, size=7, align=PP_ALIGN.LEFT)
            set_cell(t.cell(i, 1), p, size=7, align=PP_ALIGN.LEFT, bold=(c, p) == REF)
            for k, ac in enumerate(ASSET_CLASSES):
                sv = sum(saa[b] for b in BN if AC_OF[b] == ac)
                set_cell(t.cell(i, 2 + k), pct(res["ac"][ac]), size=7, fillc=AC_FILL[ac], bold=(c, p) == REF)
                set_cell(t.cell(i, 8 + k), pct(sv), size=7, color=GREY)
            set_cell(t.cell(i, 7), "")
            i += 1


def validate_slide(prs, model):
    chf = model["res"]["CHF"]["Balanced"]
    unf_tot = sum(model["saa"]["CHF"]["Balanced"][b] for b in chf["unfilled"])
    fi_hy = model["res"]["USD"]["Fixed Income"]["buckets"]["High Yield"]
    s = prs.slides.add_slide(prs.slide_layouts[19])
    title(s, "Five points to confirm before the grid is used with clients",
          "Consequences of a pure rule of three and assumptions made in the mapping")
    items = [
        ("CHF SAA buckets (E2)",
         f"The CHF SAA holds Convertibles, Global equity, Real Estate and Structured Products ({unf_tot:.1f}% in Balanced), all "
         "absent from the USD MOPO and the USD SAA. Nothing can be scaled: they stay at 0% and their weight is spread "
         "over the other lines. Option: add CHF lines for them."),
        ("Overweights grow with the ratio",
         f"Bets are proportional: high yield is 3.6× its SAA weight in USD Balanced, so it reaches {fi_hy:.1f}% in the "
         "Fixed Income profile (SAA 6%). Underweights to zero stay at zero (Govies 10+, UK outside GBP)."),
        ("New and E1 lines",
         "GBP gets a 'UK equity - vehicle to be selected' line at the SAA weight (E3). China and other commodities, "
         "with no USD SAA weight, follow their asset-class ratio (E1)."),
        ("Bucket mapping",
         "Global thematic funds and JPM Global Select are in US equity; Axiom Obligataire in Corporate IG. "
         "The 10% structured products (multizone underlyings, quanto) are sized like US equity and shown in "
         "the Global equity row."),
        ("Share classes and data",
         "Hedged share classes (EUR, GBP, CHF) must be confirmed line by line; no ISIN is assumed for them. "
         "ISIN 'CH13040563093' has 13 characters; iMGP Japan is listed in JPY but named 'USD Hedged'."),
    ]
    y = 2.5
    for h, b in items:
        section_label(s, 0.73, y, 2.4, h)
        text(s, 3.25, y - 0.03, 7.75, 0.95, [{"t": b, "size": 9.5}])
        y += 0.98


def headlines(model):
    r = model["res"]
    eq = lambda c, p: r[c][p]["ac"]["EQUITY"]
    b = lambda c, p, k: r[c][p]["buckets"][k]
    unf = sum(model["saa"]["CHF"]["Balanced"][k] for k in r["CHF"]["Balanced"]["unfilled"])
    return {
        "USD": f"ADV MOPO USD: equity runs from {eq('USD', 'Fixed Income'):.0f}% to {eq('USD', 'Equity'):.1f}% across "
               f"profiles, with Balanced unchanged",
        "EUR": f"ADV MOPO EUR: Eurozone equity is {b('EUR', 'Balanced', 'Eurozone'):.1f}% in Balanced and "
               f"{b('EUR', 'Equity', 'Eurozone'):.1f}% in Equity, as the EUR SAA's home bias requires",
        "GBP": f"ADV MOPO GBP: a UK equity line from {b('GBP', 'Conservative', 'UK'):.1f}% to "
               f"{b('GBP', 'Equity', 'UK'):.1f}% is added to follow the GBP SAA",
        "CHF": f"ADV MOPO CHF: Swiss equity rises to {b('CHF', 'Balanced', 'Switzerland'):.1f}% in Balanced, but "
               f"{unf:.1f}% of the CHF SAA has no MOPO line",
    }


def main():
    prs = Presentation(sys.argv[1])
    model = json.load(open(sys.argv[2]))
    for ph in prs.slides[0].placeholders:
        if ph.placeholder_format.idx == 0:
            ph.text = "ADV MOPO grid\nCurrencies and risk profiles"
        elif ph.placeholder_format.idx == 13:
            ph.text = f"USD · EUR · GBP · CHF  |  six profiles\nRule of three on the SYZ SAA\n{DATE}"
    method_slide(prs, model)
    overview_slide(prs, model)
    hl = headlines(model)
    for c in CCYS:
        grid_slide(prs, model, c, hl[c])
        holdings_slide(prs, model, c)
    validate_slide(prs, model)
    move_to_end(prs, [1, 2])
    prs.save(sys.argv[3])
    print("saved", sys.argv[3], len(prs.slides), "slides")


if __name__ == "__main__":
    main()
