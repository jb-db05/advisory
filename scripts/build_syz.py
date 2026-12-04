"""Merge the year-end review content into the portfolio-management team's Syz report template.
Usage: python3 build_syz.py <team_report.pptx> <out.pptx>
"""
import sys, copy, os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION

SRC, OUT = sys.argv[1], sys.argv[2]
NAVY = RGBColor(0x20, 0x29, 0x45); MUTED = RGBColor(0x5A, 0x64, 0x7A)
AMBER = RGBColor(0xF5, 0xA2, 0x1B); ORANGE = RGBColor(0xFF, 0x6C, 0x0E)
CARD = RGBColor(0xF4, 0xF5, 0xF7); CALL = RGBColor(0xFE, 0xF3, 0xE2)
RED = RGBColor(0xC0, 0x4B, 0x2B); GREEN = RGBColor(0x2E, 0x8B, 0x6A)
SLATE = RGBColor(0x4B, 0x5F, 0x80); TEAL = RGBColor(0x3B, 0xAF, 0x90)
YEL = RGBColor(0xFF, 0xC5, 0x45); GREY = RGBColor(0xB8, 0xBE, 0xCC)
PLACE = RGBColor(0xFF, 0xF3, 0xC4)

prs = Presentation(SRC)
LAY = {l.name: l for l in prs.slide_layouts}
orig = list(prs.slides)

# ---------------- helpers ----------------
def rect(s, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
    r = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    r.fill.solid(); r.fill.fore_color.rgb = color; r.line.fill.background(); r.shadow.inherit = False
    return r

def text(s, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT):
    """paras: list of paragraphs; each paragraph a list of (text, dict) runs or a (text, dict) tuple."""
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        runs = para if isinstance(para, list) else [para]
        for t, o in runs:
            r = p.add_run(); r.text = t
            f = r.font; f.size = Pt(o.get("size", 12)); f.bold = o.get("bold", False); f.italic = o.get("italic", False)
            f.color.rgb = o.get("color", NAVY)
        if runs and runs[0][1].get("space"): p.space_after = Pt(runs[0][1]["space"])
    return tb

def card(s, x, y, w, h):  # template card: grey with amber top strip
    rect(s, x, y, w, h, CARD); rect(s, x, y, w, 0.05, AMBER)

def callout(s, x, y, w, h, fill=CALL):  # template callout: cream with amber left strip
    rect(s, x, y, w, h, fill); rect(s, x, y, 0.05, h, AMBER)

def label(t): return (t.upper(), {"size": 10, "bold": True, "color": AMBER, "space": 4})

def bullet_rows(s, x, y, w, items, gap=0.95, body=11.5):
    for i, (head, body_t) in enumerate(items):
        yy = y + i * gap
        rect(s, x, yy + 0.07, 0.07, 0.07, AMBER, MSO_SHAPE.OVAL)
        text(s, x + 0.22, yy, w - 0.22, gap - 0.05, [[(head, {"size": 13, "bold": True})], [(body_t, {"size": body, "color": MUTED})]])

def new_slide(title, subtitle=None):
    s = prs.slides.add_slide(LAY["Titre seul"])
    s.shapes.title.text = title
    for ph in list(s.placeholders):
        if ph.placeholder_format.idx == 10: ph._element.getparent().remove(ph._element)
    if subtitle: text(s, 0.73, 2.0, 10.28, 0.35, [(subtitle, {"size": 13, "color": MUTED})])
    return s

def style_chart(ch, size=10):
    ch.has_title = False
    ch.font.size = Pt(size); ch.font.color.rgb = NAVY

def table(s, x, y, w, colw, rows, head_fill=NAVY, size=11, rowh=0.36, bold_last=False, aligns=None):
    gt = s.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(w), Inches(rowh * len(rows))).table
    for j, cw in enumerate(colw): gt.columns[j].width = Inches(cw)
    for i, r in enumerate(rows):
        gt.rows[i].height = Inches(rowh)
        for j, v in enumerate(r):
            c = gt.cell(i, j); c.margin_left = c.margin_right = Inches(0.08); c.margin_top = c.margin_bottom = Inches(0.03)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            opts = {}
            if isinstance(v, tuple): v, opts = v
            c.text = str(v)
            p = c.text_frame.paragraphs[0]
            p.alignment = (aligns[j] if aligns else (PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT))
            f = p.runs[0].font; f.size = Pt(size)
            c.fill.solid()
            if i == 0:
                c.fill.fore_color.rgb = head_fill; f.bold = True; f.color.rgb = RGBColor(255, 255, 255)
            else:
                last = bold_last and i == len(rows) - 1
                c.fill.fore_color.rgb = CARD if last else (opts.get("fill") or RGBColor(255, 255, 255))
                f.bold = last or opts.get("bold", False); f.color.rgb = opts.get("color", NAVY)
    return gt

def notes(s, t): s.notes_slide.notes_text_frame.text = t

# ---------------- data ----------------
# Mme: team performance report ; both: custody export 1.10-30.11.2026
MRS = dict(v0=4469985, v1=4375979, res=-94006, tw="-2.10%", inc=69433)
MR = dict(v0=6654540, v1=6515036, res=-139503, tw="-2.10%", inc=102998)  # M.: team performance report (screenshots)
f = lambda n: "{:,.0f}".format(n).replace(",", "'")
PEND = ("[M. report]", {"fill": PLACE, "color": RED})

# ---------------- edits to the team's slides ----------------
cover, agenda1, guide, agenda2, markets, ptf, contrib, agenda3, alloc, bonds, eqsec, eqgeo, agenda4, macro, views, discl, final = orig

def set_runs(shape, new):
    p = shape.text_frame.paragraphs[0]; p.runs[0].text = new
    for r in p.runs[1:]: r._r.getparent().remove(r._r)
for sh in cover.shapes:
    if sh.has_text_frame and sh.text_frame.text.strip() == "Performance report": set_runs(sh, "Year-end portfolio review")
    if sh.has_text_frame and sh.text_frame.text.strip() == "Discretionary Balanced USD": set_runs(sh, "Portfolios M. & Mme  |  Discretionary Balanced USD")

ptf.shapes.title.text = "Portfolio as of 30.11.2026 - Mme"
contrib.shapes.title.text = "Contributions - M. & Mme"
for sh in list(alloc.shapes):  # unused, hidden Symphony-certificate text boxes with unfilled tokens
    if sh.name.startswith("Symph_"): sh._element.getparent().remove(sh._element)
for sh in eqsec.placeholders:
    if sh.placeholder_format.idx == 14:
        sh.text = "Underweight technology vs. the MSCI AC World (23% vs. 31%) limited the impact of the AI sell-off"
eqsec.shapes.title.text = "Equity sectorial allocation"
s_ = eqgeo
s_.shapes.title.text = "Equity geographical allocation"

# ---------------- new slides ----------------
# Key messages
km = new_slide("Two months in: capital dipped with markets, the income kept coming in")
text(km, 0.73, 1.95, 10.28, 0.5, [("A short period for a long-term income portfolio: the dip comes from equity markets, the coupons do not depend on them.", {"size": 14, "color": MUTED})])
cards = [
    ("-2.1%", RED, "Capital, 1 Oct - 30 Nov", "Time-weighted return of each portfolio, vs. -3.9% for the S&P 500 and -8.8% for the Nasdaq. Equities -1.8 pts, bonds +0.5 pts. Unrealised: nothing was sold."),
    ("USD 200k", GREEN, "Next semi-annual distribution", "M. 125k, Mme 75k: already covered by cash and the fiduciary deposit (USD 0.49m). Coupons alone bring USD 172k a year towards the USD 400k annual objective."),
    ("6.1-6.2%", NAVY, "Bond yield to maturity", "With a 2.7-year duration, well inside the 4-year limit. Equities are underweight technology and were bought in stages, partly at lower prices."),
]
for i, (big, col, lab, body) in enumerate(cards):
    x = 0.73 + i * 3.47
    card(km, x, 2.7, 3.3, 2.3)
    text(km, x + 0.2, 2.9, 2.9, 2.0, [[(big, {"size": 26, "bold": True, "color": col})], [(lab, {"size": 13, "bold": True, "space": 6})], [(body, {"size": 11.5, "color": MUTED})]])
callout(km, 0.73, 5.3, 10.28, 1.6)
text(km, 1.0, 5.48, 9.8, 1.3, [label("What it means for you"),
     [("No changes proposed.", {"size": 15, "bold": True, "space": 4})],
     [("The portfolio is within its guidelines, its income is contractual, and our 2027 base case (\"Moderation\") supports staying invested. Short-term price swings are the cost of the long-term growth the equity part provides.", {"size": 12, "color": MUTED})]])

# Household overview
hh = new_slide("Your two accounts at a glance", "Same strategy, same holdings: portfolio Mme is about two-thirds the size of portfolio M.")
rows = [["USD", "Value 01.10.2026", "Value 30.11.2026", "Net result", "Performance (TW)", "Contractual income p.a."],
        ["M.", f(MR["v0"]), f(MR["v1"]), f(MR["res"]), MR["tw"], f(MR["inc"])],
        ["Mme", f(MRS["v0"]), f(MRS["v1"]), f(MRS["res"]), MRS["tw"], f(MRS["inc"])],
        ["Household", f(MRS["v0"] + MR["v0"]), f(MRS["v1"] + MR["v1"]), f(MRS["res"] + MR["res"]), "-2.10%", f(MRS["inc"] + MR["inc"])]]
table(hh, 0.73, 2.6, 10.28, [1.5, 1.75, 1.75, 1.6, 1.68, 2.0], rows, size=12, rowh=0.45, bold_last=True)
card(hh, 0.73, 4.75, 5.0, 2.3)
text(hh, 0.95, 4.95, 4.6, 2.0, [label("How to read it"),
     [("Net result = change in value: there were no deposits and no withdrawals in either account over the period.", {"size": 11.5, "color": MUTED, "space": 6})],
     [("Performance (TW) neutralises the timing of flows; it is the figure comparable with markets.", {"size": 11.5, "color": MUTED, "space": 6})],
     [("Values include accrued interest. Source: performance reports of both portfolios.", {"size": 11.5, "color": MUTED})]])
card(hh, 6.01, 4.75, 5.0, 2.3)
text(hh, 6.23, 4.95, 4.6, 2.0, [label("Allocation, both accounts"),
     [("Equities 48.4-48.5%  |  Fixed income 35.5%", {"size": 13, "bold": True, "space": 4})],
     [("Other inv. 7.8-8.1%  |  Liquidity 4.4-4.5%  |  Commodities 3.6%", {"size": 13, "bold": True, "space": 8})],
     [("Allocations differ by less than 0.3 points between the accounts, so the allocation pages that follow apply to both.", {"size": 11.5, "color": MUTED})]])
notes(hh, "Figures from the two performance reports (M. and Mme) as of 30.11.2026.")

# Best & worst
bw = new_slide("Best and worst performers since inception", "Time-weighted return in USD over each holding period; identical in both accounts")
hdr = ["Position", "Asset class", "Return"]
best = [["SPDR S&P US Dividend Aristocrats", "Equities", "+10.4%"], ["Polar Capital Biotechnology", "Equities", "+10.2%"], ["iShares Swiss Dividend", "Equities", "+9.9%"], ["Amazon", "Equities", "+3.9%"], ["4.4% Novartis 2031", "Fixed income", "+1.9%"]]
worst = [["iShares MSCI Global Semiconductors", "Equities", "-25.8%"], ["Alphabet A", "Equities", "-15.0%"], ["WisdomTree metals ETC", "Commodities", "-12.8%"], ["Microsoft", "Equities", "-12.3%"], ["iShares MSCI EM IMI", "Equities", "-10.8%"]]
text(bw, 0.73, 2.55, 5.0, 0.35, [("TOP 5", {"size": 12, "bold": True, "color": GREEN})])
table(bw, 0.73, 2.92, 5.0, [2.9, 1.25, 0.85], [hdr] + [[a, b, (c, {"color": GREEN, "bold": True})] for a, b, c in best], size=11, rowh=0.4)
text(bw, 6.01, 2.55, 5.0, 0.35, [("BOTTOM 5", {"size": 12, "bold": True, "color": RED})])
table(bw, 6.01, 2.92, 5.0, [2.9, 1.25, 0.85], [hdr] + [[a, b, (c, {"color": RED, "bold": True})] for a, b, c in worst], size=11, rowh=0.4)
bullet_rows(bw, 0.73, 5.65, 10.28, [
    ("Income and defensive names led", "Dividend funds and health care rose while technology fell, the role they play in an income portfolio."),
    ("Losses sit at the centre of the sell-off, not in a portfolio-specific problem", "AI-linked technology, emerging markets and gold (-12.8% over the period, in line with the metals ETC). Those lines are small: the five worst together weigh about 7% of the portfolio."),
], gap=1.0)

# Income
inc = new_slide("Income: coupons already fund close to half of the distribution", "Contractual income per year, USD (bond coupons, structured-product coupons, fiduciary interest)")
cd = CategoryChartData(); cd.categories = ["M.", "Mme", "Household"]
cd.add_series("Direct bonds", (54334, 36361, 90695))
cd.add_series("Structured products", (41964, 29052, 71016))
cd.add_series("Fiduciary deposit", (6700, 4020, 10720))
gf = inc.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(0.73), Inches(2.5), Inches(5.6), Inches(5.0), cd); ch = gf.chart
style_chart(ch); ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
for ser, col in zip(ch.series, [SLATE, AMBER, TEAL]):
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = col
    ser.data_labels.show_value = True; ser.data_labels.number_format = '#,##0'; ser.data_labels.number_format_is_linked = False
    ser.data_labels.font.size = Pt(10); ser.data_labels.font.color.rgb = RGBColor(255, 255, 255); ser.data_labels.position = XL_LABEL_POSITION.CENTER
ch.plots[0].gap_width = 70
va = ch.value_axis; va.has_major_gridlines = True; va.major_gridlines.format.line.color.rgb = RGBColor(0xE5, 0xE7, 0xEB)
va.tick_labels.number_format = '#,##0'; va.tick_labels.number_format_is_linked = False; va.format.line.fill.background()
callout(inc, 6.6, 2.5, 4.41, 2.35)
text(inc, 6.85, 2.65, 4.0, 2.15, [label("Income vs. distribution objective"),
     [("Coupons cover 41% (M.) and 46% (Mme) of the net distribution", {"size": 13, "bold": True, "space": 6})],
     [("USD 172k a year vs. USD 400k objective. The balance comes from dividends and the total return of the portfolio.", {"size": 11.5, "color": MUTED, "space": 6})],
     [("No withdrawals over Oct - Nov: income received has stayed in the accounts.", {"size": 11.5})]])
bullet_rows(inc, 6.6, 5.05, 4.41, [
    ("Contractual", "The November sell-off did not reduce a single coupon."),
    ("On top", "Dividends from the distributing equity funds are not in the chart."),
    ("Conditional", "Structured-product coupons need their underlying stocks above barrier levels; all four are within 3.4% of issue price."),
], gap=0.82, body=11)
notes(inc, "Both performance reports show no deposits and no withdrawals between 1.10 and 30.11.2026. Structured-product coupons assume coupons are paid (check term sheets for barriers).")

# Guidelines check
gl = new_slide("Your portfolio sits within its guidelines", "Actual allocation vs. the ranges of the Balanced USD mandate")
rows = [["Asset class", "Range", "M.", "Mme", "Status"],
        ["Liquidity", "0% - 45%", "4.5%", "4.4%", ("Within", {"color": GREEN, "bold": True})],
        ["Bonds", "25% - 50%", "35.5%", "35.5%", ("Within", {"color": GREEN, "bold": True})],
        ["Equities", "25% - 60%", "48.5%", "48.4%", ("Within", {"color": GREEN, "bold": True})],
        ["Other investments", "0% - 20%", "7.8%", "8.1%", ("Within", {"color": GREEN, "bold": True})],
        ["Commodities", "0% - 10%", "3.6%", "3.6%", ("Within", {"color": GREEN, "bold": True})],
        ["Bond duration", "max. 4 years", "2.7 yrs", "2.7 yrs", ("Within", {"color": GREEN, "bold": True})]]
table(gl, 0.73, 2.55, 6.0, [1.95, 1.35, 0.9, 0.9, 0.9], rows, size=12, rowh=0.46)
callout(gl, 7.05, 2.55, 3.96, 3.22)
text(gl, 7.3, 2.73, 3.55, 2.95, [label("Balance of capital and income"),
     [("Half of the portfolio is in income assets: bonds, structured products and deposits.", {"size": 12, "color": NAVY, "space": 6})],
     [("The other half, in equities, is the growth engine that protects the capital against inflation over the years.", {"size": 12, "color": MUTED})]])
text(gl, 0.73, 6.1, 10.28, 0.6, [("Other investments = the four structured products (autocallables on equity baskets). Figures from the M. and Mme performance reports as of 30.11.2026.", {"size": 10, "italic": True, "color": MUTED})])

# Distribution objective
dist = new_slide("Your distribution objective: USD 400'000 a year, paid every six months", "Net cash distribution agreed per account")
rows = [["USD", "M.", "Mme", "Total"],
        ["Reference capital", "7'000'000", "4'500'000", "11'500'000"],
        ["Net annual distribution", "250'000", "150'000", "400'000"],
        [("Semi-annual payment", {"bold": True}), ("125'000", {"bold": True}), ("75'000", {"bold": True}), ("200'000", {"bold": True})],
        ["Target net yield", "3.57%", "3.33%", "3.48%"],
        ["Target gross yield", "4.57%", "4.33%", "4.48%"]]
table(dist, 0.73, 2.55, 6.4, [2.5, 1.3, 1.3, 1.3], rows, size=12, rowh=0.45)
text(dist, 0.73, 5.35, 6.4, 0.5, [("On the value at 30.11.2026 the distribution represents 3.84% (M.) and 3.43% (Mme), as values are below the reference capital.", {"size": 10, "italic": True, "color": MUTED})])
callout(dist, 7.45, 2.55, 3.56, 3.25)
text(dist, 7.7, 2.72, 3.15, 3.0, [label("Next payment already covered"),
     [("Cash and fiduciary deposit", {"size": 13, "bold": True, "space": 4})],
     [("M.: USD 296k for a USD 125k payment", {"size": 12, "space": 2})],
     [("Mme: USD 193k for a USD 75k payment", {"size": 12, "space": 8})],
     [("The first semi-annual distribution can be paid without selling any investment.", {"size": 11.5, "color": MUTED})]])
card(dist, 0.73, 6.05, 5.0, 1.15)
text(dist, 0.95, 6.22, 4.6, 1.25, [label("Funded by coupons"),
     [("About USD 51k (M.) and 35k (Mme) of contractual coupons per half-year: 41% and 46% of each payment.", {"size": 11.5, "color": MUTED})]])
card(dist, 6.01, 6.05, 5.0, 1.15)
text(dist, 6.23, 6.22, 4.6, 1.25, [label("Funded by total return"),
     [("The balance comes from dividends and portfolio growth: the gross target (4.48%) is set one point above the net distribution.", {"size": 11.5, "color": MUTED})]])
notes(dist, "Distribution figures as agreed with the client (reference capital USD 7.0m / 4.5m). Coupons per half-year = half of the annual contractual income from the custody export; equity and fund dividends not included. Payment dates to be added if needed.")

# Scenarios
sc = new_slide("2027 outlook: \"Moderation\" is our base case", "Syz Macro Clock: four scenarios for 2027 and their probabilities")
cd = CategoryChartData(); cd.categories = ["Moderation (base case)", "Overheating to recession", "Slowdown", "Stagflationary trap"]
cd.add_series("Probability", (0.45, 0.25, 0.20, 0.10))
gf = sc.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.73), Inches(2.5), Inches(5.3), Inches(4.1), cd); ch = gf.chart
style_chart(ch, 11); ch.has_legend = False
ser = ch.series[0]; ser.format.fill.solid(); ser.format.fill.fore_color.rgb = GREY
pt = ser.points[0]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = AMBER
ser.data_labels.show_value = True; ser.data_labels.number_format = '0%'; ser.data_labels.number_format_is_linked = False
ser.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END; ser.data_labels.font.size = Pt(11); ser.data_labels.font.bold = True
ch.plots[0].gap_width = 60
ca = ch.category_axis; ca.reverse_order = True; ca.format.line.color.rgb = GREY
va = ch.value_axis; va.visible = False; va.has_major_gridlines = False; va.maximum_scale = 0.55; va.minimum_scale = 0
text(sc, 0.73, 6.75, 5.3, 0.7, [("Moderation: growth still good but slowing, headline inflation down. Overheating: inflation sticky until tightening tips the economy into recession.", {"size": 10, "italic": True, "color": MUTED})])
bullet_rows(sc, 6.35, 2.5, 4.66, [
    ("Growth", "Solid but slower in early 2027 as rate hikes and past energy costs bite; better later in the year."),
    ("Inflation", "Elevated into Q1 2027, then easing as demand moderates and oil normalises."),
    ("Central banks", "No aggressive cycle: Fed one hike in December and one in Q1 2027, then a stop; SNB one hike in Q1."),
    ("Risks", "Hawkish central banks breaking the capex cycle, a Middle East energy shock, public debt (US, France)."),
], gap=1.28, body=11)

# Themes
th = new_slide("2027 themes, and how your portfolio is already positioned")
themes = [
    ("Earnings broaden beyond AI", "In Q3 the \"other 493\" S&P 500 companies grew earnings faster than the Magnificent 7 (+32.6% vs. +22.6%), a first since 2022.", "Equal-weight S&P 500, dividend funds, technology underweight"),
    ("AI: from spending to returns", "The market now wants proof that AI spending pays: cash flow, not earnings, drove the sell-off.", "Semiconductors, Microsoft, Alphabet kept small and bought partly at lower prices"),
    ("Carry in quality, short-dated credit", "Yields are attractive but spreads tight: shorter maturities are preferred.", "6.1-6.2% yield to maturity, 2.7-year duration, 98% of bonds maturing within 7 years"),
    ("Dollar and real assets", "The USD is supported near term by rate differentials; gold stays our preferred long-term hedge.", "93% in USD; commodities 3.6%"),
]
for i, (h, b, p) in enumerate(themes):
    x = 0.73 + (i % 2) * 5.21; y = 2.3 + (i // 2) * 2.55
    card(th, x, y, 5.07, 2.3)
    text(th, x + 0.22, y + 0.2, 4.63, 2.3, [[(h, {"size": 14, "bold": True, "space": 6})], [(b, {"size": 11.5, "color": MUTED, "space": 8})],
          [("IN YOUR PORTFOLIO  ", {"size": 9.5, "bold": True, "color": AMBER})], [(p, {"size": 11.5, "bold": True})]])

# Conclusion
cl = new_slide("Conclusion: staying the course")
items = [("1", "Capital", "-2.1% in two months, explained by the equity correction and about half the S&P 500's fall (-3.9%). Unrealised, and positioned for the recovery."),
         ("2", "Income", "Next semi-annual distribution (USD 200k) covered by liquidity; coupons alone fund close to half of the USD 400k annual objective."),
         ("3", "Positioning", "Within guidelines and aligned with our 2027 house view. No switches proposed.")]
for i, (n, h, b) in enumerate(items):
    y = 2.15 + i * 1.6
    rect(cl, 0.73, y + 0.05, 0.6, 0.6, AMBER, MSO_SHAPE.OVAL)
    text(cl, 0.73, y + 0.05, 0.6, 0.6, [(n, {"size": 18, "bold": True, "color": RGBColor(255, 255, 255)})], anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    text(cl, 1.55, y, 4.9, 1.45, [[(h, {"size": 15, "bold": True, "space": 4})], [(b, {"size": 12, "color": MUTED})]])
card(cl, 6.8, 2.15, 4.21, 3.9)
text(cl, 7.02, 2.38, 3.8, 4.2, [label("What we keep monitoring"),
     [("Structured-product barriers (the GS / UBS / MS basket is furthest below issue, -3.4%)", {"size": 11.5, "space": 8})],
     [("Liquidity buffer vs. the semi-annual distributions", {"size": 11.5, "space": 8})],
     [("AI-linked holdings vs. hyperscaler cash flow and capex guidance", {"size": 11.5, "space": 8})],
     [("Fed path after the December meeting", {"size": 11.5, "space": 8})],
     [("Long-term horizon: two months is too short to judge a portfolio built for income over years", {"size": 11.5, "color": MUTED})]])

def foot(sl, t, y=7.62):
    text(sl, 0.73, y, 10.28, 0.3, [(t, {"size": 9.5, "italic": True, "color": MUTED})])
foot(alloc, "Charts: portfolio Mme. Portfolio M.: liquidity 4.5%, fixed income 35.5%, equities 48.5%, commodities 3.6%, other investments 7.8%; currencies identical.", 7.3)
foot(bonds, "Charts: portfolio Mme (yield to maturity 6.2%). Portfolio M.: yield to maturity 6.1%, duration 2.7 years; country, maturity and rating splits within 0.1 point.", 7.45)
foot(eqsec, "Portfolio Mme shown. Portfolio M. is within 0.1 point on every sector (materials 6.4%).", 7.7)
foot(eqgeo, "Portfolio Mme shown. Portfolio M. is within 0.1 point on every region (Pacific 6.0%).", 7.7)
foot(contrib, "Contributions are identical in both portfolios (M. and Mme reports).", 7.7)
ptfM = new_slide("Portfolio as of 30.11.2026 - M.")
ptfM.shapes.add_picture(os.path.join(os.path.dirname(os.path.abspath(__file__)), "mimg", "m_portfolio.png"), Inches(0.72), Inches(2.04), width=Inches(10.28))

new = dict(km=km, hh=hh, bw=bw, inc=inc, gl=gl, sc=sc, th=th, cl=cl)
order = [cover, km, agenda1, guide, gl, dist, agenda2, markets, hh, ptfM, ptf, contrib, bw, inc, agenda3, alloc, bonds, eqsec, eqgeo,
         agenda4, macro, views, sc, th, cl, discl, final]
lst = prs.slides._sldIdLst
ids = {s.slide_id: el for s, el in zip(prs.slides, list(lst))}
want = [s.slide_id for s in order]
for el in list(lst): lst.remove(el)
for sid in want: lst.append(ids[sid])
# ---- sanitise: linked Excel OLE objects -> static pictures (drops SharePoint links with account numbers)
from lxml import etree
from copy import deepcopy
NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main", "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006"}
for sl in prs.slides:
    for gf in etree.XPath(".//p:graphicFrame[.//p:oleObj]", namespaces=NS)(sl.shapes._spTree):
        pic = etree.XPath(".//mc:Fallback//p:pic", namespaces=NS)(gf)[0]
        rids = set(etree.XPath(".//p:oleObj/@r:id", namespaces=NS)(gf))
        gf.getparent().replace(gf, deepcopy(pic))
        for rid in rids:
            sl.part.drop_rel(rid)
cp = prs.core_properties
cp.title = "Year-end portfolio review 2026"; cp.author = ""; cp.last_modified_by = ""; cp.subject = ""; cp.keywords = ""; cp.comments = ""
prs.save(OUT)
# ---- post-process zip: neutral app.xml, downsample large photos
import zipfile, io, os
from PIL import Image
APP = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
       'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Office PowerPoint</Application>'
       f'<Slides>{len(order)}</Slides></Properties>')
tmp = OUT + ".tmp"
with zipfile.ZipFile(OUT) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
    for it in zi.infolist():
        data = zi.read(it.filename)
        if it.filename == "docProps/app.xml": data = APP.encode()
        elif it.filename in ("ppt/commentAuthors.xml",) or it.filename.startswith(("ppt/changesInfos/", "ppt/tags/")):
            import re as _re
            t = data.decode("utf-8")
            t = _re.sub(r'(LASTCREATOR" val=)"[^"]*"', r'\1""', t) if it.filename.startswith("ppt/tags/") else _re.sub(r'name="[^"]*"', 'name="Author"', t); t = _re.sub(r'initials="[^"]*"', 'initials="A"', t)
            t = _re.sub(r'userId="[^"]*"', 'userId=""', t); data = t.encode("utf-8")
        elif it.filename.startswith("ppt/media/") and it.filename.lower().endswith((".jpeg", ".jpg")) and len(data) > 400000:
            im = Image.open(io.BytesIO(data)); im.thumbnail((1800, 1800)); b = io.BytesIO()
            im.convert("RGB").save(b, "JPEG", quality=82, optimize=True); data = b.getvalue()
        zo.writestr(it, data)
os.replace(tmp, OUT)
print("saved", OUT, len(order), "slides")
