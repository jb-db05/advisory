"""Hugo's Syz presentation style: one call per slide recipe, house chart style, four type sizes.

Built on syz-advanced-design (AdvancedDeck) and the Syz template from syz-formating (SYZ_REPO).

    import sys; sys.path.insert(0, ".claude/skills/hugo-syz-presentation/scripts")
    from hugo_deck import HugoDeck, T
    d = HugoDeck()
    d.cover("Protecting a portfolio against a crash", "Education · portfolio protection · December 2026")
    d.figures_and_chart("Crashes are rare, but deep and fast", "Why protect · S&P 500 · last 25 years",
                        figures=[("trending_down", "−57%", "Deep: 2008, over 17 months", T.TIGER_ORANGE)],
                        chart_title="S&P 500, fall from peak to trough",
                        chart=lambda s, x, y, w, h: d.bar_chart_adv(s, x, y, w, h, cats, {"S&P 500": vals}, legend=False),
                        mono=True, footnote="Source: Yahoo Finance ...")
    d.finish("output/deck.pptx")

Every recipe takes `chart` as a callable (slide, x, y, w, h) that draws one native chart in the
area it is given; finish() then restyles every chart in the house style and snaps every text run
to the four type sizes (22 / 13 / 11 / 9).
"""
import sys
from pathlib import Path

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Pt

HERE = Path(__file__).resolve().parent
ADV = HERE.parents[1] / "syz-advanced-design" / "scripts"
if not ADV.exists():
    sys.exit(f"hugo-syz-presentation needs the syz-advanced-design skill next to it (looked in {ADV}).")
sys.path.insert(0, str(ADV))
from syz_advanced import AdvancedDeck, closes, T, I, MUTED_INK   # noqa: E402,F401

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"

# Grid of every content slide (inches): text column left, chart card right, or the mirror.
LEFT, RIGHT = 0.60, 11.09
COL_W = 5.00            # text column beside a standard chart card
CARD_X, CARD_W = 5.90, 5.19
TOP, BOTTOM = 2.70, 7.12
GUTTER = 0.40           # between a wide chart card on the left and the text on the right
TYPE = (22, 13, 11, 9)  # titles and figures / subtitles and headings / body and charts / notes
MONO_FILL, MONO_LABEL = "E3E7F2", "202945"

# Syz brand kit icons (40 official + 24 finance), rendered by scripts/render_brand_icons.py.
BRAND = HERE.parent / "assets" / "brand-icons" / "png"
BRAND_NAMES = sorted({p.stem.rsplit("_", 1)[0] for p in BRAND.glob("*_g.png")})
# Material Symbols names (syz-advanced-design) that have a Syz brand equivalent: the brand icon wins.
ALIASES = {
    "trending_down": "chart-down", "trending_up": "chart-up", "north_east": "chart-up", "show_chart": "chart-up",
    "bar_chart": "bar-chart", "query_stats": "analysis", "analytics": "analysis", "monitoring": "analysis",
    "calendar_month": "calendar", "event_repeat": "calendar", "payments": "banknote", "attach_money": "dollar",
    "account_balance": "bank", "account_balance_wallet": "wallet", "savings": "piggy-bank", "public": "globe",
    "bolt": "lightning", "hourglass_top": "hourglass", "health_and_safety": "shield", "policy": "shield",
    "calculate": "calculator", "notifications": "bell", "location_on": "location", "call": "phone",
    "diamond": "gold-bars", "currency_exchange": "exchange", "compare_arrows": "exchange",
    "description": "document", "contract": "document", "receipt_long": "document", "pie_chart": "pie-chart",
    "donut_large": "pie-chart", "candlestick_chart": "candlestick", "balance": "balance-scale",
    "gavel": "balance-scale", "flag": "target", "layers": "stack", "psychology": "brain",
    "local_shipping": "truck", "request_quote": "coins", "mail": "send",
}


def _a(tag, **attrs):
    return etree.Element(f"{{{A_NS}}}{tag}", {k: str(v) for k, v in attrs.items()})


def _sub(parent, tag, **attrs):
    el = _a(tag, **attrs)
    parent.append(el)
    return el


def _scheme(parent, val, **mods):
    s = _sub(parent, "schemeClr", val=val)
    for k, v in mods.items():
        _sub(s, k, val=v)
    return s


def _accent_gradient(n):
    """The PowerPoint chart-style gradient on theme accent n (accent1 light blue, 2 green, 3 gold, 4 orange...)."""
    g = _a("gradFill", rotWithShape="1")
    lst = _sub(g, "gsLst")
    acc = f"accent{n}"
    _scheme(_sub(lst, "gs", pos="0"), acc, satMod="103000", lumMod="102000", tint="94000")
    _scheme(_sub(lst, "gs", pos="50000"), acc, satMod="110000", lumMod="100000", shade="100000")
    _scheme(_sub(lst, "gs", pos="100000"), acc, lumMod="99000", satMod="120000", shade="78000")
    _sub(g, "lin", ang="5400000", scaled="0")
    return g


def _txpr(size=11, colour=None):
    """c:txPr with the theme minor font, `size` pt, colour tx2 (or an RGB hex)."""
    tx = etree.Element(qn("c:txPr"))
    _sub(tx, "bodyPr")
    _sub(tx, "lstStyle")
    p = _sub(tx, "p")
    ppr = _sub(p, "pPr")
    rpr = _sub(ppr, "defRPr", sz=int(size * 100), b="0")
    fill = _sub(rpr, "solidFill")
    if colour:
        _sub(fill, "srgbClr", val=colour)
    else:
        _scheme(fill, "tx2")
    for t, f in (("latin", "+mn-lt"), ("ea", "+mn-ea"), ("cs", "+mn-cs")):
        _sub(rpr, t, typeface=f)
    _sub(p, "endParaRPr", lang="en-US")
    return tx


def _set_txpr(el, size=11, colour=None):
    old = el.find(qn("c:txPr"))
    new = _txpr(size, colour)
    if old is not None:
        el.replace(old, new)
        return
    # c:txPr sits after c:spPr / c:numFmt and before the c:show* / crossAx elements
    anchor = None
    for tag in ("c:spPr", "c:numFmt", "c:tickLblPos", "c:legendPos", "c:layout", "c:overlay", "c:legendEntry"):
        found = el.findall(qn(tag))
        if found:
            anchor = found[-1]
    if anchor is not None:
        anchor.addnext(new)
    else:
        el.insert(0, new)


def _soft_line():
    ln = _a("ln", w="9525", cap="flat", cmpd="sng", algn="ctr")
    _scheme(_sub(ln, "solidFill"), "tx2", lumMod="15000", lumOff="85000")
    _sub(ln, "round")
    return ln


def _set_sppr_line(el, line):
    sp = el.find(qn("c:spPr"))
    if sp is None:
        sp = etree.SubElement(el, qn("c:spPr"))
        # c:spPr goes after c:numFmt / majorTickMark... keep simple: move before c:txPr if present
        tx = el.find(qn("c:txPr"))
        if tx is not None:
            tx.addprevious(sp)
    for old in sp.findall(f"{{{A_NS}}}ln"):
        sp.remove(old)
    sp.append(line)


def house_chart_style(chart, mono=False, size=11):
    """Restyle a native chart like the house deck: theme-accent gradient bars (or one light grey
    for a single 'context' series with mono=True), tx2 text in the theme font at `size` pt,
    soft tx2 axis line and gridlines, labels low, rounded chart corners. Line colours are kept."""
    cs = chart._chartSpace
    rc = cs.find(qn("c:roundedCorners"))
    if rc is None:
        rc = etree.Element(qn("c:roundedCorners"))
        cs.find(qn("c:chart")).addprevious(rc)
    rc.set("val", "1")
    plot = cs.find(qn("c:chart")).find(qn("c:plotArea"))
    for bar in plot.findall(qn("c:barChart")):
        grouping = bar.find(qn("c:grouping"))
        stacked = grouping is not None and grouping.get("val") in ("stacked", "percentStacked")
        k = 0
        for ser in bar.findall(qn("c:ser")):
            sp = ser.find(qn("c:spPr"))
            if sp is not None and sp.find(f"{{{A_NS}}}noFill") is not None:
                continue                                   # invisible base of a waterfall
            if sp is None:
                sp = etree.Element(qn("c:spPr"))
                ser.find(qn("c:tx")).addnext(sp) if ser.find(qn("c:tx")) is not None else ser.insert(2, sp)
            for child in list(sp):
                sp.remove(child)
            if mono:
                f = _sub(sp, "solidFill")
                _sub(f, "srgbClr", val=MONO_FILL)
            else:
                sp.append(_accent_gradient(k % 6 + 1))
            ln = _sub(sp, "ln")
            _sub(ln, "noFill")
            k += 1
            dl = ser.find(qn("c:dLbls"))
            if dl is not None:
                _set_txpr(dl, size, MONO_LABEL if mono else None)
        if not stacked:
            gw = bar.find(qn("c:gapWidth"))
            if gw is not None:
                gw.set("val", "100")
            ov = bar.find(qn("c:overlap"))
            if ov is None and gw is not None:
                ov = etree.Element(qn("c:overlap"))
                gw.addnext(ov)
            if ov is not None and len(bar.findall(qn("c:ser"))) > 1:
                ov.set("val", "-24")
    for tag in ("c:catAx", "c:valAx", "c:dateAx"):
        for ax in plot.findall(qn(tag)):
            _set_txpr(ax, size)
            mg = ax.find(qn("c:majorGridlines"))
            if mg is not None:
                _set_sppr_line(mg, _soft_line())
            if tag != "c:valAx":
                _set_sppr_line(ax, _soft_line())
    leg = cs.find(qn("c:chart")).find(qn("c:legend"))
    if leg is not None:
        _set_txpr(leg, size)


class HugoDeck(AdvancedDeck):
    """AdvancedDeck plus Hugo's slide recipes. All geometry in inches on the house grid."""

    def __init__(self, *a, **kw):
        super().__init__(*a, **kw)
        self._mono = set()

    # ------------------------------------------------------------------ building blocks
    def icon(self, slide, name, x, y, size=0.5, variant="g"):
        """Syz brand kit icon first (by brand name, e.g. 'piggy-bank', or by a Material name in
        ALIASES), else the Material Symbols set of syz-advanced-design. Prefix 'm:' forces Material.
        variant: g gradient glyph, c white glyph in an orange circle, w white glyph, b Blueberry glyph."""
        if name.startswith("m:"):
            return super().icon(slide, name[2:], x, y, size, variant)
        brand = name if name in BRAND_NAMES else ALIASES.get(name)
        if brand:
            p = BRAND / f"{brand}_{variant}.png"
            if p.exists():
                return slide.shapes.add_picture(str(p), I(x), I(y), I(size), I(size))
        return super().icon(slide, name, x, y, size, variant)

    def cover(self, title, line=None, image=None, **_):
        """Template photo cover: small grey line, navy title."""
        return self.photo_cover(title, line, image)

    def page(self, title, subtitle):
        """Content page: one-line statement title, subtitle 'Section · what it shows · status'."""
        return self.ref_slide(title, subtitle)

    def _chart_in(self, slide, chart, x, y, w, h, mono):
        before = {id(sh._element) for sh in slide.shapes}
        chart(slide, x, y, w, h)
        for sh in slide.shapes:
            if id(sh._element) not in before and sh.has_chart and mono:
                self._mono.add(sh.chart.part.partname)

    def card_chart(self, slide, chart, title, icon="bar_chart", x=CARD_X, w=CARD_W, mono=False):
        """White chart card on the grid (default: the right-hand card) with an icon title."""
        if x == CARD_X and w == CARD_W:
            cx, cy, cw, ch = self.ref_chart_card(slide, title, icon=icon)
        else:
            cx, cy, cw, ch = self.chart_card(slide, x, TOP, w, BOTTOM - TOP, title, icon=icon, tone="orange")
        self._chart_in(slide, chart, cx, cy, cw, ch, mono)
        return cx, cy, cw, ch

    def icon_figures(self, slide, items, x, y, w, h_each=1.45, icon_size=0.55):
        """Column of big figures, each with a circle icon on its left, hairlines between.
        items: [(icon, figure, text, colour)]."""
        off = icon_size + 0.14
        fh = TYPE[0] / 72 * 1.3
        for k, (ic, fig, text, col) in enumerate(items):
            yy = y + k * h_each
            if k:
                ln = slide.shapes.add_connector(1, I(x), I(yy), I(x + w), I(yy))
                ln.line.color.rgb = RGBColor.from_string("E3E7EE")
                ln.line.width = Pt(0.75)
            self.icon(slide, ic, x, yy + 0.2, icon_size, "c")
            self.text(slide, x + off, yy + 0.18, w - off, fh, [fig], TYPE[0], col or T.SPACE_BLUE,
                      bold=True, anchor="m")
            self.text(slide, x + off, yy + 0.2 + fh, w - off, h_each - fh - 0.25, [text], TYPE[2],
                      MUTED_INK)
        return y + len(items) * h_each

    # ------------------------------------------------------------------ recipes (one slide each)
    def figures_and_chart(self, title, subtitle, figures, chart_title, chart, chart_icon="bar_chart",
                          footnote=None, mono=False):
        """Why / context: 2-3 big figures with circle icons on the left, chart card on the right.
        mono=True draws a single context series in light grey with navy labels."""
        s = self.page(title, subtitle)
        self.icon_figures(s, figures, LEFT, TOP - 0.05, COL_W)
        self.card_chart(s, chart, chart_title, chart_icon, mono=mono)
        if footnote:
            self.footnote(s, footnote)
        return s

    def chart_and_points(self, title, subtitle, chart_title, chart, points, note=None, footnote=None,
                         chart_icon="query_stats", chart_w=6.2):
        """Lessons: wide chart card on the left, icon points on the right, one closing note."""
        s = self.page(title, subtitle)
        self.card_chart(s, chart, chart_title, chart_icon, x=LEFT, w=chart_w)
        x2 = LEFT + chart_w + GUTTER
        self.point_list(s, points, x=x2, y=TOP + 0.05, w=RIGHT - x2, row_h=0.92)
        if note:
            self.note(s, note, y=6.62, x=x2, w=RIGHT - x2, h=0.48)
        if footnote:
            self.footnote(s, footnote)
        return s

    def overview(self, title, subtitle, parts, centre, centre_sub, figures, pillars, footnote=None):
        """Approach: ring of the split with its legend, two key figures on the right,
        three pillars under a hairline. parts: [(name, share, detail, colour)];
        figures: [(figure, text, colour)]; pillars: [(icon, title, body)]."""
        s = self.page(title, subtitle)
        self.ring(s, parts, LEFT + 0.05, TOP + 0.05, 2.35, centre=centre, sub=centre_sub)
        self.legend_list(s, parts, LEFT + 2.75, TOP + 0.05, 3.55, row_h=0.62)
        self.figure_stack(s, figures, 7.5, TOP - 0.05, RIGHT - 7.5, h_each=1.25, fig_size=TYPE[0])
        ln = s.shapes.add_connector(1, I(LEFT), I(5.38), I(RIGHT), I(5.38))
        ln.line.color.rgb = RGBColor.from_string("E3E7EE")
        self.points(s, pillars, y=5.55, body_h=0.55)
        if footnote:
            self.footnote(s, footnote)
        return s

    def points_and_chart(self, title, subtitle, steps, chart_title, chart, extras=None, footnote=None,
                         chart_icon="show_chart"):
        """Mechanics: numbered icon steps (and optional short analogies) left, chart card right."""
        s = self.page(title, subtitle)
        self.point_list(s, steps, x=LEFT, y=TOP + 0.05, w=COL_W, row_h=1.0)
        if extras:
            self.point_list(s, extras, x=LEFT, y=TOP + 3.2, w=COL_W, row_h=0.62)
        self.card_chart(s, chart, chart_title, chart_icon)
        if footnote:
            self.footnote(s, footnote)
        return s

    def chart_steps_figures(self, title, subtitle, chart_title, chart, steps, figures, footnote=None,
                            chart_icon="show_chart", chart_w=6.0):
        """Mechanics, mirrored: wide chart card left, numbered steps and two figures right.
        figures: [(figure, text, colour)] - keep each figure to ~8 characters."""
        s = self.page(title, subtitle)
        self.card_chart(s, chart, chart_title, chart_icon, x=LEFT, w=chart_w)
        x2 = LEFT + chart_w + GUTTER
        self.point_list(s, steps, x=x2, y=TOP + 0.05, w=RIGHT - x2, row_h=0.95)
        self.figures(s, [(None, f, t, c) for f, t, c in figures], y=5.8, x=x2, w=RIGHT - x2,
                     size=TYPE[0], gap=0.3)
        if footnote:
            self.footnote(s, footnote)
        return s

    def table_slide(self, title, subtitle, header, rows, message=None, footnote=None, first_col_share=0.2):
        """Hypotheses / terms: full-width table, one message line under it."""
        s = self.page(title, subtitle)
        self.data_table(s, header, rows, y=I(TOP + 0.05), w=I(RIGHT - LEFT), first_col_share=first_col_share)
        if message:
            self.message(s, message, y=6.55, icon="info")
        if footnote:
            self.footnote(s, footnote)
        return s

    def kpis_and_chart(self, title, subtitle, kpis, chart_title, chart, note=None, footnote=None,
                       chart_icon="bar_chart"):
        """Results: one row per case (icon, figure, label) left, comparison chart right."""
        s = self.page(title, subtitle)
        self.kpi_list(s, kpis, x=LEFT, y=TOP - 0.05, w=COL_W, h=0.62, value_w=1.45)
        if note:
            self.note(s, note, y=6.4, x=LEFT, w=COL_W, h=0.7)
        self.card_chart(s, chart, chart_title, chart_icon)
        if footnote:
            self.footnote(s, footnote)
        return s

    def chart_and_figures(self, title, subtitle, chart_title, chart, figures, note=None, footnote=None,
                          chart_icon="bar_chart", chart_w=6.4):
        """Breakdown: wide chart card left (a waterfall), figures with circle icons right, a note.
        figures: [(icon, figure, text, colour)]."""
        s = self.page(title, subtitle)
        self.card_chart(s, chart, chart_title, chart_icon, x=LEFT, w=chart_w)
        x2 = LEFT + chart_w + GUTTER
        self.icon_figures(s, figures, x2, TOP - 0.05, RIGHT - x2, h_each=1.2)
        if note:
            self.note(s, note, y=6.55, x=x2, w=RIGHT - x2, h=0.5)
        if footnote:
            self.footnote(s, footnote)
        return s

    def plan_and_chart(self, title, subtitle, steps, chart_title, chart, rules=None, rules_label="Rules we follow",
                       footnote=None, chart_icon="speed"):
        """Next steps: dated steps left, rules as two figures under a label, monitoring chart right.
        steps: [(icon, date, action)]; rules: [(figure, text, colour)]."""
        s = self.page(title, subtitle)
        self.point_list(s, steps, x=LEFT, y=TOP + 0.05, w=COL_W, row_h=0.95)
        if rules:
            self.label(s, LEFT, 5.65, rules_label, icon="tune", w=COL_W)
            self.figures(s, [(None, f, t, c) for f, t, c in rules], y=6.05, x=LEFT, w=COL_W,
                         size=TYPE[0], label_h=0.4, gap=0.4)
        self.card_chart(s, chart, chart_title, chart_icon)
        if footnote:
            self.footnote(s, footnote)
        return s

    # ------------------------------------------------------------------ finish
    def finish(self, path):
        """Important Information and closing pages, house chart style, four type sizes, save."""
        self.disclaimer()
        self.closing()
        for sl in self.prs.slides:
            for sh in sl.shapes:
                if sh.has_chart:
                    house_chart_style(sh.chart, mono=sh.chart.part.partname in self._mono, size=TYPE[2])
        self.harmonize_fonts()
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        self.save(path)
        return path
