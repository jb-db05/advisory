"""
SYZ advanced design layer, on top of the repository's syz.compose library.

syz.compose gives the corporate scaffold (template, cover, content slide,
tables, cards, charts, disclaimer, closing). This module adds the
visual-guideline elements that make a deck read as designed rather than
assembled:

    icon(...)            gradient icon from the bundled Syz icon set (5.1-5.3)
    icon_card(...)       white rounded box, soft shadow, icon + title + body (8.1)
    steps(...)           vertical numbered steps, circle icon on each card
    features(...)        a row of 2-4 cards, circle icon on top
    scenarios(...)       outcome cards with condition, big figure, sub-line
    kpi_list(...)        icon + figure + label rows split by hairlines
    kpi_tiles(...)       a row of tiles: icon, big figure, label
    chart_card(...)      a shadow card with an icon title; returns the chart area
    xy_chart(...)        native XY line chart (payoffs, profiles, curves)
    date_chart(...)      native line chart over dates, with dashed reference levels
    bar_chart(...)       native column / bar chart in the palette
    gradient_callout()   the strong orange box for the one message that must land (9.2)
    label(...)           small icon + orange caps label above a block

All geometry is in INCHES (floats). The slide is 11.69 x 8.27 in (A4
landscape). Content runs from LEFT (0.60) over WIDTH (10.49); from
top(slide) down to BOTTOM (7.49); footnotes sit at 7.60.

Usage:
    import sys; sys.path.insert(0, "<skill>/scripts")
    from syz_advanced import AdvancedDeck
    d = AdvancedDeck()
    s = d.content("A one-line title with the message", kicker="SECTION",
                  standfirst="One sentence that says what the slide shows.")
    d.steps(s, [("savings", "You invest", "..."), ...], x=d.LEFT, y=d.top_in(s), w=5.0)
    d.save("output/deck.pptx")
"""
from __future__ import annotations

import os
import sys
from datetime import date
from pathlib import Path

from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

SKILL = Path(__file__).resolve().parent.parent
ICONS = SKILL / "assets" / "icons"


def _find_repo() -> Path:
    """The folder that holds syz/compose.py: $SYZ_REPO, or the first parent of this skill."""
    env = os.environ.get("SYZ_REPO")
    cands = [Path(env)] if env else []
    cands += list(SKILL.parents)
    for c in cands:
        if (c / "syz" / "compose.py").exists():
            return c
    raise SystemExit("syz/compose.py not found. Run inside the syz-formating repository, "
                     "or set SYZ_REPO to the folder that contains syz/.")


REPO = _find_repo()
sys.path.insert(0, str(REPO))
from syz import tokens as T                                     # noqa: E402
from syz.compose import (Deck, _put, _rgb, _round_rect, F, F_XB,  # noqa: E402
                         BODY_INK, MUTED_INK, HAIRLINE, CONTENT_TOP, CONTENT_TOP_TIGHT,
                         gradient_fill, soft_shadow)

EMU_IN = 914400


def I(v: float) -> Emu:
    return Emu(int(round(v * EMU_IN)))


# Tone -> (title colour, shadow colour). Guideline 9.1A(c): alternate orange and blue.
TONES = {
    "orange": (T.TIGER_ORANGE, T.MANGO_AMBER),
    "blue": (T.BLUEBERRY_BLUE, T.BLUEBERRY_BLUE),
    "good": (T.MINT_GREEN, T.MANGO_AMBER),
    "bad": (T.MULBERRY_PINK, T.BLUEBERRY_BLUE),
}
RUST = "C2500A"   # Tiger Orange darkened to 4.5:1 on white, for small orange text


def _nice_range(lo, hi, ticks=6):
    """Round an axis range out to a 1-2-5 step so gridlines fall on tidy values."""
    import math
    raw = (hi - lo) / ticks or abs(hi) or 1
    mag = 10 ** math.floor(math.log10(raw))
    step = next(m * mag for m in (1, 2, 2.5, 5, 10) if m * mag >= raw)
    return (math.floor(lo / step) * step, math.ceil(hi / step) * step)


class AdvancedDeck(Deck):  # noqa: F811 (redefined below with SyzStyle)
    LEFT, WIDTH, RIGHT = 0.60, 10.49, 11.09
    BOTTOM, FOOT = 7.49, 7.60
    GAP = 0.18
    CARD_GLOW = False          # True brings back the soft orange / blue halo
    CARD_LINE = "E3E7EE"       # card border

    # ------------------------------------------------------------ helpers
    def top_in(self, slide) -> float:
        return (CONTENT_TOP if getattr(slide, "_syz_has_standfirst", False) else CONTENT_TOP_TIGHT) / EMU_IN

    def cols(self, n: int, x: float | None = None, w: float | None = None, gap: float | None = None):
        """n equal columns: [(x, w), ...] in inches."""
        x = self.LEFT if x is None else x
        w = self.WIDTH if w is None else w
        g = self.GAP if gap is None else gap
        cw = (w - g * (n - 1)) / n
        return [(x + k * (cw + g), cw) for k in range(n)]

    def text(self, slide, x, y, w, h, lines, size=11, colour=BODY_INK, bold=False,
             align="l", anchor="t", font=None, autofit_min=None, space_after=3):
        al = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        an = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
        return _put(slide, I(x), I(y), I(w), I(h), lines, size, colour, bold,
                    font or (F_XB if bold else F), al, space_after, an, autofit_min)

    # ------------------------------------------------------------ 5.x icons
    def icon(self, slide, name, x, y, size=0.5, variant="g"):
        """variant: g = gradient glyph, c = white glyph in gradient circle (button),
        w = white glyph (orange / dark grounds), b = Blueberry glyph (flat secondary)."""
        p = ICONS / f"{name}_{variant}.png"
        if not p.exists():
            have = sorted({f.stem.rsplit('_', 1)[0] for f in ICONS.glob('*_g.png')})
            raise SystemExit(f"icon {name!r} not in the set. Add it to scripts/icons.txt and run "
                             f"scripts/render_icons.js. Available: {', '.join(have)}")
        return slide.shapes.add_picture(str(p), I(x), I(y), I(size), I(size))

    # ------------------------------------------------------------ 8.1 boxes
    def card(self, slide, x, y, w, h, tone="orange", radius=0.09, fill=T.WHITE):
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, I(x), I(y), I(w), I(h))
        shp.adjustments[0] = radius
        shp.shadow.inherit = False
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(fill)
        if self.CARD_GLOW:
            shp.line.fill.background()
            soft_shadow(shp, colour=TONES.get(tone, TONES["orange"])[1], alpha=0.28)
        else:
            # Clean card (default): fine cool-grey border and a barely-there neutral
            # shadow. No orange halo: crisper and more elegant on screen and in print.
            shp.line.color.rgb = _rgb(self.CARD_LINE)
            shp.line.width = Pt(0.75)
            sp = shp._element.spPr
            for old_ in sp.findall(qn("a:effectLst")):
                sp.remove(old_)
            eff = sp.makeelement(qn("a:effectLst"), {})
            sh = eff.makeelement(qn("a:outerShdw"), {"blurRad": str(8 * 12700), "dist": str(int(1.5 * 12700)),
                                                     "dir": "5400000", "algn": "t", "rotWithShape": "0"})
            c = sh.makeelement(qn("a:srgbClr"), {"val": T.SPACE_BLUE})
            c.append(c.makeelement(qn("a:alpha"), {"val": "7000"}))
            sh.append(c)
            eff.append(sh)
            sp.append(eff)
        return shp

    def icon_card(self, slide, x, y, w, h, icon, title, body=None, tone="orange",
                  icon_size=0.55, layout="left", title_size=13, body_size=11):
        """Card with an icon. layout='left': icon left, text right (lists, steps).
        layout='top': icon top-left, title and body below (feature rows)."""
        self.card(slide, x, y, w, h, tone)
        col = TONES.get(tone, TONES["orange"])[0]
        tcol = RUST if col == T.TIGER_ORANGE else col
        body = [body] if isinstance(body, str) else (body or [])
        pad = 0.2
        if layout == "left":
            self.icon(slide, icon, x + pad, y + (h - icon_size) / 2, icon_size, "c")
            tx = x + pad + icon_size + 0.22
            lines = [(title, {"size": title_size, "colour": tcol, "bold": True, "font": F_XB})]
            lines += [(b, {"size": body_size}) for b in body]
            self.text(slide, tx, y + 0.1, x + w - tx - pad, h - 0.2, lines, body_size, anchor="m", autofit_min=8)
        else:
            self.icon(slide, icon, x + pad, y + pad, icon_size, "c")
            ty = y + pad + icon_size + 0.15
            self.text(slide, x + pad, ty, w - 2 * pad, 0.36, [title], title_size, tcol, bold=True, autofit_min=10)
            if body:
                self.text(slide, x + pad, ty + 0.38, w - 2 * pad, y + h - ty - 0.38 - pad, body, body_size, autofit_min=8)

    def steps(self, slide, items, x=None, y=None, w=5.0, h=0.98, gap=None, numbered=True):
        """Vertical process: [(icon, title, body), ...]. Tones alternate orange / blue."""
        x = self.LEFT if x is None else x
        y = self.top_in(slide) if y is None else y
        gap = self.GAP if gap is None else gap
        for i, (ic, title, body) in enumerate(items):
            t = f"{i + 1}. {title}" if numbered else title
            self.icon_card(slide, x, y + i * (h + gap), w, h, ic, t, body, ("orange", "blue")[i % 2])
        return y + len(items) * (h + gap) - gap

    def features(self, slide, items, y=None, h=2.3, x=None, w=None):
        """A row of 2-4 cards: [(icon, title, body), ...], circle icon on top."""
        y = self.top_in(slide) if y is None else y
        for (cx, cw), (ic, title, body), k in zip(self.cols(len(items), x, w), items, range(len(items))):
            self.icon_card(slide, cx, y, cw, h, ic, title, body, ("orange", "blue")[k % 2], layout="top", icon_size=0.6)
        return y + h

    def scenarios(self, slide, items, x=None, y=None, w=5.0, h=1.1, gap=None):
        """Stacked outcome cards: [(icon, condition, figure, sub-line, tone), ...]."""
        x = self.LEFT if x is None else x
        y = self.top_in(slide) if y is None else y
        gap = self.GAP if gap is None else gap
        for i, (ic, cond, fig, sub, tone) in enumerate(items):
            yy = y + i * (h + gap)
            self.card(slide, x, yy, w, h, tone)
            col = TONES.get(tone, TONES["orange"])[0]
            col = RUST if col == T.TIGER_ORANGE else col
            self.icon(slide, ic, x + 0.22, yy + (h - 0.56) / 2, 0.56, "c")
            self.text(slide, x + 1.0, yy + 0.08, w - 1.15, h - 0.16,
                      [(cond, {"size": 11, "colour": col, "bold": True, "font": F_XB}),
                       (fig, {"size": 19, "colour": T.SPACE_BLUE, "bold": True, "font": F_XB}),
                       (sub, {"size": 10, "colour": MUTED_INK})], 11, anchor="m", space_after=1)
        return y + len(items) * (h + gap) - gap

    def kpi_list(self, slide, items, x=None, y=None, w=5.0, h=0.6, value_w=1.45):
        """[(icon, figure, label), ...] as rows: gradient glyph, big figure, label, hairline between."""
        x = self.LEFT if x is None else x
        y = self.top_in(slide) if y is None else y
        for i, (ic, val, lab) in enumerate(items):
            yy = y + i * (h + 0.08)
            self.icon(slide, ic, x + 0.27, yy + (h - 0.42) / 2, 0.42, "g")
            self.text(slide, x + 1.0, yy, value_w, h, [val], 17, T.SPACE_BLUE, bold=True, anchor="m")
            self.text(slide, x + 1.0 + value_w, yy, w - 1.0 - value_w, h, [lab], 10.5, T.BLUEBERRY_BLUE, anchor="m", autofit_min=8)
            if i < len(items) - 1:
                ln = slide.shapes.add_connector(1, I(x + 0.25), I(yy + h + 0.04), I(x + w), I(yy + h + 0.04))
                ln.line.color.rgb = _rgb(HAIRLINE)
                ln.line.width = Pt(0.75)
        return y + len(items) * (h + 0.08) - 0.08

    def kpi_tiles(self, slide, items, y=None, h=1.6, x=None, w=None):
        """[(icon, figure, label), ...] as a row of shadow tiles, centred."""
        y = self.top_in(slide) if y is None else y
        for k, ((cx, cw), (ic, val, lab)) in enumerate(zip(self.cols(len(items), x, w), items)):
            self.card(slide, cx, y, cw, h, ("orange", "blue")[k % 2])
            self.icon(slide, ic, cx + (cw - 0.5) / 2, y + 0.15, 0.5, "g")
            self.text(slide, cx + 0.1, y + 0.7, cw - 0.2, 0.45, [val], 20, T.SPACE_BLUE, bold=True, align="c", autofit_min=12)
            self.text(slide, cx + 0.12, y + 1.12, cw - 0.24, h - 1.2, [lab], 9.5, T.BLUEBERRY_BLUE, align="c", autofit_min=7.5)
        return y + h

    def chart_card(self, slide, x, y, w, h, title, icon="show_chart", tone="blue"):
        """Shadow card with an icon title row. Returns (x, y, w, h) of the area for the chart."""
        self.card(slide, x, y, w, h, tone)
        self.icon(slide, icon, x + 0.2, y + 0.17, 0.38, "g")
        self.text(slide, x + 0.65, y + 0.14, w - 0.8, 0.45, [title], 11.5, T.SPACE_BLUE, bold=True, anchor="m", autofit_min=9)
        return (x + 0.12, y + 0.65, w - 0.24, h - 0.75)

    def label(self, slide, x, y, text, icon=None, w=4.0):
        """Small orange caps label (optionally with a gradient icon) above a block."""
        dx = 0
        if icon:
            self.icon(slide, icon, x, y - 0.02, 0.28, "g")
            dx = 0.36
        self.text(slide, x + dx, y, w, 0.3, [text.upper()], 9.5, RUST, bold=True, anchor="m")

    def gradient_callout(self, slide, text, x=None, y=None, w=None, h=0.9, icon="lightbulb", title=None):
        """Guideline 9.2 'strong colour box': orange gradient, white type, white icon."""
        x = self.LEFT if x is None else x
        w = self.WIDTH if w is None else w
        y = self.top_in(slide) if y is None else y
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, I(x), I(y), I(w), I(h))
        shp.adjustments[0] = 0.12
        shp.shadow.inherit = False
        gradient_fill(shp, T.ORANGE_GRADIENT, angle=0)
        soft_shadow(shp, colour=T.BLUEBERRY_BLUE, alpha=0.20)
        self.icon(slide, icon, x + 0.25, y + (h - 0.48) / 2, 0.48, "w")
        lines = ([(title, {"size": 13, "bold": True, "font": F_XB})] if title else []) + [text]
        self.text(slide, x + 0.95, y + 0.08, w - 1.15, h - 0.16, lines, 12, T.WHITE, anchor="m", autofit_min=9)
        return y + h

    # ------------------------------------------------------------ 7.x charts
    def _style_chart(self, chart, legend=True, x_fmt=None, y_fmt=None):
        chart.has_title = False
        chart.has_legend = legend
        if legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.legend.font.size = Pt(9)
            chart.legend.font.name = F
            chart.legend.font.color.rgb = _rgb(BODY_INK)
        for ax, fmt in ((chart.category_axis, x_fmt), (chart.value_axis, y_fmt)):
            ax.tick_labels.font.size = Pt(9)
            ax.tick_labels.font.name = F
            ax.tick_labels.font.color.rgb = _rgb(MUTED_INK)
            ax.format.line.color.rgb = _rgb(HAIRLINE)
            ax.tick_label_position = XL_TICK_LABEL_POSITION.LOW
            if fmt:
                ax.tick_labels.number_format = fmt
                ax.tick_labels.number_format_is_linked = False
        chart.value_axis.has_major_gridlines = True
        chart.value_axis.major_gridlines.format.line.color.rgb = _rgb(HAIRLINE)
        chart.value_axis.major_gridlines.format.line.width = Pt(0.5)

    @staticmethod
    def _line(series, colour, width=2.25, dash=None):
        series.format.line.color.rgb = _rgb(colour)
        series.format.line.width = Pt(width)
        if dash:
            ln = series.format.line._get_or_add_ln()
            for old in ln.findall(qn("a:prstDash")):
                ln.remove(old)
            ln.append(ln.makeelement(qn("a:prstDash"), {"val": dash}))   # dash | sysDot | sysDash
        series.smooth = False
        try:
            series.marker.style = None
            from pptx.enum.chart import XL_MARKER_STYLE
            series.marker.style = XL_MARKER_STYLE.NONE
        except Exception:
            pass

    def xy_chart(self, slide, x, y, w, h, xs, series, x_fmt="0%", y_fmt="0%",
                 x_range=None, y_range=None, x_major=None, vlines=None, legend=True, points=None):
        """series: {name: (ys, colour, width, dash)}; vlines: {name: (x value, colour)} drawn as dashed verticals;
        points: {label: (x, y, colour[, pos a/b/l/r])} labelled markers (e.g. past crises on a payoff), kept out of the legend."""
        data = XyChartData()
        styles = []
        for name, (ys, col, wd, dash) in series.items():
            s = data.add_series(name)
            for a, b in zip(xs, ys):
                if b is not None and b == b:
                    s.add_data_point(float(a), float(b))
            styles.append((col, wd, dash))
        lo = min(v for ys, *_ in series.values() for v in ys if v is not None and v == v)
        hi = max(v for ys, *_ in series.values() for v in ys if v is not None and v == v)
        if not y_range:
            y_range = _nice_range(lo - (hi - lo) * 0.06, hi + (hi - lo) * 0.06)
        for name, (xv, col) in (vlines or {}).items():
            s = data.add_series(name)
            s.add_data_point(float(xv), float(y_range[0]))
            s.add_data_point(float(xv), float(y_range[1]))
            styles.append((col, 1.25, "dash"))
        n_lines = len(styles)
        points = {k: (tuple(v) + (None,))[:4] for k, v in (points or {}).items()}   # (x, y, colour, pos)
        for lab, (px, py, pc, _) in points.items():
            sp_ = data.add_series(lab)
            sp_.add_data_point(float(px), float(py))
        gf = slide.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS, I(x), I(y), I(w), I(h), data)
        ch = gf.chart
        self._style_chart(ch, legend, x_fmt, y_fmt)
        sers = list(ch.plots[0].series)
        for s, (col, wd, dash) in zip(sers, styles):
            self._line(s, col, wd, dash)
        if points:
            from pptx.enum.chart import XL_MARKER_STYLE, XL_LABEL_POSITION
            posmap = {"a": XL_LABEL_POSITION.ABOVE, "b": XL_LABEL_POSITION.BELOW,
                      "l": XL_LABEL_POSITION.LEFT, "r": XL_LABEL_POSITION.RIGHT}
            for k, (s, (lab, (px, py, pc, pos))) in enumerate(zip(sers[n_lines:], points.items())):
                s.format.line.fill.background()
                s.marker.style = XL_MARKER_STYLE.CIRCLE
                s.marker.size = 9
                s.marker.format.fill.solid()
                s.marker.format.fill.fore_color.rgb = _rgb(pc)
                s.marker.format.line.color.rgb = _rgb(T.WHITE)
                s.marker.format.line.width = Pt(1.5)
                dl = s.points[0].data_label
                dl.has_text_frame = True
                dl.text_frame.text = lab
                dl.position = posmap.get(pos) or (XL_LABEL_POSITION.ABOVE if k % 2 == 0 else XL_LABEL_POSITION.BELOW)
                r = dl.text_frame.paragraphs[0].runs[0]
                r.font.size = Pt(8.5)
                r.font.bold = True
                r.font.name = F
                r.font.color.rgb = _rgb(T.SPACE_BLUE)
            if legend:   # hide the point series from the legend
                lg = ch.legend._element
                for k in range(n_lines, len(sers)):
                    le = lg.makeelement(qn("c:legendEntry"), {})
                    idx = le.makeelement(qn("c:idx"), {"val": str(k)})
                    le.append(idx)
                    le.append(le.makeelement(qn("c:delete"), {"val": "1"}))
                    lg.insert(1, le)
        ca, va = ch.category_axis, ch.value_axis
        ca.minimum_scale, ca.maximum_scale = (x_range or (min(xs), max(xs)))
        va.minimum_scale, va.maximum_scale = y_range
        if x_major:
            ca.major_unit = x_major
        ca.has_major_gridlines = False
        return gf

    def date_chart(self, slide, x, y, w, h, dates, series, refs=None, y_fmt="0.00",
                   y_range=None, legend=True, date_fmt="mmm yy", n_labels=6):
        """Line chart over dates. dates: list of date/datetime; series: {name: (values, colour, width)};
        refs: {name: (level, colour, dash)} flat reference lines (strike, barrier, entry level).
        Built as an XY chart on Excel date serials so the axis shows n_labels evenly spaced
        dates in PowerPoint and LibreOffice alike."""
        base = date(1899, 12, 30)
        xs = [((d.date() if hasattr(d, "hour") else d) - base).days for d in dates]
        span = xs[-1] - xs[0]
        major = max(1, round(span / n_labels / 30.44)) * 30.44 if span > 120 else max(1, span // n_labels)
        ser = {k: (list(v), col, wd, None) for k, (v, col, wd) in series.items()}
        for name, (lvl, col, dash) in (refs or {}).items():
            ser[name] = ([float(lvl)] * len(xs), col, 1.5, dash or "dash")
        gf = self.xy_chart(slide, x, y, w, h, xs, ser, x_fmt=date_fmt, y_fmt=y_fmt,
                           y_range=y_range, x_major=major, legend=legend)
        return gf

    def waterfall(self, slide, x, y, w, h, steps, total_label="Total", y_fmt="0%",
                  pos=T.MINT_GREEN if hasattr(T, "MINT_GREEN") else "3BAF90", neg=T.TIGER_ORANGE,
                  tot=T.SPACE_BLUE):
        """Native waterfall (stacked columns over an invisible base): steps =
        [(label, contribution), ...]; the last column is the total."""
        cats, base, up, down, total = [], [], [], [], []
        run = 0.0
        for lab, v in steps:
            lo, hi = sorted((run, run + v))
            cats.append(lab)
            if lo < 0 < hi:                      # crosses zero: split around the axis
                base.append(0.0)
                up.append(hi)
                down.append(lo)
            elif hi <= 0:
                base.append(hi)
                up.append(0.0)
                down.append(lo - hi)
            else:
                base.append(lo)
                up.append(hi - lo)
                down.append(0.0)
            total.append(0.0)
            run += v
        cats.append(total_label)
        base.append(0.0)
        up.append(0.0)
        down.append(0.0)
        total.append(run)
        # colour each step by sign: positive steps in `pos`, negative in `neg`
        data = CategoryChartData()
        data.categories = cats
        data.add_series("base", base)
        data.add_series("up", up)
        data.add_series("down", down)
        data.add_series("total", total)
        gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, I(x), I(y), I(w), I(h), data)
        ch = gf.chart
        self._style_chart(ch, False, None, y_fmt)
        plot = ch.plots[0]
        plot.gap_width = 55
        plot.overlap = 100
        sers = list(plot.series)
        sers[0].format.fill.background()
        sers[0].format.line.fill.background()
        signs = [v for _, v in steps] + [run]
        for k, sr in enumerate(sers[1:], start=1):
            sr.format.fill.solid()
            sr.format.fill.fore_color.rgb = _rgb(tot if k == 3 else pos)
            sr.format.line.fill.background()
        for i, v in enumerate(signs[:-1]):
            for sr in (sers[1], sers[2]):
                pt = sr.points[i]
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = _rgb(pos if v >= 0 else neg)
        # one value label per column, on the visible segment
        from pptx.enum.chart import XL_LABEL_POSITION
        vals = [v for _, v in steps] + [run]
        for i, v in enumerate(vals):
            sr = sers[3] if i == len(vals) - 1 else (sers[1] if up[i] else sers[2])
            dl = sr.points[i].data_label
            dl.has_text_frame = True
            dl.text_frame.text = (f"{v:+.1%}" if i < len(vals) - 1 else f"{v:+.1%}").replace("-", "−")
            dl.position = XL_LABEL_POSITION.INSIDE_END if abs(v) > 0.03 else XL_LABEL_POSITION.CENTER
            r = dl.text_frame.paragraphs[0].runs[0]
            r.font.size = Pt(8.5)
            r.font.bold = True
            r.font.name = F
            r.font.color.rgb = _rgb(T.WHITE if abs(v) > 0.03 else T.SPACE_BLUE)
        lo = min(min(b, b + d) for b, d in zip(base, down))
        lo = min(lo, run, 0)
        hi = max(max(b + u for b, u in zip(base, up)), run, 0)
        rng = _nice_range(lo - (hi - lo) * 0.08, hi + (hi - lo) * 0.12)
        ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = rng
        ch.category_axis.tick_labels.font.size = Pt(8.5)
        return gf, signs

    def bar_chart_adv(self, slide, x, y, w, h, categories, series, y_fmt="0%",
                      colours=None, labels=True, horizontal=False, legend=None):
        """series: {name: values}. Palette order from tokens.CHART_SERIES unless colours given."""
        data = CategoryChartData()
        data.categories = categories
        for name, vals in series.items():
            data.add_series(name, vals)
        kind = XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED
        gf = slide.shapes.add_chart(kind, I(x), I(y), I(w), I(h), data)
        ch = gf.chart
        self._style_chart(ch, len(series) > 1 if legend is None else legend, None, y_fmt)
        cols = colours or T.CHART_SERIES
        plot = ch.plots[0]
        plot.gap_width = 60
        for k, s in enumerate(plot.series):
            s.format.fill.solid()
            s.format.fill.fore_color.rgb = _rgb(cols[k % len(cols)])
            if labels:
                s.data_labels.show_value = True
                s.data_labels.number_format = y_fmt
                s.data_labels.number_format_is_linked = False
                s.data_labels.font.size = Pt(9)
                s.data_labels.font.name = F
                s.data_labels.font.color.rgb = _rgb(T.SPACE_BLUE)
        return gf


# ---------------------------------------------------------------- guideline style
# The look of the Syz Visual Guidelines (pages 31, 34, 38, 42): a large orange
# gradient title with a plain navy subtitle, a light vertical section label on
# the left edge, a spaced-caps footer, ONE soft glow box per slide, figures set
# straight on white, icons in gradient circles joined by hairlines, gradient
# section dividers. Prefer these over stacks of cards: fewer boxes, more air.

def _spaced(run, spc=300):
    """Letter-spacing in 1/100 pt (the guideline's spaced caps)."""
    run.font._element.set("spc", str(spc))


def _gradient_text(run, stops=None, angle=0):
    """Tiger -> Mango gradient fill on a text run (PowerPoint renders it; viewers
    that cannot fall back to the first stop, Tiger Orange)."""
    stops = stops or [(0.0, T.TIGER_ORANGE), (1.0, T.MANGO_AMBER)]
    rpr = run.font._element
    for old in rpr.findall(qn("a:solidFill")) + rpr.findall(qn("a:gradFill")):
        rpr.remove(old)
    g = rpr.makeelement(qn("a:gradFill"), {"rotWithShape": "1"})
    lst = g.makeelement(qn("a:gsLst"), {})
    for pos, hx in stops:
        gs = lst.makeelement(qn("a:gs"), {"pos": str(int(pos * 100000))})
        gs.append(gs.makeelement(qn("a:srgbClr"), {"val": hx}))
        lst.append(gs)
    g.append(lst)
    g.append(g.makeelement(qn("a:lin"), {"ang": str(int(angle * 60000)), "scaled": "1"}))
    ln = rpr.find(qn("a:ln"))
    if ln is not None:
        ln.addnext(g)
    else:
        rpr.insert(0, g)


def _shadow(shape, colour, alpha, blur_pt=40, dist_pt=0):
    sp = shape._element.spPr
    for old in sp.findall(qn("a:effectLst")):
        sp.remove(old)
    eff = sp.makeelement(qn("a:effectLst"), {})
    sh = eff.makeelement(qn("a:outerShdw"), {"blurRad": str(int(blur_pt * 12700)),
                                             "dist": str(int(dist_pt * 12700)),
                                             "dir": "5400000", "algn": "ctr", "rotWithShape": "0"})
    c = sh.makeelement(qn("a:srgbClr"), {"val": colour})
    c.append(c.makeelement(qn("a:alpha"), {"val": str(int(alpha * 100000))}))
    sh.append(c)
    eff.append(sh)
    sp.append(eff)


class SyzStyle:
    """Mixin with the guideline-style scaffold and components (in inches)."""
    NAME = ""                     # deck name for the footer, e.g. "CRASH PROTECTION"
    SOFT_GRID = "E9ECF2"

    # ---------------------------------------------------------- reference layout
    # The house educational layout (reference: the DECU EUR/USD explainer): photo
    # cover, template title in its own regular style, one subtitle line, cards with
    # gradient icons on the left (x 0.60, w 5.00), ONE chart card on the right
    # (x 5.90, w 5.19), source line at the foot. Two to five content slides.
    REF_TOP, REF_BOTTOM = 2.70, 7.12
    REF_LX, REF_LW, REF_RX, REF_RW = 0.60, 5.00, 5.90, 5.19

    def photo_cover(self, title, line=None, image=None):
        """Template 'Cover Slide 2': photo right, logo top left, a small line
        (topic · audience · date) above a regular-weight title."""
        slide = self._slide("Cover Slide 2")
        img = Path(image) if image else SKILL / "assets" / "cover_photo.jpg"
        for ph in slide.placeholders:
            idx = ph.placeholder_format.idx
            if idx == 14 and img.exists():
                ph.insert_picture(str(img))
            elif idx == 13:
                if line:
                    ph.text_frame.text = line
                else:
                    ph._element.getparent().remove(ph._element)
        r = slide.shapes.title.text_frame.paragraphs[0].add_run()
        r.text = title
        r.font.bold = False
        return slide

    def ref_slide(self, title, subtitle=None):
        """Content slide in the reference style: the template title (regular weight,
        template size and colour, may wrap to two lines) and a 12 pt subtitle line,
        e.g. 'Topic · what the slide shows · illustrative'. Content from REF_TOP."""
        slide = self._slide("Title")
        tf = slide.shapes.title.text_frame
        tf.word_wrap = True
        tf._txBody.bodyPr.set("anchor", "b")          # sits on the subtitle, as in the reference
        r = tf.paragraphs[0].add_run()
        r.text = title
        r.font.bold = False
        for ph in slide.placeholders:
            if ph.placeholder_format.idx == 14:
                if subtitle:
                    rr = ph.text_frame.paragraphs[0].add_run()
                    rr.text = subtitle
                    rr.font.size = Pt(12)
                    rr.font.bold = False
                    rr.font.name = "Nunito SemiBold"
                    rr.font.color.rgb = _rgb(BODY_INK)
                else:
                    ph._element.getparent().remove(ph._element)
        slide._syz_top = self.REF_TOP
        return slide

    def mini_cards(self, slide, items, y, x=None, w=None, h=1.05):
        """Two small cards side by side under the left column: [(icon, title, body), ...]."""
        x = self.REF_LX if x is None else x
        w = self.REF_LW if w is None else w
        for k, ((cx, cw), (ic, title, body)) in enumerate(zip(self.cols(len(items), x, w, gap=0.2), items)):
            self.card(slide, cx, y, cw, h, "orange")
            self.icon(slide, ic, cx + 0.15, y + (h - 0.5) / 2, 0.5, "c")
            self.text(slide, cx + 0.75, y + 0.08, cw - 0.85, h - 0.16,
                      [(title, {"size": 11, "colour": RUST, "bold": True, "font": F_XB}),
                       (body, {"size": 10})], 10, anchor="m", autofit_min=8, space_after=2)
        return y + h

    def ref_chart_card(self, slide, title, icon="show_chart", y=None, h=None):
        """The right-hand chart card of the reference layout; returns the chart area."""
        y = self.REF_TOP if y is None else y
        h = (self.REF_BOTTOM - y) if h is None else h
        return self.chart_card(slide, self.REF_RX, y, self.REF_RW, h, title, icon=icon, tone="orange")

    # ---------------------------------------------------------- scaffold
    def page(self, title, subtitle=None, section=None):
        """Content slide in the guideline style: big orange gradient title,
        regular navy subtitle, vertical 'SECTION n | NAME' label, spaced footer.
        Lay content from self.top_in(slide) (2.45 in with a subtitle, 2.05 without)."""
        slide = self._slide("Title")
        tf = slide.shapes.title.text_frame
        tf.word_wrap = True
        r = tf.paragraphs[0].add_run()
        r.text = title
        r.font.size = Pt(30 if len(title) <= 46 else 26 if len(title) <= 56 else 22)
        r.font.bold = True
        r.font.name = F_XB
        _gradient_text(r)
        for ph in slide.placeholders:
            if ph.placeholder_format.idx == 14:
                if subtitle:
                    rr = ph.text_frame.paragraphs[0].add_run()
                    rr.text = subtitle
                    rr.font.size = Pt(15)
                    rr.font.name = F
                    rr.font.color.rgb = _rgb(T.SPACE_BLUE)
                else:
                    ph._element.getparent().remove(ph._element)
        if section:
            tb = slide.shapes.add_textbox(I(0.12), I(0.35), I(0.32), I(3.6))
            bp = tb.text_frame._txBody.bodyPr
            bp.set("vert", "vert270")
            bp.set("anchor", "t")
            p = tb.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT
            rr = p.add_run()
            rr.text = section.upper()
            rr.font.size = Pt(8)
            rr.font.name = F
            rr.font.color.rgb = _rgb(T.BLUEBERRY_BLUE)
            _spaced(rr, 250)
        if self.NAME:
            tb = self.text(slide, 6.2, 7.92, 4.85, 0.22, [self.NAME.upper() + "    |"], 8,
                           T.BLUEBERRY_BLUE, align="r", anchor="m")
            _spaced(tb.text_frame.paragraphs[0].runs[0], 250)
        slide._syz_top = 2.45 if subtitle else 2.05
        return slide

    def top_in(self, slide) -> float:
        if hasattr(slide, "_syz_top"):
            return slide._syz_top
        return (CONTENT_TOP if getattr(slide, "_syz_has_standfirst", False) else CONTENT_TOP_TIGHT) / EMU_IN

    def section(self, n, title):
        """Guideline section divider (p.31): full orange gradient, logo top centre,
        'SECTION n' in spaced caps and a big white title, centred."""
        slide = self._slide("Title slide gradient")
        t = slide.shapes.title
        t.left, t.top, t.width, t.height = I(0.7), I(4.05), I(10.29), I(1.0)
        p = t.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = title
        r.font.size = Pt(40)
        r.font.bold = True
        r.font.name = F_XB
        r.font.color.rgb = _rgb(T.WHITE)
        tb = self.text(slide, 0.7, 3.55, 10.29, 0.4, [f"SECTION {n}"], 12, T.WHITE, align="c", anchor="b")
        _spaced(tb.text_frame.paragraphs[0].runs[0], 300)
        return slide

    # ---------------------------------------------------------- boxes
    def glow_box(self, slide, x, y, w, h, colour=None, alpha=0.22, radius_in=0.28):
        """Big white rounded box with the soft orange glow (8.1). One per slide."""
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, I(x), I(y), I(w), I(h))
        shp.adjustments[0] = min(0.5, radius_in / min(w, h))
        shp.shadow.inherit = False
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(T.WHITE)
        shp.line.fill.background()
        _shadow(shp, colour or T.MANGO_AMBER, alpha, blur_pt=45)
        return shp

    def chart_box(self, slide, x, y, w, h, title=None, pad=0.3):
        """Glow box with a quiet navy title; returns the chart area (x, y, w, h)."""
        self.glow_box(slide, x, y, w, h)
        top = 0.22
        if title:
            self.text(slide, x + pad, y + 0.2, w - 2 * pad, 0.32, [title], 11, T.SPACE_BLUE, bold=True, anchor="m")
            top = 0.6
        return (x + pad - 0.08, y + top, w - 2 * pad + 0.16, h - top - 0.2)

    def pill(self, slide, x, y, text, w=None, h=0.42, size=11, icon=None):
        """Primary button (8.2): gradient pill, white bold text, soft blue 20% shadow."""
        w = w or max(1.4, 0.115 * size / 11 * len(text) + 0.7 + (0.35 if icon else 0))
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, I(x), I(y), I(w), I(h))
        shp.adjustments[0] = 0.5
        shp.shadow.inherit = False
        gradient_fill(shp, [(0.0, T.MANGO_AMBER), (1.0, T.TIGER_ORANGE)], angle=0)
        _shadow(shp, T.BLUEBERRY_BLUE, 0.20, blur_pt=12, dist_pt=3)
        dx = 0
        if icon:
            self.icon(slide, icon, x + 0.16, y + (h - 0.26) / 2, 0.26, "w")
            dx = 0.3
        self.text(slide, x + dx, y, w - dx, h, [text], size, T.WHITE, bold=True, align="c", anchor="m")
        return x + w

    def message(self, slide, text, y, x=None, w=None, icon="lightbulb"):
        """The take-away line, without a box: gradient icon button + navy sentence."""
        x = self.LEFT if x is None else x
        w = self.WIDTH if w is None else w
        self.icon(slide, icon, x, y, 0.46, "c")
        self.text(slide, x + 0.62, y - 0.04, w - 0.62, 0.54, [text], 14, T.SPACE_BLUE, anchor="m",
                  font="Nunito SemiBold", autofit_min=10)
        return y + 0.5

    # ---------------------------------------------------------- figures on white
    def stats(self, slide, items, y, x=None, w=None, h=1.25, fig_size=34, icons=True):
        """Figures straight on white, split by thin vertical hairlines:
        [(icon or None, figure, label, colour or None), ...]."""
        cols = self.cols(len(items), x, w, gap=0)
        for k, ((cx, cw), it) in enumerate(zip(cols, items)):
            ic, fig, lab = it[:3]
            col = (it[3] if len(it) > 3 and it[3] else T.SPACE_BLUE)
            content = (0.5 if ic and icons else 0) + fig_size / 72 * 1.25 + 0.5
            yy = y + max(0.0, (h - content) / 2)      # centred in the row
            if ic and icons:
                self.icon(slide, ic, cx + (cw - 0.4) / 2, yy, 0.4, "g")
                yy += 0.5
            self.text(slide, cx + 0.1, yy, cw - 0.2, fig_size / 72 * 1.25, [fig], fig_size, col,
                      bold=True, align="c", anchor="m", autofit_min=16)
            yy += fig_size / 72 * 1.25 + 0.02
            self.text(slide, cx + 0.2, yy, cw - 0.4, 0.48, [lab], 10.5, MUTED_INK, align="c", autofit_min=8)
            if k:
                ln = slide.shapes.add_connector(1, I(cx), I(y + 0.1), I(cx), I(y + h - 0.1))
                ln.line.color.rgb = _rgb(HAIRLINE)
                ln.line.width = Pt(0.75)
        return y + h

    def figure_stack(self, slide, items, x, y, w, h_each=1.45, fig_size=30, align="l"):
        """A column of big figures on white, label under each, hairline between.
        Sits beside a chart. items: [(figure, label, colour or None), ...]."""
        for i, it in enumerate(items):
            fig, lab = it[:2]
            col = it[2] if len(it) > 2 and it[2] else T.SPACE_BLUE
            yy = y + i * h_each
            if i:
                ln = slide.shapes.add_connector(1, I(x), I(yy), I(x + w), I(yy))
                ln.line.color.rgb = _rgb(HAIRLINE)
                ln.line.width = Pt(0.75)
            fh = fig_size / 72 * 1.3
            self.text(slide, x, yy + 0.18, w, fh, [fig], fig_size, col, bold=True, align=align,
                      anchor="m", autofit_min=16)
            self.text(slide, x, yy + 0.2 + fh, w, h_each - fh - 0.25, [lab], 10.5, MUTED_INK,
                      align=align, autofit_min=8)
        return y + len(items) * h_each

    def flow(self, slide, items, y, x=None, w=None, icon_size=0.7, body_h=0.9, line=True, numbered=True):
        """Horizontal process without boxes: gradient icon buttons on a hairline,
        small number, bold title, one short line. [(icon, title, body), ...]."""
        cols = self.cols(len(items), x, w)
        cy = y + icon_size / 2
        x0 = cols[0][0] + cols[0][1] / 2
        x1 = cols[-1][0] + cols[-1][1] / 2
        if line:
            ln = slide.shapes.add_connector(1, I(x0), I(cy), I(x1), I(cy))
            ln.line.color.rgb = _rgb(T.GOLD_YELLOW)
            ln.line.width = Pt(1.25)
        for k, ((cx, cw), (ic, title, body)) in enumerate(zip(cols, items)):
            mx = cx + cw / 2
            self.icon(slide, ic, mx - icon_size / 2, y, icon_size, "c")
            if numbered:
                self.text(slide, cx, y + icon_size + 0.15, cw, 0.3, [f"0{k + 1}"], 9, RUST, bold=True, align="c")
            self.text(slide, cx, y + icon_size + 0.42, cw, 0.36, [title], 13, T.SPACE_BLUE, bold=True,
                      align="c", autofit_min=10)
            if body:
                self.text(slide, cx + 0.1, y + icon_size + 0.8, cw - 0.2, body_h, [body], 10.5, MUTED_INK,
                          align="c", autofit_min=8)
        return y + icon_size + 0.8 + (body_h if any(b for *_, b in items) else 0)

    def timeline_h(self, slide, items, y, x=None, w=None):
        """Horizontal timeline: gradient line, alternating orange / navy dots,
        date above, a short line below. [(date, text), ...]."""
        x = self.LEFT if x is None else x
        w = self.WIDTH if w is None else w
        bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, I(x), I(y - 0.025), I(w), I(0.05))
        bar.adjustments[0] = 0.5
        bar.shadow.inherit = False
        gradient_fill(bar, [(0.0, T.TIGER_ORANGE), (0.5, T.MANGO_AMBER), (1.0, T.GOLD_YELLOW)], angle=0)
        for k, ((cx, cw), (dt, txt)) in enumerate(zip(self.cols(len(items), x, w), items)):
            mx = cx + cw / 2
            dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, I(mx - 0.13), I(y - 0.13), I(0.26), I(0.26))
            dot.shadow.inherit = False
            dot.fill.solid()
            dot.fill.fore_color.rgb = _rgb(T.TIGER_ORANGE if k % 2 == 0 else T.SPACE_BLUE)
            dot.line.color.rgb = _rgb(T.WHITE)
            dot.line.width = Pt(2.5)
            _shadow(dot, T.BLUEBERRY_BLUE, 0.2, blur_pt=8, dist_pt=2)
            self.text(slide, cx, y - 0.62, cw, 0.4, [dt], 13, RUST if k % 2 == 0 else T.SPACE_BLUE,
                      bold=True, align="c", anchor="b")
            self.text(slide, cx + 0.08, y + 0.28, cw - 0.16, 1.2, [txt], 10.5, BODY_INK, align="c", autofit_min=8)
        return y + 1.5

    def donut(self, slide, items, x, y, w, h, centre="", hole=84, box=True):
        """Guideline 7.3 pie chart: thin ring with the title in the centre, two-
        column legend (colour square, CAPS label in the series colour, grey note).
        items: [(label, value, note, colour), ...]."""
        if box:
            self.glow_box(slide, x, y, w, h)
        d = min(h - 0.6, w * 0.38)
        dx, dy = x + 0.45, y + (h - d) / 2
        # The ring is drawn with block arcs, not a chart: the thin guideline ring
        # then looks the same in PowerPoint, Keynote and LibreOffice.
        total = float(sum(it[1] for it in items))
        ang = 270.0
        gap = 1.2 if len(items) > 1 else 0
        ring = []
        for it in items:
            sweep = 360.0 * it[1] / total
            arc = slide.shapes.add_shape(MSO_SHAPE.BLOCK_ARC, I(dx), I(dy), I(d), I(d))
            arc.shadow.inherit = False
            arc.adjustments[0] = ((ang + gap / 2) % 360) * 0.6
            arc.adjustments[1] = ((ang + sweep - gap / 2) % 360) * 0.6
            arc.adjustments[2] = (100 - hole) / 200.0
            arc.fill.solid()
            arc.fill.fore_color.rgb = _rgb(it[3])
            arc.line.fill.background()
            ring.append(arc)
            ang += sweep
        gf = ring
        if centre:
            self.text(slide, dx + d * 0.18, dy + d * 0.3, d * 0.64, d * 0.4, [centre], 16, T.SPACE_BLUE,
                      align="c", anchor="m", autofit_min=10)
        lx = dx + d + 0.55
        lw = x + w - lx - 0.3
        rows = (len(items) + 1) // 2
        rh = min(0.95, (h - 0.8) / rows)
        ly0 = y + (h - rows * rh) / 2
        for k, it in enumerate(items):
            col, row = k // rows, k % rows
            cx = lx + col * lw / 2
            cy = ly0 + row * rh
            sq = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, I(cx), I(cy + 0.06), I(0.14), I(0.14))
            sq.shadow.inherit = False
            sq.fill.solid()
            sq.fill.fore_color.rgb = _rgb(it[3])
            sq.line.fill.background()
            lab = self.text(slide, cx + 0.26, cy, lw / 2 - 0.35, 0.28, [it[0].upper()], 9.5,
                            RUST if it[3] in (T.TIGER_ORANGE, T.MANGO_AMBER, T.GOLD_YELLOW) else it[3],
                            bold=True, anchor="m", autofit_min=7)
            _spaced(lab.text_frame.paragraphs[0].runs[0], 60)
            if it[2]:
                self.text(slide, cx + 0.26, cy + 0.28, lw / 2 - 0.35, rh - 0.3, [it[2]], 9.5, MUTED_INK,
                          autofit_min=7.5)
        return gf

    # ---------------------------------------------------------- clean table
    def data_table(self, slide, header, rows, x=None, y=None, w=None, first_col_labels=True,
                   first_col_share=0.32, align_values="c"):
        """syz.compose data_table with only horizontal rules: every cell gets explicit
        'no line' left / right / top borders (some viewers otherwise draw a black grid),
        a wider label column and centred figures."""
        kw = {k: v for k, v in (("x", x), ("y", y), ("w", w)) if v is not None}
        end = Deck.data_table(self, slide, header, rows, first_col_labels=first_col_labels, **kw)
        tbl = [sh for sh in slide.shapes if sh.has_table][-1].table
        total = sum(c.width for c in tbl.columns)
        n = len(tbl.columns)
        if n > 1:
            tbl.columns[0].width = Emu(int(total * first_col_share))
            for c in range(1, n):
                tbl.columns[c].width = Emu(int(total * (1 - first_col_share) / (n - 1)))
        al = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align_values]
        for r, row in enumerate(tbl.rows):
            for c, cell in enumerate(row.cells):
                pr = cell._tc.get_or_add_tcPr()
                keep = {}
                for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                    el = pr.find(qn(tag))
                    if el is not None:
                        pr.remove(el)
                        keep[tag] = el
                for i, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
                    el = keep.get(tag) if tag in ("a:lnT", "a:lnB") else None
                    if el is None:
                        el = pr.makeelement(qn(tag), {"w": "0"})
                        el.append(el.makeelement(qn("a:noFill"), {}))
                    pr.insert(i, el)
                if c:
                    for p_ in cell.text_frame.paragraphs:
                        p_.alignment = al
        return end

    # ---------------------------------------------------------- lighter charts
    def _style_chart(self, chart, legend=True, x_fmt=None, y_fmt=None):
        """Quiet axes: no value-axis line, very light gridlines, legend at the bottom."""
        chart.has_title = False
        chart.has_legend = legend
        if legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.legend.font.size = Pt(9.5)
            chart.legend.font.name = F
            chart.legend.font.color.rgb = _rgb(BODY_INK)
        for ax, fmt in ((chart.category_axis, x_fmt), (chart.value_axis, y_fmt)):
            ax.tick_labels.font.size = Pt(9)
            ax.tick_labels.font.name = F
            ax.tick_labels.font.color.rgb = _rgb(MUTED_INK)
            ax.tick_label_position = XL_TICK_LABEL_POSITION.LOW
            if fmt:
                ax.tick_labels.number_format = fmt
                ax.tick_labels.number_format_is_linked = False
        chart.category_axis.format.line.color.rgb = _rgb(HAIRLINE)
        chart.value_axis.format.line.fill.background()
        from pptx.enum.chart import XL_TICK_MARK
        chart.value_axis.major_tick_mark = XL_TICK_MARK.NONE
        chart.category_axis.major_tick_mark = XL_TICK_MARK.NONE
        chart.value_axis.has_major_gridlines = True
        chart.value_axis.major_gridlines.format.line.color.rgb = _rgb(self.SOFT_GRID)
        chart.value_axis.major_gridlines.format.line.width = Pt(0.5)


# ---------------------------------------------------------------- minimal (portfolio template)
# The look of the Syz portfolio review decks: template photo cover and agenda,
# navy statement titles with a short grey subtitle, content straight on white,
# small gradient icons as accents, thin orange rules instead of boxes. This is
# the default for client education and high-level decks: minimalist, clear,
# elegant. Rules: <= ~35 words of body per slide, one idea per slide, no cards,
# at most 3 colours (navy, orange, one secondary).

COVER_PHOTO = SKILL / "assets" / "cover_photo.jpg"


class Minimal:
    def classic_cover(self, title, intro=""):
        """Portfolio-review cover: logo, small intro line, navy title, template photo right.
        title may hold a line break: 'Structured Products\nPortfolio Review'."""
        slide = self._slide("Cover Slide 2")
        self._fill_placeholder_picture(slide, 14, COVER_PHOTO)
        tf = slide.shapes.title.text_frame
        tf.word_wrap = True
        for k, line in enumerate(title.split("\n")):
            p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
            r = p.add_run()
            r.text = line
            r.font.size = Pt(22)
            r.font.name = F
            r.font.color.rgb = _rgb(T.SPACE_BLUE)
        for ph in slide.placeholders:
            if ph.placeholder_format.idx == 13:
                if intro:
                    r = ph.text_frame.paragraphs[0].add_run()
                    r.text = intro
                    r.font.size = Pt(10)
                    r.font.color.rgb = _rgb(MUTED_INK)
                else:
                    ph._element.getparent().remove(ph._element)
        return slide

    def classic_agenda(self, items, current=None):
        return self.agenda(items, current=current, image=COVER_PHOTO)

    def slide(self, title, subtitle=None):
        """Navy statement title (one line), short grey subtitle. Content from top_in(slide)."""
        s = self.content(title, standfirst=subtitle)
        for ph in s.placeholders:
            if ph.placeholder_format.idx == 14 and subtitle:
                for r in ph.text_frame.paragraphs[0].runs:
                    r.font.size = Pt(12)
                    r.font.color.rgb = _rgb(MUTED_INK)
                    r.font.name = F
        s._syz_top = 2.55 if subtitle else 2.1
        return s

    def rule(self, slide, x, y, w=0.45, h=0.04):
        """Short Tiger -> Mango accent rule: the only ornament on a minimal page."""
        r = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, I(x), I(y), I(w), I(h))
        r.shadow.inherit = False
        gradient_fill(r, [(0.0, T.TIGER_ORANGE), (1.0, T.MANGO_AMBER)], angle=0)
        return r

    def figures(self, slide, items, y, x=None, w=None, size=30, label_h=0.55, gap=0.35):
        """Key figures, left-aligned editorial style: accent rule, optional small icon,
        big figure, grey label. [(icon or None, figure, label[, colour]), ...]."""
        cols = self.cols(len(items), x, w, gap=gap)
        fig_h = size / 72 * 1.3
        for (cx, cw), it in zip(cols, items):
            ic, fig, lab = it[:3]
            col = it[3] if len(it) > 3 and it[3] else T.SPACE_BLUE
            self.rule(slide, cx, y)
            yy = y + 0.2
            if ic:
                self.icon(slide, ic, cx, yy, 0.34, "g")
                yy += 0.44
            self.text(slide, cx, yy, cw, fig_h, [fig], size, col, bold=True, anchor="m", autofit_min=14)
            self.text(slide, cx, yy + fig_h, cw, label_h, [lab], 10.5, MUTED_INK, autofit_min=8)
        return y + 0.2 + (0.44 if any(it[0] for it in items) else 0) + fig_h + label_h

    def points(self, slide, items, y, x=None, w=None, body_h=1.0, gap=0.45):
        """Ideas side by side, no boxes: small gradient icon, bold navy heading,
        one or two grey lines. [(icon, heading, body), ...]."""
        cols = self.cols(len(items), x, w, gap=gap)
        for (cx, cw), (ic, head, body) in zip(cols, items):
            self.icon(slide, ic, cx, y, 0.46, "g")
            self.text(slide, cx, y + 0.62, cw, 0.36, [head], 13, T.SPACE_BLUE, bold=True, autofit_min=10)
            if body:
                self.text(slide, cx, y + 1.0, cw, body_h, [body], 10.5, MUTED_INK, autofit_min=8)
        return y + 1.0 + body_h

    def point_list(self, slide, items, x, y, w, row_h=0.95, icon_size=0.42):
        """Vertical list without boxes: gradient glyph, bold navy heading, grey line,
        hairline between rows. [(icon, heading, body), ...]. Pairs well beside a chart."""
        for k, (ic, head, body) in enumerate(items):
            yy = y + k * row_h
            self.icon(slide, ic, x, yy + 0.04, icon_size, "g")
            tx = x + icon_size + 0.22
            self.text(slide, tx, yy, w - (tx - x), 0.32, [head], 12.5, T.SPACE_BLUE, bold=True, anchor="m",
                      autofit_min=10)
            if body:
                self.text(slide, tx, yy + 0.32, w - (tx - x), row_h - 0.42, [body], 10.5, MUTED_INK, autofit_min=8)
            if k < len(items) - 1:
                ln = slide.shapes.add_connector(1, I(tx), I(yy + row_h - 0.06), I(x + w), I(yy + row_h - 0.06))
                ln.line.color.rgb = _rgb(HAIRLINE)
                ln.line.width = Pt(0.5)
        return y + len(items) * row_h

    def note(self, slide, text, y, x=None, w=None, h=0.5):
        """The take-away: thin orange bar and one navy sentence. Once per slide at most."""
        x = self.LEFT if x is None else x
        w = self.WIDTH if w is None else w
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, I(x), I(y), I(0.05), I(h))
        bar.shadow.inherit = False
        gradient_fill(bar, [(0.0, T.TIGER_ORANGE), (1.0, T.MANGO_AMBER)], angle=90)
        self.text(slide, x + 0.22, y, w - 0.22, h, [text], 13, T.SPACE_BLUE, anchor="m",
                  font="Nunito SemiBold", autofit_min=10)
        return y + h

    def ring(self, slide, items, x, y, d, centre="", sub="", hole=86):
        """Thin allocation ring drawn with block arcs (renders the same everywhere).
        items: [(label, value, note, colour), ...]."""
        total = float(sum(it[1] for it in items))
        ang = 270.0
        for it in items:
            sweep = 360.0 * it[1] / total
            a = slide.shapes.add_shape(MSO_SHAPE.BLOCK_ARC, I(x), I(y), I(d), I(d))
            a.shadow.inherit = False
            a.adjustments[0] = ((ang + 0.8) % 360) * 0.6
            a.adjustments[1] = ((ang + sweep - 0.8) % 360) * 0.6
            a.adjustments[2] = (100 - hole) / 200.0
            a.fill.solid()
            a.fill.fore_color.rgb = _rgb(it[3])
            a.line.fill.background()
            ang += sweep
        if centre:
            self.text(slide, x + d * 0.15, y + d * 0.33, d * 0.7, d * 0.2, [centre], 26, T.SPACE_BLUE,
                      bold=True, align="c", anchor="m")
        if sub:
            self.text(slide, x + d * 0.15, y + d * 0.53, d * 0.7, d * 0.16, [sub], 10, MUTED_INK, align="c")

    def legend_list(self, slide, items, x, y, w, row_h=0.72, fmt="{:.0%}"):
        """Vertical legend for a ring: colour square, navy label, grey note, value right,
        hairline between rows."""
        for k, (lab, val, note, col) in enumerate(items):
            yy = y + k * row_h
            sq = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, I(x), I(yy + 0.1), I(0.14), I(0.14))
            sq.shadow.inherit = False
            sq.fill.solid()
            sq.fill.fore_color.rgb = _rgb(col)
            sq.line.fill.background()
            self.text(slide, x + 0.3, yy, w - 1.3, 0.32, [lab], 12, T.SPACE_BLUE, bold=True, anchor="m")
            if note:
                self.text(slide, x + 0.3, yy + 0.3, w - 1.3, 0.3, [note], 10, MUTED_INK)
            self.text(slide, x + w - 1.0, yy, 1.0, 0.32, [fmt.format(val)], 16, col if col != T.GOLD_YELLOW else RUST,
                      bold=True, align="r", anchor="m")
            if k < len(items) - 1:
                ln = slide.shapes.add_connector(1, I(x), I(yy + row_h - 0.07), I(x + w), I(yy + row_h - 0.07))
                ln.line.color.rgb = _rgb(HAIRLINE)
                ln.line.width = Pt(0.5)
        return y + len(items) * row_h

    def timeline_min(self, slide, items, y, x=None, w=None):
        """Hairline timeline, small orange dots, navy date above, grey line below."""
        x = self.LEFT if x is None else x
        w = self.WIDTH if w is None else w
        cols = self.cols(len(items), x, w, gap=0.3)
        ln = slide.shapes.add_connector(1, I(x), I(y), I(x + w), I(y))
        ln.line.color.rgb = _rgb(HAIRLINE)
        ln.line.width = Pt(1)
        for k, ((cx, cw), (dt, txt)) in enumerate(zip(cols, items)):
            dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, I(cx), I(y - 0.07), I(0.14), I(0.14))
            dot.shadow.inherit = False
            gradient_fill(dot, [(0.0, T.TIGER_ORANGE), (1.0, T.MANGO_AMBER)], angle=45)
            self.text(slide, cx, y - 0.5, cw, 0.34, [dt], 12, T.SPACE_BLUE, bold=True, anchor="b")
            self.text(slide, cx, y + 0.2, cw, 0.9, [txt], 10.5, MUTED_INK, autofit_min=8)
        return y + 1.1


TYPE_SCALE = (22, 13, 11, 9)   # titles + key figures / headings + subtitles / body + charts / notes


def harmonize_fonts(prs, scale=TYPE_SCALE, skip_first=1, skip_last=2, chart_size=None):
    """Snap every text run, slide title and chart text to a 4-step type scale, so a deck
    uses at most four sizes. Cover (first) and disclaimer / closing (last two) keep the
    template's own sizes. chart_size defaults to the body size (scale[2])."""
    big, head, body, small = scale
    chart_size = chart_size or body

    def snap(pt):
        return big if pt >= 15 else head if pt >= 12 else body if pt >= 9.5 else small

    slides = list(prs.slides)
    for sl in slides[skip_first:len(slides) - skip_last]:
        for sh in sl.shapes:
            if sh.has_text_frame:
                is_title = sh.is_placeholder and sh.placeholder_format.type is not None and \
                    "TITLE" in str(sh.placeholder_format.type) and "SUB" not in str(sh.placeholder_format.type)
                bp = sh.text_frame._txBody.bodyPr
                for el in bp.findall(qn("a:normAutofit")):        # no hidden shrinking: sizes stay on the scale
                    bp.remove(el)
                for p_ in sh.text_frame.paragraphs:
                    for r in p_.runs:
                        if is_title:
                            r.font.size = Pt(big)
                        elif r.font.size is not None:
                            r.font.size = Pt(snap(r.font.size.pt))
            if sh.has_table:
                for row in sh.table.rows:
                    for c in row.cells:
                        for p_ in c.text_frame.paragraphs:
                            for r in p_.runs:
                                if r.font.size is not None:
                                    r.font.size = Pt(body if r.font.size.pt >= 9.5 else small)
            if sh.has_chart:
                part = sh.chart.part
                for el in part._element.iter():
                    if el.tag in (qn("a:defRPr"), qn("a:rPr")) and el.get("sz"):
                        el.set("sz", str(int(chart_size * 100)))
    return prs


class AdvancedDeck(Minimal, SyzStyle, AdvancedDeck):   # noqa: F811
    """AdvancedDeck with the guideline style on top. AdvancedDeck(name="DECK NAME")
    puts the name in the spaced footer of every page()."""

    def __init__(self, *a, name="", **k):
        super().__init__(*a, **k)
        self.NAME = name

    def harmonize_fonts(self, scale=TYPE_SCALE, chart_size=None):
        """Snap the whole deck to a 4-size type scale (see module-level harmonize_fonts)."""
        return harmonize_fonts(self.prs, scale, chart_size=chart_size)


# ---------------------------------------------------------------- market data
def closes(tickers, start, end=None, cache=None):
    """Daily closes from Yahoo Finance (yfinance) as a DataFrame, one column per ticker.
    With cache=<csv>, reads the file when it exists and writes it after a download,
    so a deck rebuilds offline with the same figures."""
    import pandas as pd
    if cache and Path(cache).exists():
        return pd.read_csv(cache, index_col=0, parse_dates=True)
    try:
        import yfinance as yf
    except ImportError:
        raise SystemExit("yfinance is not installed: pip install yfinance (or pass a cached CSV).")
    out = {}
    for t in ([tickers] if isinstance(tickers, str) else tickers):
        h = yf.Ticker(t).history(start=start, end=end, auto_adjust=False)["Close"]
        if h.empty:
            raise SystemExit(f"No prices for {t!r} from Yahoo Finance: check the symbol (e.g. ROP.SW, EURUSD=X).")
        h.index = h.index.tz_localize(None).normalize()
        out[t] = h.groupby(level=0).last()
    df = pd.DataFrame(out).ffill().dropna()
    if cache:
        Path(cache).parent.mkdir(parents=True, exist_ok=True)
        df.to_csv(cache)
    return df
