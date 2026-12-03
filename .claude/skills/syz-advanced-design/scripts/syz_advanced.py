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


class AdvancedDeck(Deck):
    LEFT, WIDTH, RIGHT = 0.60, 10.49, 11.09
    BOTTOM, FOOT = 7.49, 7.60
    GAP = 0.18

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
        shp.line.fill.background()
        soft_shadow(shp, colour=TONES.get(tone, TONES["orange"])[1], alpha=0.28)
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
                 x_range=None, y_range=None, x_major=None, vlines=None, legend=True):
        """series: {name: (ys, colour, width, dash)}; vlines: {name: (x value, colour)} drawn as dashed verticals."""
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
        gf = slide.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS, I(x), I(y), I(w), I(h), data)
        ch = gf.chart
        self._style_chart(ch, legend, x_fmt, y_fmt)
        for s, (col, wd, dash) in zip(ch.plots[0].series, styles):
            self._line(s, col, wd, dash)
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
