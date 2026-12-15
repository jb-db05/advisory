"""SYZ advanced slide style -- building blocks for python-pptx.

The style of the reference deck "Protecting a portfolio against a crash"
(December 2026): white page, a message headline, a "Section · detail"
subtitle, gradient icons, thin grey separators, big ExtraBold figures, white
cards with a hairline border and a very soft shadow, an orange accent bar for
the conclusion, and a grey source line at the foot of every content page.

    from syz_advanced import Deck
    d = Deck()                                   # assets/advanced_template.pptx
    d.cover("Protecting a portfolio against a crash", "Portfolio protection · December 2026")
    s = d.slide("Crashes are rare, but they can be deep and fast",
                "Why protect · S&P 500 from peak to trough · last 25 years")
    s.rows(0.60, 2.75, 5.0, [("trending_down", "−57%", "Deep: 2008, over 17 months")],
           kpi=True, circle=True)
    x, y, w, h = s.card(5.90, 2.70, 5.19, 4.42, "S&P 500, fall from peak to trough", "bar_chart")
    s.source("Source: Yahoo Finance ...")
    d.save("out.pptx")

All positions are in inches on the A4 landscape page (11.69 x 8.27 in).
Grid: margins 0.60 / 11.09, content 2.70 -> 7.12, source line at 7.60.
Two-column split: left 0.60 -> 5.60, right card 5.90 -> 11.09.
"""
from __future__ import annotations

import copy
import os

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

import syz_icons

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "..", "..", "assets", "advanced_template.pptx")
if not os.path.exists(TEMPLATE):  # kit used outside a skill folder
    TEMPLATE = os.path.join(HERE, "advanced_template.pptx")

# ---- palette (hex without #) --------------------------------------------
INK = "202945"        # headlines, row heads, figures
INK2 = "2A3252"       # subtitle, callouts, table body
GREY = "66708A"       # body text under a head, source line
SLATE = "4B5F80"      # secondary series, labels next to KPIs
ORANGE = "FF6C0E"     # key figure, accent
RUST = "C2500A"       # orange text on white at small size, caps labels
AMBER = "FFA400"
GOLD = "FFC545"
MINT = "3BAF90"
SKY = "79D6FF"
RULE = "D2D7DF"       # separators, table row rules
CARD_LINE = "E3E7EE"  # card border
GRID = "E9ECF2"       # chart gridlines
NEUTRAL = "E3E7F2"    # neutral bars (the market, the benchmark)
SERIES = [ORANGE, INK, GOLD, SLATE, MINT, SKY]

HEAD = "Nunito Sans ExtraBold"
BODY = "Nunito Sans"
SEMI = "Nunito SemiBold"


def _rgb(h):
    return RGBColor.from_string(h)


class Slide:
    def __init__(self, deck: "Deck", slide):
        self.deck, self.s = deck, slide

    # ---- text --------------------------------------------------------
    def text(self, x, y, w, h, text, size=11, color=GREY, font=BODY, bold=False,
             align="l", anchor="t", caps=False, after=3):
        tb = self.s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        for side in ("left", "right", "top", "bottom"):
            setattr(tf, f"margin_{side}", 0)
        tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE,
                              "b": MSO_ANCHOR.BOTTOM}[anchor]
        lines = text if isinstance(text, list) else [text]
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
            p.space_after = Pt(after)
            runs = line if isinstance(line, list) else [(line, {})]
            for chunk in runs:
                t, fmt = chunk if isinstance(chunk, tuple) else (chunk, {})
                r = p.add_run()
                r.text = t.upper() if caps else t
                f = r.font
                f.size = Pt(fmt.get("size", size))
                f.bold = fmt.get("bold", bold)
                f.name = fmt.get("font", font)
                f.color.rgb = _rgb(fmt.get("color", color))
        return tb

    def head(self, x, y, w, text, size=13, color=INK):
        return self.text(x, y, w, 0.32, text, size=size, color=color, font=HEAD, bold=True)

    # ---- shapes ------------------------------------------------------
    def icon(self, name, x, y, size=0.42, circle=False):
        return self.s.shapes.add_picture(syz_icons.icon(name, circle), Inches(x), Inches(y),
                                         Inches(size), Inches(size))

    def rule(self, x, y, w, color=RULE):
        ln = self.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y),
                                         Inches(x + w), Inches(y))
        ln.line.color.rgb = _rgb(color)
        ln.line.width = Pt(0.75)
        return ln

    def _accent_fill(self, shape):
        """Orange to pale orange, as on the reference accent bars."""
        sp = shape._element.spPr
        for tag in ("a:solidFill", "a:noFill", "a:gradFill"):
            for el in sp.findall(qn(tag)):
                sp.remove(el)
        grad = etree.SubElement(sp, qn("a:gradFill"))
        lst = etree.SubElement(grad, qn("a:gsLst"))
        for pos, extra in ((0, None), (50000, None), (100000, True)):
            gs = etree.SubElement(lst, qn("a:gs"), pos=str(pos))
            c = etree.SubElement(gs, qn("a:srgbClr"), val=ORANGE)
            if extra:
                etree.SubElement(c, qn("a:lumMod"), val="20000")
                etree.SubElement(c, qn("a:lumOff"), val="80000")
        # gradFill must come right after the geometry
        geom = sp.find(qn("a:prstGeom"))
        sp.remove(grad)
        geom.addnext(grad)
        shape.line.fill.background()
        shape.shadow.inherit = False

    def dash(self, x, y, w=0.45):
        """Short orange dash that sits above a KPI figure."""
        r = self.s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.04))
        self._accent_fill(r)
        return r

    def card(self, x, y, w, h, title=None, icon=None):
        """White card, hairline border, soft shadow. Returns the inner box (x, y, w, h)."""
        c = self.s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        c.adjustments[0] = min(0.5, 0.40 / min(w, h))  # 0.40 in radius, as the reference
        c.fill.solid()
        c.fill.fore_color.rgb = _rgb("FFFFFF")
        c.line.color.rgb = _rgb(CARD_LINE)
        c.line.width = Pt(0.75)
        sp = c._element.spPr
        eff = etree.SubElement(sp, qn("a:effectLst"))
        sh = etree.SubElement(eff, qn("a:outerShdw"), blurRad="101600", dist="19050",
                              dir="5400000", algn="t", rotWithShape="0")
        clr = etree.SubElement(sh, qn("a:srgbClr"), val=INK)
        etree.SubElement(clr, qn("a:alpha"), val="7000")
        c.text_frame.text = ""
        top = y + 0.17
        if title:
            tx = x + 0.20
            if icon:
                self.icon(icon, x + 0.20, y + 0.17, 0.38)
                tx = x + 0.65
            self.text(tx, y + 0.14, x + w - 0.15 - tx, 0.45, title, size=11, color=INK,
                      font=HEAD, bold=True, anchor="m")
            top = y + 0.65
        return (x + 0.12, top, w - 0.24, y + h - 0.10 - top)

    def callout(self, x, y, w, text, h=0.48, size=13):
        """Orange bar on the left + SemiBold text: the slide's conclusion."""
        bar = self.s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(0.05), Inches(h))
        self._accent_fill(bar)
        self.text(x + 0.22, y, w - 0.22, h, text, size=size, color=INK, font=SEMI, anchor="m")

    def note(self, x, y, w, text, icon="info", h=0.54):
        """Disc icon + SemiBold sentence, under a table."""
        self.icon(icon, x, y + 0.04, 0.46, circle=True)
        self.text(x + 0.62, y, w - 0.62, h, text, size=13, color=INK, font=SEMI, anchor="m")

    def label(self, x, y, text, icon=None, w=5.0):
        """Small caps rust label: 'RULES WE FOLLOW'."""
        tx = x
        if icon:
            self.icon(icon, x, y - 0.02, 0.28)
            tx = x + 0.36
        self.text(tx, y, w, 0.30, text, size=11, color=RUST, font=HEAD, bold=True, caps=True, anchor="m")

    def kpi(self, x, y, w, value, label, color=INK, dash=True):
        """Dash, 22 pt figure, grey label underneath."""
        if dash:
            self.dash(x, y)
            y += 0.20
        self.text(x, y, w, 0.36, value, size=22, color=color, font=HEAD, bold=True)
        self.text(x, y + 0.40, w, 0.50, label, size=11, color=GREY)

    def rows(self, x, y, w, items, row_h=0.95, icon_size=None, circle=False, kpi=False,
             rules=True, gap=0.64):
        """Icon + head + body rows separated by thin rules.

        items: (icon, head, body[, head_color]). kpi=True renders heads at 22 pt
        (figures); otherwise 13 pt. circle=True uses the disc icons (_c).
        """
        size = icon_size or (0.55 if circle else 0.42)
        if kpi and gap == 0.64:
            gap = 0.69
        for i, it in enumerate(items):
            name, head, body = it[:3]
            hcol = it[3] if len(it) > 3 else INK
            yy = y + i * row_h
            if name:
                self.icon(name, x - 0.01, yy + (0.10 if circle else 0.04), size, circle)
            tx = x + gap
            if kpi:
                self.text(tx, yy + 0.08, w - gap, 0.40, head, size=22, color=hcol, font=HEAD, bold=True)
                self.text(tx, yy + 0.50, w - gap, row_h - 0.55, body, size=11, color=GREY)
            else:
                self.text(tx, yy, w - gap, 0.32, head, size=13, color=hcol, font=HEAD, bold=True)
                self.text(tx, yy + 0.32, w - gap, row_h - 0.40, body, size=11, color=GREY)
            if rules and i < len(items) - 1:
                self.rule(x if kpi else tx, yy + row_h - 0.10, w if kpi else w - gap)

    def columns(self, x, y, w, items, gap=0.45, icon_size=0.46):
        """Icons on top, head and body underneath, side by side (3 or 4 columns)."""
        n = len(items)
        cw = (w - gap * (n - 1)) / n
        for i, (name, head, body) in enumerate(items):
            cx = x + i * (cw + gap)
            if name:
                self.icon(name, cx, y, icon_size)
            self.text(cx, y + 0.62, cw, 0.36, head, size=13, color=INK, font=HEAD, bold=True)
            self.text(cx, y + 1.00, cw, 0.60, body, size=11, color=GREY)

    def legend_row(self, x, y, w, square, head, sub, value, value_color=INK):
        """Coloured square, head + sub, figure on the right (allocation lists)."""
        r = self.s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y + 0.10), Inches(0.14), Inches(0.14))
        r.fill.solid(); r.fill.fore_color.rgb = _rgb(square); r.line.fill.background()
        r.shadow.inherit = False
        self.text(x + 0.30, y, w - 1.3, 0.32, head, size=13, color=INK, font=HEAD, bold=True)
        self.text(x + 0.30, y + 0.30, w - 1.3, 0.30, sub, size=11, color=GREY)
        self.text(x + w - 1.0, y, 1.0, 0.32, value, size=22, color=value_color, font=HEAD, bold=True)

    def picture(self, path, x, y, w=None, h=None, frame=True):
        """A screenshot, fitted in (w, h) keeping its ratio, with a hairline frame."""
        from PIL import Image
        iw, ih = Image.open(path).size
        if w and h:
            k = min(w / iw, h / ih)
            pw, ph = iw * k, ih * k
            x, y = x + (w - pw) / 2, y + (h - ph) / 2
        elif w:
            pw, ph = w, w * ih / iw
        else:
            pw, ph = h * iw / ih, h
        pic = self.s.shapes.add_picture(path, Inches(x), Inches(y), Inches(pw), Inches(ph))
        if frame:
            pic.line.color.rgb = _rgb(CARD_LINE)
            pic.line.width = Pt(0.75)
        return pic

    def table(self, x, y, w, rows, col_w=None, row_h=0.52, first_bold=True):
        """Header in orange with an orange rule, grey row rules, no fills."""
        nr, nc = len(rows), len(rows[0])
        gt = self.s.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(row_h * nr))
        tbl = gt.table
        tblPr = tbl._tbl.tblPr
        for a in ("firstRow", "bandRow"):
            tblPr.set(a, "0")
        sid = tblPr.find(qn("a:tableStyleId"))
        if sid is not None:
            tblPr.remove(sid)
        col_w = col_w or [w / nc] * nc
        for j, cw in enumerate(col_w):
            tbl.columns[j].width = Inches(cw)
        for i, row in enumerate(rows):
            tbl.rows[i].height = Inches(row_h)
            for j, val in enumerate(row):
                cell = tbl.cell(i, j)
                cell.fill.background()
                cell.margin_left = cell.margin_right = Inches(0.05)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf = cell.text_frame
                tf.text = ""
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
                r = p.add_run(); r.text = str(val)
                r.font.size = Pt(11); r.font.name = BODY
                if i == 0:
                    r.font.bold = True; r.font.color.rgb = _rgb(ORANGE)
                else:
                    r.font.bold = first_bold and j == 0
                    r.font.color.rgb = _rgb(INK if j == 0 else INK2)
                tcPr = cell._tc.get_or_add_tcPr()
                for side, show in (("lnL", None), ("lnR", None), ("lnT", None),
                                   ("lnB", (ORANGE, 15240) if i == 0 else (RULE, 9525))):
                    el = tcPr.find(qn(f"a:{side}"))
                    if el is not None:
                        tcPr.remove(el)
                    ln = etree.SubElement(tcPr, qn(f"a:{side}"), w=str(show[1] if show else 0))
                    if show:
                        f = etree.SubElement(ln, qn("a:solidFill"))
                        etree.SubElement(f, qn("a:srgbClr"), val=show[0])
                    else:
                        etree.SubElement(ln, qn("a:noFill"))
                # tcPr children order: borders before fill
                fill = tcPr.find(qn("a:noFill"))
                if fill is not None:
                    tcPr.remove(fill); tcPr.append(fill)
        return tbl

    def bar_chart(self, x, y, w, h, categories, series, colors=None, number_format='0"%"',
                  labels=True, legend=None):
        """Native, editable clustered bar chart in the house style."""
        from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
        cd = CategoryChartData()
        cd.categories = categories
        for name, vals in series:
            cd.add_series(name, vals)
        gf = self.s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(y),
                                     Inches(w), Inches(h), cd)
        ch = gf.chart
        style_chart(ch, number_format)
        from pptx.enum.chart import XL_TICK_LABEL_POSITION
        ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        colors = colors or SERIES
        for i, s in enumerate(ch.series):
            s.format.fill.solid(); s.format.fill.fore_color.rgb = _rgb(colors[i % len(colors)])
            s.invert_if_negative = False
            if labels:
                s.data_labels.show_value = True
                s.data_labels.number_format = number_format
                s.data_labels.number_format_is_linked = False
                s.data_labels.font.size = Pt(9)
                s.data_labels.font.color.rgb = _rgb(INK2)
        ch.plots[0].gap_width = 100
        ch.has_legend = bool(legend if legend is not None else len(series) > 1)
        if ch.has_legend:
            ch.legend.position = XL_LEGEND_POSITION.BOTTOM
            ch.legend.include_in_layout = False
            ch.legend.font.size = Pt(9)
        return ch

    def source(self, text):
        """Grey source / method line at the foot of the page."""
        self.text(0.60, 7.60, 10.49, 0.44, text, size=9, color=GREY)


def style_chart(ch, number_format='0"%"'):
    """Nunito Sans 11 pt, light gridlines on the value axis only, no frame."""
    ch.has_title = False
    ch.font.name = BODY
    ch.font.size = Pt(11)
    ch.font.color.rgb = _rgb(INK2)
    try:
        va = ch.value_axis
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = _rgb(GRID)
        va.major_gridlines.format.line.width = Pt(0.75)
        va.format.line.fill.background()
        va.tick_labels.number_format = number_format
        va.tick_labels.number_format_is_linked = False
        ca = ch.category_axis
        ca.format.line.color.rgb = _rgb(RULE)
        ca.has_major_gridlines = False
    except (ValueError, AttributeError):
        pass
    cs = ch._chartSpace
    rc = cs.find(qn("c:roundedCorners"))
    if rc is None:
        rc = etree.SubElement(cs, qn("c:roundedCorners"))
        cs.remove(rc); cs.insert(0, rc)
    rc.set("val", "0")
    sp = cs.find(qn("c:spPr"))
    if sp is None:
        sp = etree.SubElement(cs, qn("c:spPr"))
        txpr = cs.find(qn("c:txPr"))
        if txpr is not None:
            cs.remove(sp); txpr.addprevious(sp)
    for el in list(sp):
        sp.remove(el)
    etree.SubElement(sp, qn("a:noFill"))
    ln = etree.SubElement(sp, qn("a:ln")); etree.SubElement(ln, qn("a:noFill"))


class Deck:
    """The advanced template: cover, content pages ('Title' layout), then the
    template's Important Information and closing pages, which stay last."""

    def __init__(self, template: str = TEMPLATE):
        self.p = Presentation(template)
        self.layouts = {l.name: l for l in self.p.slide_layouts}
        self._closing = list(self.p.slides._sldIdLst)[1:]  # disclaimer, final page
        self._cover = self.p.slides[0]
        self.n_content = 0

    def cover(self, title, kicker, picture=None):
        for ph in self._cover.placeholders:
            idx = ph.placeholder_format.idx
            if idx == 0:
                ph.text = title
            elif ph.has_text_frame:
                ph.text = kicker
        if picture:  # replace the cover photo, keeping its frame
            pic = [s for s in self._cover.shapes if s.shape_type == 13 or "Picture" in s.name][0]
            rid = pic._element.blipFill.blip.rEmbed
            _, new = self._cover.part.get_or_add_image_part(picture)
            pic._element.blipFill.blip.set(qn("r:embed"), new)
        return Slide(self, self._cover)

    def drop_cover(self):
        lst = self.p.slides._sldIdLst
        first = list(lst)[0]
        self.p.part.drop_rel(first.get(qn("r:id")))
        lst.remove(first)

    def slide(self, title, subtitle, layout="Title"):
        s = self.p.slides.add_slide(self.layouts[layout])
        for ph in s.placeholders:
            idx = ph.placeholder_format.idx
            if idx == 0:
                ph.text = title
                bp = ph.text_frame._txBody.bodyPr
                for k, v in (("lIns", "0"), ("tIns", "0"), ("rIns", "0"), ("bIns", "0"),
                             ("anchor", "b"), ("wrap", "square")):
                    bp.set(k, v)
                for el in list(bp):
                    bp.remove(el)
                etree.SubElement(bp, qn("a:noAutofit"))
                for r in ph.text_frame.paragraphs[0].runs:
                    r.font.bold = False  # headline is regular weight, bottom-anchored
            elif ph.has_text_frame:
                ph.text = subtitle
                for r in ph.text_frame.paragraphs[0].runs:
                    r.font.name = SEMI; r.font.size = Pt(13); r.font.color.rgb = _rgb(INK2)
        # keep the closing pages last
        lst = self.p.slides._sldIdLst
        new = list(lst)[-1]
        lst.remove(new)
        self._closing[0].addprevious(new) if self._closing else lst.append(new)
        self.n_content += 1
        return Slide(self, s)

    def drop_closing(self):
        """For internal notes: no Important Information / closing page."""
        lst = self.p.slides._sldIdLst
        for el in self._closing:
            self.p.part.drop_rel(el.get(qn("r:id")))
            lst.remove(el)
        self._closing = []

    def save(self, path):
        self.p.save(path)
        return path
