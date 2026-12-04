"""French, anonymised (Prince / Princesse) year-end review built on the portfolio-management team's Syz report.
Usage: python3 build_fr.py <team_report.pptx> <out.pptx>
Team charts (linked Excel images, English) are rebuilt as native French charts from the reports' figures.
"""
import sys, os, re, io, zipfile
from copy import deepcopy
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION, XL_TICK_MARK

SRC, OUT = sys.argv[1], sys.argv[2]
HERE = os.path.dirname(os.path.abspath(__file__))
NAVY = RGBColor(0x20, 0x29, 0x45); MUTED = RGBColor(0x5A, 0x64, 0x7A)
AMBER = RGBColor(0xF5, 0xA2, 0x1B); LAMBER = RGBColor(0xFB, 0xD3, 0x8C)
CARD = RGBColor(0xF4, 0xF5, 0xF7); CALL = RGBColor(0xFE, 0xF3, 0xE2)
RED = RGBColor(0xC0, 0x4B, 0x2B); GREEN = RGBColor(0x2E, 0x8B, 0x6A)
SLATE = RGBColor(0x4B, 0x5F, 0x80); TEAL = RGBColor(0x3B, 0xAF, 0x90); LTEAL = RGBColor(0xB5, 0xE3, 0xD5)
GREY = RGBColor(0xB8, 0xBE, 0xCC); WHITE = RGBColor(255, 255, 255); LINE = RGBColor(0xD5, 0xD9, 0xE0)
NB = " "

def pct(v, d=1, sign=False):
    s = f"{abs(v):.{d}f}".replace(".", ",")
    return ("−" if v < 0 else ("+" if sign and v > 0 else "")) + s + NB + "%"
def num(n):
    s = "{:,.0f}".format(abs(n)).replace(",", "'")
    return ("−" if n < 0 else "") + s

prs = Presentation(SRC)
LAY = {l.name: l for l in prs.slide_layouts}
orig = list(prs.slides)
cover, agenda1, guide, agenda2, markets, ptf, contrib, agenda3, alloc, bonds, eqsec, eqgeo, agenda4, macro, views, discl, final = orig

# ---------------- helpers ----------------
def rect(s, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE, line=None, dash=False):
    r = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if color is None: r.fill.background()
    else: r.fill.solid(); r.fill.fore_color.rgb = color
    if line is None: r.line.fill.background()
    else:
        r.line.color.rgb = line; r.line.width = Pt(1.25)
        if dash: r.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    r.shadow.inherit = False
    return r

def text(s, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT):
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

def card(s, x, y, w, h): rect(s, x, y, w, h, CARD); rect(s, x, y, w, 0.05, AMBER)
def callout(s, x, y, w, h, fill=CALL): rect(s, x, y, w, h, fill); rect(s, x, y, 0.05, h, AMBER)
def label(t): return (t.upper(), {"size": 10, "bold": True, "color": AMBER, "space": 4})
def foot(s, t, y=7.62): text(s, 0.73, y, 10.28, 0.3, [(t, {"size": 9.5, "italic": True, "color": MUTED})])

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

def table(s, x, y, w, colw, rows, size=11, rowh=0.36, bold_last=False, aligns=None):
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
                c.fill.fore_color.rgb = NAVY; f.bold = True; f.color.rgb = WHITE
            else:
                last = bold_last and i == len(rows) - 1
                c.fill.fore_color.rgb = CARD if last else (opts.get("fill") or WHITE)
                f.bold = last or opts.get("bold", False); f.color.rgb = opts.get("color", NAVY)
    return gt

def notes(s, t): s.notes_slide.notes_text_frame.text = t

def hbar(s, x, y, w, h, cats, series, colors, fmt=pct, gap=55, overlap=0, point_colors=None, legend=False, vmin=None, vmax=None, size=10):
    cd = CategoryChartData(); cd.categories = cats
    for name, vals in series: cd.add_series(name, vals)
    if legend:
        lx = x + w - 0.1 - 1.75 * len(series)
        for (nm, _), col in zip(series, colors):
            rect(s, lx, y + 0.06, 0.16, 0.16, col); text(s, lx + 0.24, y, 1.45, 0.28, [(nm, {'size': size})]); lx += 1.75
        y += 0.3; h -= 0.3
    ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), cd).chart
    ch.has_title = False; ch.font.size = Pt(size); ch.font.color.rgb = NAVY; ch.has_legend = False
    pl = ch.plots[0]; pl.gap_width = gap; pl.overlap = overlap
    for si, (ser, col) in enumerate(zip(ch.series, colors)):
        ser.format.fill.solid(); ser.format.fill.fore_color.rgb = col; ser.invert_if_negative = False
        for pi, v in enumerate(series[si][1]):
            pt = ser.points[pi]
            if point_colors and si == 0 and point_colors[pi] is not None:
                pt.format.fill.solid(); pt.format.fill.fore_color.rgb = point_colors[pi]
            dl = pt.data_label; dl.has_text_frame = True; dl.text_frame.text = fmt(v); dl.position = XL_LABEL_POSITION.OUTSIDE_END
            rf = dl.text_frame.paragraphs[0].runs[0].font; rf.size = Pt(size - 1); rf.color.rgb = NAVY
    ca = ch.category_axis; ca.reverse_order = True; ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    ca.format.line.color.rgb = LINE; ca.major_tick_mark = XL_TICK_MARK.NONE; ca.tick_labels.font.size = Pt(size)
    va = ch.value_axis; va.visible = False; va.has_major_gridlines = False
    if vmin is not None: va.minimum_scale = vmin
    if vmax is not None: va.maximum_scale = vmax
    return ch

def shp(sl, name):
    def walk(shapes):
        for sh in shapes:
            if sh.name == name: return sh
            if sh.shape_type == 6:
                r = walk(sh.shapes)
                if r: return r
    return walk(sl.shapes)

def set_para(para, texts, size=None):
    runs = para.runs
    for i, t in enumerate(texts):
        runs[i].text = t
        if size: runs[i].font.size = Pt(size)
    for r in runs[len(texts):]: r._r.getparent().remove(r._r)

def set_shape(sl, name, paras, size=None):
    tf = shp(sl, name).text_frame
    for i, texts in enumerate(paras):
        if texts is None: continue
        set_para(tf.paragraphs[i], texts if isinstance(texts, list) else [texts], size)

def remove(sh): sh._element.getparent().remove(sh._element)
def drop_ole(sl):
    for sh in list(sl.shapes):
        if sh.shape_type in (7, 10) or (sh.shape_type == 3 and False): remove(sh)
    for gf in sl.shapes._spTree.xpath(".//p:graphicFrame"):
        if gf.xpath(".//*[local-name()='oleObj']"): gf.getparent().remove(gf)

# ---------------- data ----------------
P = dict(v0=6654540, v1=6515036, res=-139503, tw=-2.10, inc=102998, liq=95685 + 200000, dist=250000, ref=7000000)   # Prince
Q = dict(v0=4469985, v1=4375979, res=-94006, tw=-2.10, inc=69433, liq=73408 + 120000, dist=150000, ref=4500000)    # Princesse

# ================= team slides, translated =================
for sh in cover.shapes:
    if not sh.has_text_frame: continue
    t = sh.text_frame.text.strip()
    if t == "Performance report": set_para(sh.text_frame.paragraphs[0], ["Revue de fin d'année 2026"])
    if t == "Discretionary Balanced USD": set_para(sh.text_frame.paragraphs[0], ["Prince & Princesse  |  Mandat discrétionnaire Équilibré USD"])

AG = {"Investment Guidelines": "Directives d'investissement", "Performance & AUM": "Performance et actifs",
      "Portfolio Allocation": "Allocation du portefeuille", "Outlook": "Perspectives"}
for a in (agenda1, agenda2, agenda3, agenda4):
    for sh in a.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip() in AG:
            set_para(sh.text_frame.paragraphs[0], [AG[sh.text_frame.text.strip()]])

# Strategy and guidelines
guide.shapes.title.text = "Stratégie et directives"
set_shape(guide, "Espace réservé du contenu 3", [
    "L'objectif est d'équilibrer la préservation du capital et la génération de revenus.",
    "L'investisseur accepte des variations négatives du capital.",
    "Le portefeuille est investi en actions et en obligations, complétées par des placements alternatifs.",
    "Cette catégorie correspond à une tolérance moyenne au risque et à la volatilité."])
set_shape(guide, "Espace réservé du texte 4", ["Portefeuille : Équilibré"])
for n, t in {"TextBox 52": "OBLIGATIONS", "TextBox 55": "CONSERVATEUR", "TextBox 57": "MODÉRÉ", "TextBox 59": "CROISSANCE",
             "TextBox 61": "ACTIONS", "TextBox 63": "ÉQUILIBRÉ", "Rectangle 64": "RENDEMENT", "Rectangle 65": "VOLATILITÉ"}.items():
    set_shape(guide, n, [t])
TBL = {"Strategy": "Stratégie", "Balanced": "Équilibrée", "Risk Profile": "Profil de risque", "Medium": "Moyen", "Reference Currency": "Monnaie de référence",
       "Constraints": "Contraintes", "Duration Max 4 years": "Duration max. 4 ans", "Cash": "Liquidités", "0% to 45%": "0 % à 45 %",
       "Bonds": "Obligations", "25% to 50%": "25 % à 50 %", "Equities": "Actions", "25% to 60%": "25 % à 60 %",
       "Other Investments": "Autres placements", "0% to 20%": "0 % à 20 %", "Commodities": "Matières premières", "0% to 10%": "0 % à 10 %"}
for sh in guide.shapes:
    if sh.has_table:
        for row in sh.table.rows:
            for c in row.cells:
                for para in c.text_frame.paragraphs:
                    t = "".join(r.text for r in para.runs).strip()
                    if t in TBL: set_para(para, [TBL[t]])

# Markets
markets.shapes.title.text = "Les marchés en octobre et novembre 2026"
set_shape(markets, "TextBox 2", ["Deux mois difficiles pour les actions, sous l'effet des doutes sur l'intelligence artificielle. Les obligations et le dollar ont joué leur rôle de valeurs refuges."])
for n, a, b, c in [("TextBox 5", "−3,9" + NB + "%", "Actions US (S&P 500)", "Pire période depuis le printemps 2025"),
                   ("TextBox 8", "−8,8" + NB + "%", "Tech US (Nasdaq)", "Doutes sur les dépenses en IA"),
                   ("TextBox 11", "+2,5" + NB + "%", "Emprunts d'État US", "Recherche de sécurité"),
                   ("TextBox 14", "−12,8" + NB + "%", "Or", "Trois mois de baisse"),
                   ("TextBox 17", "+2,9" + NB + "%", "Dollar US", "En hausse face à toutes les grandes devises")]:
    set_shape(markets, n, [[a], [b], [c]])
set_shape(markets, "TextBox 18", ["Performances totales en octobre et novembre 2026, en monnaie locale. Source : Bloomberg."])
set_shape(markets, "TextBox 19", ["CE QUI S'EST PASSÉ"])
set_shape(markets, "TextBox 21", ["La technologie a mené la baisse", "Les investisseurs se sont demandé si les sommes investies dans l'IA seront rentables. La baisse s'est étendue à tout le marché en novembre, avant un fort rebond la dernière semaine."])
set_shape(markets, "TextBox 23", ["Les obligations ont amorti le choc", "Quand les actions ont reculé, les capitaux se sont tournés vers les emprunts d'État, qui ont progressé. L'économie est restée solide : emploi dynamique, inflation encore un peu trop élevée."])
set_shape(markets, "TextBox 25", ["Pétrole en baisse, dollar en hausse", "Le pétrole a fortement reculé en novembre, l'escalade redoutée au Moyen-Orient n'ayant pas eu lieu. Le dollar s'est apprécié face à toutes les grandes devises."])
set_shape(markets, "TextBox 28", ["CE QUE CELA SIGNIFIE POUR VOUS", "C'est pour ces périodes que votre portefeuille est équilibré.",
    "Les actions apportent la croissance dans la durée mais peuvent baisser vite. Les obligations et la fermeté du dollar ont compensé une partie de la baisse, et les obligations offrent désormais un revenu attrayant.",
    "Les fluctuations créent aussi des opportunités d'achat, que nous avons saisies en investissant votre portefeuille par étapes."])

# Valuation and results (team slide 6: picture replaced by a native French table for both portfolios)
ptf.shapes.title.text = "Évaluation et résultats au 30.11.2026"
for sh in list(ptf.shapes):
    if sh.shape_type == 13: remove(sh)
rows = [["USD", "Prince", "Princesse", "Total"],
        [("Valeur au 30.11.2026", {"bold": True}), (num(P["v1"]), {"bold": True}), (num(Q["v1"]), {"bold": True}), (num(P["v1"] + Q["v1"]), {"bold": True})],
        ["Total des dépôts", "–", "–", "–"],
        ["Total des retraits", "–", "–", "–"],
        ["Résultat net de la période", num(P["res"]), num(Q["res"]), num(P["res"] + Q["res"])],
        [("Valeur au 01.10.2026", {"bold": True}), (num(P["v0"]), {"bold": True}), (num(Q["v0"]), {"bold": True}), (num(P["v0"] + Q["v0"]), {"bold": True})],
        ["Capital moyen investi", num(P["v0"]), num(Q["v0"]), num(P["v0"] + Q["v0"])],
        [("Performance de la période (TW)", {"bold": True}), (pct(P["tw"], 2), {"bold": True}), (pct(Q["tw"], 2), {"bold": True}), (pct(-2.10, 2), {"bold": True})],
        ["Revenu contractuel annuel", num(P["inc"]), num(Q["inc"]), num(P["inc"] + Q["inc"])]]
table(ptf, 0.73, 2.2, 6.1, [2.65, 1.15, 1.15, 1.15], rows, size=11.5, rowh=0.42)
text(ptf, 7.2, 2.2, 3.8, 0.35, [("Performance mensuelle (TW)", {"size": 13, "bold": True})])
im = Image.open(os.path.join(HERE, "mimg", "prince_report.png")).convert("RGB").crop((722, 292, 1316, 622))
buf = io.BytesIO(); im.save(buf, "PNG"); buf.seek(0)
ptf.shapes.add_picture(buf, Inches(7.2), Inches(2.62), width=Inches(3.8))
text(ptf, 7.2, 4.85, 3.8, 0.8, [("Graphique de l'équipe de gestion : octobre puis novembre 2026. Profil identique pour les deux portefeuilles.", {"size": 10, "italic": True, "color": MUTED})])
callout(ptf, 0.73, 6.25, 10.28, 1.15)
text(ptf, 1.0, 6.38, 9.8, 0.95, [label("À retenir"),
     [("Aucun dépôt ni retrait sur la période : le résultat net reflète uniquement les marchés. Les deux portefeuilles affichent la même performance, −2,10" + NB + "%, contre −3,9" + NB + "% pour le S&P 500.", {"size": 12})]])

# Contributions
contrib.shapes.title.text = "Contributions au 30.11.2026"
set_shape(contrib, "Espace réservé du texte 2", ["Contribution à la performance, en monnaie locale"])
drop_ole(contrib)
set_shape(contrib, "TextBox 9", ["Investir par étapes a été utile",
    "Nous avons investi en plusieurs tranches, de fin septembre à mi-novembre. Une partie des fonds était encore en liquidités pendant les baisses d'octobre et de novembre, et les achats suivants ont été faits à des prix plus bas, ce qui a limité le recul par rapport à un investissement en une fois."])
for n in ("Rectangle 5", "Rectangle 7"): shp(contrib, n).height = Inches(1.95)
shp(contrib, "TextBox 9").height = Inches(1.7)
cats = ["Total", "Change", "Liquidités", "Obligations", "Actions", "Matières premières", "Autres placements"]
vals = [-2.1, -0.1, 0.0, 0.5, -1.8, -0.5, -0.1]
hbar(contrib, 0.73, 2.5, 5.7, 4.9, cats, [("Contribution", vals)], [SLATE], point_colors=[AMBER] + [None] * 6, vmin=-3.0, vmax=1.5, size=11)
card(contrib, 6.71, 3.6, 4.76, 2.6)
text(contrib, 6.95, 3.8, 4.3, 2.3, [label("Lecture"),
     [("Les obligations ont ajouté 0,5 point ; les actions ont retiré 1,8 point et les matières premières 0,5 point.", {"size": 11.5, "space": 6})],
     [("Contributions identiques pour Prince et Princesse.", {"size": 11.5, "color": MUTED})]])

# Asset allocation
alloc.shapes.title.text = "Allocation d'actifs"
for sh in list(alloc.shapes):
    if sh.name.startswith("Symph_"): remove(sh)
drop_ole(alloc)
text(alloc, 0.73, 2.1, 5.6, 0.35, [("Par classe d'actifs", {"size": 13, "bold": True})])
hbar(alloc, 0.73, 2.4, 5.6, 4.7, ["Liquidités", "Obligations", "Actions", "Matières premières", "Autres placements"],
     [("Prince", [4.5, 35.5, 48.5, 3.6, 7.8]), ("Princesse", [4.4, 35.5, 48.4, 3.6, 8.1])], [SLATE, AMBER], legend=True, vmin=0, vmax=60, gap=45)
text(alloc, 6.75, 2.1, 4.25, 0.35, [("Par devise (les deux portefeuilles)", {"size": 13, "bold": True})])
hbar(alloc, 6.75, 2.4, 4.25, 4.7, ["USD", "EUR", "JPY", "CHF", "GBP"], [("Devise", [93.0, 1.9, 1.9, 1.7, 1.5])], [SLATE], vmin=0, vmax=110)
foot(alloc, "Autres placements = les quatre produits structurés (autocallables sur paniers d'actions). Source : rapports de performance au 30.11.2026.", 7.3)

# Bonds
bonds.shapes.title.text = "Allocation obligataire"
drop_ole(bonds)
for sh in list(bonds.shapes):
    if sh.has_text_frame and "Yield-to-Maturity" in sh.text_frame.text: remove(sh)
for i, (ttl, c, v) in enumerate([
        ("Par pays", ["Amérique du Nord", "Europe", "Mondial"], [74.5, 22.4, 3.1]),
        ("Par échéance", ["0–3 ans", "3–5 ans", "5–7 ans", "7–10 ans", "10 ans et plus"], [43.4, 53.8, 1.1, 1.5, 0.2]),
        ("Par notation", ["AAA", "AA", "A", "BBB", "BB", "B", "CCC", "Non noté"], [0.2, 18.7, 26.3, 16.8, 20.9, 8.2, 1.1, 7.9])]):
    x = 0.73 + i * 3.47
    text(bonds, x, 2.1, 3.3, 0.35, [(ttl, {"size": 13, "bold": True})])
    hbar(bonds, x, 2.4, 3.3, 3.6, c, [(ttl, v)], [[TEAL, AMBER, SLATE][i]], vmin=0, vmax=100)
for i, (big, lab) in enumerate([("6,1" + NB + "% | 6,2" + NB + "%", "Rendement à l'échéance (Prince | Princesse)"), ("2,7 ans", "Duration (les deux portefeuilles)")]):
    x = 0.73 + i * 3.47
    card(bonds, x, 6.2, 3.3, 1.05)
    text(bonds, x + 0.2, 6.33, 2.9, 0.85, [[(big, {"size": 18, "bold": True})], [(lab, {"size": 10.5, "color": MUTED})]])
text(bonds, 7.67, 6.2, 3.34, 1.05, [("Graphiques : Princesse. Prince est identique à 0,1 point près (0–3 ans 43,5" + NB + "%, 3–5 ans 53,7" + NB + "% ; AA 18,8" + NB + "%, B 8,1" + NB + "%, non noté 7,8" + NB + "%).", {"size": 9.5, "italic": True, "color": MUTED})], anchor=MSO_ANCHOR.MIDDLE)

# Equity sectors / geography
SEC = ["Immobilier", "Services aux collectivités", "Services de communication", "Matériaux", "Technologies de l'information", "Industrie",
       "Santé", "Finance", "Énergie", "Consommation de base", "Consommation discrétionnaire"]
eqsec.shapes.title.text = "Allocation sectorielle des actions"
for sh in eqsec.placeholders:
    if sh.placeholder_format.idx == 14:
        sh.text = "La sous-pondération de la technologie par rapport au MSCI AC World (23" + NB + "% contre 31" + NB + "%) a limité l'impact de la correction liée à l'IA"
drop_ole(eqsec)
hbar(eqsec, 0.73, 2.25, 10.28, 5.35, SEC, [("Portefeuille", [1.5, 3.0, 8.9, 6.5, 23.2, 8.1, 10.7, 19.6, 2.7, 5.5, 10.2]),
     ("MSCI AC World", [1.5, 2.4, 7.8, 3.5, 31.3, 10.2, 8.8, 16.4, 4.3, 4.9, 8.5])], [SLATE, AMBER], legend=True, vmin=0, vmax=36, gap=40, size=10)
foot(eqsec, "Portefeuille : valeurs de Princesse. Prince est identique à 0,1 point près (matériaux 6,4" + NB + "%).", 7.7)
eqgeo.shapes.title.text = "Allocation géographique des actions"
drop_ole(eqgeo)
text(eqgeo, 0.73, 1.85, 10.28, 0.35, [("Surpondération de l'Amérique du Nord et de la Suisse, en ligne sur les marchés émergents", {"size": 13, "color": MUTED})])
hbar(eqgeo, 0.73, 2.3, 10.28, 5.3, ["Marchés émergents", "Pacifique", "Europe", "Suisse", "Amérique du Nord"],
     [("Portefeuille", [9.6, 6.1, 6.3, 4.4, 73.7]), ("MSCI AC World", [9.1, 6.5, 8.1, 2.0, 67.3])], [SLATE, AMBER], legend=True, vmin=0, vmax=85, gap=50, size=11)
foot(eqgeo, "Portefeuille : valeurs de Princesse. Prince est identique à 0,1 point près (Pacifique 6,0" + NB + "%).", 7.7)

# Macro (3 columns)
macro.shapes.title.text = "Croissance et inflation devraient ralentir : croissance encore solide, inflation encore élevée au T1 2027"
set_shape(macro, "TextBox 4", ["Croissance"]); set_shape(macro, "TextBox 8", ["Banques centrales"]); set_shape(macro, "TextBox 11", ["Politique"])
for n_, w_ in (("TextBox 4", 2.1), ("TextBox 8", 2.4), ("TextBox 11", 2.0)):
    b_ = shp(macro, n_); b_.width = Inches(w_); b_.text_frame.word_wrap = False
set_shape(macro, "Content Placeholder 5", [
    "Sans solution au conflit au Moyen-Orient, les prix de l'énergie ont tout de même reculé grâce à une offre accrue et à des craintes sur la croissance. Cela devrait soutenir l'activité plus tard en 2027, mais les hausses de taux et l'effet retardé des prix de l'énergie la freineront d'abord début 2027.",
    "Après la hausse des prix et des taux en 2026, nous attendons une modération de la consommation et de la demande, qui devrait atténuer l'inflation et contenir les effets de second tour en 2027.",
    "En 2027, le soutien budgétaire s'atténue aux États-Unis, mais l'investissement des entreprises et les dépenses publiques hors des États-Unis devraient limiter l'impact des prix et des taux élevés."], size=10.5)
set_shape(macro, "Content Placeholder 6", [
    "Malgré un contexte géopolitique volatil, les prix de l'énergie se sont détendus, mais les prix hors énergie montrent des pressions persistantes, à rebours de la baisse de l'été.",
    "Face au risque d'effets de second tour, avec des produits pétroliers raffinés encore chers, la Fed, la BCE et la BoJ ont relevé leurs taux en septembre et prévoient de poursuivre leur cycle de hausse.",
    "Même avec une modération des prix de l'énergie en 2027, nous attendons encore deux hausses de la Fed, de la BCE, de la BoJ et de la BoE d'ici l'été prochain, et une hausse de la BNS. Pas de cycle agressif à ce stade."], size=10.5)
set_shape(macro, "Content Placeholder 1", [
    "La crise au Moyen-Orient semble s'être un peu apaisée, mais l'incertitude géopolitique reste élevée. Les parties ont intérêt à trouver un accord dans les prochains mois, ce qui modérerait les prix de l'énergie.",
    "Hors choc énergétique, la politique budgétaire américaine soutiendra moins la croissance en 2027 qu'en 2026, sauf changement venu du nouveau Congrès. Nous attendons un soutien budgétaire en Chine et en Europe, où certains gouvernements amortissent la hausse des prix de l'énergie.",
    "La crise au Moyen-Orient, les droits de douane américains et les mesures de rétorsion pèsent toujours sur le commerce mondial, mais bien moins qu'au 1er semestre 2026 ou en 2025."], size=10.5)

# Investment views (3 columns)
views.shapes.title.text = "Nos convictions d'investissement actuelles"
set_shape(views, "Content Placeholder 2", [["ACTIONS"],
    "Exposition neutre aux actions : bénéfices solides et marges records d'un côté, taux réels élevés et tensions croissantes sur le crédit de l'autre.",
    "Fondamentaux favorables : croissance attendue des bénéfices 2026 relevée à 34,8" + NB + "% (États-Unis) et 24,1" + NB + "% (Europe), et 2027 aussi (16,3" + NB + "% et 8,4" + NB + "%). Révisions post-correction à surveiller.",
    "Valorisations devenues favorables : P/E prévisionnel du S&P 500 ramené à 16,5x, contre plus de 22x il y a un an ; Europe, Japon et émergents à leur moyenne ou en dessous. Une revalorisation pourrait suivre un assouplissement monétaire ou des retours suffisants sur l'IA.",
    "Principaux risques : crédit et financement. Bilans solides, tensions concentrées sur les émetteurs les plus fragiles. À surveiller : spreads de crédit et capacité des hyperscalers à financer l'IA par leurs flux d'exploitation."], size=10)
set_shape(views, "Content Placeholder 3", [["OBLIGATIONS"],
    ["Emprunts d'État :", " ", "la hausse des rendements a restauré de la valeur et les marchés obligataires ont progressé lors de la correction, confirmant leur rôle de refuge. Vue neutre."],
    ["Nous évitons toujours la dette publique française et restons prudents sur les pays à dynamique de dette défavorable ou dont la banque centrale semble peu déterminée face à l'inflation."],
    [" ", "Entreprises : ", "rendements attrayants et scénario constructif, mais spreads serrés et faible marge de sécurité. Vue neutre, préférence nette pour les échéances courtes, surtout en haut rendement."],
    ["Marchés émergents", " : ", "nous privilégions les échéances courtes et moyennes d'émetteurs sélectionnés aux fondamentaux solides."]], size=10)
set_shape(views, "Content Placeholder 4", [["DEVISES & MATIÈRES PREMIÈRES"],
    "Les hausses de taux attendues de la Fed, l'écart de taux favorable aux États-Unis et la recherche de sécurité (Moyen-Orient, phases de « risk off ») soutiennent une vue positive sur l'USD.",
    "Toutes les devises (EUR, CHF, GBP, émergentes) restent sous-pondérées face au dollar.",
    "À moyen terme, l'USD reste selon nous dans une tendance baissière pour des raisons structurelles.",
    "Désescalade au Moyen-Orient, vue négative sur l'énergie en 2027, perspectives plus faibles pour les métaux industriels : nous avons ramené les matières premières à neutre.",
    "L'or reste surpondéré, l'une de nos couvertures préférées contre la dépréciation monétaire. À court terme, la hausse des rendements américains augmente le coût de sa détention."], size=10)

# ================= new slides (French) =================
km = new_slide("Deux mois après le lancement : le capital a suivi les marchés, les revenus continuent d'arriver")
text(km, 0.73, 2.0, 10.28, 0.5, [("Une période courte pour un portefeuille de revenu à long terme : la baisse vient des marchés actions, les coupons n'en dépendent pas.", {"size": 13, "color": MUTED})])
for i, (big, col, lab, body) in enumerate([
        (pct(-2.1), RED, "Capital, 1er oct. – 30 nov.", "Performance de chaque portefeuille, contre −3,9" + NB + "% pour le S&P 500 et −8,8" + NB + "% pour le Nasdaq. Actions −1,8 pt, obligations +0,5 pt. Pertes non réalisées : rien n'a été vendu."),
        ("USD 200'000", GREEN, "Prochaine distribution semestrielle", "Prince 125'000, Princesse 75'000 : déjà couverte par les liquidités mises de côté. Les coupons seuls rapportent USD 172'000 par an sur un objectif de 400'000."),
        ("6,1–6,2" + NB + "%", NAVY, "Rendement obligataire à l'échéance", "Pour une duration de 2,7 ans, bien en deçà de la limite de 4 ans. Actions sous-pondérées en technologie et investies par étapes.")]):
    x = 0.73 + i * 3.47
    card(km, x, 2.7, 3.3, 2.4)
    text(km, x + 0.2, 2.9, 2.9, 2.1, [[(big, {"size": 24, "bold": True, "color": col})], [(lab, {"size": 13, "bold": True, "space": 6})], [(body, {"size": 11.5, "color": MUTED})]])
callout(km, 0.73, 5.4, 10.28, 1.6)
text(km, 1.0, 5.58, 9.8, 1.3, [label("Ce que cela signifie pour vous"), [("Aucun changement proposé.", {"size": 15, "bold": True, "space": 4})],
     [("Le portefeuille respecte ses directives, ses revenus sont contractuels et notre scénario central 2027 (« Modération ») plaide pour rester investi. Les fluctuations à court terme sont le prix de la croissance à long terme qu'apporte la poche actions.", {"size": 12, "color": MUTED})]])

gl = new_slide("Votre portefeuille respecte ses directives", "Allocation effective par rapport aux fourchettes du mandat Équilibré USD")
ok = ("Respecté", {"color": GREEN, "bold": True})
rows = [["Classe d'actifs", "Fourchette", "Prince", "Princesse", "Statut"],
        ["Liquidités", "0–45" + NB + "%", pct(4.5), pct(4.4), ok], ["Obligations", "25–50" + NB + "%", pct(35.5), pct(35.5), ok],
        ["Actions", "25–60" + NB + "%", pct(48.5), pct(48.4), ok], ["Autres placements", "0–20" + NB + "%", pct(7.8), pct(8.1), ok],
        ["Matières premières", "0–10" + NB + "%", pct(3.6), pct(3.6), ok], ["Duration obligataire", "max. 4 ans", "2,7 ans", "2,7 ans", ok]]
table(gl, 0.73, 2.55, 6.3, [1.95, 1.25, 0.95, 1.05, 1.1], rows, size=12, rowh=0.46)
callout(gl, 7.3, 2.55, 3.71, 3.22)
text(gl, 7.55, 2.73, 3.3, 2.95, [label("Équilibre capital et revenus"),
     [("La moitié du portefeuille est investie en actifs de revenu : obligations, produits structurés et dépôts.", {"size": 12, "space": 6})],
     [("L'autre moitié, en actions, est le moteur de croissance qui protège le capital contre l'inflation dans la durée.", {"size": 12, "color": MUTED})]])
foot(gl, "Autres placements = les quatre produits structurés (autocallables sur paniers d'actions). Source : rapports de performance au 30.11.2026.", 6.1)

dist = new_slide("Votre objectif de distribution : USD 400'000 par an, versés chaque semestre", "Distribution nette en espèces convenue pour chaque compte")
rows = [["USD", "Prince", "Princesse", "Total"],
        ["Capital de référence", "7'000'000", "4'500'000", "11'500'000"],
        ["Distribution nette annuelle", "250'000", "150'000", "400'000"],
        [("Versement semestriel", {"bold": True}), ("125'000", {"bold": True}), ("75'000", {"bold": True}), ("200'000", {"bold": True})],
        ["Rendement net cible", "3,57" + NB + "%", "3,33" + NB + "%", "3,48" + NB + "%"],
        ["Rendement brut cible", "4,57" + NB + "%", "4,33" + NB + "%", "4,48" + NB + "%"]]
table(dist, 0.73, 2.55, 6.4, [2.5, 1.3, 1.3, 1.3], rows, size=12, rowh=0.45)
callout(dist, 7.45, 2.55, 3.56, 2.7)
text(dist, 7.7, 2.72, 3.15, 2.45, [label("Rapporté à la valeur actuelle"),
     [("3,84" + NB + "% pour Prince, 3,43" + NB + "% pour Princesse", {"size": 13, "bold": True, "space": 6})],
     [("Les valeurs au 30.11.2026 étant inférieures au capital de référence, la distribution pèse un peu plus que le rendement net cible.", {"size": 11.5, "color": MUTED})]])
card(dist, 0.73, 5.65, 5.0, 1.35)
text(dist, 0.95, 5.82, 4.6, 1.1, [label("Financée par les coupons"),
     [("Environ USD 51'000 (Prince) et 35'000 (Princesse) de coupons contractuels par semestre : 41" + NB + "% et 46" + NB + "% de chaque versement.", {"size": 11.5, "color": MUTED})]])
card(dist, 6.01, 5.65, 5.0, 1.35)
text(dist, 6.23, 5.82, 4.6, 1.1, [label("Et par le rendement total"),
     [("Le solde vient des dividendes et de la progression du portefeuille : le rendement brut cible (4,48" + NB + "%) est fixé un point au-dessus de la distribution nette.", {"size": 11.5, "color": MUTED})]])
notes(dist, "Objectifs de distribution convenus avec le client (capital de référence USD 7,0 mio / 4,5 mio). Coupons par semestre = moitié du revenu contractuel annuel (export de dépôt) ; dividendes non inclus.")

# Reserve visual: what has been set aside for the distributions
rv = new_slide("Les distributions des 12 prochains mois sont déjà mises de côté", "Liquidités réservées (comptes courants et dépôt fiduciaire) et coupons attendus, en USD")
X0, W = 2.35, 8.4; SCALE = W / 400000
def seg(s, x, y, w, h, fill, txt, txt_col=NAVY, line=None, dash=False):
    rect(s, x, y, w, h, fill, line=line, dash=dash)
    text(s, x + 0.05, y, max(w - 0.1, 0.2), h, [[(t, {"size": 10, "bold": i == 0, "color": txt_col})] for i, t in enumerate(txt)], anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
for r, (name, d) in enumerate([("Prince", P), ("Princesse", Q)]):
    y = 3.0 + r * 1.8; h = 0.95; pay = d["dist"] / 2
    text(rv, 0.73, y, 1.55, h, [[(name, {"size": 15, "bold": True})], [("Objectif : " + num(d["dist"]) + " par an", {"size": 10, "color": MUTED})]], anchor=MSO_ANCHOR.MIDDLE)
    x = X0
    for k in range(2):
        w = pay * SCALE; seg(rv, x, y, w - 0.03, h, AMBER, [f"{k + 1}{'er' if k == 0 else 'e'} versement", num(pay)]); x += w
    rest = d["liq"] - 2 * pay; w = rest * SCALE
    seg(rv, x, y, w - 0.03, h, LAMBER, ["Marge", num(rest)]); x += w
    w = d["inc"] * SCALE
    seg(rv, x, y, w, h, LTEAL, ["Coupons attendus", "sur 12 mois", num(d["inc"])], line=TEAL, dash=True)
    xl = X0 + d["dist"] * SCALE
    ln = rv.shapes.add_connector(1, Inches(xl), Inches(y - 0.22), Inches(xl), Inches(y + h + 0.1)); ln.line.color.rgb = NAVY; ln.line.width = Pt(1.75)
    text(rv, xl - 1.2, y - 0.45, 2.4, 0.22, [("Besoin 12 mois : " + num(d["dist"]), {"size": 9.5, "bold": True})], align=PP_ALIGN.CENTER)
    text(rv, X0, y + h + 0.12, 8.4, 0.3, [("Liquidités mises de côté : " + num(d["liq"]) + " = " + f"{d['liq'] / pay:.1f}".replace(".", ",") + " versements semestriels", {"size": 10.5, "color": MUTED})])
# axis
ay = 6.65
rv.shapes.add_connector(1, Inches(X0), Inches(ay), Inches(X0 + W), Inches(ay)).line.color.rgb = LINE
for v in range(0, 400001, 100000):
    xx = X0 + v * SCALE
    rv.shapes.add_connector(1, Inches(xx), Inches(ay), Inches(xx), Inches(ay + 0.06)).line.color.rgb = LINE
    text(rv, xx - 0.5, ay + 0.08, 1.0, 0.2, [(num(v), {"size": 9, "color": MUTED})], align=PP_ALIGN.CENTER)
# legend
lx = 0.73; ly = 7.1
for fill, line, t in [(AMBER, None, "Liquidités affectées aux versements"), (LAMBER, None, "Marge de liquidités"), (LTEAL, TEAL, "Coupons attendus (non encore encaissés)")]:
    rect(rv, lx, ly + 0.04, 0.22, 0.16, fill, line=line, dash=line is not None)
    text(rv, lx + 0.3, ly, 3.0, 0.25, [(t, {"size": 10})]); lx += 3.25
foot(rv, "Liquidités au 30.11.2026. Coupons contractuels sur 12 mois (obligations, produits structurés, dépôt fiduciaire) ; coupons des produits structurés conditionnels ; dividendes non inclus.", 7.5)
notes(rv, "Lecture : les liquidités déjà sur les comptes couvrent les deux versements semestriels des 12 prochains mois (2,4 versements pour Prince, 2,6 pour Princesse). Les coupons reconstituent la réserve au fil de l'année.")

bw = new_slide("Meilleures et moins bonnes positions depuis le lancement", "Performance en USD sur la période de détention ; identique dans les deux portefeuilles")
hdr = ["Position", "Classe", "Perf."]
best = [["SPDR S&P US Dividend Aristocrats", "Actions", 10.4], ["Polar Capital Biotechnology", "Actions", 10.2], ["iShares Swiss Dividend", "Actions", 9.9], ["Amazon", "Actions", 3.9], ["4,4" + NB + "% Novartis 2031", "Obligations", 1.9]]
worst = [["iShares MSCI Global Semiconductors", "Actions", -25.8], ["Alphabet A", "Actions", -15.0], ["WisdomTree ETC métaux", "Mat. premières", -12.8], ["Microsoft", "Actions", -12.3], ["iShares MSCI EM IMI", "Actions", -10.8]]
text(bw, 0.73, 2.55, 5.0, 0.35, [("LES 5 MEILLEURES", {"size": 12, "bold": True, "color": GREEN})])
table(bw, 0.73, 2.92, 5.0, [2.85, 1.3, 0.85], [hdr] + [[a, b, (pct(c, 1, True), {"color": GREEN, "bold": True})] for a, b, c in best], size=11, rowh=0.4)
text(bw, 6.01, 2.55, 5.0, 0.35, [("LES 5 MOINS BONNES", {"size": 12, "bold": True, "color": RED})])
table(bw, 6.01, 2.92, 5.0, [2.85, 1.3, 0.85], [hdr] + [[a, b, (pct(c, 1, True), {"color": RED, "bold": True})] for a, b, c in worst], size=11, rowh=0.4)
bullet_rows(bw, 0.73, 5.65, 10.28, [
    ("Les valeurs de revenu et défensives en tête", "Les fonds de dividendes et la santé ont progressé pendant que la technologie reculait : c'est leur rôle dans un portefeuille de revenu."),
    ("Les pertes sont au cœur de la correction, pas propres au portefeuille", "Technologie liée à l'IA, marchés émergents et or (−12,8" + NB + "% sur la période, comme l'ETC métaux). Ces lignes sont petites : les cinq moins bonnes pèsent ensemble environ 7" + NB + "% du portefeuille.")], gap=1.0)

inc = new_slide("Revenus : les coupons financent déjà près de la moitié de la distribution", "Revenu contractuel annuel, en USD (coupons obligataires, coupons des produits structurés, intérêts fiduciaires)")
cd = CategoryChartData(); cd.categories = ["Prince", "Princesse", "Total"]
S = [("Obligations directes", (54334, 36361, 90695)), ("Produits structurés", (41964, 29052, 71016)), ("Dépôt fiduciaire", (6700, 4020, 10720))]
for n, v in S: cd.add_series(n, v)
ch = inc.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(0.73), Inches(2.5), Inches(5.6), Inches(5.0), cd).chart
ch.has_title = False; ch.font.size = Pt(10); ch.font.color.rgb = NAVY
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
for (n, v), ser, col in zip(S, ch.series, [SLATE, AMBER, TEAL]):
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = col
    for pi, val in enumerate(v):
        dl = ser.points[pi].data_label; dl.has_text_frame = True; dl.text_frame.text = num(val); dl.position = XL_LABEL_POSITION.CENTER
        f = dl.text_frame.paragraphs[0].runs[0].font; f.size = Pt(9.5); f.color.rgb = WHITE
ch.plots[0].gap_width = 70
va = ch.value_axis; va.visible = False; va.has_major_gridlines = False
ch.category_axis.format.line.color.rgb = LINE; ch.category_axis.major_tick_mark = XL_TICK_MARK.NONE
callout(inc, 6.6, 2.5, 4.41, 2.45)
text(inc, 6.85, 2.65, 4.0, 2.25, [label("Revenus et objectif de distribution"),
     [("Les coupons couvrent 41" + NB + "% (Prince) et 46" + NB + "% (Princesse) de la distribution nette", {"size": 13, "bold": True, "space": 6})],
     [("USD 172'431 par an pour un objectif de 400'000. Le solde vient des dividendes et du rendement total du portefeuille.", {"size": 11.5, "color": MUTED, "space": 6})],
     [("Aucun retrait sur octobre–novembre : les revenus encaissés sont restés sur les comptes.", {"size": 11.5})]])
bullet_rows(inc, 6.6, 5.15, 4.41, [
    ("Contractuels", "La correction de novembre n'a réduit aucun coupon."),
    ("En plus", "Les dividendes des fonds actions distribuants ne figurent pas dans le graphique."),
    ("Conditionnels", "Les coupons des produits structurés exigent que les actions sous-jacentes restent au-dessus des barrières ; les quatre sont à moins de 3,4" + NB + "% de leur prix d'émission.")], gap=0.8, body=10.5)

sc = new_slide("Perspectives 2027 : la « Modération » est notre scénario central", "Syz Macro Clock : quatre scénarios pour 2027 et leurs probabilités")
c2 = hbar(sc, 0.73, 2.5, 5.3, 4.1, ["Modération (scénario central)", "Surchauffe puis récession", "Ralentissement", "Piège stagflationniste"],
          [("Probabilité", [45, 25, 20, 10])], [GREY], fmt=lambda v: f"{v:.0f}" + NB + "%", point_colors=[AMBER, None, None, None], vmin=0, vmax=55, size=11)
text(sc, 0.73, 6.75, 5.3, 0.7, [("Modération : croissance encore bonne mais en ralentissement, inflation en baisse. Surchauffe : inflation persistante jusqu'à ce que le resserrement fasse basculer l'économie en récession.", {"size": 10, "italic": True, "color": MUTED})])
bullet_rows(sc, 6.35, 2.5, 4.66, [
    ("Croissance", "Solide mais plus lente début 2027 sous l'effet des hausses de taux et des coûts énergétiques passés ; meilleure plus tard dans l'année."),
    ("Inflation", "Élevée jusqu'au T1 2027, puis en baisse avec la modération de la demande et la normalisation du pétrole."),
    ("Banques centrales", "Pas de cycle agressif : une hausse de la Fed en décembre et une au T1 2027, puis une pause ; une hausse de la BNS au T1."),
    ("Risques", "Banques centrales trop restrictives qui cassent le cycle d'investissement, choc énergétique au Moyen-Orient, dette publique (États-Unis, France).")], gap=1.28, body=11)

th = new_slide("Thèmes 2027 et positionnement de votre portefeuille")
for i, (h, b, p) in enumerate([
        ("Des bénéfices au-delà de l'IA", "Au T3, les « 493 autres » sociétés du S&P 500 ont vu leurs bénéfices croître plus vite que les « 7 Magnifiques » (+32,6" + NB + "% contre +22,6" + NB + "%), une première depuis 2022.", "S&P 500 équipondéré, fonds de dividendes, sous-pondération de la technologie"),
        ("IA : des dépenses aux résultats", "Le marché veut la preuve que les dépenses en IA sont rentables : ce sont les flux de trésorerie, pas les bénéfices, qui ont provoqué la correction.", "Semi-conducteurs, Microsoft, Alphabet : positions limitées, achetées en partie à des prix plus bas"),
        ("Portage sur du crédit de qualité à court terme", "Rendements attrayants mais spreads serrés : préférence pour les échéances courtes.", "Rendement à l'échéance de 6,1–6,2" + NB + "%, duration de 2,7 ans, 98" + NB + "% des obligations à moins de 7 ans"),
        ("Dollar et actifs réels", "L'USD est soutenu à court terme par l'écart de taux ; l'or reste notre couverture préférée à long terme.", "93" + NB + "% en USD ; matières premières 3,6" + NB + "%")]):
    x = 0.73 + (i % 2) * 5.21; y = 2.15 + (i // 2) * 2.65
    card(th, x, y, 5.07, 2.45)
    text(th, x + 0.22, y + 0.2, 4.63, 2.15, [[(h, {"size": 14, "bold": True, "space": 6})], [(b, {"size": 11.5, "color": MUTED, "space": 8})],
          [("DANS VOTRE PORTEFEUILLE", {"size": 9.5, "bold": True, "color": AMBER})], [(p, {"size": 11.5, "bold": True})]])

cl = new_slide("Conclusion : garder le cap")
for i, (n, h, b) in enumerate([
        ("1", "Capital", "−2,1" + NB + "% en deux mois, expliqué par la correction des actions et environ la moitié de la baisse du S&P 500 (−3,9" + NB + "%). Pertes non réalisées, portefeuille positionné pour la reprise."),
        ("2", "Revenus", "Les deux prochaines distributions semestrielles sont couvertes par les liquidités mises de côté ; les coupons seuls financent près de la moitié de l'objectif annuel de USD 400'000."),
        ("3", "Positionnement", "Conforme aux directives et à notre vue 2027. Aucun arbitrage proposé.")]):
    y = 2.15 + i * 1.6
    rect(cl, 0.73, y + 0.05, 0.6, 0.6, AMBER, MSO_SHAPE.OVAL)
    text(cl, 0.73, y + 0.05, 0.6, 0.6, [(n, {"size": 18, "bold": True, "color": WHITE})], anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    text(cl, 1.55, y, 4.9, 1.45, [[(h, {"size": 15, "bold": True, "space": 4})], [(b, {"size": 12, "color": MUTED})]])
card(cl, 6.8, 2.15, 4.21, 4.3)
text(cl, 7.02, 2.38, 3.8, 4.0, [label("Ce que nous surveillons"),
     [("Barrières des produits structurés (le panier GS / UBS / MS est le plus éloigné de son prix d'émission, −3,4" + NB + "%)", {"size": 11.5, "space": 8})],
     [("Réserve de liquidités face aux distributions semestrielles", {"size": 11.5, "space": 8})],
     [("Positions liées à l'IA face aux flux de trésorerie et aux investissements des hyperscalers", {"size": 11.5, "space": 8})],
     [("Trajectoire de la Fed après la réunion de décembre", {"size": 11.5, "space": 8})],
     [("Horizon long : deux mois sont trop courts pour juger un portefeuille construit pour générer des revenus sur plusieurs années", {"size": 11.5, "color": MUTED})]])

# ================= disclaimer + side texts (layouts / master) =================
DISC = {
 "This communication has been sent to recipients for information purposes only": "La présente communication est adressée à ses destinataires à titre d'information uniquement et ne saurait être considérée comme une publicité, une offre ou une recommandation personnalisée d'achat ou de vente d'un instrument financier, d'un autre placement ou d'une devise.",
 "This communication is not directed to any person": "La présente communication ne s'adresse à aucune personne relevant d'une juridiction dans laquelle, en raison de sa nationalité, de sa résidence ou pour tout autre motif, sa diffusion ou son utilisation est interdite. Elle ne peut être citée, reproduite, divulguée, distribuée ou mentionnée, en tout ou en partie, à des tiers sans l'accord écrit préalable de la Banque.",
 "This communication may contain information on past performances": "La présente communication peut contenir des informations sur les performances passées d'un produit financier, des évaluations et analyses économiques et financières de toute nature, ainsi que des opinions de la Banque ou de tiers. Les évaluations de marché, conditions et méthodes de calcul, rendements et opinions exprimés peuvent être modifiés sans préavis. Les informations et opinions contenues dans ce document ont été établies et fournies de bonne foi, sur la base d'informations provenant de sources jugées fiables, mais n'ont pas été vérifiées de manière indépendante. Ni la Banque ni les fournisseurs de données et autres sources concernés ne donnent de garantie d'aucune sorte, expresse ou implicite, quant à l'exactitude, la fiabilité, l'actualité ou l'exhaustivité des informations communiquées, de la méthodologie utilisée ou des prix mentionnés.",
 "Past performance is not a reliable indicator": "Les performances passées ne constituent pas un indicateur fiable des résultats actuels ou futurs. Toute référence à la performance passée d'un placement ne garantit pas sa performance future. Les fluctuations des taux de change peuvent avoir un effet défavorable sur la valeur, le prix ou le revenu de tout placement.",
 "Nothing in the present communication constitutes": "Rien dans la présente communication ne constitue un conseil en placement, juridique, comptable ou fiscal. Ces informations ne tiennent pas compte de la situation personnelle (notamment des connaissances et de l'expérience financières), des objectifs de placement ni du profil de risque des destinataires. Certains instruments financiers mentionnés (en particulier, mais pas exclusivement, les produits dérivés, options et contrats à terme) comportent un risque de perte élevé et peuvent ne pas convenir. Les destinataires sont invités à consulter leurs propres conseillers, notamment sur les conséquences fiscales d'un placement dans tout produit financier mentionné, et à évaluer eux-mêmes l'adéquation de ce produit.",
 "Should a recipient make an investment": "Si un destinataire effectue un placement sur la base de la présente communication, il en supporte seul les conséquences. La Banque, ses administrateurs, employés, sociétés affiliées ou mandataires ne sauraient en aucun cas être tenus responsables de dommages de quelque nature que ce soit résultant de l'utilisation de tout ou partie des informations fournies.",
 "Important Information": "Informations importantes",
 "PRIVATE ": "PRIVÉ ", "& CONFIDENTIAL": "& CONFIDENTIEL",
 "Please see important information at the end of the document": "Voir les informations importantes en fin de document",
}
A_T = "{http://schemas.openxmlformats.org/drawingml/2006/main}t"
for part in [prs.slide_master] + list(prs.slide_layouts):
    for t in part._element.iter(A_T):
        if not t.text: continue
        for k, v in DISC.items():
            if t.text == k or t.text.strip() == k.strip() or (len(k) > 25 and t.text.strip().startswith(k)):
                t.text = v; break

# ================= order, sanitise, save =================
order = [cover, km, agenda1, guide, gl, dist, agenda2, markets, ptf, contrib, bw, inc, rv, agenda3, alloc, bonds, eqsec, eqgeo,
         agenda4, macro, views, sc, th, cl, discl, final]
lst = prs.slides._sldIdLst
ids = {s.slide_id: el for s, el in zip(prs.slides, list(lst))}
want = [s.slide_id for s in order]
for el in list(lst): lst.remove(el)
for sid in want: lst.append(ids[sid])
# drop any remaining external (linked) relationships, e.g. SharePoint links carrying account numbers
for sl in prs.slides:
    for rid, rel in list(sl.part.rels.items()):
        if rel.is_external and "oleObject" in rel.reltype: sl.part.drop_rel(rid)
cp = prs.core_properties
cp.title = "Revue de fin d'année 2026"; cp.author = ""; cp.last_modified_by = ""; cp.subject = ""; cp.keywords = ""; cp.comments = ""
cp.language = "fr-CH"
prs.save(OUT)

APP = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
       'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Office PowerPoint</Application>'
       f'<Slides>{len(order)}</Slides></Properties>')
tmp = OUT + ".tmp"
with zipfile.ZipFile(OUT) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
    for it in zi.infolist():
        data = zi.read(it.filename)
        if it.filename == "docProps/app.xml": data = APP.encode()
        elif it.filename == "ppt/commentAuthors.xml" or it.filename.startswith(("ppt/changesInfos/", "ppt/tags/")):
            t = data.decode("utf-8")
            if it.filename.startswith("ppt/tags/"): t = re.sub(r'(LASTCREATOR" val=)"[^"]*"', r'\1""', t)
            else:
                t = re.sub(r'name="[^"]*"', 'name="Author"', t); t = re.sub(r'initials="[^"]*"', 'initials="A"', t); t = re.sub(r'userId="[^"]*"', 'userId=""', t)
            data = t.encode("utf-8")
        elif it.filename.startswith("ppt/media/") and it.filename.lower().endswith((".jpeg", ".jpg")) and len(data) > 400000:
            im = Image.open(io.BytesIO(data)); im.thumbnail((1800, 1800)); b = io.BytesIO()
            im.convert("RGB").save(b, "JPEG", quality=82, optimize=True); data = b.getvalue()
        zo.writestr(it, data)
os.replace(tmp, OUT)
print("saved", OUT, len(order), "slides")
