"""The two O01 deck types, built from a case file (JSON).

    sp_review       Structured Product Portfolio Review
    client_review   Client Portfolio Review

The case file carries the client's pseudonym, the positions and the advisor's
messages. Every figure on a slide is computed here from a named source; the
messages are the only free text, and they come from the case file. Anything
missing is shown as "n/a" and listed on the "Sources and method" slide.
See apps/O01/O01_README.md for the case-file format.
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path
from xml.sax.saxutils import escape

from syz_advisory.decks import analytics as A
from syz_advisory.decks import charts as C
from syz_advisory.decks.ooxml import (AMBER, BLUEBERRY, BODY_B, BODY_L, BODY_T, BODY_W, Deck, GREEN, GREY, INK,
                                      MINT, MULBERRY, ORANGE, PALETTE, RED, RUST, Run, Slide, T_AMBER, T_GREEN, T_HEAD,
                                      T_RED, para)
from syz_advisory.decks.inputs import ingest, load_terms
from syz_advisory.decks.sources import (CALCULATED, INCONSISTENT, MISSING, CsvPrices, FirstOf, Market, Terms, merge,
                                        terms_from_case)
from syz_advisory.marketdata import major_currency

NA = "n/a"
RAG = {"green": ("On track", T_GREEN), "amber": ("Watch", T_AMBER), "red": ("At risk", T_RED), "grey": ("No data", T_HEAD),
       "called": ("Called?", BLUEBERRY), "matured": ("Matured", T_HEAD)}       # (label, text colour in tables)
ROWS_PER_PAGE = 10


# ------------------------------------------------------------------ formatting
def pct(v, d: int = 1, sign: bool = False) -> str:
    if v is None:
        return NA
    return f"{v:+.{d}%}" if sign else f"{v:.{d}%}"


def pts(v) -> str:
    return NA if v is None else f"{v * 100:+.1f} pts"


def money(v, ccy: str = "", short: bool = False) -> str:
    if v is None:
        return NA
    if short and abs(v) >= 1e12:
        s = f"{v / 1e12:,.2f}tn"
    elif short and abs(v) >= 1e9:
        s = f"{v / 1e9:,.1f}bn"
    elif short and abs(v) >= 1e6:
        s = f"{v / 1e6:,.2f}m"
    elif short and abs(v) >= 1e4:
        s = f"{v / 1e3:,.0f}k"
    else:
        s = f"{v:,.0f}"
    return f"{ccy} {s.replace(',', chr(39))}".strip()


def day(d) -> str:
    return d.strftime("%d %b %Y") if isinstance(d, date) else NA


# ------------------------------------------------------------------ context
@dataclass
class Context:
    case: dict
    market: Market
    as_of: date
    ccy: str
    deck: Deck = field(default_factory=Deck)
    flags: list[tuple[str, str]] = field(default_factory=list)      # (where, what)
    sources: list[str] = field(default_factory=list)
    sections: list[tuple[str, Slide]] = field(default_factory=list)

    def flag(self, where: str, what: str) -> None:
        if (where, what) not in self.flags:
            self.flags.append((where, what))

    def source(self, text: str) -> None:
        if text not in self.sources:
            self.sources.append(text)


def content(ctx: Context, title: str, subtitle: str = "", section: str | None = None) -> Slide:
    s = ctx.deck.add("One Content")
    s.set_title(title)
    if subtitle:
        s.set_subtitle(subtitle)
    if section:
        ctx.sections.append((section, s))
    return s


def message_list(ctx: Context, key: str) -> list[str]:
    return [m for m in (ctx.case.get("messages") or {}).get(key, []) if m and str(m).strip()]


# ------------------------------------------------------------------ cover, agenda, closing
def cover(ctx: Context, title: str) -> None:
    s = ctx.deck.add("Cover Slide 2")
    run = f'<a:r><a:rPr lang="en-GB" dirty="0"/><a:t>{escape(title)}</a:t></a:r>'
    s.placeholder('<p:ph type="ctrTitle"/>', [f"<a:p>{run}</a:p>"], "Title")
    intro = f"{ctx.case.get('client', 'Client')} · {ctx.as_of:%d %B %Y}"
    s.placeholder('<p:ph type="body" sz="quarter" idx="13"/>', [f'<a:p><a:r><a:rPr lang="en-GB" dirty="0"/><a:t>{escape(intro)}</a:t></a:r></a:p>'], "Intro")
    s.picture_placeholder(14, ctx.deck.cover_image)
    s.title = title


def agenda(ctx: Context) -> Slide:
    s = ctx.deck.add("Agenda")
    s.picture_placeholder(14, ctx.deck.cover_image)
    s.title = "Agenda"
    return s


def fill_agenda(ctx: Context, s: Slide) -> None:
    seen = []
    for name, slide in ctx.sections:
        if name not in [n for n, _ in seen]:
            seen.append((name, ctx.deck.slides.index(slide) + 1))
    for k, (name, page) in enumerate(seen[:5]):
        s.placeholder(f'<p:ph type="body" sz="quarter" idx="{20 + k}"/>',
                      [f'<a:p><a:r><a:rPr lang="en-GB" dirty="0"/><a:t>{escape(name)}</a:t></a:r></a:p>'], "Section")
        s.placeholder(f'<p:ph type="body" sz="quarter" idx="{25 + k}"/>',
                      [f'<a:p><a:r><a:rPr lang="en-GB" dirty="0"/><a:t>{page}</a:t></a:r></a:p>'], "Page")


def sources_slide(ctx: Context, extra_method: list[str]) -> None:
    s = content(ctx, "Sources, method and open points", f"As of {day(ctx.as_of)} · figures marked n/a could not be sourced",
                section="Sources and method")
    half = (BODY_W - 0.3) / 2
    left = [f"• {x}" for x in ctx.sources] + [""] + [f"• {x}" for x in extra_method]
    s.text(BODY_L, BODY_T, half, BODY_B - BODY_T, ["Sources and method"] + left, 9, floor=7)
    flags = [f"• {w}: {t}" for w, t in ctx.flags] or ["• Nothing open: every figure shown was sourced."]
    s.text(BODY_L + half + 0.3, BODY_T, half, BODY_B - BODY_T, ["Open points to check before sending"] + flags, 9,
           color=RUST if ctx.flags else INK, floor=6.5)


def closing(ctx: Context) -> None:
    ctx.deck.add("Disclaimer (general)").title = "Important information"
    ctx.deck.add("1_Final page - with Offices").title = "Syz offices"


def messages_slide(ctx: Context, title: str, section: str) -> None:
    risks, opps, steps = message_list(ctx, "risks"), message_list(ctx, "opportunities"), message_list(ctx, "next_steps")
    if not (risks or opps or steps):
        return
    s = content(ctx, title, "Advisor's assessment", section=section)
    cols = [(h, m, c) for h, m, c in (("Risks", risks, RED), ("Opportunities", opps, GREEN), ("Next steps", steps, BLUEBERRY)) if m]
    w = (BODY_W - 0.25 * (len(cols) - 1)) / len(cols)
    for k, (head, items, color) in enumerate(cols):
        x = BODY_L + k * (w + 0.25)
        s.box(x, BODY_T, w, 0.06, fill=color, name="Accent")
        s.text(x, BODY_T + 0.12, w, 0.4, [head], 13, bold=True, color=INK, fit=False)
        s.text(x, BODY_T + 0.55, w, BODY_B - BODY_T - 0.6, items, 11, bullets=True, floor=8.5)


def kpi_row(s: Slide, items: list[tuple[str, str, str]], y: float = BODY_T, h: float = 1.15) -> float:
    gap = 0.18
    w = (BODY_W - gap * (len(items) - 1)) / len(items)
    size = min(Slide.kpi_size(w, h, v, l, n) for v, l, n in items)
    for k, (value, label, note) in enumerate(items):
        s.kpi(BODY_L + k * (w + gap), y, w, h, value, label, PALETTE[k % len(PALETTE)], note, vsize=size)
    return y + h


# ------------------------------------------------------------------ structured products
@dataclass
class Position:
    label: str
    nominal: float | None
    currency: str
    terms: Terms
    status: A.ProductStatus | None = None
    product: object = None
    payoff_notes: list[str] = field(default_factory=list)
    prices: dict = field(default_factory=dict)
    weight: float | None = None


def load_position(ctx: Context, raw: dict, base: Path) -> Position:
    src = raw.get("source") or {}
    if src:
        kind, rel = next(iter(src.items()))
        path = (base / rel).resolve()
        terms = load_terms({kind: path})
        what = {"html": "HTML factsheets / pricer pages", "pdf": "PDF term sheets / factsheets",
                "text": "term-sheet text", "file": "factsheets and term sheets"}.get(kind, kind)
        ctx.source(f"Product terms: {what}, read by O01 and cross-checked with the B01 term-sheet rules")
        if raw.get("terms"):
            terms = merge(terms, raw["terms"])
    else:
        terms = terms_from_case(raw.get("terms") or {})
        ctx.source("Product terms: entered in the case file by the advisor")
    isin = terms.get("isin") or ""
    label = raw.get("label") or " ".join(x for x in (terms.get("issuer"), f"{pct(terms.get('coupon'), 2)}", "/".join(
        u.ticker.split()[0] for u in terms.underlyings[:3] if u.ticker)) if x and x != NA) or isin or "Product"
    pos = Position(label, raw.get("nominal"), raw.get("currency") or terms.get("currency") or ctx.ccy, terms)
    for f in terms.flags:
        ctx.flag(label, f)
    fixing = terms.get("initial_fixing") or (ctx.as_of - timedelta(days=365))
    for u in terms.underlyings:
        if u.symbol:
            s = ctx.market.prices(u.symbol, fixing)
            if s.closes:
                pos.prices[u.symbol] = s
            else:
                ctx.flag(label, f"no price history for {u.symbol} ({u.name})")
    if pos.prices:
        ctx.source("Underlying prices: daily closes, unadjusted (barriers and strikes are set on traded prices); "
                   "Yahoo Finance, or the price file given with --prices")
    elif any(u.last is not None for u in terms.underlyings):
        ctx.source("Underlying levels: market prices printed on the factsheets (no price history available)")
    pos.status = A.product_status(terms, pos.prices, ctx.as_of)
    for f in pos.status.flags:
        ctx.flag(label, f)
    pos.product, pos.payoff_notes = A.payoff_product(terms)
    for n in pos.payoff_notes:
        ctx.flag(label, n)
    return pos


def to_reporting(ctx: Context, positions: list[Position]) -> None:
    rates = {}
    total = 0.0
    for p in positions:
        if p.nominal is None:
            ctx.flag(p.label, "nominal missing: excluded from weights")
            continue
        if p.currency not in rates:
            fx = (ctx.case.get("fx") or {}).get(p.currency) or ctx.market.fx(p.currency, ctx.ccy, ctx.as_of)
            rates[p.currency] = fx
            if fx is None:
                ctx.flag("FX", f"no {p.currency}/{ctx.ccy} rate: {p.currency} positions excluded from weights")
            elif p.currency != ctx.ccy:
                ctx.source(f"FX: {p.currency}/{ctx.ccy} {fx:.4f}" + (" (case file)" if (ctx.case.get("fx") or {}).get(p.currency) else " (Yahoo Finance close)"))
        fx = rates[p.currency]
        if fx is not None:
            p.weight = p.nominal * fx
            total += p.weight
    for p in positions:
        p.weight = p.weight / total if p.weight is not None and total else None
    ctx.case["_total_reporting"] = total


def sp_overview(ctx: Context, positions: list[Position], section: str) -> None:
    head = ["#", "Product", "Issuer", "Nominal", "Coupon p.a.", "Barrier", "Worst-of vs initial", "To barrier", "Maturity", "Status"]
    pages = [positions[i:i + ROWS_PER_PAGE] for i in range(0, len(positions), ROWS_PER_PAGE)] or [[]]
    for n, page in enumerate(pages):
        rows, colors = [head], {}
        for i, p in enumerate(page, start=1 + n * ROWS_PER_PAGE):
            t, st = p.terms, p.status
            barrier = t.get("barrier")
            rag = st.rag if st else "grey"
            rows.append([str(i), p.label, t.get("issuer") or NA, money(p.nominal, p.currency, short=True),
                         pct(t.get("coupon"), 2), pct(barrier, 0) if barrier is not None else "none",
                         pct(st.worst_level, 1) if st else NA, pts(st.distance_to_barrier) if st else NA,
                         day(t.get("final_fixing")), RAG[rag][0]])
            for j in (0, 7, len(head) - 1):          # number, distance to barrier and status, as in the reference
                colors[(len(rows) - 1, j)] = RAG[rag][1]
        title = ctx.case.get("titles", {}).get("overview") or _overview_title(positions)
        s = content(ctx, title + (" (cont.)" if n else ""), "Status at the last available close; worst-of = lowest underlying vs its initial fixing",
                    section=section)
        h = s.table(BODY_L, BODY_T, BODY_W, rows, size=10, max_h=BODY_B - BODY_T - 0.35, cell_colors=colors, bold_cols=(1,),
                    align=["l", "l", "l", "r", "r", "r", "r", "r", "r", "l"])
        s.caption(BODY_L, BODY_T + h + 0.05, BODY_W, "Status: On track = worst-of more than 15 pts above the barrier; Watch = within 15 pts; "
                  "At risk = at or below the barrier, or an American barrier already touched. Calculated from Yahoo Finance closes.")


def _overview_title(positions: list[Position]) -> str:
    rag = [p.status.rag for p in positions if p.status]
    red, amber, called = rag.count("red"), rag.count("amber"), rag.count("called")
    live = len(positions) - called - rag.count("matured")
    lead = f"{called} product{'s' if called > 1 else ''} probably called early; " if called else ""
    if red:
        return lead + f"{red} of {live} live products at or below their barrier"
    if amber:
        return lead + f"{amber} of {live} live products within 15 points of their barrier"
    return lead + (f"all {live} live products are comfortably above their barriers" if lead else
                   f"All {live} products are comfortably above their barriers")


def sp_allocation(ctx: Context, positions: list[Position], section: str) -> None:
    weighted = [p for p in positions if p.weight]
    if not weighted:
        ctx.flag("Allocation", "no weights (nominals or FX missing): allocation slide skipped")
        return
    fam: dict[str, float] = {}
    iss: dict[str, float] = {}
    und: dict[str, float] = {}
    for p in weighted:
        kind = p.product.kind if p.product else (p.terms.get("product_type") or "Other")
        name = {"Autocallable": "Autocallable", "BRC": "Barrier reverse convertible", "RC": "Reverse convertible",
                "Bonus": "Bonus certificate", "Capital Protected": "Capital protected"}.get(kind, kind)
        fam[name] = fam.get(name, 0) + p.weight
        iss[p.terms.get("issuer") or NA] = iss.get(p.terms.get("issuer") or NA, 0) + p.weight
        for u in p.terms.underlyings:
            und[u.name] = und.get(u.name, 0) + p.weight / max(1, len(p.terms.underlyings))
    fam_rows = sorted(fam.items(), key=lambda kv: -kv[1])
    iss_rows = sorted(iss.items(), key=lambda kv: -kv[1])
    top_iss = iss_rows[0]
    s = content(ctx, f"Largest issuer exposure: {top_iss[0]} at {pct(top_iss[1], 0)} of the portfolio",
                f"Weights by nominal in {ctx.ccy}, as of {day(ctx.as_of)}", section=section)
    colors = PALETTE[:len(fam_rows)]
    s.text(BODY_L, BODY_T, 4.9, 0.3, ["By product type"], 10, bold=True, fit=False)
    xml, wb = C.doughnut([k for k, _ in fam_rows], [round(v, 6) for _, v in fam_rows], colors)
    s.chart(BODY_L, BODY_T + 0.3, 2.4, 2.4, xml, wb)
    legend = [["■ " + k, pct(v)] for k, v in fam_rows]
    s.table(BODY_L + 2.5, BODY_T + 0.5, 2.4, [["Type", "Share"]] + legend, size=10, max_h=2.2, align=["l", "r"])
    _colour_bullets(s, colors)
    s.text(BODY_L + 5.3, BODY_T, BODY_W - 5.3, 0.3, ["By issuer (credit exposure)"], 10, bold=True, fit=False)
    xml, wb = C.bars([k for k, _ in iss_rows[:8]], {"Share of portfolio": [round(v, 6) for _, v in iss_rows[:8]]},
                     colors=[BLUEBERRY], fmt="0%")
    s.chart(BODY_L + 5.3, BODY_T + 0.3, BODY_W - 5.3, 2.4, xml, wb)
    und_rows = sorted(und.items(), key=lambda kv: -kv[1])[:8]
    if und_rows:
        s.text(BODY_L, BODY_T + 2.85, BODY_W, 0.3, ["By underlying (look-through)"], 10, bold=True, fit=False)
        xml, wb = C.bars([k for k, _ in und_rows], {"Look-through weight": [round(v, 6) for _, v in und_rows]},
                         colors=[AMBER], fmt="0%")
        s.chart(BODY_L, BODY_T + 3.15, BODY_W, BODY_B - BODY_T - 3.5, xml, wb)
        s.caption(BODY_L, BODY_B - 0.28, BODY_W, "Underlying look-through: each product's weight split equally over its underlyings "
                  "(worst-of products are exposed to the weakest name, so this understates single-name risk). Calculated.")


def _colour_bullets(s: Slide, colors: list[str]) -> None:
    """Colour the '■' markers of the last table in series order."""
    xml = s.shapes[-1]
    for c in colors:
        xml = xml.replace(f'<a:srgbClr val="{INK}"/></a:solidFill><a:latin typeface="Open Sans"/><a:cs typeface="Open Sans"/></a:rPr><a:t>■ ',
                          f'<a:srgbClr val="{c}"/></a:solidFill><a:latin typeface="Open Sans"/><a:cs typeface="Open Sans"/></a:rPr><a:t>■ ', 1)
    s.shapes[-1] = xml


def sp_product_pages(ctx: Context, p: Position, section: str) -> None:
    t, st = p.terms, p.status
    # --- page 1: terms and payoff
    if st and st.called_on:
        title = (f"{p.label}: autocall condition met on {day(st.called_on)} (worst-of {pct(st.called_level, 0)}); "
                 "probably redeemed early, to be confirmed with the issuer")
    elif st and st.rag == "matured":
        title = f"{p.label}: matured on {day(t.get('final_fixing'))}"
    elif st and st.worst_level is not None and t.get("barrier") is not None:
        title = (f"{p.label}: worst underlying at {pct(st.worst_level, 0)} of initial, "
                 f"{abs(st.distance_to_barrier) * 100:.0f} pts {'above' if st.distance_to_barrier >= 0 else 'below'} the {pct(t.get('barrier'), 0)} barrier")
    elif st and st.worst_level is not None and t.get("strike") is not None:
        gap = st.distance_to_strike
        title = (f"{p.label}: worst underlying at {pct(st.worst_level, 0)} of initial, "
                 f"{abs(gap) * 100:.0f} pts {'above' if gap >= 0 else 'below'} the {pct(t.get('strike'), 0)} strike"
                 if abs(gap) >= 0.005 else f"{p.label}: worst underlying at its {pct(t.get('strike'), 0)} strike")
    elif st and st.worst_level is not None:
        title = f"{p.label}: worst underlying at {pct(st.worst_level, 0)} of initial"
    else:
        title = f"{p.label}: terms and payoff"
    s = content(ctx, title, f"{t.get('isin') or 'ISIN n/a'} · {t.get('product_type') or 'type n/a'} · {money(p.nominal, p.currency)}",
                section=section)
    rows = [["Term", "Value", "Check"]]
    spec = [("Issuer", "issuer", str), ("Currency", "currency", str), ("Coupon p.a.", "coupon", lambda v: pct(v, 2)),
            ("Coupon frequency", "frequency", lambda v: {1: "Monthly", 3: "Quarterly", 4: "Every 4 months", 6: "Semi-annual", 12: "Annual", 0: "In fine"}.get(v, f"{v} months")),
            ("Strike", "strike", lambda v: pct(v, 0)), ("Barrier", "barrier", lambda v: pct(v, 0)),
            ("Barrier observation", "barrier_type", lambda v: {"american": "American (daily closes)", "european": "European (at maturity)",
                                                                "none": "No barrier"}.get(str(v), str(v))),
            ("Autocall trigger", "autocall_trigger", lambda v: pct(v, 0)),
            ("Initial fixing", "initial_fixing", day), ("Final fixing", "final_fixing", day), ("Settlement", "settlement", str)]
    colors = {}
    for label, key, fmt in spec:
        v = t.fields.get(key)
        if v is None or (v.value is None and v.status != MISSING):
            continue
        shown = fmt(v.value) if v.value is not None else NA
        mark = {"ok": "✓", CALCULATED: "calc.", INCONSISTENT: "check", MISSING: "missing"}.get(v.status, v.status)
        rows.append([label, shown, mark])
        if v.status in (INCONSISTENT, MISSING):
            colors[(len(rows) - 1, 2)] = T_RED
    for u in t.underlyings[:5]:
        rows.append([f"Underlying", f"{u.name} ({u.ticker or u.symbol or NA})", "✓" if u.symbol else "no symbol"])
    h = s.table(BODY_L, BODY_T, 4.6, rows, size=10, max_h=BODY_B - BODY_T - 0.3, align=["l", "l", "c"],
                col_weights=[1.5, 2.4, 0.7], cell_colors=colors)
    s.caption(BODY_L, BODY_T + h + 0.04, 4.6, f"Source: {t.source_name}. ✓ read and cross-checked; 'check' = sources disagree.")
    if p.product:
        levels, series = A.payoff_lines(p.product)
        styles = {A.UNDERLYING: (GREY, 1.25, "dash"),
                  "Product, barrier breached": (RED, 2.25, None), "Product, barrier not breached": (ORANGE, 2.25, None),
                  "Product": (ORANGE, 2.25, None)}
        be = A.breakeven(p.product)
        markers = {}
        if st and st.worst_level is not None and st.rag not in ("called", "matured"):
            markers[f"Today {st.worst_level:.0%}"] = (round(st.worst_level, 4), INK)
        if p.product.barrier is not None:
            markers[f"Barrier {p.product.barrier:.0%}"] = (p.product.barrier, RED)
        if be is not None and (p.product.barrier is None or abs(be - p.product.barrier) > 0.02):
            markers[f"Breakeven {be:.0%}"] = (be, MULBERRY)
        xml, wb = C.payoff(levels, series, styles=styles, markers=markers)
        x = BODY_L + 4.9
        calls = A.early_redemptions(p.product, t)
        chart_h = 3.0 if calls else 3.6
        s.text(x, BODY_T, BODY_W - 4.9, 0.3, ["Return at maturity vs final level of the worst underlying"], 10, bold=True, fit=False)
        s.chart(x, BODY_T + 0.3, BODY_W - 4.9, chart_h, xml, wb)
        y = BODY_T + 0.3 + chart_h + 0.05
        s.caption(x, y, BODY_W - 4.9, "Per unit of nominal incl. coupons, before fees and taxes, ignoring issuer default. "
                  + (f"Breakeven: the worst underlying can fall to {be:.0%} of initial before capital is lost. " if be else "")
                  + "Calculated from the terms.")
        if calls:
            head = ["If called at"] + [f"{day(c['date']) if c['date'] else str(c['months']) + 'M'}" for c in calls]
            row1 = ["Trigger"] + [pct(c["trigger"], 0) for c in calls]
            row2 = ["Return"] + [pct(c["return"], 1, sign=True) for c in calls]
            s.table(x, y + 0.35, BODY_W - 4.9, [head, row1, row2], size=10, max_h=BODY_B - y - 0.4,
                    align=["l"] + ["r"] * len(calls))
    else:
        ctx.flag(p.label, "payoff diagram not drawn (terms incomplete)")
    # --- page 2: performance since the initial fixing
    if not p.prices:
        return
    fixing = t.get("initial_fixing")
    series_list = [p.prices[u.symbol] for u in t.underlyings if u.symbol in p.prices]
    dates, cols = A.align([x.since(fixing) if fixing else x for x in series_list])
    named = {}
    for u, col in zip([u for u in t.underlyings if u.symbol in p.prices], cols):
        us = next((r for r in st.underlyings if r.symbol == u.symbol), None)
        base = us.initial if us and us.initial else next((c for c in col if c is not None), None)
        named[u.name] = [round(c / base * 100, 3) if c is not None and base else None for c in col]
    styles = {}
    for label, key, color in (("Barrier", "barrier", RED), ("Strike", "strike", GREY), ("Autocall trigger", "autocall_trigger", MINT)):
        v = t.get(key)
        if v is not None and not (key == "strike" and t.get("barrier") is not None and abs(v - 1) < 1e-9):
            named[f"{label} {v:.0%}"] = [round(v * 100, 3)] * len(dates)
            styles[f"{label} {v:.0%}"] = (color, 1.25, "dash")
    worst = st.worst
    title = (f"Since the initial fixing, {worst.name} is the weakest underlying at {pct(worst.level, 0)} of its initial level"
             if worst else "Underlyings since the initial fixing")
    last = day(date.fromisoformat(dates[-1])) if dates else NA
    s2 = content(ctx, title, f"Rebased to 100 at the initial fixing ({day(fixing)}) · daily closes to {last}", section=section)
    xml, wb = C.lines_over_dates(dates, named, styles=styles, fmt="0")
    s2.chart(BODY_L, BODY_T, 7.0, BODY_B - BODY_T - 0.35, xml, wb)
    s2.caption(BODY_L, BODY_B - 0.3, 7.0, "Source: Yahoo Finance, unadjusted daily closes; initial levels from the factsheet where given.")
    x = BODY_L + 7.25
    w = BODY_W - 7.25
    first_tile = ((day(st.called_on), "Autocall condition met", "probably redeemed: confirm") if st.called_on else
                  (pct(st.worst_level, 1), "Worst-of vs initial", "calculated"))
    if t.get("barrier") is not None:
        protection = [(pts(st.distance_to_barrier), "Distance to barrier", "calculated"),
                      ({True: "Yes", False: "No", None: NA}[st.barrier_breached], "Barrier touched since fixing",
                       "daily closes" if t.get("barrier_type") != "european" else "observed at maturity only")]
    else:      # no barrier: the strike is where capital starts to be lost (e.g. a low-strike autocall)
        below = st.worst_level < t.get("strike") if st.worst_level is not None and t.get("strike") is not None else None
        protection = [(pts(st.distance_to_strike), "Distance to strike", "no barrier: strike = protection"),
                      ({True: "Yes", False: "No", None: NA}[below], "Below the strike today",
                       "a loss at maturity if it stays there" if below else "calculated")]
    tiles = [first_tile, *protection,
             (("none" if st.rag in ("called", "matured") else day(st.next_observation)), "Next observation",
              "product called or matured" if st.rag in ("called", "matured") else "estimated from frequency"),
             (f"{st.months_left:.1f}" if st.months_left is not None else NA, "Months to final fixing", "")]
    th = (BODY_B - BODY_T - 0.12 * 4) / 5
    size = min(Slide.kpi_size(w, th, v, l, n) for v, l, n in tiles)
    for k, (v, l, n) in enumerate(tiles):
        s2.kpi(x, BODY_T + k * (th + 0.12), w, th, v, l, [ORANGE, RED, MULBERRY, BLUEBERRY, AMBER][k], n, vsize=size)


def sp_scenarios(ctx: Context, positions: list[Position], section: str) -> None:
    usable = [p for p in positions if p.product and p.status and p.status.worst_level is not None
              and p.status.rag not in ("called", "matured")]
    for p in positions:
        if p.status and p.status.rag in ("called", "matured"):
            ctx.flag(p.label, f"left out of the scenarios ({RAG[p.status.rag][0].rstrip('?').lower()})")
    if not usable:
        return
    shocks = (0.10, 0.0, -0.10, -0.20, -0.30)
    head = ["Product", "Worst-of today"] + [f"{s:+.0%}" if s else "Unchanged" for s in shocks]
    rows, colors = [head], {}
    port = [0.0] * len(shocks)
    wsum = 0.0
    for p in usable:
        sc = A.scenarios(p.product, p.status, shocks)
        rows.append([p.label, pct(p.status.worst_level, 0)] + [pct(x["total"], 1, sign=True) for x in sc])
        for j, x in enumerate(sc):
            if x["total"] < 0:
                colors[(len(rows) - 1, 2 + j)] = T_RED
        if p.weight:
            wsum += p.weight
            for j, x in enumerate(sc):
                port[j] += p.weight * x["total"]
    if wsum:
        rows.append(["Portfolio (weighted)", ""] + [pct(v / wsum, 1, sign=True) for v in port])
    worst_case = min(port) / wsum if wsum else None
    title = (f"If every worst underlying fell 30% from today, the portfolio would return {pct(worst_case, 0, sign=True)} at maturity"
             if worst_case is not None else "Return at maturity under simple scenarios")
    s = content(ctx, title, "Worst underlying moves from today's level and stays there until the final fixing", section=section)
    h = s.table(BODY_L, BODY_T, BODY_W, rows, size=10, max_h=BODY_B - BODY_T - 0.6, cell_colors=colors,
                bold_rows=(len(rows) - 1,) if wsum else ())
    s.caption(BODY_L, BODY_T + h + 0.06, BODY_W, "Total return over the product's life per unit of nominal, incl. coupons, before fees and taxes. "
              "Ignores early redemption, path and issuer default; a barrier already touched stays touched. Calculated, not a forecast.")


def build_sp_review(ctx: Context, base: Path) -> Deck:
    positions = [load_position(ctx, raw, base) for raw in ctx.case.get("products", [])]
    if not positions:
        raise ValueError("an sp_review case needs at least one product")
    to_reporting(ctx, positions)
    cover(ctx, ctx.case.get("title") or "Structured Products Portfolio Review")
    ag = agenda(ctx)
    # summary
    total = ctx.case.get("_total_reporting")
    coupons = [(p.weight, p.terms.get("coupon")) for p in positions if p.weight and p.terms.get("coupon") is not None]
    avg_coupon = sum(w * c for w, c in coupons) / sum(w for w, _ in coupons) if coupons else None
    rag = [p.status.rag for p in positions]
    nxt = min((p.status.next_observation for p in positions if p.status.next_observation), default=None)
    title = ctx.case.get("titles", {}).get("summary") or (
        f"{money(total, ctx.ccy, short=True)} across {len(positions)} structured products, "
        f"paying {pct(avg_coupon, 1)} p.a. on average" if total and avg_coupon is not None else f"{len(positions)} structured products")
    s = content(ctx, title, f"Summary · as of {day(ctx.as_of)}", section="Summary")
    kpi_row(s, [(money(total, ctx.ccy, short=True), "Total nominal", f"in {ctx.ccy}, calculated"),
                (pct(avg_coupon, 2), "Average coupon p.a.", "nominal-weighted"),
                (f"{rag.count('green')} / {rag.count('amber')} / {rag.count('red')}", "On track / watch / at risk", "vs barrier"),
                (str(rag.count("called") + rag.count("matured")), "Probably called or matured", "to confirm"),
                (day(nxt), "Next observation", "estimated")])
    msgs = message_list(ctx, "summary")
    if msgs:
        s.text(BODY_L, BODY_T + 1.4, BODY_W, BODY_B - BODY_T - 1.4, msgs, 13, bullets=True, floor=10)
    else:
        ctx.flag("Summary", "no advisor messages in the case file: summary shows figures only")
    sp_overview(ctx, positions, "Portfolio overview")
    sp_allocation(ctx, positions, "Portfolio overview")
    for p in positions:
        sp_product_pages(ctx, p, "Products")
    sp_scenarios(ctx, positions, "Scenarios and risks")
    messages_slide(ctx, ctx.case.get("titles", {}).get("assessment") or "Assessment and next steps", "Scenarios and risks")
    sources_slide(ctx, ["Worst-of: lowest underlying level relative to its initial fixing.",
                        "Barrier touched: any daily close at or below the barrier since the initial fixing (American barriers). "
                        "The issuer's own fixing is authoritative.",
                        "Payoff and scenarios: at maturity, per unit of nominal, before fees and taxes; issuer credit risk comes on top.",
                        "Next observation: initial fixing plus whole coupon periods; check the term sheet's schedule."])
    closing(ctx)
    fill_agenda(ctx, ag)
    return ctx.deck


# ------------------------------------------------------------------ client portfolio review
def build_client_review(ctx: Context, base: Path) -> Deck:
    raw = ctx.case.get("holdings", [])
    if not raw:
        raise ValueError("a client_review case needs holdings")
    if all(h.get("value") is not None for h in raw):
        # values are what the custody statement reports; weights are derived from them
        stated = [h.get("weight") for h in raw]
        holdings = A.weights([{**h, "weight": None} for h in raw])
        off = [h.get("name") for h, w in zip(holdings, stated) if w is not None and abs(w - h["weight"]) > 0.005]
        if off:
            ctx.flag("Holdings", f"weights in the input differ from the values for {len(off)} positions "
                                 f"(e.g. {off[0]}): weights recalculated from the values")
    else:
        holdings = A.weights(raw)
    if abs(sum(h["weight"] or 0 for h in holdings) - 1) > 0.01:
        ctx.flag("Holdings", f"weights sum to {sum(h['weight'] or 0 for h in holdings):.1%}, not 100%")
    ctx.source("Positions and values: case file (advisor)")
    for h in holdings:
        if not h.get("symbol") and h.get("isin") and (h.get("asset_class") or "") not in ("Cash", "Bonds", "Structured products"):
            sym = ctx.market.search(h["isin"])
            if sym:
                h["symbol"] = sym
                ctx.flag(h.get("name") or h["isin"], f"Yahoo symbol {sym} found from the ISIN -- check it is the right listing")
    period = ctx.case.get("period_days", 365)
    start = ctx.as_of - timedelta(days=period)
    prices = {}
    for h in holdings:
        sym = h.get("symbol")
        if sym:
            ser = ctx.market.prices(sym, start, adjusted=True)
            if ser.closes:
                prices[sym] = ser
            else:
                ctx.flag(h.get("name", sym), f"no Yahoo prices for {sym}")
    bench_sym = ctx.case.get("benchmark", {}).get("symbol") if isinstance(ctx.case.get("benchmark"), dict) else ctx.case.get("benchmark")
    bench_name = ctx.case.get("benchmark", {}).get("name", bench_sym) if isinstance(ctx.case.get("benchmark"), dict) else bench_sym
    bench = ctx.market.prices(bench_sym, start, adjusted=True) if bench_sym else None
    if prices:
        ctx.source(f"Prices: Yahoo Finance daily closes adjusted for dividends and splits, {day(start)} to {day(ctx.as_of)}")
    # Portfolio-level comparisons are made in the reporting currency: a USD fund and a
    # CHF stock only add up once both are in CHF. Single-position figures stay local.
    fx_cache: dict[str, object] = {}

    def to_base(symbol: str, ser, stated: str | None):
        quote = major_currency(ctx.market.info(symbol).get("currency") or stated or ctx.ccy)[0]
        if quote == ctx.ccy:
            return ser
        if quote not in fx_cache:
            fx = ctx.market.prices(f"{quote}{ctx.ccy}=X", start - timedelta(days=10))
            fx_cache[quote] = fx if fx.closes else None
            if fx.closes:
                ctx.source(f"FX: {quote}/{ctx.ccy} daily closes, Yahoo Finance")
            else:
                ctx.flag("FX", f"no {quote}/{ctx.ccy} history: {quote} prices left in {quote} on the performance chart")
        return A.in_currency(ser, fx_cache[quote])

    prices_base = {h["symbol"]: to_base(h["symbol"], prices[h["symbol"]], h.get("currency"))
                   for h in holdings if h.get("symbol") in prices}
    bench_base = to_base(bench_sym, bench, None) if bench and bench.closes else bench
    cover(ctx, ctx.case.get("title") or "Client Portfolio Review")
    ag = agenda(ctx)
    conc = A.concentration(holdings)
    dates, proxy, covered = A.proxy_performance(holdings, prices_base)
    proxy_ret = proxy[-1] / 100 - 1 if proxy and proxy[-1] else None
    total = sum(h.get("value") or 0 for h in holdings) or None
    top_n, top_w = (10, conc["top10"]) if conc["positions"] > 12 else (5, conc["top5"])
    # summary
    s = content(ctx, ctx.case.get("titles", {}).get("summary") or
                f"{money(total, ctx.ccy, short=True)} in {conc['positions']} positions; the {top_n} largest make up {pct(top_w, 0)}",
                f"Summary · as of {day(ctx.as_of)}", section="Summary")
    kpi_row(s, [(money(total, ctx.ccy, short=True), "Portfolio value", "case file"),
                (str(conc["positions"]), "Positions", ""),
                (pct(top_w, 0), f"Top {top_n} weight", "calculated"),
                (f"{conc['effective_n']:.1f}" if conc["effective_n"] else NA, "Effective positions", "1 / sum of squared weights"),
                (pct(proxy_ret, 1, sign=True), f"Allocation, {period // 30} months", f"in {ctx.ccy}, illustrative")])
    msgs = message_list(ctx, "summary")
    if msgs:
        s.text(BODY_L, BODY_T + 1.4, BODY_W, BODY_B - BODY_T - 1.4, msgs, 13, bullets=True, floor=10)
    else:
        ctx.flag("Summary", "no advisor messages in the case file: summary shows figures only")
    # allocation
    classes = A.breakdown(holdings, "asset_class")
    target = ctx.case.get("target_allocation") or {}
    lead, lead_w = classes[0]
    gap = max(((k, v - target[k]) for k, v in classes if k in target), key=lambda kv: abs(kv[1]), default=None)
    s = content(ctx, ctx.case.get("titles", {}).get("allocation") or (
                f"Largest gap to the strategic allocation: {gap[0]} at {pts(gap[1])}" if gap else
                f"Largest asset class: {lead} at {pct(lead_w, 0)}"),
                "Asset allocation by market value" + (" against the agreed strategic allocation" if target else ""), section="Allocation")
    colors = PALETTE[:len(classes)]
    xml, wb = C.doughnut([k for k, _ in classes], [round(v, 6) for _, v in classes], colors)
    s.chart(BODY_L, BODY_T + 0.2, 3.6, 3.6, xml, wb)
    head = ["Asset class", "Actual"] + (["Target", "Difference"] if target else [])
    rows = [head] + [["■ " + k, pct(v)] + ([pct(target.get(k)), pts(v - target[k]) if k in target else NA] if target else [])
                     for k, v in classes]
    s.table(BODY_L + 4.0, BODY_T + 0.3, BODY_W - 4.0, rows, size=10, max_h=BODY_B - BODY_T - 0.6)
    _colour_bullets(s, colors)
    # concentration
    top = sorted(holdings, key=lambda h: -(h.get("weight") or 0))[:10]
    s = content(ctx, ctx.case.get("titles", {}).get("concentration") or
                f"Largest position: {top[0].get('name')} at {pct(top[0].get('weight'), 1)}", "Ten largest positions and currency exposure",
                section="Allocation")
    xml, wb = C.bars([h.get("name", "") for h in top], {"Weight": [round(h.get("weight") or 0, 6) for h in top]}, colors=[ORANGE])
    s.chart(BODY_L, BODY_T, 6.3, BODY_B - BODY_T - 0.3, xml, wb)
    ccys = A.breakdown(holdings, "currency")
    xml, wb = C.bars([k for k, _ in ccys], {"Weight": [round(v, 6) for _, v in ccys]}, colors=[BLUEBERRY])
    s.text(BODY_L + 6.6, BODY_T, BODY_W - 6.6, 0.3, ["By currency"], 10, bold=True, fit=False)
    s.chart(BODY_L + 6.6, BODY_T + 0.3, BODY_W - 6.6, 2.0, xml, wb)
    regions = A.breakdown(holdings, "region")
    if any(h.get("region") for h in holdings):
        xml, wb = C.bars([k for k, _ in regions[:6]], {"Weight": [round(v, 6) for _, v in regions[:6]]}, colors=[AMBER])
        s.text(BODY_L + 6.6, BODY_T + 2.4, BODY_W - 6.6, 0.3, ["By region"], 10, bold=True, fit=False)
        s.chart(BODY_L + 6.6, BODY_T + 2.7, BODY_W - 6.6, 2.0, xml, wb)
    s.caption(BODY_L, BODY_B - 0.28, BODY_W, f"Concentration: top 5 {pct(conc['top5'], 0)}, top 10 {pct(conc['top10'], 0)}, "
              f"Herfindahl {conc['hhi']:.3f}. Calculated from the case-file values.")
    # performance
    if proxy:
        series = {"Current allocation (illustrative)": proxy}
        bench = bench_base
        if bench and bench.closes:
            bdates, bcols = A.align([bench])
            lookup = dict(zip(bdates, bcols[0]))
            first = next((lookup.get(d) for d in dates if lookup.get(d)), None)
            last = None
            vals = []
            for d in dates:
                last = lookup.get(d, last)
                vals.append(round(last / first * 100, 4) if last and first else None)
            series[bench_name] = vals
            ctx.source(f"Benchmark: {bench_name} ({bench_sym}), Yahoo Finance")
        bench_ret = (series[bench_name][-1] / 100 - 1) if bench and bench_name in series and series[bench_name][-1] else None
        title = ctx.case.get("titles", {}).get("performance") or (
            f"Today's allocation would have returned {pct(proxy_ret, 1, sign=True)} over the period"
            + (f", vs {pct(bench_ret, 1, sign=True)} for the {bench_name}" if bench_ret is not None else ""))
        s = content(ctx, title, f"In {ctx.ccy}, rebased to 100 · {day(start)} to {day(ctx.as_of)} · covers {pct(covered, 0)} of the portfolio",
                    section="Performance")
        xml, wb = C.lines_over_dates(dates, series, colors=[ORANGE, BLUEBERRY])
        s.chart(BODY_L, BODY_T, 6.4, BODY_B - BODY_T - 0.35, xml, wb)
        s.caption(BODY_L, BODY_B - 0.3, 6.4, "Illustrative: today's weights applied to past prices, no trades, flows or fees. "
                  "Not the portfolio's actual performance.")
        rows = [["Position", "Return (local)", "Volatility", "Drawdown"]]
        for h in sorted(holdings, key=lambda h: -(h.get("weight") or 0)):
            ser = prices.get(h.get("symbol"))
            if ser:
                rows.append([h.get("name", h.get("symbol")), pct(A.total_return(ser.closes), 1, sign=True),
                             pct(A.volatility(ser.closes), 1), pct(A.max_drawdown(ser.closes), 1)])
        s.table(BODY_L + 6.65, BODY_T, BODY_W - 6.65, rows[:16], size=10, max_h=BODY_B - BODY_T - 0.35)
        s.caption(BODY_L + 6.65, BODY_B - 0.3, BODY_W - 6.65, "Calculated from daily closes; volatility annualised.")
        ctx.flag("Performance", "the performance chart is an illustration of the current allocation, not the account's track record")
    else:
        ctx.flag("Performance", "no price history for any position: performance slide skipped")
    bond_page(ctx, holdings)
    # spotlights: single securities and funds
    for h in holdings:
        if h.get("spotlight") and h.get("symbol"):
            security_page(ctx, h, prices_base.get(h["symbol"]), bench_base, bench_name)
        if h.get("fund_detail") and h.get("symbol"):
            fund_page(ctx, h)
    # structured products held
    if ctx.case.get("products"):
        positions = [load_position(ctx, raw, base) for raw in ctx.case["products"]]
        to_reporting(ctx, positions)
        sp_overview(ctx, positions, "Structured products")
        for p in positions:
            sp_product_pages(ctx, p, "Structured products")
    messages_slide(ctx, ctx.case.get("titles", {}).get("assessment") or "Assessment and next steps", "Assessment")
    sources_slide(ctx, ["Weights: market values from the case file, in " + ctx.ccy + ".",
                        "Effective number of positions: 1 / sum of squared weights.",
                        "Return, volatility and drawdown: from adjusted daily closes over the period shown; past performance is no guide to the future.",
                        "Fund data: Yahoo Finance fund profile; check fees and holdings against the latest factsheet before sending."])
    closing(ctx)
    fill_agenda(ctx, ag)
    return ctx.deck


def bond_page(ctx: Context, holdings: list[dict]) -> None:
    """Direct bonds: yield, duration, maturity ladder, issuer and rating -- when the inputs give
    at least a maturity per bond (plus a price or a yield)."""
    rows, notes = A.bond_rows(holdings, ctx.as_of)
    bonds_w = sum(h.get("weight") or 0 for h in holdings if (h.get("asset_class") or "").lower() == "bonds")
    if not rows:
        if bonds_w > 0:
            ctx.flag("Bonds", "no bond detail (maturity, coupon, price or yield): bond analysis slide skipped")
        return
    for n in notes:
        ctx.flag("Bonds", n)
    w = sum(r.get("weight") or 0 for r in rows) or 1
    def wavg(key):
        vals = [(r.get("weight") or 0, r.get(key)) for r in rows if r.get(key) is not None]
        tot = sum(x for x, _ in vals)
        return sum(x * v for x, v in vals) / tot if tot else None
    ytm, dur, yrs = wavg("ytm"), wavg("mod_duration"), wavg("years")
    s = content(ctx, ctx.case.get("titles", {}).get("bonds") or
                (f"Direct bonds yield {pct(ytm, 2)} on average, with a modified duration of {dur:.1f} years"
                 if ytm is not None and dur is not None else "Direct bonds: yield, duration and maturities"),
                f"{len(rows)} bonds, {pct(w, 0)} of the portfolio · weights by market value", section="Allocation")
    kpi_row(s, [(pct(w, 1), "Direct bonds", "share of the portfolio"), (pct(ytm, 2), "Yield to maturity", "weighted"),
                (f"{dur:.1f}" if dur is not None else NA, "Modified duration", "years, weighted"),
                (f"{yrs:.1f}" if yrs is not None else NA, "Average maturity", "years, weighted"),
                (f"{-dur * 0.01:+.1%}" if dur is not None else NA, "Price effect of +1% in yields", "-duration x 1%")], h=1.05)
    ladder: dict[int, float] = {}
    for r in rows:
        ladder[r["maturity_date"].year] = ladder.get(r["maturity_date"].year, 0) + (r.get("weight") or 0) / w
    years = sorted(ladder)
    xml, wb = C.bars([str(y) for y in years], {"Share of bonds": [round(ladder[y], 6) for y in years]},
                     horizontal=False, colors=[BLUEBERRY], fmt="0%")
    top = BODY_T + 1.25
    s.text(BODY_L, top, 4.3, 0.3, ["Maturity ladder"], 10, bold=True, fit=False)
    s.chart(BODY_L, top + 0.3, 4.3, BODY_B - top - 0.65, xml, wb)
    table = [["Bond", "Coupon", "Maturity", "YTM", "Mod. dur.", "Rating"]]
    for r in sorted(rows, key=lambda r: r["maturity_date"])[:12]:
        table.append([r.get("name") or r.get("isin") or NA, pct(r.get("coupon"), 2), day(r["maturity_date"]),
                      pct(r.get("ytm"), 2) + ("*" if r.get("ytm_source") == "calculated" else ""),
                      f"{r['mod_duration']:.1f}" if r.get("mod_duration") is not None else NA, r.get("rating") or NA])
    s.table(BODY_L + 4.6, top, BODY_W - 4.6, table, size=10, max_h=BODY_B - top - 0.35)
    s.caption(BODY_L, BODY_B - 0.3, BODY_W, "* yield calculated from price, coupon and maturity (annual coupons, accrued interest "
              "ignored); duration and the +1% effect are first-order estimates. Ratings as given in the inputs.")
    ctx.source("Bond analytics: yield to maturity and duration calculated by O01 where the inputs give only price, coupon and maturity")


def security_page(ctx: Context, h: dict, ser, bench, bench_name) -> None:
    info = ctx.market.info(h["symbol"])
    name = h.get("name") or info.get("longName") or h["symbol"]
    ret = A.total_return(ser.closes) if ser else None
    s = content(ctx, ctx.case.get("titles", {}).get(h["symbol"]) or f"{name}: {pct(ret, 1, sign=True)} over the period",
                f"{h['symbol']} · {info.get('sector') or info.get('quoteType') or ''} · weight {pct(h.get('weight'), 1)}", section="Positions")
    if ser and ser.closes:
        series_list = [ser] + ([bench] if bench and bench.closes else [])
        dates, cols = A.align(series_list)
        named = {name: [round(c / cols[0][0] * 100, 3) if c and cols[0][0] else None for c in cols[0]]}
        if len(cols) > 1:
            first = next((c for c in cols[1] if c), None)
            named[bench_name] = [round(c / first * 100, 3) if c and first else None for c in cols[1]]
        xml, wb = C.lines_over_dates(dates, named, colors=[ORANGE, BLUEBERRY])
        s.chart(BODY_L, BODY_T, 6.4, BODY_B - BODY_T - 0.35, xml, wb)
        s.caption(BODY_L, BODY_B - 0.3, 6.4, f"In {ctx.ccy}, rebased to 100. Source: Yahoo Finance, adjusted daily closes and FX.")
    facts = [("Market cap", money(info.get("marketCap"), info.get("currency") or "", short=True)),
             ("P/E trailing", f"{info['trailingPE']:.1f}" if info.get("trailingPE") else NA),
             ("P/E forward", f"{info['forwardPE']:.1f}" if info.get("forwardPE") else NA),
             ("Dividend yield", pct(info.get("dividendYield") / 100 if info.get("dividendYield") and info["dividendYield"] > 1 else info.get("dividendYield"), 2)),
             ("52-week range", f"{info['fiftyTwoWeekLow']:,.2f} – {info['fiftyTwoWeekHigh']:,.2f}" if info.get("fiftyTwoWeekLow") else NA),
             ("Analyst target (mean)", f"{info['targetMeanPrice']:,.2f}" if info.get("targetMeanPrice") else NA),
             ("Analysts", str(info.get("numberOfAnalystOpinions") or NA)),
             ("Volatility", pct(A.volatility(ser.closes) if ser else None, 1)),
             ("Max drawdown", pct(A.max_drawdown(ser.closes) if ser else None, 1))]
    s.table(BODY_L + 6.65, BODY_T, BODY_W - 6.65, [["Fact", "Value"]] + [list(f) for f in facts], size=10, max_h=BODY_B - BODY_T - 0.35)
    s.caption(BODY_L + 6.65, BODY_B - 0.3, BODY_W - 6.65, "Yahoo Finance; analyst figures are third-party consensus, not SYZ views.")
    if not info:
        ctx.flag(name, "no Yahoo profile: facts shown as n/a")
    ctx.source("Company facts and consensus: Yahoo Finance quote summary")


def fund_page(ctx: Context, h: dict) -> None:
    f = ctx.market.fund(h["symbol"])
    name = h.get("name") or f.get("name") or h["symbol"]
    if not f:
        ctx.flag(name, f"no Yahoo fund data for {h['symbol']}: fund page skipped")
        return
    r, rc = f.get("returns") or {}, f.get("category_returns") or {}
    one, one_c = r.get("oneYearTotalReturn"), rc.get("oneYearTotalReturn")
    title = ctx.case.get("titles", {}).get(h["symbol"]) or (
        f"{name}: {pct(one, 1, sign=True)} over one year vs {pct(one_c, 1, sign=True)} for its category" if one is not None else f"{name}: fund profile")
    s = content(ctx, title, f"{h['symbol']} · {f.get('category') or 'category n/a'} · weight {pct(h.get('weight'), 1)}", section="Positions")
    facts = [["Fact", "Value"], ["Fund family", f.get("family") or NA], ["Category", f.get("category") or NA],
             ["Legal type", f.get("legal_type") or NA], ["Expense ratio", pct(f.get("expense_ratio"), 2)],
             ["Turnover", pct(f.get("turnover"), 0)],
             ["Stocks / bonds / cash", " / ".join(pct((f.get("asset_mix") or {}).get(k), 0) for k in ("stock", "bond", "cash"))]]
    s.table(BODY_L, BODY_T, 4.3, facts, size=10, max_h=2.6)
    labels = ["YTD", "1 year", "3 years", "5 years (avg p.a.)"]
    keys = ["ytdReturnPct", "oneYearTotalReturn", "threeYearTotalReturn", "fiveYrAvgReturnPct"]
    xml, wb = C.bars(labels, {"Fund": [r.get(k) for k in keys], "Category": [rc.get(k) for k in keys]},
                     horizontal=False, colors=[ORANGE, GREY])
    s.text(BODY_L, BODY_T + 2.3, 4.3, 0.3, ["Returns vs category"], 10, bold=True, fit=False)
    s.chart(BODY_L, BODY_T + 2.6, 4.3, BODY_B - BODY_T - 2.95, xml, wb)
    top = (f.get("top_holdings") or [])[:10]
    if top:
        xml, wb = C.bars([t["name"] or t["symbol"] for t in top], {"Weight in fund": [t["weight"] for t in top]}, colors=[BLUEBERRY])
        s.text(BODY_L + 4.6, BODY_T, BODY_W - 4.6, 0.3, ["Ten largest holdings"], 10, bold=True, fit=False)
        s.chart(BODY_L + 4.6, BODY_T + 0.3, BODY_W - 4.6, BODY_B - BODY_T - 0.65, xml, wb)
    s.caption(BODY_L, BODY_B - 0.28, BODY_W, "Source: Yahoo Finance fund profile; check fees and holdings against the fund's latest factsheet.")
    ctx.source("Fund facts: Yahoo Finance fund profile, holdings and performance modules")
    ctx.flag(name, "fund fees and holdings come from Yahoo: confirm against the official factsheet")


# ------------------------------------------------------------------ entry point
def build(case_path: Path, market: Market, out: Path) -> tuple[Path, Context]:
    case = json.loads(case_path.read_text(encoding="utf-8"))
    base = case_path.parent
    # "inputs": any files (PDF, HTML, CSV, Excel) read and sorted automatically; what the case
    # file states itself wins over what was read.
    if case.get("inputs"):
        found = ingest([(base / p).resolve() for p in case["inputs"]], currency=case.get("currency"))
        for key in ("holdings", "products", "prices"):
            if found.case.get(key) and not case.get(key):
                case[key] = found.case[key]
        case.setdefault("type", found.case["type"])
        case.setdefault("_ingest_flags", []).extend(found.flags)
    as_of = date.fromisoformat(case["as_of"]) if case.get("as_of") else date.today()
    market.as_of = market.as_of or as_of
    price_files = [(base / (p["file"] if isinstance(p, dict) else p)).resolve() for p in case.get("prices", [])]
    if price_files:
        market.client = FirstOf(market.client, CsvPrices(price_files))
    ctx = Context(case, market, as_of, case.get("currency", "CHF"))
    for where, what in case.get("_ingest_flags", []):
        ctx.flag(where, what)
    if price_files:
        ctx.source("Price files: " + ", ".join(p.name for p in price_files))
    kind = case.get("type")
    if kind == "sp_review":
        build_sp_review(ctx, base)
    elif kind == "client_review":
        build_client_review(ctx, case_path.parent)
    else:
        raise ValueError(f"case type must be 'sp_review' or 'client_review', not {kind!r}")
    ctx.deck.save(out)
    return out, ctx
