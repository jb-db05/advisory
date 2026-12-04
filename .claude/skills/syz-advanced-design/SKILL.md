---
name: syz-advanced-design
description: Builds sophisticated, visually polished SYZ PowerPoint presentations in the advanced Syz design style, on the official Syz template and the Syz Visual Guidelines. Adds to the repository's syz.compose library the elements that make a deck look designed rather than assembled - gradient icons from a bundled Syz icon set, white rounded cards with soft orange or blue shadows, numbered step flows, outcome and scenario cards, KPI rows and tiles, chart cards, payoff and price charts with strike and barrier lines, and strong gradient call-outs - with yfinance market data and a render-and-check QC step. Use when asked for a Syz-style, premium, educational, sales or pitch presentation, slides that are more visual, use icons or follow the visual guidelines, an explainer deck on a product or market, or to make an existing Syz deck look more advanced.
---

# SYZ advanced design

Produces decks that look like the Syz design team made them: one message per slide, white
rounded cards on soft shadows, gradient icons, native charts in the palette, generous space.

The scaffold (template, cover, title, kicker, standfirst, tables, disclaimer, closing) comes from
the repository's `syz/compose.py`. This skill adds the design layer in
[scripts/syz_advanced.py](scripts/syz_advanced.py) and the icon set in `assets/icons/`.
Run the scripts; do not rewrite them.

## Workflow

1. **Get the content and the message.** Read every input (term sheet, notes, PDF, data). Write
   the storyline first as one sentence per slide: that sentence becomes the slide title. 4-8
   content slides is the usual length; an explainer is 2-4.
2. **Pick a recipe per slide** from [references/layouts.md](references/layouts.md): mechanics →
   steps; outcomes → scenarios + payoff chart; market context → chart card + KPI tiles;
   key points → features + call-out; terms → kpi_list or `data_table`. Never two
   identical recipes in a row.
3. **Choose icons by meaning** from [references/icons.md](references/icons.md). One icon per
   idea, the same icon for the same idea across the deck.
4. **Get figures from sources only.** Prices via `closes()` (Yahoo Finance, cached to CSV so the
   deck rebuilds identically); terms from the user's documents. A hypothetical value says
   "hypothetical" on the slide and in the footnote. Chart rules:
   [references/charts-data.md](references/charts-data.md).
5. **Write the build script** in the scratchpad or `output/`. Use the guideline style
   (`page`, `section`, `chart_box`, `stats`, `flow`, `donut`, `timeline_h`, `message`) by default:
   ```python
   import sys; sys.path.insert(0, ".claude/skills/syz-advanced-design/scripts")
   from syz_advanced import AdvancedDeck, closes, T
   d = AdvancedDeck(name="Deck name")            # name goes in the spaced footer
   d.cover("Title", kicker="EDUCATION", subtitle="...", dateline="December 2026")
   d.section(1, "Why it matters")                # orange gradient divider
   s = d.page("Short message title", "One plain subtitle", "Section 1  |  Why it matters")
   y = d.top_in(s)
   d.stats(s, [("timer", "-34%", "COVID-19, in 33 days", T.TIGER_ORANGE), ...], y=y)
   x, y2, w, h = d.chart_box(s, d.LEFT, y + 1.8, d.WIDTH, 3.4)
   d.bar_chart_adv(s, x, y2, w, h, cats, {"S&P 500": vals}, legend=False)
   d.footnote(s, "Source / hypothetical note.")
   d.disclaimer(); d.closing(); d.save("output/deck.pptx")
   ```
   Geometry is in inches: content from `d.LEFT` (0.60) over `d.WIDTH` (10.49), from
   `d.top_in(s)` down to `d.BOTTOM` (7.49); `d.cols(n)` gives equal columns, `d.GAP` = 0.18.
   A full worked deck in this style: [examples/guideline_style.py](examples/guideline_style.py).
6. **QC and look.** Run
   `python .claude/skills/syz-advanced-design/scripts/qc.py output/deck.pptx`. Fix every ERROR,
   then open `contact_sheet.png` and a full-size page of each recipe and check against
   [references/qc-checklist.md](references/qc-checklist.md). Iterate until clean.
7. **Hand over** the .pptx (and the PDF from the QC folder if asked), the list of hypothetical
   values, the data sources and dates, and any open points.

## Reference layout: client education (house standard)

The reference deck is the DECU EUR/USD explainer: photo cover, 2-5 content slides, each
with the template title (regular weight) and one subtitle line, **cards with gradient icons
on the left and one chart card on the right**, a source line at the foot.

```python
d = AdvancedDeck()
d.photo_cover("Product in two pages", "Education · topic · December 2026")
s = d.ref_slide("A message title", "Topic · what the slide shows · illustrative")
d.steps(s, [(icon, title, body)] * 3, x=d.REF_LX, y=d.REF_TOP, w=d.REF_LW, h=0.95, gap=0.16)
d.mini_cards(s, [(icon, title, body), (icon, title, body)], y=6.07)
x, y, w, h = d.ref_chart_card(s, "Chart title", icon="show_chart")
d.xy_chart(s, x, y, w, h, ...)          # or date_chart / bar_chart_adv / ring + legend_list
d.footnote(s, "Source ..."); d.disclaimer(); d.closing()
```

Left column alternatives: `scenarios` (2 outcome cards) + `kpi_list` (3 rows). Cards are clean
by default: white, fine `E3E7EE` border, faint neutral shadow, **no orange halo**
(`CARD_GLOW = True` restores the old glow). Charts keep the legend at the bottom.

## Guideline style (section dividers, figures on white)

From the Syz Visual Guidelines (section dividers p.31, data display p.34, buttons p.38,
PowerPoint best practice p.42). **Smooth, not boxy:** at most one glow box per slide, figures
sit on white, icons in gradient circles joined by hairlines, a slide reads in five seconds.

| Method | Use |
| --- | --- |
| `page(title, subtitle, section)` | content slide: big Tiger→Mango gradient title, regular navy subtitle, vertical spaced "SECTION n \| NAME" label at the left edge, spaced footer |
| `section(n, title)` | full orange gradient divider, logo top centre, "SECTION n" + big white title |
| `glow_box(s, x, y, w, h)` | big white rounded box, soft orange glow: the one container on a slide |
| `chart_box(s, x, y, w, h, title)` | glow box with a quiet navy title; returns the chart area |
| `stats(s, [(icon/None, figure, label, colour)], y)` | big figures on white split by thin vertical hairlines (put inside a glow box or not) |
| `flow(s, [(icon, title, body)], y, line=, numbered=)` | horizontal process: icon buttons on a gold hairline, 01/02/03, title, one line |
| `donut(s, [(label, value, note, colour)], x, y, w, h, centre=)` | thin ring with the title in the middle, 2-column legend (square, CAPS label in series colour, grey note) |
| `timeline_h(s, [(date, text)], y)` | gradient line, white-ringed dots alternating orange / navy |
| `message(s, text, y, icon=)` | the take-away sentence with an icon button, no box |
| `pill(s, x, y, text)` | primary button: gradient pill, white bold text, blue 20% shadow |

Writing rules for this style: titles of 3-7 words; subtitles one short line; labels under
figures of 2-6 words; one `message` per slide at most; no body paragraphs. Numbers go in
`stats`, not in sentences. Never stack more than one row of cards; if a slide needs more
than ~40 words, split it. Charts use the light styling (no value axis line, faint gridlines,
legend on top); drop the legend for a single series.

The card components below (`icon_card`, `steps`, `features`, `scenarios`, `kpi_list`,
`kpi_tiles`, `gradient_callout`) are still available but are boxier: use them sparingly,
never more than one card group per slide.

## Components (AdvancedDeck)

| Method | Use |
| --- | --- |
| `icon(s, name, x, y, size, variant)` | `g` gradient glyph, `c` white glyph in gradient circle, `w` white, `b` Blueberry |
| `card(s, x, y, w, h, tone)` | white rounded box, soft shadow; tone `orange`/`blue`/`good`/`bad` |
| `icon_card(..., layout="left"/"top")` | card with circle icon, title, body |
| `steps(s, [(icon, title, body)], x, y, w, h)` | numbered vertical process, tones alternate |
| `features(s, [(icon, title, body)], y, h)` | row of 2-4 cards, icon on top |
| `scenarios(s, [(icon, condition, figure, sub, tone)])` | outcome cards with a big figure |
| `kpi_list(s, [(icon, figure, label)])` | figures in rows split by hairlines |
| `kpi_tiles(s, [(icon, figure, label)], y, h, x, w)` | tiles with centred figure |
| `chart_card(s, x, y, w, h, title, icon)` | card with icon title; returns the chart area |
| `xy_chart(...)` | payoff / profile lines, dashed verticals (strike) |
| `date_chart(...)` | price history with flat reference lines (strike, barrier) |
| `bar_chart_adv(...)` | columns or bars with labels |
| `waterfall(s, x, y, w, h, [(label, contribution)])` | contribution breakdown (scenario attribution), positive green, negative orange, total navy |
| `gradient_callout(s, text, title=, icon=)` | the strong orange box, once per slide at most |
| `label(s, x, y, text, icon)` | small orange caps label over a block |
| `text(s, x, y, w, h, lines, size, ...)` | text box; lines may be `(text, {size, colour, bold})` |

Everything in `syz.compose.Deck` is still there: `agenda`, `divider`, `data_table`, `term_table`,
`donut_chart`, `timeline`, `process_flow`, `button`, `soft_background`, `footnote`. See the
repository's `SKILL.md` for those.

## Rules that are never relaxed

- The template's cover, *Important Information* and closing pages frame every deck.
- Palette and type only from `syz/tokens.py`: Nunito Sans, Tiger / Mango / Gold / Blueberry /
  Space, secondary colours only for data, at most three per slide. Small orange text uses
  `RUST` (C2500A) for contrast. Summary in [references/design-system.md](references/design-system.md).
- No grey text boxes: content sits on white cards with shadows, or directly on white.
- One message per slide; the orange title states it; the vertical label names the section.
- Smooth layout: one glow box per slide at most, figures on white, no walls of text boxes.
- No invented figures; no client names or account numbers in slides or file names.
- If an icon is missing, add its Material Symbols name to `scripts/icons.txt` and re-render
  (instructions in [references/icons.md](references/icons.md)); never substitute emoji in a
  designed deck.

## Example

Request: "Make two educational slides on a EUR/USD DCI, Syz style, with icons and a real chart."

1. Storyline: "A DCI pays a higher coupon in exchange for a possible conversion" / "Two
   outcomes at maturity, both with the coupon" / "Where the strike sits against one year of
   EUR/USD".
2. Recipes: steps + kpi_list; scenarios + call-out + payoff chart card; date chart card + 3 tiles.
3. Spot from `closes("EURUSD=X", ...)`; strike and coupon marked hypothetical.
4. `python .claude/skills/syz-advanced-design/examples/dci_explainer.py output/dci.pptx` then
   `qc.py output/dci.pptx`: 7 slides, 0 errors; contact sheet checked.

## Not for

- Restyling an existing deck in place: use the repository's `syz-restyle` (`restyle.py`).
- Structured products proposal or review decks from a sheet or term sheets: use
  `syz-presentation-builder` / `syz-client-presentations`; this skill can then polish slides.
- Word documents and weekly market summaries.
