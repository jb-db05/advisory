---
name: hugo-syz-presentation
description: Builds client presentations on any subject in Hugo's Syz house style - a photo cover, one statement title per slide with a 'Section · what it shows · status' subtitle, a fixed grid of a text column beside a white chart card, big figures with circle icons from the Syz brand kit, native charts in the theme-accent gradient style, at most four font sizes (22/13/11/9), sourced figures and footnotes, closed by the template's Important Information and closing pages. Turns any brief, notes, data, term sheet, research or existing deck into a storyline, picks one recipe per slide from a catalogue of nine layouts, and renders a QC'd PowerPoint. Use when asked for a presentation, deck, slides, pitch, explainer or educational presentation in Hugo's style, the house style, 'like the crash protection deck', a Syz presentation for a client, Trustees or committee, or to rework a deck into this format.
---

# Hugo SYZ presentation

Makes any subject look like the reference deck: calm, educational, high level. The look comes
from a fixed grid, nine slide recipes, the house chart style and four type sizes; the content
comes from the user's material. [examples/crash_protection.py](examples/crash_protection.py) is
one finished deck built this way: copy its pattern, not its subject.

Requires: the `syz-advanced-design` skill in the same skills folder, the Syz template repository
`syz-formating` (path in `SYZ_REPO`), Python with `python-pptx`, `lxml`, `pandas`, `yfinance`;
LibreOffice and `pdftoppm` for QC.

## Workflow

1. **Read everything the user gives** (brief, notes, PDF, data, an old deck). Note the audience
   (client, Trustees, committee, internal), the decision they must take, and every figure with
   its source and date.
2. **Write the storyline before any code**: one sentence per slide, which becomes its title.
   Follow the arc in [references/storyline.md](references/storyline.md) - why it matters →
   what history or the data shows → our approach → how it works → assumptions → results →
   where the result comes from → next steps. 6-10 content slides; an explainer 3-5.
3. **Give each slide one recipe** from [references/recipes.md](references/recipes.md) by what
   the slide must do (context, lesson, approach, mechanics, assumptions, results, breakdown,
   plan). Alternate chart-right and chart-left recipes; never the same recipe twice in a row.
4. **Get the figures from sources only.** Market data with `closes(ticker, start, cache=csv)`
   (Yahoo Finance, cached so the deck rebuilds identically); terms and yields from the user's
   documents; model values (option premiums, scenarios) computed in the script and labelled
   "model", "illustrative" or "assumption" on the slide and in its footnote. Never type a price.
5. **Write the build script** in the scratchpad or `output/`:
   ```python
   import sys; sys.path.insert(0, ".claude/skills/hugo-syz-presentation/scripts")
   from hugo_deck import HugoDeck, closes, T
   d = HugoDeck()
   d.cover("Title of the deck", "Education · subject · Month YYYY")
   d.figures_and_chart("Statement title", "Section · what it shows · status",
       figures=[("trending_down", "−34%", "One line that explains the figure", T.TIGER_ORANGE)],
       chart_title="What the chart shows", mono=True,
       chart=lambda s, x, y, w, h: d.bar_chart_adv(s, x, y, w, h, cats, {"Series": vals}, legend=False),
       footnote="Source: ..., to YYYY-MM-DD.")
   d.finish("output/deck.pptx")      # disclaimer, closing, chart style, 4 font sizes, save
   ```
   Every recipe takes `chart` as a callable `(slide, x, y, w, h)` drawing one native chart
   (`bar_chart_adv`, `xy_chart`, `date_chart`, `waterfall` from syz-advanced-design) in the
   area given; `finish()` restyles all charts and snaps all text to 22/13/11/9 pt.
6. **QC**: `python .claude/skills/syz-advanced-design/scripts/qc.py output/deck.pptx`. Fix every
   error, then delete old page PNGs and look at every page against
   [references/style.md](references/style.md): nothing wraps that should not, no label overlaps,
   figures fit on one line, footnote present on every content slide.
7. **Hand over** the .pptx and PDF, the storyline, the list of model or hypothetical values,
   and the sources with dates.

## Rules

- One message per slide; the title states it in one line (≤ ~60 characters).
- Subtitle pattern: `Section · what the slide shows · status` (status: illustrative,
  assumptions not forecasts, subject to approval...).
- Four sizes only: 22 titles and figures, 13 subtitles and headings, 11 body and charts,
  9 footnotes. Figures ≤ ~8 characters at 22 pt ("> −30%", not "Beyond −30%").
- Body text ≤ ~40 words per slide outside the chart; one closing note at most.
- Colours: navy for text, Tiger orange for the figure that matters, Space blue for the others;
  charts use the theme accents in order; a single context series is light grey (`mono=True`).
- Icons: the Syz brand kit first (40 official Syz icons + 24 finance icons, bundled in
  `assets/brand-icons/`), Material Symbols only for ideas it lacks; same icon for the same idea
  throughout. Names, meanings and lookup order: [references/icons.md](references/icons.md).
- Every content slide ends with a footnote: source and date, model and assumptions.
- No client names, account numbers or personal data in slides or file names.
- Cover, Important Information and closing pages always come from the template.

## Example

Request: "Make a presentation for the committee on adding gold to the portfolio, Hugo style."

1. Storyline: "Gold has protected in some crises, not all" / "Real yields drive gold most of the
   time" / "Our approach: 5% core, built up on weakness" / "How we would buy it: ETF vs
   physical" / "Three hypotheses for next year" / "What 5% of gold changes in each" / "How we
   would put it in place".
2. Recipes: figures_and_chart (mono) → chart_and_points → overview → points_and_chart →
   table_slide → kpis_and_chart → plan_and_chart.
3. Data: `closes("GC=F")`, `closes("^TNX")`, crisis windows; hypotheses marked as assumptions.
4. Build, QC (0 errors), look at every page, hand over with sources.

## Not for

- Restyling a deck in place keeping its slides: use the repository's `syz-restyle`.
- Structured product proposal or review books from term sheets: `syz-presentation-builder` /
  `syz-client-presentations`.
- Word documents and weekly market summaries.
