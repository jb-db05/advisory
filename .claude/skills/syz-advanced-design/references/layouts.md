# Slide recipes

Each recipe is one message. Coordinates in inches; `y = d.top_in(s)`.

## Guideline-style recipes (default)

Smooth pages: one glow box at most, figures on white, a short subtitle, one take-away line.

| Message | Recipe | Calls |
| --- | --- | --- |
| Headline numbers + evidence | 3 `stats` on white, chart box below | `d.stats(s, items, y=y, h=1.55)`; `d.chart_box(s, L, y+1.8, W, ...)` |
| One chart, one lesson | full-width chart box, `message` under it | `d.chart_box(s, L, y, W, 3.95)`; `d.message(s, text, y=y+4.3)` |
| Allocation | `donut` in a full-width glow box, `message` under it | `d.donut(s, items, L, y, W, 3.9, centre="Portfolio")` |
| Mechanism | `flow` of 3-4 steps, key terms as `stats` in a glow box below | `d.flow(s, items, y)`; `d.glow_box(s, L, y+2.55, W, 1.75)`; `d.stats(..., x=L+0.2, w=W-0.4)` |
| Do / don't, three ideas | `flow(line=False, numbered=False, icon_size=0.95)` + `message` | |
| Payoff or price history | chart box left (w 6.6-6.9), 3 `stats` stacked right, one per call | `d.stats(s, [one], y=y+0.1+i*1.62, x=x2, w=R-x2, h=1.4)` |
| Scenarios | 4 `stats` with icons in one glow box, `message` below | `d.glow_box(s, L, y, W, 2.8)`; `d.stats(..., h=2.3, fig_size=26)` |
| Plan | `timeline_h` of 4-5 dates, rules as `stats` in a glow box | `d.timeline_h(s, items, y=y+0.85)` |
| New part of the story | `section(n, title)` | |

Never two identical recipes in a row; never more than one glow box group per slide.

## Card recipes (boxier, use sparingly)

| Message type | Recipe | Code sketch |
| --- | --- | --- |
| How it works (3-5 steps) | steps left (w 5.6), example terms right as `label` + `kpi_list` | `d.steps(s, items, w=5.6, h=0.9)`; `d.kpi_list(s, rows, x=6.55, y=y+0.42, w=4.54)` |
| Outcomes / scenarios | 2-3 scenario cards left (w 4.6), call-out under them, payoff chart card right | `d.scenarios(...)`; `d.gradient_callout(s, ..., w=4.6)`; `d.chart_card(s, 5.45, y, 5.64, 4.9, ...)` + `d.xy_chart` |
| Market context | date chart card (w 7.0) + 3 stacked KPI tiles right | `d.chart_card` + `d.date_chart(..., refs={"Strike": (K, T.TIGER_ORANGE, "dash")})`; loop `d.kpi_tiles([one], y=y+i*1.66, h=1.5, x=tx, w=d.RIGHT-tx)` |
| Key points / risks | 3-4 feature cards + call-out below | `d.features(s, items, h=2.3)`; `d.gradient_callout(s, ..., y=y+2.75)` |
| Headline numbers | 3-5 KPI tiles across, chart or table below | `d.kpi_tiles(s, items, h=1.6)` then chart card at `y+1.8` |
| Terms of a product | `kpi_list` in two columns, or compose `term_table` | `d.kpi_list(s, a, x=d.LEFT, w=5.1)`; `d.kpi_list(s, b, x=5.99, w=5.1)` |
| Comparison A vs B | two `icon_card(layout="top")` side by side, tones orange/blue, bar chart below | `for (x,w),... in zip(d.cols(2), ...)` |
| Allocation | donut (`d.donut_chart`) left, `kpi_list` legend right | |
| Timeline / schedule | compose `d.timeline` or `d.process_flow` | |
| Agenda / sections | `d.agenda([...])`, `d.divider(title)` | |

Rhythm across a deck: alternate text-led and chart-led slides; never the same recipe twice in a
row; one call-out per slide at most, and not on every slide. Leave white space: if a slide is
less than half full, add a call-out or chart; if it overflows, split it.
