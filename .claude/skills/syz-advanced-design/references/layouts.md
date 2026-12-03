# Slide recipes

Each recipe is one message. Coordinates in inches; `y = d.top_in(s)`.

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
