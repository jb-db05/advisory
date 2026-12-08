# Slide recipes (HugoDeck)

Read this when choosing the layout of each slide. Each recipe builds one full slide on the
house grid and returns it. `chart` is always a callable `(slide, x, y, w, h)` that draws one
native chart; useful bodies:

- `d.bar_chart_adv(s, x, y, w, h, categories, {name: values}, legend=False, labels=True)`
- `d.xy_chart(s, x, y, w, h, xs, {name: (ys, colour, width, dash)}, y_range=, x_major=, vlines={name: (x, colour)})`
- `d.date_chart(s, x, y, w, h, dates, {name: (values, colour, width)}, refs={name: (level, colour, "dash")})`
- `d.waterfall(s, x, y, w, h, [(label, contribution), ...], total_label="Total")`

Grid (inches): text column x 0.60 w 5.00; chart card x 5.90 w 5.19; wide card on the left
x 0.60 w 6.0-6.4 with text 0.40 to its right; content from y 2.70 to 7.12; footnote at 7.60.
A picture of every recipe: `assets/reference_contact_sheet.png` (slides in the order below).

| Recipe | Layout | Use for | Content limits |
| --- | --- | --- | --- |
| `figures_and_chart(title, subtitle, figures, chart_title, chart, chart_icon, footnote, mono)` | 3 figures with circle icons left, chart card right | Context, why it matters | figures: `(icon, figure, text, colour)`, 2-3; `mono=True` for one context series |
| `chart_and_points(title, subtitle, chart_title, chart, points, note, footnote, chart_icon, chart_w=6.2)` | wide chart left, icon points right, note | Lessons from data, comparisons | points: `(icon, heading, line)`, 3-4 |
| `overview(title, subtitle, parts, centre, centre_sub, figures, pillars, footnote)` | ring + legend, 2 figures, 3 pillars below | Approach, allocation, the proposal in one picture | parts: `(name, share, detail, colour)` 3-5; figures `(figure, text, colour)`; pillars `(icon, title, body)` x3 |
| `points_and_chart(title, subtitle, steps, chart_title, chart, extras, footnote, chart_icon)` | numbered steps (+2 analogies) left, chart right | How it works | steps 3, extras 0-2 |
| `chart_steps_figures(title, subtitle, chart_title, chart, steps, figures, footnote, chart_icon, chart_w=6.0)` | wide chart left, steps + 2 figures right | Variant, cost, trade-off | steps 3; figures `(figure, text, colour)` x2, ≤ 8 characters |
| `table_slide(title, subtitle, header, rows, message, footnote, first_col_share)` | full-width table, message line | Hypotheses, terms, comparisons | ≤ 7 columns, ≤ 6 rows |
| `kpis_and_chart(title, subtitle, kpis, chart_title, chart, note, footnote, chart_icon)` | one row per case left, chart right | Results by case | kpis `(icon, figure, label)` 3-5 |
| `chart_and_figures(title, subtitle, chart_title, chart, figures, note, footnote, chart_icon, chart_w=6.4)` | wide chart (waterfall) left, icon figures right, note | Breakdown, attribution | figures `(icon, figure, text, colour)` x3 |
| `plan_and_chart(title, subtitle, steps, chart_title, chart, rules, rules_label, footnote, chart_icon)` | dated steps + rules left, monitoring chart right | Next steps, implementation, monitoring | steps `(icon, date, action)` x3; rules `(figure, text, colour)` x2 |

Also: `d.cover(title, line)`, `d.page(title, subtitle)` for a free slide on the same grid
(then `icon_figures`, `point_list`, `kpi_list`, `card_chart`, `note`, `footnote`), and
`d.finish(path)`.

## Choosing

- Data that tells the story → a chart recipe; the chart takes the card, words take the column.
- No chart for the slide → `table_slide` or `overview`; do not invent a chart.
- Alternate chart right (figures_and_chart, points_and_chart, kpis_and_chart, plan_and_chart)
  and chart left (chart_and_points, chart_steps_figures, chart_and_figures).
