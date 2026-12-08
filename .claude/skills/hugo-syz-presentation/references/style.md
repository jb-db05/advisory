# House style and page check

Read this when checking the rendered pages, or when building a slide by hand with `d.page`.

## Page

- Template slide "Title": statement title (template style, regular weight) and subtitle at
  13 pt; Syz logo top right from the template.
- Cover: template "Cover Slide 2" with the photo; one grey line above the title.
- End: `finish()` adds Important Information and the closing page.

## Type (four sizes, enforced by `finish()`)

| Size | Used for |
| --- | --- |
| 22 pt | slide titles, big figures |
| 13 pt | subtitles, step and point headings, notes |
| 11 pt | body text, chart axes, labels and legends, card titles |
| 9 pt | footnotes and sources |

Font: Nunito Sans (template theme). Bold only for figures and headings.

## Colour

Navy (Space blue) text; Tiger orange for the figure that carries the message and the closing
note's rule; Space blue for the other figures; grey for explanatory lines. Charts: theme
accents in order - light blue, green, gold, orange - as a soft vertical gradient; a single
context series in light grey `E3E7F2` with navy labels.

## Charts (house_chart_style, applied by `finish()`)

Native PowerPoint charts, editable. Text tx2 in the theme font at 11 pt; soft axis line and
gridlines (tx2 at 15%); category labels low; bar gap 100 and overlap −24; values on bars where
there are ≤ 10 bars; legend at the bottom only with 2+ series; line colours kept as drawn
(blue for the reference, orange for our solution, dashed grey for strikes and levels).

## Page check (every page, after QC)

- Title on one line; subtitle on one line.
- No figure wraps; no text overflows its block; no label collides with a marker or axis.
- Exactly 22/13/11/9 pt (count `sz` values in slide and chart XML if unsure).
- Chart card and text column top-aligned at 2.70 in; nothing below 7.12 in except the footnote.
- Footnote present with source and date; model and hypothetical values said so.
- No client names, no account numbers.
