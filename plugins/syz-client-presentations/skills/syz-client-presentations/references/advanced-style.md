# Advanced SYZ style

Read this when the user asks for the **advanced SYZ style** ("advanced syz pres", "like the crash
protection deck", "with icons"), or for slides that are not one of the generator's reviews:
education and explainer decks, strategy notes, internal announcements, one or two slides on a
new process or tool. The generator's review decks keep the standard style in
[writing.md](writing.md); this style is opt-in.

Reference: *Protecting a portfolio against a crash* (Portfolio protection, December 2026), 10
content pages. Its theme, layouts, cover, Important Information and closing pages are in
`assets/advanced_template.pptx`. The building blocks are in `scripts/advanced/syz_advanced.py`.

## The look in one paragraph

A white A4 landscape page. A regular-weight headline that states the message, with a grey
"Section · detail" line under it. Below, two zones: on the left, facts as rows (gradient icon,
ExtraBold head, grey body, hairline separators) or big figures; on the right, a white card with a
hairline border and a very soft shadow that holds the chart, table or screenshot, headed by a
small icon and an ExtraBold 11 pt title. The page ends with an orange accent bar and the
conclusion in one sentence, then a grey source line.

## Page grid (inches, A4 landscape 11.69 × 8.27)

| Zone | Position |
| --- | --- |
| Headline (title placeholder, layout `Title`) | 0.73, 1.13, 10.28 × 0.95, bottom-anchored, regular weight, no insets |
| Subtitle (placeholder 14) | 0.73, 2.09, Nunito SemiBold 13 pt `#2A3252`, "Section · scope · basis" |
| Content | x 0.60 → 11.09, y 2.70 → 7.12 |
| Two zones | left 0.60 → 5.60 (5.0 wide); right card 5.90 → 11.09 (5.19 × 4.42) |
| Full-width band | a rule at about 5.40, then three columns of 3.20 every 3.65 |
| Source line | 0.60, 7.60, 10.49 wide, Nunito Sans 9 pt `#66708A` |

Swap the sides when the chart is the first thing to read (the card goes left at 0.60, rows on the
right at 7.00 to 7.84).

## Type

| Role | Face | Size | Colour |
| --- | --- | --- | --- |
| Headline | template title (Nunito Sans), not bold | template | ink `#202945` |
| Subtitle, callout | Nunito SemiBold | 13 | `#2A3252` / ink |
| Row head, column head | Nunito Sans ExtraBold | 13 | ink |
| Card title | Nunito Sans ExtraBold | 11 | ink |
| Key figure | Nunito Sans ExtraBold | 22 | orange `#FF6C0E` for the figure that carries the message, ink for the others, blueberry `#4B5F80` or rust `#C2500A` to match a series |
| Body under a head | Nunito Sans | 11 | grey `#66708A` |
| Caps label ("RULES WE FOLLOW") | Nunito Sans ExtraBold, caps | 11 | rust `#C2500A` |
| Table | Nunito Sans | 11 | header orange bold; first column ink bold; cells `#2A3252` |
| Source line | Nunito Sans | 9 | grey |

Text boxes have no insets, 3 pt after each paragraph, and grow with their text.
Nunito Sans (ExtraBold) and Nunito SemiBold must be installed where the deck is opened; if they
are not, say so, as PowerPoint would substitute them.

## Colour

Ink `#202945`, ink 2 `#2A3252`, grey `#66708A`, orange `#FF6C0E`, rust `#C2500A`, amber
`#FFA400`, gold `#FFC545`, blueberry `#4B5F80`, mint `#3BAF90`, sky `#79D6FF`.
Lines: separators `#D2D7DF`, card border `#E3E7EE`, chart gridlines `#E9ECF2`; neutral bars (the
market, the benchmark) `#E3E7F2`. Series order: orange, ink, gold, blueberry, mint, sky.
One orange figure per zone: orange marks the message, not every number.

## Components (`syz_advanced.Slide`)

| Method | What it draws | Used for |
| --- | --- | --- |
| `rows(x, y, w, items)` | icon 0.42 in (`_g`) + head 13 pt + body, rules between | 3 to 5 facts, steps "1. … 2. …" |
| `rows(..., circle=True, kpi=True)` | disc icon 0.55 in (`_c`) + 22 pt figure + body | 2 or 3 headline figures |
| `card(x, y, w, h, title, icon)` | white rounded card, `#E3E7EE` border, shadow ink 7% blur 8 pt; returns the inner box | the chart, table or screenshot |
| `bar_chart(x, y, w, h, cats, series)` | native editable chart: no frame, gridlines on values only, labels 9 pt | inside a card |
| `table(x, y, w, rows)` | orange header and rule, grey row rules, no fills | scenario grids |
| `note(x, y, w, text)` | disc icon + SemiBold sentence | the line under a table |
| `callout(x, y, w, text)` | orange gradient bar 0.05 in + SemiBold 13 | the conclusion, once per page |
| `kpi(x, y, w, value, label)` | orange dash + 22 pt figure + grey label | rules, thresholds, a closing figure |
| `legend_row(...)` | colour square + head/sub + figure on the right | allocation lists beside a donut |
| `columns(x, y, w, items)` | icon on top, head, body, side by side | the band of three under a rule |
| `label(x, y, text, icon)` | caps rust label with a small icon | a section inside a page |
| `picture(path, x, y, w, h)` | screenshot fitted with a hairline frame | tools, screens, documents |
| `source(text)` | source and method line | every content page |

`Deck()` opens the template; `cover(title, kicker)`, `slide(title, subtitle)` (always before the
closing pages), `drop_cover()` / `drop_closing()` for an internal one- or two-pager, `save(path)`.

## Icons

Material Symbols Rounded, filled, in the SYZ gradient (orange `#FF6C0E` → amber `#FFA400` →
gold `#FFC545`), 192 px PNG:

- `name_g.png`: gradient glyph, for rows, card titles and columns;
- `name_c.png`: white glyph on a gradient disc, for headline figures and notes.

About 80 are ready in `scripts/advanced/icons/` (shield, trending_down, timer, public, calendar_month,
send, badge, verified_user, ...). Any other Material Symbols name is generated on first use by
`syz_icons.icon(name, circle)`, which downloads the font once from GitHub; `python
scripts/advanced/syz_icons.py --list` lists the names. Pick the icon for its meaning (a shield for
protection, a timer for speed), the same icon for the same idea across the deck, and never more
than one icon per row.

## Writing in this style

- The headline is the message, with its figure when there is one: "Crashes are rare, but they can
  be deep and fast", "A put spread: most of the protection for about half the cost".
- Subtitle: "Section · what is shown · basis" (Why protect / How it works / Strategy / Scenarios /
  Next steps), with "illustrative" when the figures are modelled.
- Row heads are short claims ("Gold: useful, not reliable"); the body gives the figure that proves
  it, in one line of at most about 12 words.
- Numbered heads for a mechanism ("1. You pay a premium", "2. You fix a strike").
- One callout per page, one sentence, starting with what to retain ("Our conclusion: …").
- Every page with a figure carries a source line: source, date of the data, method, and "Past
  performance is not a reliable indicator of future results" where history is shown.
- The rules of [writing.md](writing.md) on tone and confidentiality still apply.

## Build and check

```bash
cd scripts/advanced
python examples/reference_pages.py      # rebuilds three reference pages: a visual check
```

Then convert to PDF (`soffice --headless --convert-to pdf`) and look at every page: no text over
the source line, no head that wraps onto its body, one orange figure per zone, the closing pages
last (client decks) or dropped (internal notes, on request only).
