---
name: syz-client-presentations
description: Produces client-ready SYZ PowerPoint presentations and charts on the SYZ template - Structured Product Portfolio Reviews, Client Portfolio Reviews and equity / underlying chart decks. Reads any mix of inputs (PDF / HTML term sheets, factsheets and reports, CSV / Excel positions, product lists, price files), detects the format, extracts and validates the terms and positions, uses yfinance / Yahoo Finance for prices, FX and fund data, and applies structured-product, equity and bond analysis - payoff diagrams with barrier, breakeven and autocall, barrier distances, scenarios, yield and duration, allocation and concentration. Also builds slides in the advanced SYZ style (gradient icons, cards, big figures) for explainers, strategy notes and announcements. Use when asked for a structured products review, an SP portfolio deck, a client portfolio review, a payoff chart, a stock or underlying chart, slides built from term sheets, factsheets, a positions extract or a list of holdings, or any SYZ slides in the advanced style.
---

# SYZ client presentations

A bundled pure-Python generator builds the decks on the real SYZ template (`assets/S00_template.pptx`). Your job: feed it the inputs, check what it read, write the case file and the messages, review. It computes every figure and refuses to invent missing ones.

**Where to run it.** From this skill's folder (on claude.ai typically `/mnt/skills/user/syz-client-presentations`):

```bash
pip install yfinance openpyxl      # once per session; yfinance is optional, openpyxl required
python scripts/o01.py --sample sp  # setup check: must end with "QC: no issues."
```

In the SYZ Advisory workspace (Claude Code, Windows) use `.\.venv\Scripts\python apps\O01\O01_run.py` with the same options (yfinance cannot be installed there; the built-in Yahoo client is used).

## Workflow

1. **Take whatever the user uploads** (on claude.ai: `/mnt/user-data/uploads/`) and read it all at once:
   ```bash
   python scripts/o01.py --ingest /mnt/user-data/uploads/* --client C-0042 --as-of 2026-10-14 --currency CHF
   ```
   The format is detected from the content, not the extension:

   | Input | What is extracted |
   | --- | --- |
   | PDF term sheet / factsheet / product report | ISIN, issuer, currency, product type, coupon (annualised), strike, barrier and its observation, autocall trigger and schedule, dates, underlyings with Bloomberg → Yahoo symbols and initial levels (checked against the strike), denomination, settlement |
   | PDF portfolio report | position lines carrying an ISIN (flagged: verify) |
   | HTML factsheet / product page / pricer | the same terms from any layout; tables on the page |
   | CSV / TSV / Excel | header row found (preamble skipped), columns mapped in EN / FR / DE, decimal comma and thousands separators detected per file, then classified: **positions** (value / weight / quantity), **product list** (barrier / strike / autocall), **prices** (date + close, long or wide) |
   | Text | terms from pasted term-sheet text |

   It writes a **draft case file** and prints what it found per file and every open point. Product nominals are matched from the positions by ISIN.
2. **Check before writing anything.** Read the report; for any product use `python scripts/o01.py --terms FILE` to see each field's value, `status` and `source`. `missing` / `inconsistent` → ask the user, or set it in the case file's `terms` override (labelled "case file (advisor)"). Never fill a term from memory. See [references/data-sources.md](references/data-sources.md).
3. **Complete the case file** ([references/case-file.md](references/case-file.md)): pseudonym only (`C-0042` — if the user gives a name, replace it and say so), `as_of`, `currency`, type (`sp_review` or `client_review`), benchmark, strategic allocation, nominals the inputs did not give.
4. **Build**: `python scripts/o01.py <case>.json [--prices prices.csv]`. The first line says which market data was used (yfinance, the stdlib Yahoo client, price files, or factsheet prices only). On claude.ai the `.pptx` and an `.preview.html` go to `/mnt/user-data/outputs/`.
5. **Write the messages** (`summary`, `risks`, `opportunities`, `next_steps`) from the printed figures, using [references/analysis.md](references/analysis.md), [references/sp-knowledge.md](references/sp-knowledge.md) and [references/equity-bonds.md](references/equity-bonds.md), in the tone of [references/writing.md](references/writing.md). Rebuild.
6. **Review** against [references/qc-checklist.md](references/qc-checklist.md); fix QC errors (exit code 1); resolve or keep visible every open point.
7. **Hand over** the deck (link it), the open points, and what to confirm with an issuer.

## Charts of an equity or an underlying

```bash
python scripts/o01.py --chart NVDA NESN.SW --vs ^GSPC --period 1y --png
```

Two slides per symbol (price with 50/200-day averages and facts; total return vs the benchmark with beta and correlation) and, with `--png`, a SYZ-style PNG per symbol. Details: [references/equity-bonds.md](references/equity-bonds.md).

## What each deck shows

- **SP review**: summary KPIs; overview with status (On track / Watch / At risk / Called?); allocation by product type, issuer and underlying; per product the terms with their source, the **payoff diagram** (product with and without barrier event vs the underlying, markers for today, barrier and breakeven) and the early-redemption strip for autocalls, then performance since the initial fixing with barrier / strike / trigger lines; scenarios at maturity; assessment; sources and open points.
- **Client review**: summary; allocation vs strategy; concentration, currency, region; **bond slide** (yield, duration, maturity ladder) when positions carry bond details; performance of the current allocation vs benchmark in the reporting currency; single-security and fund pages; structured products held (as above); assessment; sources and open points.

## Rules that are never relaxed

- Every number comes from a named source (input file, case file, yfinance / Yahoo, a price file) or is calculated from them; observed, calculated and assumed figures are labelled on the slide.
- Missing data shows as `n/a` and is an open point. Do not look up prices or terms on the web and type them in.
- Barrier and strike monitoring uses **unadjusted** closes; performance uses adjusted closes **in the reporting currency**.
- A product whose autocall condition was met on a past observation is "Called?" until confirmed with the issuer.
- The template's Important Information and offices pages close every deck.

## Example

Request: "Here are the term sheets and the custody extract for client C-0042. Prepare the review as of 14 October."

1. `--ingest` on the uploads → 3 PDF term sheets, 1 HTML factsheet, positions CSV (French headers, 10 rows); nominals matched by ISIN; open point: "initial fixing level of Palo Alto Networks not found".
2. Complete the draft: benchmark `URTH`, strategic allocation from the user, `spotlight` on the largest stock.
3. Build → 19 slides, QC clean; bond slide: yield 2.6 %, duration 3.5; a low-strike autocall 0.4 pts below its 60 % strike.
4. Write three summary messages and the risks, rebuild, review, hand over the deck and the open points.

## Advanced SYZ style (any other slides)

For the advanced style ("advanced syz", "like the crash protection deck", "with icons"), or for
slides that are not a review (an explainer, a strategy note, one or two slides announcing a tool
or a process), read [references/advanced-style.md](references/advanced-style.md) and build with
the kit, not with `o01.py`:

```python
import sys; sys.path.insert(0, "scripts/advanced")
from syz_advanced import Deck, ORANGE
d = Deck()                                        # assets/advanced_template.pptx
d.cover("Protecting a portfolio against a crash", "Portfolio protection · December 2026")
s = d.slide("Crashes are rare, but they can be deep and fast",
            "Why protect · S&P 500 from peak to trough · last 25 years")
s.rows(0.60, 2.85, 5.0, [("trending_down", "−57%", "Deep: 2008, over 17 months", ORANGE)],
       row_h=1.45, circle=True, kpi=True)
x, y, w, h = s.card(5.90, 2.70, 5.19, 4.42, "S&P 500, fall from peak to trough", "bar_chart")
s.bar_chart(x, y, w, h, ["2008", "2020"], [("S&P 500", [-57, -34])])
s.source("Source: Yahoo Finance, daily closes to 2026-12-03.")
d.save("deck.pptx")
```

Every figure still comes from a named source; the review decks keep the standard style. Render
to PDF and look at each page before handing over. `scripts/advanced/examples/reference_pages.py`
rebuilds three reference pages; the icon catalogue is `references/advanced-icons.png`.

## Not for

Weekly market updates and "week in 7 charts" (separate skills), Excel-only exports, and anything that needs a real client name on the slides.
