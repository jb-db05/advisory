# Routing: which engine for which request

Read after the three questions are answered. Commands run from the workspace root with
`.\.venv\Scripts\python`. `<sheet>` is the proposal sheet, `<tickers>` the checked-symbols JSON,
`<story>` the themes JSON (default `data/G01/in/G01_presentation_themes.json`).

## The matrix

| Objective | PDF | Word | PowerPoint |
| --- | --- | --- | --- |
| Proposal overview | **G01 deck**, full or `--compact` | **G01 Word**, full only | not available: offer PDF or Word |
| Review of an existing proposal (not yet bought) | **G01 deck** on the original sheet, today's prices | **G01 Word**, full only | not available: offer PDF or Word |
| Review of products now held (have fixings, term sheets, positions) | not available: offer PowerPoint | not available: offer PowerPoint | **O01 `sp_review`** (or `client_review` for the whole portfolio) |
| New investment idea | **G01 deck** on a one-to-three-product sheet | **G01 Word**, full only | not available: offer PDF or Word |

Compact applies to the G01 PDF only. For compact Word, offer the full Word document (sections can be
deleted in Word) or the compact PDF. The O01 deck has no length switch: its length follows the
products held. Say so if the user asked for compact.

How to tell the two reviews apart: a proposal that was only presented has no initial fixing.
Products that were bought have an ISIN, a fixing date and initial levels in a term sheet or
positions extract. Ask if unclear.

## Commands

### G01 thematic deck, PDF

```powershell
.\.venv\Scripts\python apps\G01\G01_presentation.py <sheet> --tickers <tickers> --themes <story> `
    [--compact] --out data\G01\out\G01_presentation_<date>[_compact]_vN.pdf
```

- **Full**, about 26 pages: cover; executive summary (KPIs, theme families, three messages);
  protection; approach; coupons and issuers; vol-vs-correlation map and summary table; one page
  per product (case, why this basket, chart, underlyings with consensus, correlation matrix,
  coupon and ten-year replay); disclaimer; closing page.
- **Compact**, about 14 pages for 18 products: cover; executive summary; one portfolio table
  (with each product's weight);
  protection; thematic rationale; three product cards per page; coupons, shock scenarios and
  issuers; disclaimer; closing page.

### G01 thematic deck, Word

```powershell
.\.venv\Scripts\python apps\G01\G01_presentation_word.py <sheet> --tickers <tickers> --themes <story> `
    --out data\G01\out\G01_presentation_<date>_vN.docx
```

This is the full content as editable text; the charts are pictures. It opens an Edge window for a
few seconds and needs internet access for pdf.js. Warn the user before running it.

### O01 PowerPoint review

```powershell
.\.venv\Scripts\python apps\O01\O01_run.py --ingest <files…> --client C-0042 --as-of <date> --currency <CCY>
.\.venv\Scripts\python apps\O01\O01_run.py <case.json> --preview
```

Then follow `.claude/skills/syz-client-presentations/SKILL.md` steps 2–7: check the terms, complete
the case file, write the messages, run QC.

## Inputs each engine needs

| Engine | Required | Optional |
| --- | --- | --- |
| G01 deck / Word | Sheet with, per product: underlyings, coupon, protection, maturity. Tickers JSON for every name. Story file covering every product number | `Issuer` column (empty = TBD), `Stepdown`, a `CASH` row |
| O01 review | Terms per product (term sheet, factsheet or pricer page), a pseudonym, an as-of date, a currency | Positions extract, benchmark, strategic allocation, price files |

For a **new investment idea**, write the sheet yourself from the idea, in the format of
`.claude/skills/syz-proposal-charts/references/sheet-format.md`: one row per product, values
copied exactly. The coupon must come from an issuer quote, a term sheet or the user. If the quote
is a saved LYNQS or Visibility page, the Workbench's *Term Sheet* tab reads it. With no coupon, stop
and ask; the income figures would otherwise be wrong.
