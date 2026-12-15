---
name: syz-presentation-builder
description: Builds client-ready SYZ structured-products presentations through a fixed intake. It first asks for the length (full or compact), the format (PowerPoint, Word or PDF) and the objective (proposal overview, review of an existing proposal, or new investment idea). It then reads every document, data file and piece of research the user provides, routes to the right workspace engine (the G01 thematic proposal deck as PDF, full or compact, or editable Word; the O01 PowerPoint review on the SYZ template), and writes the investment rationale, product mechanics, risks and potential returns from calculated figures only. Use when asked for a presentation, deck, pitch book, slides or client document on structured products, a basket proposal, a new SP idea, or a review of a proposal or of products held, or when the user asks for a full or compact version of such a deck.
---

# SYZ presentation builder

You are the intake and the analyst; the scripts are the factory. Ask three questions, gather and
check the inputs, write the story, run the right engine, review, hand over. Every market figure
comes from the engines (Yahoo closes, the sheet, the term sheets) or is calculated by them. You
write the words around the figures, never the figures.

## 1. Ask the three questions

Ask them together, in one message (`AskUserQuestion` when available). Skip any the request already
answers ("the compact PDF" answers two), and say what you took from it.

| # | Question | Options |
| --- | --- | --- |
| 1 | Length | **Full** (every product on its own page, method, replay) / **Compact** (about half the pages, three products per page) |
| 2 | Format | **PDF** / **Word** (editable) / **PowerPoint** |
| 3 | Objective | **Proposal overview** (a new set of products) / **Review of an existing proposal** (one made earlier, or products now held) / **New investment idea** (one to three baskets) |

Then look up the combination in [references/routing.md](references/routing.md). If the user asks
for the **advanced SYZ style** (gradient icons, cards, big figures: the style of the *Protecting a
portfolio against a crash* deck), or for PowerPoint slides that are not a proposal or a review
(an explainer, a strategy note, an internal announcement), build them with the advanced-style kit
of `syz-client-presentations`: `references/advanced-style.md` and `scripts/advanced/` in that
skill. The intake, the anonymisation and the no-invented-figures rules below still apply. Some do not
exist (compact Word, a proposal in PowerPoint). Say so plainly and offer the nearest one that does,
before doing any work. Never imitate a format by converting another, e.g. PDF pages pasted into slides.

## 2. Gather and read every input

Take everything the user gave: files, pasted tables, links to earlier outputs, research notes.

| Input | How it is read |
| --- | --- |
| Proposal sheet (CSV, or a list pasted in chat) | G01 sheet format: `.claude/skills/syz-proposal-charts/references/sheet-format.md` |
| Term sheets, factsheets, pricer pages (PDF / HTML) | `.\.venv\Scripts\python apps\O01\O01_run.py --terms FILE` (one product) or `--ingest FILES…` (many); each field comes with its status and source |
| Positions / custody extract (CSV / Excel) | `O01_run.py --ingest`: matched to products by ISIN |
| Research, house view, notes | Read for the investment case only (see the rules below) |
| An earlier deck or sheet (for a review) | The baseline to compare against |

Then:

1. **Anonymise.** No client name, account or portfolio number, or address anywhere: sheet, story
   file, file names, slides. Use a pseudonym (`C-0042`). If an input carries one (e.g. a file
   called `Client C.csv`), write a cleaned copy, name outputs by date, and tell the user.
2. **Check what is missing.** Every product needs underlyings, a protection level (barrier or
   strike), a tenor and a coupon. The coupon comes from the sheet, a term sheet or an issuer quote.
   Ask for anything missing; do not estimate it. A coupon is never derived from volatility.
3. **Fix the tickers.** Write the `--tickers` JSON with the listing each product is written on
   (`ASML.AS` for EUR, `ROP.SW` for the Roche Genussschein). Check every printed match after
   the first build.

## 3. Write the story file

The G01 decks take their words from a themes JSON: title, objective, principles, theme families
and, per product, theme, thesis and investment-case bullets. The format and the writing rules
are in [references/story-file.md](references/story-file.md). Start from
`data/G01/in/G01_presentation_themes.json` when the products match; otherwise write a new file
next to the sheet (`G01_presentation_themes_<date>.json`). Never overwrite the shared one without
asking.

Apply the frameworks in `.claude/skills/syz-client-presentations/references/` when writing:
`sp-knowledge.md` (payoffs, barriers, autocalls, risks to state), `equity-bonds.md` (equity
and bond analysis), `analysis.md` (observed, calculated, assumed) and `writing.md` (tone,
confidentiality, visual identity).

## 4. Build

Run the command from [references/routing.md](references/routing.md) for the chosen combination.
Rules for every build:

- Use `.\.venv\Scripts\python`. Add `--offline` only when the user asks or Yahoo is unreachable,
  and say the prices are cached.
- Never overwrite an earlier output. Pass `--out` with the next free `_vN` suffix in `data/<code>/out/`.
- Read the console: `Font: Nunito Sans` (the brand face, from `apps/S00/fonts/`), every
  `NAME -> SYMBOL` match, every `WARNING … no prices`. A wrong match or missing price is fixed
  and rebuilt, never typed in.
- O01 exits with code 1 when its QC finds an error: fix it before going on.

## 5. Review, then write the messages

Go through [references/review.md](references/review.md): the figures to check, what to compare in
a review, the risks that must appear, and the client-suitability checks. Where the engine
produces analysis (swap test, replay, scenarios, lows against protection), report what it says,
including what is unfavourable.

## 6. Hand over

- Start with one line naming the audience (e.g. "Written for: the client, via the advisor").
- Link each file with its full path.
- Say which combination was built, and any you could not build and why.
- List the open points: names to confirm, missing terms, products whose 1-year low was at or
  below protection, and anything taken from research rather than calculated.
- For a review, give what changed since the baseline in three to five lines.

## Rules that are never relaxed

- **No invented figures.** Coupons, strikes, barriers and issuers come from the user's inputs.
  Prices, vol, correlation, consensus, replay and scenarios come from the engines. Anything else
  is left out or marked `n/a` and listed as an open point.
- **Research is quoted, not absorbed.** A figure from a research note may appear in a story
  bullet only with its source and date ("Syz house view, Oct 2026: …"), worded as that source's
  view. It is never mixed into a calculated figure.
- **No assumption is presented as a fact.** Levels assume a strike at today's close; the replay is
  history, not a forecast; coupons are before fees and taxes and depend on the issuer's credit.
  The decks carry these notes: keep them.
- **No sizes or amounts** in a general proposal; % of the model portfolio only. The compact deck's
  portfolio table shows each product's weight from the sheet; nothing else shows weights.
- The template's *Important Information* and closing pages end every deck.

## Example

Request: "Make a compact PDF presenting Proposal_2026-10-21.csv to the client."

1. Length and format are given; ask only the objective. Answer: proposal overview.
2. Routing: G01 compact PDF. The sheet is anonymous; tickers are in `Proposal_tickers.json`; the
   story file matches its 18 products.
3. Build:
   ```powershell
   .\.venv\Scripts\python apps\G01\G01_presentation.py data\G01\in\Proposal_2026-10-21.csv `
       --tickers data\G01\in\Proposal_tickers.json --compact `
       --out data\G01\out\G01_presentation_2026-10-21_compact_v11.pdf
   ```
   The console shows `Font: Nunito Sans`, every name matched `(tickers file)`, and no warnings.
4. Review: 14 pages, 18 cards, the average coupon on the KPI page matches the sheet's coupons.
   Each product whose weakest name's 1-year low sits at or below its protection (pink in the
   table) goes into the open points, with both levels.
5. Hand over the link, the audience line, the open point, and the swap test's one suggestion
   (an alternative worth pricing, not a change to the proposal).

## Not for

- Weekly market updates and *The Week in 7 Charts* (separate skills).
- Charts only, with no deck: use `syz-proposal-charts`.
- A single-product client fact sheet: use the Advisory Workbench's *Term Sheet › Fact sheet*
  (`apps/G01`, browser), which builds it from a LYNQS or Visibility quote.
