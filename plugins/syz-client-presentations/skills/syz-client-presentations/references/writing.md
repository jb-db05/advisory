# Writing and design standards

Read this when writing messages or titles, or when changing the generator's layouts.

## One slide, one message

- The **title is the message**, a full sentence with the figure in it: "Bank B is the largest issuer at 46% of the portfolio", not "Issuer allocation". The generator writes such headlines; override with `titles` only when another message matters more.
- The subtitle states scope and basis: date, currency, method.
- Summary: at most three bullets, each ≤ 20 words, each a fact plus its consequence. Example: "The NVIDIA/Microsoft/Apple note probably redeemed on 16 Sep: CHF 210k to reinvest."

## Tone

- Factual, plain English, short sentences. No superlatives, no exclamation marks, no "guaranteed", "safe", "risk-free", "will".
- Balanced: every opportunity sits next to its risk; downside scenarios are shown, not only the base case.
- Past performance is described as past ("returned", "would have returned"), never extrapolated.
- Forward-looking analyst figures are attributed ("consensus target, Yahoo Finance").
- Issuer credit risk is mentioned whenever structured products are discussed.
- Suitability: the deck informs; it does not recommend a specific transaction unless the advisor's message does, and then with its risks.

## Confidentiality (FINMA / Swiss banking secrecy)

- Pseudonyms only (`C-0042`) on the cover, in file names and in the case file. No client names, account or portfolio numbers, addresses or relationship details.
- Uploads and outputs are working copies. Remind the user to file the finished deck in the bank's approved storage.

## Visual identity (from `assets/S00_template.pptx`)

| Element | Rule |
| --- | --- |
| Page | A4 landscape 29.70 × 21.00 cm, the template's own master: logo top right, compliance footer, page number |
| Body area | 0.73 → 11.01 in wide, 2.55 → 7.55 in high; nothing below 7.55 in (footer at 7.76 in) |
| Titles | template title style: amber `#FFA400`, 24 pt (shrinks to 16 pt for long headlines), bold |
| Text | ink `#202945`; body 11–13 pt; tables 8.5–10 pt; captions 6.5–7.5 pt grey italic |
| Font | **Open Sans** everywhere (theme patched). Nunito Sans is the brand face but is not installed, and PowerPoint would substitute it silently |
| Colours | theme order: orange `#FF6C0E`, blueberry `#4B5F80`, amber `#FFA400`, mulberry `#AC5D85`, mint `#3BAF90`, sky `#79D6FF`; red `#C62828` for barriers and losses, green `#2E7D32` for positive status, rust `#C2500A` for orange text |
| Charts | native, editable PowerPoint charts with data embedded; no frames, no 3D, no gradients; light gridlines on value axes only |
| Payoff diagram | x = final level of the worst underlying (% of initial), y = return incl. coupons; product with barrier breached (red) and not breached (orange), direct investment dashed grey |
| Performance chart | rebased to 100 at the initial fixing (products) or period start (portfolios); barrier red dashed, strike grey dashed, autocall trigger mint dashed |
| Status colours | On track green tint, Watch amber tint, At risk red tint, Called? blue tint |
| KPI tiles | value large and bold, label, small italic note on the basis; tiles in a row share one value size |

These rules are the standard style of the review decks. The advanced style (icons, cards, Nunito Sans) is described in [advanced-style.md](advanced-style.md) and is used only when asked for, or for slides that are not a review.

Avoid (standard style): decorative icons and images, more than one chart type per message, legends that repeat axis labels, truncated product names, text over the footer.
