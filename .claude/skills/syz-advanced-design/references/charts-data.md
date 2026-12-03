# Charts and market data

## Data

- `closes(tickers, start, end=None, cache="data/x.csv")` returns daily closes (one column per
  ticker) from Yahoo Finance via yfinance, and caches them. Keep the CSV next to the build script so
  the deck rebuilds with the same figures; say the date of the last close on the slide.
- Use the listing the product is written on: `ROP.SW` (CHF), `ASML.AS` (EUR), FX as `EURUSD=X`,
  indices `^GSPC`, `^STOXX50E`, `^SSMI`. Check each symbol's last price against a known level.
- Derived figures (1-year high/low, % of days above a level, distances, breakevens) are
  calculated in the script from those closes, never typed in.
- Terms (strike, coupon, barrier, tenor) come from the user's documents. If illustrative, label
  them "hypothetical" on the slide and in the footnote.

## Chart rules (guidelines 7)

- Native PowerPoint charts only (editable), inside a `chart_card` with an icon and a title that
  says what is plotted and the unit.
- Main line Space Blue 2-2.5 pt or Tiger for the product; comparisons Blueberry dashed;
  levels (strike, barrier, entry) as dashed flat lines (`refs` in `date_chart`, `vlines` in
  `xy_chart`). Max 4 series.
- Axis labels 9 pt muted, light hairline gridlines on the value axis only, legend at the bottom.
  `xy_chart` rounds the y-range to tidy 1-2-5 steps; pass `y_range` to force one.
- `date_chart` is an XY chart on date serials: 6 evenly spaced date labels in PowerPoint and
  LibreOffice. Use `n_labels` to change it.
- Payoffs: x in underlying level or % of initial, y in value per 100 invested; set `x_major`.
- Footnote every chart: source (Yahoo Finance + ticker), period, "past performance is not a
  reliable indicator", and "hypothetical" where relevant.
