# Icons: Syz brand kit first

Read this when choosing icons. `d.icon(...)` and every recipe look up a name in this order:

1. **Syz brand kit name** (assets/brand-icons/png), e.g. `piggy-bank`, `bank`, `shield`.
2. **Material name with a Syz equivalent** (ALIASES in scripts/hugo_deck.py), e.g. `trending_down` →
   `chart-down`, `calendar_month` → `calendar`, `account_balance` → `bank`.
3. **Material Symbols** from syz-advanced-design for ideas the brand kit lacks (e.g. `speed`,
   `autorenew`, `check_circle`, `cancel`, `sell`, `tune`). Prefix `m:` to force Material.

Variants: `g` gradient glyph, `c` white glyph in an orange circle (figures, steps), `w` white
(orange or dark grounds), `b` Blueberry (flat, secondary). Pick by eye: `assets/brand-icons/syz/overview.png`
and `assets/brand-icons/finance/overview.png`.

## Syz icons (official, Visual Guidelines p. 24)

cloud, play, presentation, home, bank, folder, archive, stack, bookmark, crown, lock, clock, key,
microphone, phone, location, bell, send, speaker, calculator, dollar, strategy, chess-queen,
megaphone, ship, drop, hourglass, truck, bag, moon, lightning, headphones, brain, apple, star,
bar-chart, paperclip, contrast, image, sun

## Finance icons (same style, not official: get brand approval before external use)

coins, wallet, piggy-bank, chart-up, chart-down, pie-chart, candlestick, shield, umbrella,
percent, briefcase, safe, globe, balance-scale, target, calendar, document, exchange, gold-bars,
credit-card, euro, growth, analysis, banknote

## Suggested meanings (keep one icon per idea across a deck)

| Idea | Icon |
| --- | --- |
| Fall, loss, crash | chart-down |
| Growth, gain | chart-up / growth |
| Protection, hedge | shield / umbrella |
| Yield, income, savings | piggy-bank / coins |
| Cost, premium, payment | banknote |
| Bank, institution, core | bank |
| Time, speed of a move | hourglass / clock |
| Geopolitics, world | globe |
| Gold, real assets | gold-bars |
| Target, strike, level | target |
| Date, schedule | calendar |
| Allocation | pie-chart |
| Analysis, data | analysis / bar-chart |
| Currency | exchange / euro / dollar |
| Risk balance, rules | balance-scale |
| Shock, sudden event | lightning |
| Strategy, plan | strategy / chess-queen |

## Adding icons from a newer brand kit

Copy the SVGs into `assets/brand-icons/<set>/{gradient,flat,white}/` (same file name in each),
then run `python scripts/render_brand_icons.py` (needs `pip install cairosvg pillow`).
