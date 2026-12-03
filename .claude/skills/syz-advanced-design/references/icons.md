# Icon catalogue

87 Material Symbols Rounded (filled, Apache 2.0) rendered in the Syz style, in `assets/icons/`.
Each name has four files: `_g` gradient glyph, `_c` white glyph in a gradient circle, `_w` white, `_b` Blueberry.

## By meaning

| Idea | Suggested icon |
| --- | --- |
| Invest, deposit | `savings` |
| Coupon, income, repayment | `payments` |
| Currency, conversion | `currency_exchange / swap_horiz` |
| Bank, issuer | `account_balance` |
| Rate, yield | `percent` |
| Breakeven, trade-off | `balance` |
| Strike, level | `flag / target` |
| Performance up / down | `trending_up / trending_down` |
| Price history | `show_chart / candlestick_chart` |
| Allocation | `pie_chart / donut_large` |
| Maturity, date | `calendar_month` |
| Autocall, observation | `event_repeat` |
| Tenor, waiting | `hourglass_top / timer` |
| Capital protection, barrier | `shield / verified_user` |
| No early exit, lock-up | `lock` |
| Risk, caution | `warning` |
| Legal, terms | `gavel / contract / description` |
| Idea, tip | `lightbulb` |
| Investor profile, judgement | `psychology` |
| Good outcome / bad outcome | `check_circle / cancel` |
| Choice, settings | `tune` |
| Sectors | `factory, bolt, eco, oil_barrel, memory, medical_services, ...` |

## Full list

- **Money and markets**: `savings`, `payments`, `euro`, `attach_money`, `currency_franc`, `currency_exchange`, `account_balance`, `account_balance_wallet`, `request_quote`, `receipt_long`, `sell`, `percent`, `calculate`, `balance`
- **Charts and analysis**: `show_chart`, `stacked_line_chart`, `candlestick_chart`, `bar_chart`, `pie_chart`, `donut_large`, `monitoring`, `analytics`, `query_stats`, `trending_up`, `trending_down`, `trending_flat`, `north_east`, `south_east`, `compare_arrows`, `swap_horiz`
- **Time**: `calendar_month`, `event_repeat`, `schedule`, `timer`, `hourglass_top`, `autorenew`
- **Protection and risk**: `shield`, `verified_user`, `security`, `lock`, `key`, `policy`, `health_and_safety`, `warning`, `gavel`, `contract`
- **Ideas and outcomes**: `target`, `lightbulb`, `psychology`, `rocket_launch`, `flag`, `star`, `diamond`, `workspace_premium`, `check_circle`, `cancel`, `info`, `help`, `speed`, `tune`, `filter_alt`, `layers`, `search`, `notifications`
- **Sectors and themes**: `public`, `factory`, `bolt`, `eco`, `oil_barrel`, `water_drop`, `memory`, `smartphone`, `sports_esports`, `medical_services`, `home`, `apartment`, `shopping_bag`, `local_shipping`, `flight`, `school`
- **People and contact**: `groups`, `person`, `handshake`, `description`, `mail`, `call`, `location_on`

## Adding icons

1. Find the name at fonts.google.com/icons (style Rounded, Fill on) and add it to `scripts/icons.txt`.
2. From the skill folder:
```bash
npm pack @material-symbols/svg-400@0.27.0 && tar -xzf material-symbols-svg-400-0.27.0.tgz
node scripts/render_icons.js package/rounded scripts/icons.txt assets/icons
```
3. Delete `package/` and the .tgz. Exit code 2 lists names that were not found.

Rules: one icon per idea, same icon for the same idea everywhere, `c` variant inside cards,
`g` variant in lists and titles, `w` only on orange or dark grounds.
