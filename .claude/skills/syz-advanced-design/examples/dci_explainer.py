"""
Example: a short educational deck on a Dual Currency Investment (EUR/USD),
built with the syz-advanced-design layer. It shows every component once.

    python .claude/skills/syz-advanced-design/examples/dci_explainer.py [out.pptx]

Market data: EUR/USD closes from Yahoo Finance, cached in examples/data/eurusd.csv
so the example rebuilds offline. Product terms are HYPOTHETICAL and labelled so.
"""
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "scripts"))
from syz_advanced import AdvancedDeck, closes, T, RUST   # noqa: E402

OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("output/syz_advanced_example.pptx")

# ---- data -------------------------------------------------------------------
px = closes("EURUSD=X", "2025-12-01", cache=HERE / "data" / "eurusd.csv").iloc[:, 0]
px = px[px.index >= px.index[-1] - __import__("pandas").Timedelta(days=365)]
SPOT = float(px.iloc[-1])
K = round(SPOT * 1.016, 4)           # hypothetical strike 1.6% above spot
CPN, DAYS = 0.04, 30                 # hypothetical 4% p.a., 30 days
c = CPN * DAYS / 360
BE = K * (1 + c)

d = AdvancedDeck()
d.cover("Dual Currency Investment", kicker="EDUCATION",
        subtitle="How a DCI on EUR/USD works, in four slides", dateline="Illustrative example")

# ---- 1. mechanics: steps + kpi list -----------------------------------------
s = d.content("A DCI pays a higher coupon in exchange for a possible currency conversion",
              kicker="HOW IT WORKS",
              standfirst="You deposit EUR, choose a strike, and accept to be repaid in USD if EUR ends above it.")
y = d.top_in(s)
d.steps(s, [
    ("savings", "You invest EUR", "For a short tenor, typically 1 week to 3 months."),
    ("tune", "You choose a strike", "The EUR/USD level at which you accept to switch to USD."),
    ("calendar_month", "At maturity", "EUR/USD is compared with the strike, once."),
    ("payments", "You are repaid", "In EUR or in USD, always with the coupon."),
], x=d.LEFT, y=y, w=5.6, h=0.9)
d.label(s, 6.55, y, "Example terms (hypothetical)", icon="description")
d.kpi_list(s, [
    ("currency_exchange", f"{SPOT:.4f}", "EUR/USD spot (Yahoo Finance, last close)"),
    ("flag", f"{K:.4f}", "Strike, hypothetical"),
    ("percent", f"{CPN:.0%} p.a.", f"Coupon, hypothetical ({DAYS} days = {c:.2%})"),
    ("balance", f"{BE:.4f}", "Breakeven = strike x (1 + coupon)"),
], x=6.55, y=y + 0.42, w=4.54)
d.footnote(s, "Terms are hypothetical and for illustration only. Coupon before fees and taxes; issuer credit risk applies.")

# ---- 2. outcomes: scenarios + payoff chart ----------------------------------
s = d.content("Two outcomes at maturity, both with the coupon", kicker="SCENARIOS")
y = d.top_in(s)
d.scenarios(s, [
    ("check_circle", f"EUR/USD at or below {K:.4f}", "EUR + coupon", "You keep your currency and earn the enhanced rate.", "good"),
    ("swap_horiz", f"EUR/USD above {K:.4f}", "USD at the strike + coupon", "Converted at a better rate than spot today.", "blue"),
], x=d.LEFT, y=y, w=4.6, h=1.35)
d.gradient_callout(s, "Choose a strike at a level where holding USD suits you anyway.",
                   x=d.LEFT, y=y + 3.15, w=4.6, h=1.05, title="The rule of thumb")
cx, cy, cw, ch = d.chart_card(s, 5.45, y, 5.64, 4.9, "Value at maturity, in EUR terms (per 100 invested)")
xs = [K * (0.94 + i * 0.002) for i in range(61)]
dci = [100 * (1 + c) * (min(1.0, K / x)) for x in xs]
cash = [100 * (1 + 0.02 * DAYS / 360)] * len(xs)
d.xy_chart(s, cx, cy, cw, ch, xs,
           {"DCI": (dci, T.TIGER_ORANGE, 2.5, None),
            "EUR deposit, 2% (hypothetical)": (cash, T.BLUEBERRY_BLUE, 1.5, "dash")},
           x_fmt="0.00", y_fmt="0", vlines={"Strike": (K, T.SPACE_BLUE)}, x_major=0.02)
d.footnote(s, "Hypothetical terms. USD amounts valued back in EUR at the final rate. Not a forecast.")

# ---- 3. market context: date chart + tiles ----------------------------------
s = d.content("Where the strike sits against one year of EUR/USD", kicker="MARKET CONTEXT")
y = d.top_in(s)
cx, cy, cw, ch = d.chart_card(s, d.LEFT, y, 7.0, 4.9, "EUR/USD, daily close, 1 year", icon="show_chart")
d.date_chart(s, cx, cy, cw, ch, list(px.index), {"EUR/USD": (list(px.values), T.SPACE_BLUE, 2.0)},
             refs={"Strike (hypothetical)": (K, T.TIGER_ORANGE, "dash")}, y_fmt="0.00")
hi, lo = float(px.max()), float(px.min())
above = float((px > K).mean())
tx = d.LEFT + 7.0 + d.GAP
for i, (ic, v, lab) in enumerate([("trending_up", f"{hi:.4f}", "1-year high"),
                                  ("trending_down", f"{lo:.4f}", "1-year low"),
                                  ("pie_chart", f"{above:.0%}", "of days above the strike")]):
    d.kpi_tiles(s, [(ic, v, lab)], y=y + i * 1.66, h=1.5, x=tx, w=d.RIGHT - tx)
d.footnote(s, "Source: Yahoo Finance (EURUSD=X), daily closes. Past levels do not predict future ones.")

# ---- 4. features row -------------------------------------------------------
s = d.content("What to weigh before investing", kicker="KEY POINTS")
d.features(s, [
    ("trending_up", "Enhanced yield", "A coupon above a EUR deposit, paid in every scenario."),
    ("currency_exchange", "Currency risk", "Repayment in USD if EUR rises above the strike."),
    ("lock", "No early exit", "Capital is committed until maturity."),
    ("account_balance", "Issuer risk", "Repayment depends on the bank's credit."),
], h=2.3)
d.gradient_callout(s, "A DCI suits an investor who is comfortable holding either currency at the strike. "
                   "It is a currency decision first, a yield decision second.",
                   y=d.top_in(s) + 2.3 + 0.45, h=1.0, title="In one sentence", icon="psychology")
d.disclaimer()
d.closing()

OUT.parent.mkdir(parents=True, exist_ok=True)
d.save(OUT)
print(OUT)
