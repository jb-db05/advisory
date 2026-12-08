"""Reference deck: 'Protecting a portfolio against a crash' (education, 12 slides).

    python .claude/skills/hugo-syz-presentation/examples/crash_protection.py output/crash_protection.pptx

Data: examples/data/crises.json (S&P 500 and other assets over each crisis, Yahoo Finance) and
examples/data/vix.csv (^VIX daily closes, cached). Option premiums come from a Black-Scholes
model with an assumed skew and are labelled as such on the slides.
"""
import json
import sys
from math import erf, exp, log, sqrt
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "scripts"))
from hugo_deck import HugoDeck, closes, T   # noqa: E402

OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("output/crash_protection.pptx")
DATA = HERE / "data"

# ---- data -------------------------------------------------------------------------------
CR = {r["name"]: r for r in json.load(open(DATA / "crises.json", encoding="utf-8"))}
vix = closes("^VIX", "2024-12-01", cache=DATA / "vix.csv").iloc[:, 0]
ASOF, VIX = vix.index[-1].strftime("%Y-%m-%d"), float(vix.iloc[-1])


def put(S, K, Tm, r, q, v):
    N = lambda x: 0.5 * (1 + erf(x / sqrt(2)))                      # noqa: E731
    d1 = (log(S / K) + (r - q + v * v / 2) * Tm) / (v * sqrt(Tm))
    return K * exp(-r * Tm) * N(-(d1 - v * sqrt(Tm))) - S * exp(-q * Tm) * N(-d1)


ATM = 0.235                                                          # assumed, VIX about 24
P90 = put(100, 90, 1.04, 0.043, 0.012, ATM + 0.035) / 100
C_DEC = P90 - put(100, 70, 1.04, 0.043, 0.012, ATM + 0.105) / 100
CARRY = sum(w * y for w, y in [(0.15, 0.042), (0.25, 0.0445), (0.20, 0.0475), (0.20, 0.0525), (0.05, 0.0), (0.05, 0.03)])

CASH, TY, IGY, DIV = 0.043, 0.0475, 0.0525, 0.03
W = {"cash": 0.46, "treas": 0.20, "ig": 0.20, "gold": 0.05, "eq": 0.05}
# name, modelled on, S&P, Treasuries 1-3y, A-rated 1-5y, gold, Swiss equities (USD), put payout, icon, short name
SCEN = [("No crash", "Normal year", 0.05, 0.0, 0.0, 0.0, 0.05, 0.0, "check_circle", "No crash"),
        ("Sudden crash", "COVID-19 2020", -0.30, 0.02, -0.02, -0.03, -0.28, 0.20, "bolt", "Sudden crash"),
        ("Deep bear market", "Financial crisis 2008", -0.45, 0.05, -0.06, 0.20, -0.45, 0.20, "trending_down", "Deep bear"),
        ("Inflation bear market", "2022", -0.25, -0.04, -0.06, -0.07, -0.25, 0.15, "hourglass_top", "Inflation"),
        ("Geopolitical shock", "Ukraine 2022, Iran", -0.05, 0.0, -0.01, 0.05, -0.05, 0.0, "public", "Geopolitics")]


def contrib(sc):
    _, _, sp, tp, ig, g, eq, pay, *_ = sc
    return {"Yield": W["cash"] * CASH + W["treas"] * TY + W["ig"] * IGY + W["eq"] * DIV,
            "Treas.": W["treas"] * tp, "A-rated": W["ig"] * ig, "Gold": W["gold"] * g,
            "Equity": W["eq"] * eq, "Puts": pay, "Premium": -0.04}


RES = [sum(contrib(sc).values()) for sc in SCEN]
pct = lambda v: "0%" if abs(v) < 0.005 else f"{v:+.0%}".replace("-", "−")   # noqa: E731
m_ = lambda v: f"{v:+.1%}".replace("-", "−")                                 # noqa: E731
gfc, covid, infl, nov = (CR[k] for k in ("Global Financial Crisis 2007-09", "COVID-19 crash 2020",
                                         "Inflation bear market 2022", "Chip sell-off Nov 2026"))

d = HugoDeck()
d.cover("Protecting a portfolio against a crash", "Education · portfolio protection · December 2026")

# 1 why: figures + context chart (grey) ---------------------------------------------------
crashes = [("Dot-com bust 2000-02", "2000"), ("Global Financial Crisis 2007-09", "2008"),
           ("US downgrade / euro crisis 2011", "2011"), ("COVID-19 crash 2020", "2020"),
           ("Inflation bear market 2022", "2022"), ("Russia invades Ukraine 2022", "Ukraine"),
           ("Tariff shock 2025", "2025"), ("Chip sell-off Nov 2026", "Nov 26")]
d.figures_and_chart(
    "Crashes are rare, but they can be deep and fast", "Why protect · S&P 500 from peak to trough · last 25 years",
    figures=[("trending_down", pct(gfc["spx"]), "Deep: the financial crisis of 2008, over 17 months", T.TIGER_ORANGE),
             ("hourglass_top", pct(covid["spx"]), "Fast: the COVID-19 crash of 2020, in only 33 days", T.TIGER_ORANGE),
             ("public", "−1% to −7%", "Wars moved markets less: Ukraine and Iran, quickly recovered", T.SPACE_BLUE)],
    chart_title="S&P 500, fall from peak to trough", mono=True,
    chart=lambda s, x, y, w, h: d.bar_chart_adv(s, x, y, w, h, [n for _, n in crashes],
                                                {"S&P 500": [CR[k]["spx"] for k, _ in crashes]}, legend=False),
    footnote=f"Source: Yahoo Finance, S&P 500 daily closes (price index) to {ASOF}. Ukraine and Iran: last close before the "
             "event to the low shortly after. Past performance is not a reliable indicator of future results.")

# 2 lessons: chart + points -------------------------------------------------------------
cats = [("Global Financial Crisis 2007-09", "GFC 2008"), ("COVID-19 crash 2020", "COVID 2020"),
        ("Inflation bear market 2022", "Inflation 2022"), ("Chip sell-off Nov 2026", "Nov 2026")]
d.chart_and_points(
    "No “safe” asset protected in every crisis", "Lessons from history · how each asset moved while the S&P 500 fell",
    "Change during each crisis",
    lambda s, x, y, w, h: d.bar_chart_adv(s, x, y, w, h, [n for _, n in cats], {
        "Short Treasuries": [CR[k]["shy"] for k, _ in cats], "Long Treasuries": [CR[k]["tlt"] for k, _ in cats],
        "Gold": [CR[k]["gold"] for k, _ in cats], "Swiss equities (USD)": [CR[k]["smi_usd"] for k, _ in cats]}, labels=False),
    points=[("shield", "Short Treasuries: the anchor", f"Worst case {pct(infl['shy'])} in 2022; positive in every other crisis."),
            ("trending_down", "Long Treasuries: it depends", f"{pct(gfc['tlt'])} in 2008, but {pct(infl['tlt'])} when inflation drove the fall."),
            ("diamond", "Gold: useful, not reliable", f"{pct(gfc['gold'])} in 2008, {pct(nov['gold'])} in November 2026."),
            ("currency_franc", "Swiss equities", "They fall with the market, a little less.")],
    note="Our conclusion: short bonds plus a real hedge.",
    footnote=f"Over the dates of each S&P 500 fall. Treasuries: iShares SHY (1–3y) and TLT (20y+), total return; gold: COMEX "
             f"front month; SMI converted at USD/CHF. Source: Yahoo Finance to {ASOF}.")

# 3 approach: overview ----------------------------------------------------------------
d.overview(
    "Our approach: 90% that earns, 10% that protects", "Strategy · the income of the defensive part pays for the insurance",
    parts=[("Cash, T-bills", 0.40, "Money market and T-bills", T.TIGER_ORANGE),
           ("Short bonds", 0.40, "Treasuries, A-rated, 1–5y", T.SPACE_BLUE),
           ("Gold, equities", 0.10, "Gold 5%; equities 5% → 15%", T.GOLD_YELLOW),
           ("Protection", 0.10, "Put spreads, cash reserve", T.BLUEBERRY_BLUE)],
    centre="90 / 10", centre_sub="earn / protect",
    figures=[(f"≈ {CARRY:.1%}", "Yield of the portfolio a year: it pays for the protection", T.TIGER_ORANGE),
             ("Known", "Worst case of the protection: the premium, paid once", T.SPACE_BLUE)],
    pillars=[("account_balance", "A defensive core, 90%", "Cash, T-bills, Treasuries and A-rated bonds of 1–5 years, gold, equities."),
             ("shield", "Protection, 10%", "S&P 500 put spreads: 4% now, 3% in 2027, 3% cash reserve."),
             ("cancel", "No costly hedges", "No leveraged or inverse ETFs, VIX products or short futures.")],
    footnote="Indicative yields from the 30 November 2026 note: T-bills 4.3–4.6%, 1–3y Treasuries ≈ 4.75%, A-rated 1–5y "
             "5.0–5.5%, money market ≈ 4.2%. Equities start at 5%, Swiss first, and build up to 15%.")

# 4 mechanics: what is a put ---------------------------------------------------------------
xs = [0.55 + i * 0.01 for i in range(71)]
d.points_and_chart(
    "What is a put? The right to sell at a price fixed today", "How it works · a put option on the S&P 500 · illustrative",
    steps=[("payments", "1. You pay a premium", f"Today, once: about {P90:.1%} of the amount insured for one year (model)."),
           ("flag", "2. You fix a strike", "For example 90% of today's level: you are covered below it."),
           ("shield", "3. Below the strike, it pays", "At expiry: the difference between the strike and the index.")],
    extras=[("home", "Like home insurance", "A premium, an excess (the first 10%), then cover."),
            ("lock", "Maximum loss", "The premium, nothing more.")],
    chart_title="One year later: S&P 500 alone vs with a 90% put",
    chart=lambda s, x, y, w, h: d.xy_chart(s, x, y, w, h, xs, {
        "S&P 500 alone": ([v - 1 for v in xs], T.BLUEBERRY_BLUE, 2.0, None),
        "S&P 500 + put at 90%, net of premium": ([max(v, 0.9) - 1 - P90 for v in xs], T.TIGER_ORANGE, 2.75, None)},
        y_range=(-0.45, 0.25), x_major=0.1, vlines={"Strike 90%": (0.9, T.FAINT_INK)}),
    footnote="Horizontal axis: S&P 500 at expiry, in % of today's level. Dividends ignored. Premium from a Black-Scholes model "
             "(one year, assumed volatility skew at a VIX of about 24); actual prices come from the trading desk.")

# 5 mechanics, mirrored: put spread --------------------------------------------------------
xs2 = [0.50 + i * 0.01 for i in range(61)]
d.chart_steps_figures(
    "A put spread: most of the protection for about half the cost",
    "How it works · buy a put at 90%, sell a put at 70%, same expiry · illustrative",
    "Net payout at expiry, % of the amount insured",
    lambda s, x, y, w, h: d.xy_chart(s, x, y, w, h, xs2, {
        "Put at 90%": ([max(0, 0.9 - v) - P90 for v in xs2], T.BLUEBERRY_BLUE, 2.0, "dash"),
        "Put spread 90/70": ([max(0, min(0.2, 0.9 - v)) - C_DEC for v in xs2], T.TIGER_ORANGE, 2.75, None)},
        y_range=(-0.10, 0.40), x_major=0.1),
    steps=[("shield", "1. Buy a put at 90%", "Protection starts once the S&P 500 is 10% lower."),
           ("sell", "2. Sell a put at 70%", "We give up cover beyond a 30% fall and receive a premium for it."),
           ("payments", "3. Pay the difference once", f"About {C_DEC:.1%} instead of {P90:.1%} for the put alone.")],
    figures=[("Up to 20%", "paid between −10% and −30%", T.TIGER_ORANGE),
             ("> −30%", "beyond it, bonds and gold take over", T.SPACE_BLUE)],
    footnote="Horizontal axis: S&P 500 at expiry, in % of today's level. One-year options, model premiums (Black-Scholes, "
             "assumed skew, VIX ≈ 24). Before expiry the value also depends on time and volatility.")

# 6 hypotheses: table -------------------------------------------------------------------
d.table_slide(
    "Five crisis hypotheses for the next twelve months",
    "Scenarios · each one built on a real crisis · assumptions, not forecasts",
    ["Hypothesis", "Modelled on", "S&P 500", "Treasuries 1–3y", "A-rated 1–5y", "Gold", "Swiss equities"],
    [[n, a, pct(sp), pct(tp), pct(ig), pct(g), pct(eq)] for n, a, sp, tp, ig, g, eq, *_ in SCEN],
    message="Prices move as in the crisis named; on top, every bond and cash position keeps earning its yield for the year.",
    footnote="Price moves rounded from the named episodes (Yahoo Finance: SHY, COMEX gold, SMI in USD). A-rated 1–5y: assumed "
             "spread losses, as no free daily series exists. S&P 500 level assumed to be still there when the put spreads expire.")

# 7 results: kpis + chart -------------------------------------------------------------------
d.kpis_and_chart(
    "How the portfolio would come through each hypothesis",
    "Scenarios · whole portfolio over twelve months, after the cost of protection",
    kpis=[(sc[8], m_(r), f"{sc[0]}: S&P 500 {pct(sc[2])}") for sc, r in zip(SCEN, RES)],
    note="Calm year: the yield pays for the insurance. Weak spot: a slow fall after the protection expires.",
    chart_title="S&P 500 vs the portfolio, by hypothesis",
    chart=lambda s, x, y, w, h: d.bar_chart_adv(s, x, y, w, h, [sc[9] for sc in SCEN],
                                                {"S&P 500": [sc[2] for sc in SCEN], "Portfolio": RES}),
    footnote=f"Illustrative. Yields: cash and T-bills {CASH:.1%}, Treasuries 1–3y {TY:.2%}, A-rated 1–5y {IGY:.2%}, equity "
             "dividends 3%. Protection: 4% premium for put spreads on the whole portfolio, 90/70; second tranche not bought.")

# 8 breakdown: waterfall + icon figures ------------------------------------------------------
wn, _, wsp, *_ = SCEN[2]
parts = contrib(SCEN[2])
d.chart_and_figures(
    "Where the result comes from in a deep bear market",
    f"Scenarios · ‘{wn}’ hypothesis, contribution of each part · illustrative",
    "Contribution to the portfolio, %",
    lambda s, x, y, w, h: d.waterfall(s, x, y, w, h, list(parts.items()), total_label="Total", y_fmt="0%"),
    figures=[("savings", m_(parts["Yield"]), "Yield keeps coming: cash and bonds over the year", T.SPACE_BLUE),
             ("shield", pct(parts["Puts"] + parts["Premium"]),
              f"The put spreads pay the maximum 20% with the S&P 500 at {pct(wsp)}, net of premium", T.TIGER_ORANGE),
             ("trending_down", m_(parts["Equity"]), "Small equity loss: only 5% of the portfolio in equities", T.SPACE_BLUE)],
    note=f"Gold {m_(parts['Gold'])} and A-rated bonds {m_(parts['A-rated'])} (wider spreads) of the portfolio.",
    footnote=f"Same assumptions as the previous page. S&P 500 alone in this hypothesis: {pct(wsp)}.")

# 9 next steps: plan + monitoring chart -----------------------------------------------------
d.plan_and_chart(
    "How we would put it in place", "Next steps · subject to the Trustees' approval",
    steps=[("calendar_month", "December 2026", "Invest the defensive 90% and buy put spreads for 4% (June and December 2027)."),
           ("speed", "During 2027", f"Second tranche for 3% if the VIX falls below 18 (today {VIX:.1f})."),
           ("autorenew", "After a payout", "Buy protection again at lower levels with the 3% reserve.")],
    rules=[("10y > 5.5%", "Review bond duration", T.SPACE_BLUE),
           ("> 60% of max", "Take profit, buy again lower", T.TIGER_ORANGE)],
    chart_title="VIX, the price of protection, two years",
    chart=lambda s, x, y, w, h: d.date_chart(s, x, y, w, h, list(vix.index), {"VIX": (list(vix.values), T.SPACE_BLUE, 1.5)},
                                             refs={"Buy level 18": (18, T.TIGER_ORANGE, "dash")}, y_fmt="0"),
    footnote=f"Source: Yahoo Finance (^VIX), daily closes to {ASOF}. A lower VIX means cheaper options.")

print(d.finish(OUT))
