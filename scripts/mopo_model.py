"""ADV MOPO Balanced: transpose the USD reference portfolio to EUR, GBP, CHF-Global and CHF-Domestic
using the logic decoded from the SYZ TAA documents.

Logic decoded from the SYZ TAA PDFs (verified on all 24 profiles, see validate_fx_rule):
  1. Asset-class TAA is common to all currencies (Balanced: Equity 47, Alternatives 10, Gold 3);
     only CHF moves 1% from fixed income to cash and tilts FI (fewer govies, more IG / HY).
  2. Equity regions: US, Japan, EM fixed; the European sleeve (Eurozone + UK + Switzerland = 12.5%)
     is tilted to the home market. CHF-Domestic also moves about half of US equity into Swiss equity.
  3. FX: govies, IG and HY are held in the home currency (hedged). USD exposure comes from US equity,
     hedge funds, EM debt and gold. 50% of US equity, EM debt and hedge funds is hedged; gold is
     unhedged; GBP / CHF / JPY / Other equity exposure is unhedged. Home currency = residual.
     CHF-Domestic: hedge funds are fully hedged in the net exposure (the PDF's 'FX Hedging' line still
     shows 50% of them, an inconsistency to flag).

Transposition rule for the MOPO: for every TAA bucket b and currency c
     MOPO_c[b] = MOPO_USD[b] + (TAA_c[b] - TAA_USD[b])
so the MOPO keeps exactly the same active bets versus its TAA in every currency. Lines inside a bucket
are scaled pro rata, rounded to 0.5%, and an anchor line absorbs the rounding.
"""
import json
from decimal import Decimal, ROUND_HALF_UP

CCYS = ["USD", "EUR", "GBP", "CHF-GLOBAL", "CHF-DOMESTIC"]
HOME = {"USD": "USD", "EUR": "EUR", "GBP": "GBP", "CHF-GLOBAL": "CHF", "CHF-DOMESTIC": "CHF"}
LABEL = {"USD": "USD", "EUR": "EUR", "GBP": "GBP", "CHF-GLOBAL": "CHF-Global", "CHF-DOMESTIC": "CHF-Domestic"}
FX_ORDER = ["USD", "EUR", "GBP", "CHF", "JPY", "Other"]

# TAA buckets (sub-asset classes) in PDF order, with parent asset class
BUCKETS = [("Cash", "CASH"),
           ("Govies 1 - 10", "FIXED INCOME"), ("Govies 10+", "FIXED INCOME"), ("Corporate IG", "FIXED INCOME"),
           ("High Yield", "FIXED INCOME"), ("EM Debt", "FIXED INCOME"),
           ("US", "EQUITY"), ("Eurozone", "EQUITY"), ("UK", "EQUITY"), ("Switzerland", "EQUITY"),
           ("Japan", "EQUITY"), ("EM", "EQUITY"), ("China", "EQUITY"),
           ("Hedge Funds", "ALTERNATIVES"), ("Gold", "COMMODITIES"), ("Commodities", "COMMODITIES")]
ASSET_CLASSES = ["CASH", "FIXED INCOME", "EQUITY", "ALTERNATIVES", "COMMODITIES"]
REGION_CCY = {"US": "USD", "Eurozone": "EUR", "UK": "GBP", "Switzerland": "CHF", "Japan": "JPY",
              "EM": "Other", "China": "Other"}

# Derived USD Balanced TAA (no USD TAA document was supplied):
#  - asset classes and FI split: identical to EUR (the non-CHF pattern);
#  - equity: European sleeve all non-home -> Eurozone 4.0 (GBP's non-home Eurozone weight), UK 1.0,
#    Switzerland 1.5; the 6.0% home-bias increment (same size as EUR and GBP) goes to US: 29 + 6 = 35.
USD_TAA_NOTE = ("Derived: no USD TAA supplied. Asset classes and FI split = EUR/GBP pattern; European "
                "equity sleeve at non-home weights (EZ 4.0, UK 1.0, CH 1.5); the 6.0% home-bias increment "
                "goes to US (29 + 6 = 35). USD investor: no FX hedge.")

# --- USD reference MOPO (sheet 'Model Portfolio', Aug-26) ----------------------------------------
# (isin, name, type, listed ccy, weight, bucket, anchor, note)
MOPO_USD = [
    ("", "Cash", "Cash", "USD", 5.0, "Cash", True, ""),
    ("LU1860994273", "DNCA Invest - Alpha Bonds", "Fund", "USD", 6.0, "Govies 1 - 10", True,
     "Flexible sovereign/rates fund mapped to Govies 1-10"),
    ("CH13040563093", "Syz USD High Quality Credit 2032", "Fund", "USD", 7.5, "Corporate IG", True,
     "ISIN has 13 characters in the source file; to be checked"),
    ("LU1876461036", "Axiom Lux - Axiom Obligataire", "Fund", "USD", 4.5, "Corporate IG", False,
     "Financial subordinated debt mapped to Corporate IG (issuer quality); could be classed HY"),
    ("IE00BD5CTV53", "BNY Mellon Global Short-Dated High Yield Bond Fund", "Fund", "USD", 4.0, "High Yield", True,
     "Funds the cat bond line (6.5% -> 4.0%): High Yield bucket unchanged at 9.0%"),
    ("CH0414256021", "Syz Emerging Market Corporate Bond Certificate", "Fund", "USD", 4.5, "EM Debt", True, ""),
    ("LU3153038347", "Nordic High Yield Storm Bond Fund", "Fund", "USD", 2.5, "High Yield", False, ""),
    ("IE00BYTQ6H57", "Leadenhall CAT Bond Fund", "Fund", "USD", 2.5, "High Yield", False,
     "Cat bonds (Focus List): BB-type floating-rate risk, low correlation to credit; sized like HY"),
    ("IE00BDVPNG13", "WisdomTree Artificial Intelligence UCITS ETF", "ETF", "USD", 3.0, "US", False,
     "Global thematic, US-dominated -> US bucket"),
    ("LU2967930277", "THEAM - Nuclear Opportunities", "Fund", "USD", 2.0, "US", False, "Global thematic -> US bucket"),
    ("LU0234576444", "Goldman Sachs US Small Cap CORE Equity Portfolio", "Fund", "USD", 2.5, "US", False, ""),
    ("LU0075056555", "BlackRock World Mining Fund", "Fund", "USD", 2.0, "US", False, "Global sector fund -> US bucket (USD)"),
    ("LU1480590048", "THEAM - Quant Equity Eurozone", "Fund", "EUR", 4.5, "Eurozone", True, ""),
    ("LU0070217475", "JPMorgan Global Select Equity Fund", "Fund", "USD", 5.0, "US", False, "Global core, ~US-weighted -> US bucket"),
    ("LU2625060020", "Invesco Emerging Markets Equity Fund", "Fund", "USD", 2.0, "EM", True, ""),
    ("", "SESP (DPM Swiss equities, equally weighted)", "DPM", "CHF", 2.0, "Switzerland", True, "Syz DPM portfolio, no listed security"),
    ("LU0106261372", "Schroder US Large Cap Fund", "Fund", "USD", 5.5, "US", True, "Core US anchor line"),
    ("LU0933609074", "iMGP Japan Opportunities (USD Hedged)", "Fund", "JPY", 2.0, "Japan", True,
     "Source lists JPY but the class name says USD-hedged; TAA logic needs the unhedged class"),
    ("IE00B3XLHR60", "Polar Biotechnology Fund", "Fund", "USD", 2.0, "US", False, ""),
    ("IE00BF2K4B19", "Franklin Templeton ClearBridge Value Infrastructure Fund", "Fund", "USD", 2.0, "US", False,
     "Global infrastructure -> US bucket (USD)"),
    ("LU3269411313", "Decalia AEGIS Defense", "Fund", "USD", 2.0, "US", False, "Global defence -> US bucket (USD)"),
    ("XS3315944077", "China Next Winners Certificate", "Certificate", "USD", 2.0, "China", True, ""),
    ("", "Structured products", "SP", "USD", 10.0, "US", False, "Equity-linked, USD -> US bucket"),
    ("", "Scarce Assets AMC", "Alternative", "USD", 2.0, "Hedge Funds", False, ""),
    ("", "SPMO II", "Alternative", "EUR", 1.5, "Hedge Funds", False, ""),
    ("", "Co-investments", "Alternative", "EUR", 1.5, "Hedge Funds", False, ""),
    ("", "Themis II", "Alternative", "USD", 2.0, "Hedge Funds", False, ""),
    ("", "Ares/Stepstone (US direct lending)", "Alternative", "USD", 3.0, "Hedge Funds", True, ""),
    ("CH1137874280", "Swiss Positive Fund-Physical Gold", "Fund", "USD", 2.0, "Gold", True, ""),
    ("GB00B15KXQ89", "Wisdomtree Copper ETF", "ETF", "USD", 1.5, "Commodities", True, ""),
    ("GB00B15KYH63", "WisdomTree Agriculture (AIGA LN)", "ETF", "USD", 1.5, "Commodities", False, ""),
]
PLACEHOLDER = {"UK": "UK equity - vehicle to be selected (GBP)",
               "Govies 10+": "Long-dated govies - vehicle to be selected",
               "Eurozone": "Eurozone equity - vehicle to be selected",
               "Switzerland": "Swiss equity - vehicle to be selected",
               "Convertibles": "Convertibles IG (global hedged) - vehicle to be selected",
               "Real Estate": "Real estate (local) - vehicle to be selected",
               "Structured Products": "Structured products (alternatives) - to be selected",
               "Commodities": "Commodities - vehicle to be selected",
               "China": "China equity - vehicle to be selected",
               "Japan": "Japan equity - vehicle to be selected",
               "EM": "EM equity - vehicle to be selected",
               "EM Debt": "EM debt - vehicle to be selected",
               "High Yield": "High yield - vehicle to be selected",
               "Corporate IG": "Corporate IG - vehicle to be selected",
               "Govies 1 - 10": "Govies 1-10 - vehicle to be selected",
               "Hedge Funds": "Hedge funds - vehicle to be selected",
               "Gold": "Gold - vehicle to be selected",
               "US": "US equity - vehicle to be selected",
               "Global": "Global equity - vehicle to be selected",
               "Cash": "Cash"}

FI_HOME = {"Govies 1 - 10", "Govies 10+", "Corporate IG", "High Yield"}


def asset_class(bucket):
    return dict(BUCKETS)[bucket]


def hedge_ratio(bucket, ccy):
    """Share of a line's foreign-currency exposure hedged back to the home currency (TAA rule)."""
    if ccy == "USD":
        return 0.0
    if bucket in ("US", "EM Debt"):
        return 0.5
    if bucket == "Hedge Funds":
        return 1.0 if ccy == "CHF-DOMESTIC" else 0.5
    return 0.0  # gold, commodities, non-USD equity regions: unhedged


QUANTO_TYPES = {"SP"}  # structured products are issued quanto in the client's currency: no FX exposure


def exposure_ccy(line_ccy, bucket, ccy, kind=None):
    """Currency the line exposes the investor to, in the version for reference currency `ccy`."""
    if kind in QUANTO_TYPES:
        return HOME[ccy]
    if bucket == "Cash" or bucket in FI_HOME:
        return HOME[ccy]                        # home cash / home-hedged share class
    if bucket in REGION_CCY:
        return REGION_CCY[bucket]
    return line_ccy                             # EM debt, alternatives, gold, commodities


def share_class(line_ccy, bucket, ccy, kind=None):
    h = HOME[ccy]
    if kind in QUANTO_TYPES:
        return f"Quanto {h} (issue ccy may vary)"
    if bucket == "Cash":
        return h
    if bucket in FI_HOME:
        return h if line_ccy == h else f"{h}-hedged"
    exp = exposure_ccy(line_ccy, bucket, ccy)
    if exp == h:
        return h if line_ccy == h else f"{h} / {h}-hedged"
    hr = hedge_ratio(bucket, ccy)
    if bucket == "Japan":
        return "JPY (unhedged)"
    if hr > 0:
        return f"{line_ccy} + {int(hr * 100)}% FX overlay"
    return f"{line_ccy} (unhedged)"


def r05(x):
    return float((Decimal(str(x)) / Decimal("0.5")).quantize(Decimal("1"), rounding=ROUND_HALF_UP) * Decimal("0.5"))


def taa_tables(lib):
    """Balanced TAA / SAA / FX per currency, USD derived."""
    out = {}
    for c in CCYS[1:]:
        d = lib[c]["Balanced"]
        out[c] = {"TAA": {b: d["TAA"][b] for b, _ in BUCKETS}, "SAA": {b: d["SAA"][b] for b, _ in BUCKETS},
                  "FX": d["FX"], "HEDGE": d["HEDGE"]}
    eur = out["EUR"]
    taa = dict(eur["TAA"]); saa = dict(eur["SAA"])
    for t in (taa, saa):
        t.update({"US": t["US"] + 6.0, "Eurozone": 4.0, "UK": 1.0, "Switzerland": 1.5})
    out["USD"] = {"TAA": taa, "SAA": saa}
    fx, hedge = fx_from_weights([(b, w, "USD") for b, w in taa.items() if w and b not in ("Hedge Funds", "Gold", "EM Debt")]
                                + [(b, taa[b], "USD") for b in ("Hedge Funds", "Gold", "EM Debt")], "USD")
    out["USD"]["FX"], out["USD"]["HEDGE"] = fx, hedge
    return out


def fx_from_weights(items, ccy):
    """items: (bucket, weight, line_ccy). Returns (net exposure by ccy, hedge by ccy)."""
    h = HOME[ccy]
    net, hedge = {k: 0.0 for k in FX_ORDER}, {}
    for b, w, lc, *kind in items:
        e = exposure_ccy(lc, b, ccy, kind[0] if kind else None)
        if e == h:
            continue
        hr = hedge_ratio(b, ccy)
        net[e] += w * (1 - hr)
        if hr:
            hedge[e] = hedge.get(e, 0.0) + w * hr
    net[h] = 100.0 - sum(v for k, v in net.items() if k != h)
    return net, hedge


def validate_fx_rule(lib):
    """Re-derive FX net exposure of every TAA profile with the decoded rule. Returns list of mismatches."""
    bad = []
    for c, profs in lib.items():
        for p, d in profs.items():
            T = d["TAA"]
            items = [(b, T[b], "USD") for b, _ in BUCKETS if T.get(b)]
            net, _ = fx_from_weights(items, c)
            for k, v in d["FX"].items():
                if abs(net[k] - v) > 0.06:
                    bad.append((c, p, k, net[k], v))
    return bad


def transpose(taa):
    usd_b = {}
    for l in MOPO_USD:
        usd_b[l[5]] = usd_b.get(l[5], 0) + l[4]
    versions = {}
    for c in CCYS:
        lines = []
        for b, _ in BUCKETS:
            target = usd_b.get(b, 0.0) + taa[c]["TAA"][b] - taa["USD"]["TAA"][b]
            members = [l for l in MOPO_USD if l[5] == b]
            if not members:
                if abs(target) > 1e-9:
                    lines.append({"isin": "", "name": PLACEHOLDER.get(b, f"{b} - vehicle to be selected"), "type": "To select",
                                  "listed": REGION_CCY.get(b, HOME[c]), "usd_w": 0.0, "w": target, "bucket": b,
                                  "anchor": True, "note": "New line required by the home-currency TAA", "placeholder": True})
                continue
            f = target / usd_b[b]
            ws = {l[1]: r05(l[4] * f) for l in members if not l[6]}
            anchor_w = target - sum(ws.values())
            for l in members:
                w = anchor_w if l[6] else ws[l[1]]
                lines.append({"isin": l[0], "name": l[1], "type": l[2], "listed": l[3], "usd_w": l[4], "w": round(w, 4),
                              "bucket": b, "anchor": l[6], "note": l[7], "placeholder": False})
        for ln in lines:
            ln["ac"] = asset_class(ln["bucket"])
            ln["exp"] = exposure_ccy(ln["listed"], ln["bucket"], c, ln["type"])
            ln["hedge"] = hedge_ratio(ln["bucket"], c) if ln["exp"] != HOME[c] else 0.0
            ln["share_class"] = share_class(ln["listed"], ln["bucket"], c, ln["type"])
        bw = {b: sum(l["w"] for l in lines if l["bucket"] == b) for b, _ in BUCKETS}
        aw = {a: sum(l["w"] for l in lines if l["ac"] == a) for a in ASSET_CLASSES}
        net, hedge = fx_from_weights([(l["bucket"], l["w"], l["listed"], l["type"]) for l in lines], c)
        versions[c] = {"lines": lines, "buckets": bw, "asset_classes": aw, "fx": net, "hedge": hedge,
                       "total": sum(l["w"] for l in lines)}
    return versions


def taa_asset_classes(t):
    return {a: sum(t[b] for b, ac in BUCKETS if ac == a) for a in ASSET_CLASSES}


if __name__ == "__main__":
    import sys
    lib = json.load(open(sys.argv[1]))
    print("FX rule mismatches:", validate_fx_rule(lib))
    taa = taa_tables(lib)
    v = transpose(taa)
    for c in CCYS:
        x = v[c]
        print(f"\n== {c}: total {x['total']:.2f}  AC {x['asset_classes']}")
        print("  diff vs TAA:", {b: round(x['buckets'][b] - taa[c]['TAA'][b], 2) for b, _ in BUCKETS})
        print("  FX MOPO", {k: round(w, 2) for k, w in x['fx'].items()}, "hedge", x['hedge'])
        print("  FX TAA ", taa[c]["FX"], taa[c]["HEDGE"])
        for l in x["lines"]:
            if l["w"] != l["usd_w"] or l["placeholder"]:
                print(f"   {l['name'][:45]:45s} {l['usd_w']:5.1f} -> {l['w']:5.2f}  [{l['share_class']}]")
    json.dump({"taa": taa, "versions": v}, open(sys.argv[2], "w"), indent=1)
