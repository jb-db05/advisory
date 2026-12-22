"""ADV MOPO grid: USD Balanced reference adapted to every currency and risk profile with the rule of three
on the SYZ SAA grids.

Rule (per TAA/SAA bucket b, currency c, profile p):
    raw weight of a line in bucket b = USD Balanced weight x SAA[c,p][b] / SAA[USD,Balanced][b]
Exceptions
    E1  SAA USD Balanced = 0 but the MOPO holds the bucket (China, Commodities): use the ratio of the parent
        asset class instead.
    E2  SAA USD Balanced = 0 and the MOPO holds nothing there (CHF only: Convertibles, Global equity, Real
        Estate, Structured Products): nothing to scale -> 0, flagged.
    E3  Home-market equity bucket empty in the USD MOPO (UK for GBP): new 'vehicle to be selected' line at
        the SAA weight.
Then every line is rescaled so the portfolio sums to 100% and rounded to 0.5% by largest remainder.
USD Balanced is unchanged by construction (all ratios = 1).
"""
import json
import sys
from decimal import Decimal, ROUND_HALF_UP

import openpyxl

from mopo_model import MOPO_USD, PLACEHOLDER, QUANTO_TYPES

# Structured products (multizone underlyings) are sized like US equity but shown in the Global row of the grids.
GRID_BUCKET = {t: "Global" for t in QUANTO_TYPES}

CCYS = ["USD", "EUR", "GBP", "CHF"]
SAA_SHEET = {"USD": "USD", "EUR": "EUR", "GBP": "GBP", "CHF": "CHF-Glob"}
LABEL = {"USD": "USD", "EUR": "EUR", "GBP": "GBP", "CHF": "CHF (Global)"}
HOME = {"USD": "USD", "EUR": "EUR", "GBP": "GBP", "CHF": "CHF"}
PROFILES = ["Fixed Income", "Conservative", "Moderate", "Balanced", "Growth", "Equity"]
REF = ("USD", "Balanced")

# SAA grid rows (row in sheet, short bucket name, asset class)
BUCKETS = [(3, "Cash", "CASH"),
           (5, "Govies 1 - 10", "FIXED INCOME"), (6, "Govies 10+", "FIXED INCOME"), (7, "Corporate IG", "FIXED INCOME"),
           (8, "High Yield", "FIXED INCOME"), (9, "EM Debt", "FIXED INCOME"), (10, "Convertibles", "FIXED INCOME"),
           (12, "US", "EQUITY"), (13, "Eurozone", "EQUITY"), (14, "UK", "EQUITY"), (15, "Switzerland", "EQUITY"),
           (16, "Japan", "EQUITY"), (17, "EM", "EQUITY"), (18, "China", "EQUITY"), (19, "Global", "EQUITY"),
           (21, "Hedge Funds", "ALTERNATIVES"), (22, "Real Estate", "ALTERNATIVES"),
           (23, "Structured Products", "ALTERNATIVES"),
           (25, "Gold", "COMMODITIES"), (26, "Commodities", "COMMODITIES")]
BNAMES = [b for _, b, _ in BUCKETS]
AC_OF = {b: a for _, b, a in BUCKETS}
ASSET_CLASSES = ["CASH", "FIXED INCOME", "EQUITY", "ALTERNATIVES", "COMMODITIES"]
HOME_EQUITY = {"USD": "US", "EUR": "Eurozone", "GBP": "UK", "CHF": "Switzerland"}
STEP = 0.5


def read_saa(path):
    wb = openpyxl.load_workbook(path)
    saa = {}
    for c in CCYS:
        ws = wb[SAA_SHEET[c]]
        saa[c] = {}
        for j, p in enumerate(PROFILES):
            assert ws.cell(1, 3 + j).value == p, (c, p)
            saa[c][p] = {b: round(float(ws.cell(r, 3 + j).value or 0) * 100, 4) for r, b, _ in BUCKETS}
            tot = sum(saa[c][p].values())
            assert abs(tot - 100) < 1e-6, (c, p, tot)
    return saa


def ac_sum(d, ac):
    return sum(v for b, v in d.items() if AC_OF[b] == ac)


def r05(x):
    return float((Decimal(str(round(x, 8))) / Decimal(str(STEP))).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
                 * Decimal(str(STEP)))


def largest_remainder(lines):
    """Round to STEP so the total is exactly 100: floor every line, then give one step to the largest
    remainders (ties: first line first). Same algorithm as the Excel formulas."""
    for l in lines:
        l["floor"] = int(l["norm"] / STEP + 1e-9) * STEP
        l["rem"] = round(l["norm"] - l["floor"], 8)
    k = round((100 - sum(l["floor"] for l in lines)) / STEP)
    order = sorted([i for i, l in enumerate(lines) if l["norm"] > 0], key=lambda i: (-lines[i]["rem"], i))
    bump = set(order[:k])
    for i, l in enumerate(lines):
        l["w"] = l["floor"] + (STEP if i in bump else 0.0)
    assert abs(sum(l["w"] for l in lines) - 100) < 1e-9


def ratio(saa, c, p, b):
    ref = saa[REF[0]][REF[1]]
    if ref[b] > 0:
        return saa[c][p][b] / ref[b], "bucket"
    a = AC_OF[b]
    ra = ac_sum(ref, a)
    return (ac_sum(saa[c][p], a) / ra if ra else 0.0), "asset class (E1)"


def build(saa):
    usd_b = {b: 0.0 for b in BNAMES}
    for l in MOPO_USD:
        usd_b[GRID_BUCKET.get(l[2], l[5])] += l[4]
    out = {}
    for c in CCYS:
        out[c] = {}
        for p in PROFILES:
            lines = []
            for l in MOPO_USD:
                f, how = ratio(saa, c, p, l[5])
                lines.append({"isin": l[0], "name": l[1], "type": l[2], "listed": l[3], "bucket": l[5],
                              "ac": AC_OF[l[5]], "ref": l[4], "ratio": f, "how": how, "raw": l[4] * f,
                              "placeholder": False, "note": l[7],
                              "grid_bucket": GRID_BUCKET.get(l[2], l[5])})
            hb = HOME_EQUITY[c]
            if usd_b[hb] == 0 and saa[c][p][hb] > 0:
                lines.append({"isin": "", "name": PLACEHOLDER.get(hb, f"{hb} equity - vehicle to be selected"),
                              "type": "To select", "listed": HOME[c], "bucket": hb, "ac": "EQUITY", "ref": 0.0,
                              "ratio": None, "how": "home market at SAA weight (E3)", "raw": saa[c][p][hb],
                              "placeholder": True, "note": "Home-market equity absent from the USD MOPO",
                              "grid_bucket": hb})
            tot = sum(l["raw"] for l in lines)
            for l in lines:
                l["norm"] = l["raw"] * 100 / tot
            largest_remainder(lines)
            bw = {b: sum(l["w"] for l in lines if l["grid_bucket"] == b) for b in BNAMES}
            unfilled = [b for b in BNAMES if saa[c][p][b] > 0 and usd_b[b] == 0 and saa[REF[0]][REF[1]][b] == 0]
            out[c][p] = {"lines": lines, "buckets": bw, "scale": 100 / tot, "unfilled": unfilled,
                         "ac": {a: ac_sum(bw, a) for a in ASSET_CLASSES}}
    return out


if __name__ == "__main__":
    saa = read_saa(sys.argv[1])
    res = build(saa)
    for c in CCYS:
        print(f"\n===== {c}")
        print("%-14s" % "" + "".join("%9s" % p[:8] for p in PROFILES))
        for b in BNAMES:
            print("%-14s" % b[:14] + "".join("%5.1f/%-3.0f" % (res[c][p]["buckets"][b], saa[c][p][b]) for p in PROFILES))
        print("%-14s" % "scale" + "".join("%9.3f" % res[c][p]["scale"] for p in PROFILES))
        print("unfilled", {p: res[c][p]["unfilled"] for p in PROFILES if res[c][p]["unfilled"]})
    ref = res["USD"]["Balanced"]["lines"]
    assert all(abs(l["w"] - l["ref"]) < 1e-9 for l in ref), "USD Balanced changed!"
    print("\nUSD Balanced unchanged: OK")
    json.dump({"saa": saa, "res": res}, open(sys.argv[2], "w"), indent=1)
