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


def split_bucket(total, refs):
    """Share a bucket's SAA weight between its lines pro rata to their USD MOPO weights, on the 0.5% grid
    (largest remainders); a residual below 0.5 (SAA weights such as 26.2) goes to the largest line."""
    rt = sum(refs)
    raw = [total * r / rt for r in refs]
    fl = [int(x / STEP + 1e-9) * STEP for x in raw]
    k = int((total - sum(fl)) / STEP + 1e-9)
    order = sorted(range(len(raw)), key=lambda i: (-(raw[i] - fl[i]), i))
    for i in order[:k]:
        fl[i] += STEP
    fl[max(range(len(raw)), key=lambda i: (refs[i], -i))] += round(total - sum(fl), 6)
    return [round(x, 6) for x in fl]


def build(saa, ideas_kept=True):
    """ADV MOPO = SYZ SAA by asset class, adapted to the investment ideas, in every currency and profile.

    With ideas_kept=False (the TAA version), every bucket follows the grid: a held bucket at 0 in the
    grid gets 0, a grid bucket with no line is shared out pro rata inside its asset class.

    * each asset class gets exactly its SAA weight;
    * inside it, the 'idea' buckets (held in the MOPO, never used by the SAA USD Balanced: structured
      products, China, other commodities) keep their share of the asset class in the USD MOPO Balanced;
    * the rest of the asset class follows the SAA bucket weights, over the buckets that hold a MOPO line
      (an SAA bucket with no line is shared out pro rata);
    * lines of a bucket share it pro rata to their USD MOPO weights; weights on the 0.5% grid (largest
      remainders inside the asset class, a residual below 0.5 on the largest line).
    """
    held = {}
    for l in MOPO_USD:
        gb = GRID_BUCKET.get(l[2], l[5])
        held[gb] = held.get(gb, 0.0) + l[4]
    out = {}
    for c in CCYS:
        out[c] = {}
        for p in PROFILES:
            s = saa[c][p]
            lines = []
            for l in MOPO_USD:
                gb = GRID_BUCKET.get(l[2], l[5])
                lines.append({"isin": l[0], "name": l[1], "type": l[2], "listed": l[3], "bucket": gb,
                              "ac": AC_OF[gb], "ref": l[4], "ratio": None, "how": "", "raw": 0.0,
                              "placeholder": False, "note": l[7], "grid_bucket": gb, "w": 0.0})
            hb = HOME_EQUITY[c]
            if not any(l["bucket"] == hb for l in lines) and s[hb] > 0:
                lines.append({"isin": "", "name": PLACEHOLDER.get(hb, f"{hb} equity - vehicle to be selected"),
                              "type": "To select", "listed": HOME[c], "bucket": hb, "ac": AC_OF[hb], "ref": 0.0,
                              "ratio": None, "how": "home market (E3)", "raw": 0.0, "placeholder": True,
                              "note": "Home-market equity absent from the USD MOPO", "grid_bucket": hb, "w": 0.0})
            for a in ASSET_CLASSES:
                tot = ac_sum(s, a)
                ls = [l for l in lines if l["ac"] == a]
                if tot <= 0 or not ls:
                    continue
                bks = sorted({l["bucket"] for l in ls}, key=BNAMES.index)
                ref_saa = saa[REF[0]][REF[1]]
                ideas = [b for b in bks if ref_saa[b] == 0] if ideas_kept else []
                mopo_ac = sum(held.get(b, 0.0) for b in bks)
                share = {b: held.get(b, 0.0) / mopo_ac for b in ideas}
                rest = tot * (1 - sum(share.values()))
                saa_held = sum(s[b] for b in bks if b not in ideas)
                target = {b: tot * share[b] for b in ideas}
                for b in bks:
                    if b not in ideas:
                        target[b] = rest * s[b] / saa_held if saa_held else 0.0
                if not saa_held and ideas:  # no held SAA bucket in this asset class: the ideas take it all
                    k = sum(target.values())
                    target = {b: v * tot / k for b, v in target.items()}
                elif not saa_held:  # strict grid, no held bucket weighted: the held buckets share it pro rata
                    target = {b: tot * held.get(b, 0.0) / mopo_ac for b in bks}
                raw = []
                for l in ls:
                    inb = [x for x in ls if x["bucket"] == l["bucket"]]
                    rs = [x["ref"] or 1.0 for x in inb] if not any(x["ref"] for x in inb) else [x["ref"] for x in inb]
                    raw.append(target[l["bucket"]] * (l["ref"] or (1.0 if not any(x["ref"] for x in inb) else 0.0)) / sum(rs))
                ws = split_bucket(tot, raw) if any(raw) else [0.0] * len(raw)
                for l, w, r in zip(ls, ws, raw):
                    l["w"], l["raw"], l["norm"] = w, r, r
                    l["how"] = "idea bucket (MOPO share)" if l["bucket"] in ideas else "SAA bucket"
            for l in lines:
                l["ratio"] = l["w"] / l["ref"] if l["ref"] else None
            bw = {b: sum(l["w"] for l in lines if l["grid_bucket"] == b) for b in BNAMES}
            acw = {a: ac_sum(bw, a) for a in ASSET_CLASSES}
            assert all(abs(acw[a] - ac_sum(s, a)) < 1e-6 for a in ASSET_CLASSES), (c, p, acw)
            out[c][p] = {"lines": lines, "buckets": bw, "scale": 1.0, "unfilled": [], "ac": acw}
    return out


def build_rule_of_three(saa):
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
    print("\nMOPO = SAA in every asset class: OK")
    json.dump({"saa": saa, "res": res}, open(sys.argv[2], "w"), indent=1)
