"""Read the TAA of the IC TAA Cockpit, from the sources the team uses:
* Balanced: the 'TAA' column of the currency sheets USD, EUR, GBP, CHF_Global;
* Fixed Income, Conservative, Moderate, Growth, Equity: the 'TAA OUTPUT' block of sheet OtherProfiles.

usage: python3 read_taa.py cockpit.xlsm out_taa_model.json
Weights in %, 20 buckets in the SAA-grid order, every profile sums to 100.
"""
import json
import sys

import openpyxl

from mopo_saa import BUCKETS, CCYS, PROFILES, build

SHEET = {"USD": "USD", "EUR": "EUR", "GBP": "GBP", "CHF": "CHF_Global"}
OTHER_COL = {"USD": "USD", "CHF": "CHF GLOB", "EUR": "EUR", "GBP": "GBP"}
BN = [b for _, b, _ in BUCKETS]
AC_ROWS = {"CASH", "FIXED INCOME", "EQUITY", "ALTERNATIVES", "COMMODITIES", "TOTAL", "USD", "CHF GLOB", "CHF DOM",
           "EUR", "GBP", "TAA OUTPUT"}


def bucket_rows(rows, label_col):
    """The 20 bucket rows after a header: label in label_col, not an asset-class or total row."""
    out = []
    for r in rows:
        v = r[label_col]
        if isinstance(v, str) and v.strip() and v.strip() not in AC_ROWS:
            out.append(r)
        if len(out) == len(BN):
            return out
    raise ValueError("bucket rows not found")


def read_taa(cockpit):
    wb = openpyxl.load_workbook(cockpit, data_only=True, read_only=True)
    taa = {c: {} for c in CCYS}
    # Balanced: currency sheets, column headed 'TAA'
    for c in CCYS:
        rows = list(wb[SHEET[c]].iter_rows(min_row=1, max_row=30, max_col=12, values_only=True))
        hdr = rows[2]
        j = next(k for k, v in enumerate(hdr) if isinstance(v, str) and v.strip() == "TAA")
        taa[c]["Balanced"] = {b: round(float(r[j] or 0) * 100, 4) for b, r in zip(BN, bucket_rows(rows[3:], 1))}
    # other profiles: OtherProfiles, block 'TAA OUTPUT' (labels in col 10, currencies in cols 11-15)
    rows = list(wb["OtherProfiles"].iter_rows(min_row=1, max_row=wb["OtherProfiles"].max_row, max_col=16,
                                              values_only=True))
    for p in PROFILES:
        if p == "Balanced":
            continue
        i = next(i for i, r in enumerate(rows) if r[2] == p.upper() and rows[i + 1][11] == "USD")
        hdr = rows[i + 1]
        for c in CCYS:
            j = hdr.index(OTHER_COL[c], 11)  # the TAA OUTPUT block (cols 3-7 are the rule-of-3 approximation)
            taa[c][p] = {b: round(float(r[j] or 0) * 100, 4) for b, r in zip(BN, bucket_rows(rows[i + 2:], 10))}
    for c in CCYS:
        for p in PROFILES:
            tot = sum(taa[c][p].values())
            assert abs(tot - 100) < 1e-3, (c, p, tot)
    date = next((v for v in (wb["TAA Output Grids"]["B1"].value,) if hasattr(v, "year")), None)
    return taa, date


if __name__ == "__main__":
    taa, date = read_taa(sys.argv[1])
    res = build(taa, ideas_kept=False)  # every bucket = TAA (no carve-out for the ADV ideas)
    json.dump({"saa": taa, "res": res, "source": "TAA", "strict": True, "date": str(date)[:10]}, open(sys.argv[2], "w"), indent=1)
    print("TAA of", str(date)[:10], "read: Balanced from the currency sheets, other profiles from OtherProfiles")
