"""Bloomberg PRTU / PORT holdings lists (ISIN or ticker, weight) for the Balanced portfolios.

usage: python3 make_prtu.py saa_model.json out_dir
Weights are the model's included lines (liquid, with a security) rescaled to 100%.
"""
import csv
import json
import sys

from build_perf_bbg import SEC, portfolio_lines
from mopo_saa import CCYS, HOME


def rows(model, c):
    out = []
    for x in portfolio_lines(model, c):
        if x["status"] != "Included":
            continue
        s = SEC[x["sec"]]
        ccy = s[4]
        fx = ("home class" if ccy == HOME[c] else
              "hedged in the model: not applied in PORT" if x["h"] > 0 else "unhedged")
        out.append([s[2], s[1], ccy, round(x["rw"] * 100, 2), fx])
    return out


if __name__ == "__main__":
    model = json.load(open(sys.argv[1]))
    for c in CCYS:
        with open(f"{sys.argv[2]}/PRTU_{c}_Balanced.csv", "w", newline="") as f:
            w = csv.writer(f)
            w.writerow(["ISIN / ticker", "Name", "Class ccy", "Weight %", "FX in the model"])
            r = rows(model, c)
            w.writerows(r)
        print(c, len(r), "lines", round(sum(x[3] for x in r), 2))
