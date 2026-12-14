"""Parse the SYZ TAA PDFs (text layer) into a JSON library: profile -> TAA/SAA/FX."""
import json, re, sys
import pdfplumber

ROWS = ["CASH", "Cash", "FIXED INCOME", "Govies 1 - 10", "Govies 10+", "Corporate IG", "High Yield",
        "EM Debt", "EQUITY", "US", "Eurozone", "UK", "Switzerland", "Japan", "EM", "China",
        "ALTERNATIVES", "Hedge Funds", "COMMODITIES", "Gold", "Commodities"]
PCT = r"(-?\d+\.\d)%"

def parse(path, ccy):
    out = {}
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            t = page.extract_text() or ""
            m = re.match(r"(\w[\w ]*?) Asset Allocation " + re.escape(ccy), t)
            if not m:
                continue
            prof = m.group(1).strip()
            d = {"TAA": {}, "SAA": {}, "FX": {}, "HEDGE": {}}
            lines = t.splitlines()
            hedge_mode = False
            for ln in lines:
                for r in ROWS:
                    mm = re.match(re.escape(r) + r" " + PCT + r" " + PCT + r" " + PCT + r"(.*)$", ln)
                    if mm:
                        d["TAA"][r] = float(mm.group(1)); d["SAA"][r] = float(mm.group(2))
                        rest = mm.group(4)
                        fx = re.match(r"\s+([A-Z][a-z]*|[A-Z]{3}) " + PCT, rest)
                        if fx:
                            (d["HEDGE"] if hedge_mode else d["FX"])[fx.group(1)] = float(fx.group(2))
                        if "FX Hedging" in rest:
                            hedge_mode = True
                        break
            out[prof] = d
    return out

if __name__ == "__main__":
    files = dict(a.split("=", 1) for a in sys.argv[2:])
    lib = {ccy: parse(p, ccy) for ccy, p in files.items()}
    json.dump(lib, open(sys.argv[1], "w"), indent=1)
    for c, v in lib.items():
        print(c, list(v), {k: len(x["TAA"]) for k, x in v.items()}, v["Balanced"]["FX"], v["Balanced"]["HEDGE"])
