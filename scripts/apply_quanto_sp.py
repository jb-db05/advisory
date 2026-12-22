"""Structured products are quanto: patch an existing ADV MOPO deck in place.

usage: python3 apply_quanto_sp.py saa_model.json deck_in.pptx deck_out.pptx

* grid slides (EUR, GBP, CHF): 'FX: USD net' and 'FX: hedged (overlay)' rows recomputed with structured products
  counted in the home currency (no USD exposure, no overlay);
* Investment Ideas slides: 'Structured products' shown in a 'Multizone' bucket (multi-region underlyings)
  with share class 'Quanto <home ccy>';
* a footnote line on each Investment Ideas slide saying the issue currency can vary.
Every other text, edit and layout of the deck is kept.
"""
import json
import sys

from pptx import Presentation
from pptx.util import Inches, Pt

import build_grid_pptx as G
from build_pptx import GREY, pct, text
from mopo_saa import CCYS, HOME, PROFILES

NOTE = ("Structured products are issued quanto in the portfolio's currency: no FX exposure and no FX hedge; "
        "the issue currency can vary from one product to another.")


def ccy_of(title):
    for c in CCYS:
        if title.startswith(f"ADV MOPO {c}"):
            return c
    return None


def replace_text(cell, txt):
    """Keep the cell's run formatting, change its text."""
    p = cell.text_frame.paragraphs[0]
    runs = p.runs
    runs[0].text = txt
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


def main(model_path, src, dst):
    model = json.load(open(model_path))
    prs = Presentation(src)
    log = []
    for i, s in enumerate(prs.slides, 1):
        if s.shapes.title is None:
            continue
        c = ccy_of(s.shapes.title.text)
        if not c:
            continue
        for sh in s.shapes:
            if not sh.has_table:
                continue
            t = sh.table
            for row in t.rows:
                lab = row.cells[0].text.strip()
                if lab in ("FX: USD net", "FX: hedged (overlay)") and HOME[c] != "USD":
                    k = 0 if lab == "FX: USD net" else 1
                    for j, p in enumerate(PROFILES):
                        v = pct(G.fx(model, c, p)[k])
                        old = row.cells[1 + 2 * j].text
                        replace_text(row.cells[1 + 2 * j], v)
                        log.append((i, c, lab, p, old, v))
                if lab == "Structured products":
                    if row.cells[1].text.strip() == "US":
                        replace_text(row.cells[1], "Multizone")
                        log.append((i, c, "SP bucket", "", "US", "Multizone"))
                    last = row.cells[len(t.columns) - 1]
                    old = last.text
                    replace_text(last, f"Quanto {HOME[c]}")
                    log.append((i, c, "SP share class", "", old, f"Quanto {HOME[c]}"))
                    if not any(x.has_text_frame and x.text_frame.text.startswith("Structured products are issued quanto")
                               for x in s.shapes):
                        bottom = sh.top + sh.height
                        text(s, 0.73, bottom / 914400 + 0.03, 10.28, 0.2,
                             [{"t": NOTE, "size": 6.5, "color": GREY}])
    prs.save(dst)
    return log


if __name__ == "__main__":
    for line in main(*sys.argv[1:4]):
        print(*line)
