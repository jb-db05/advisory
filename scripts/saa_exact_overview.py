"""Overview and cover slides of the team's deck for ADV MOPO = SYZ SAA (no comparison).

usage: python3 saa_exact_overview.py saa_model.json deck_in.pptx deck_out.pptx
* slide 'The 24 portfolios ...': the SAA half of the table is removed, the remaining columns are widened to
  the table's width and get the model asset-class weights (= SAA); title and subtitle say so;
* cover: 'Rule of three on the SYZ SAA' -> 'Weights = SYZ SAA'.
"""
import json
import os
import sys

from pptx import Presentation
from pptx.oxml.ns import qn

from apply_quanto_sp import replace_text
from build_pptx import pct
from mopo_saa import ASSET_CLASSES, CCYS, PROFILES


SRC = os.environ.get("MOPO_SRC", "SAA")  # SAA or TAA: the grid the weights come from
STRICT = os.environ.get("MOPO_STRICT") == "1"


def main(model_path, src, dst):
    model = json.load(open(model_path))
    prs = Presentation(src)
    for s in prs.slides:
        for sh in s.shapes:
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if "Rule of three on the SYZ SAA" in r.text:
                            r.text = r.text.replace("Rule of three on the SYZ SAA", f"Asset-class weights = SYZ {SRC}")
        t0 = s.shapes.title.text if s.shapes.title is not None else ""
        if not t0.startswith("The 24 portfolios"):
            continue
        replace_text(s.shapes.title, f"The 24 portfolios: ADV MOPO = SYZ {SRC}")
        for sh in s.shapes:
            if sh.has_text_frame and sh.text_frame.text.startswith("Asset-class weights"):
                replace_text(sh, f"Asset-class weights, ADV MOPO = SYZ {SRC} "
                                 f"({'every bucket at the ' + SRC + ' weight' if STRICT else 'ADV ideas inside each asset class'}) · "
                                 f"CHF = CHF non-domestic (CHF-Global {SRC}) · % of portfolio")
        gf = [sh for sh in s.shapes if sh.has_table][0]
        tbl = gf.table._tbl
        keep = 7
        cols = tbl.find(qn("a:tblGrid")).findall(qn("a:gridCol"))
        total = sum(int(c.get("w")) for c in cols)
        for c in cols[keep:]:
            c.getparent().remove(c)
        for tr in tbl.findall(qn("a:tr")):
            for tc in tr.findall(qn("a:tc"))[keep:]:
                tr.remove(tc)
            for tc in tr.findall(qn("a:tc")):
                if tc.get("gridSpan") and int(tc.get("gridSpan")) > keep - 2:
                    tc.set("gridSpan", str(keep - 2))
        kept = cols[:keep]
        k = total / sum(int(c.get("w")) for c in kept)
        for c in kept:
            c.set("w", str(int(int(c.get("w")) * k)))
        t = gf.table
        replace_text(t.cell(0, 2), f"ADV MOPO = SYZ {SRC}")
        r = 2
        for c in CCYS:
            for p in PROFILES:
                ac = model["res"][c][p]["ac"]
                for j, a in enumerate(ASSET_CLASSES):
                    replace_text(t.cell(r, 2 + j), pct(ac[a]))
                r += 1
    prs.save(dst)


if __name__ == "__main__":
    main(*sys.argv[1:4])
