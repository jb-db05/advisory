"""Remove the ISIN column (and its note) that add_isin_column.py put on the Investment Ideas slides.

usage: python3 remove_isin_column.py in.pptx out.pptx
The column's width goes back to Holding (0.56 in) and Share class / FX (the rest), as before.
"""
import sys

from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Inches


def main(src, dst):
    prs = Presentation(src)
    n = 0
    for s in prs.slides:
        gfs = [sh for sh in s.shapes if sh.has_table and sh.table.cell(0, 0).text.strip() == "Holding"
               and sh.table.cell(0, 1).text.strip() == "ISIN"]
        for gf in gfs:
            tbl = gf.table._tbl
            cols = tbl.find(qn("a:tblGrid")).findall(qn("a:gridCol"))
            w_isin = int(cols[1].get("w"))
            give_hold = min(int(Inches(0.56)), w_isin)
            cols[0].set("w", str(int(cols[0].get("w")) + give_hold))
            cols[-1].set("w", str(int(cols[-1].get("w")) + w_isin - give_hold))
            cols[1].getparent().remove(cols[1])
            for tr in tbl.findall(qn("a:tr")):
                tr.remove(tr.findall(qn("a:tc"))[1])
            for sh in list(s.shapes):
                if sh.has_text_frame and sh.text_frame.text.startswith("ISIN: class from the Focus List"):
                    sh._element.getparent().remove(sh._element)
            t = gf.table  # the long names went one size down to fit next to the ISIN: back to the column's size
            size = next(r.font.size for row in list(t.rows)[1:] for r in row.cells[0].text_frame.paragraphs[0].runs
                        if r.font.size)
            for row in list(t.rows)[1:]:
                for r in row.cells[0].text_frame.paragraphs[0].runs:
                    r.font.size = size
            n += 1
    prs.save(dst)
    print("ISIN column removed on", n, "slides")


if __name__ == "__main__":
    main(*sys.argv[1:3])
