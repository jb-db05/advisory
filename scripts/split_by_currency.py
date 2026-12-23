"""Split the ADV MOPO grid deck into one deck per currency.

usage: python3 split_by_currency.py deck.pptx out_dir [prefix]
Each deck: cover (currency named), the overview restricted to that currency's six portfolios, the
currency's grid and Investment Ideas slides, disclaimer and final page. Slides are found by their title.
"""
import os
import sys

from pptx import Presentation

CCY = [("USD", "USD", "USD"), ("EUR", "EUR", "EUR"), ("GBP", "GBP", "GBP"), ("CHF", "CHF (Global)", "CHF")]


def drop_slide(prs, idx):
    lst = prs.slides._sldIdLst
    sid = list(lst)[idx]
    prs.part.drop_rel(sid.rId)
    lst.remove(sid)


def set_runs(para, text):
    rs = para.runs
    rs[0].text = text
    for r in rs[1:]:
        r.text = ""


def make(src, c, label, tag, dst):
    prs = Presentation(src)
    keep = []
    for i, s in enumerate(prs.slides):
        t = (s.shapes.title.text if s.shapes.title is not None else "").strip()
        if i == 0 or not t:  # cover, disclaimer, final page
            keep.append(i)
        elif t.startswith("The 24 portfolios"):
            keep.append(i)
        elif t.startswith(f"ADV MOPO {tag}"):
            keep.append(i)
    for i in sorted(set(range(len(prs.slides))) - set(keep), reverse=True):
        drop_slide(prs, i)
    slides = list(prs.slides)
    # cover
    for sh in slides[0].shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                txt = "".join(r.text for r in p.runs)
                if txt.startswith("USD · EUR · GBP · CHF"):
                    set_runs(p, f"{label}  |  six profiles")
                elif txt == "Currencies and risk profiles":
                    set_runs(p, f"{label} risk profiles")
    for s in slides[1:]:
        t = s.shapes.title.text.strip() if s.shapes.title is not None else ""
        if t.startswith("The 24 portfolios"):
            set_runs(s.shapes.title.text_frame.paragraphs[0], f"The 6 portfolios: ADV MOPO {label} = SYZ TAA")
            for sh in s.shapes:
                if sh.has_text_frame and sh != s.shapes.title and "CHF = CHF non-domestic" in sh.text_frame.text:
                    p = sh.text_frame.paragraphs[0]
                    txt = "".join(r.text for r in p.runs)
                    if c != "CHF":
                        txt = txt.replace(" · CHF = CHF non-domestic (CHF-Global TAA)", "")
                    set_runs(p, txt)
                if sh.has_table:
                    tbl = sh.table._tbl
                    rows = list(sh.table.rows)
                    start = next(k for k, r in enumerate(rows) if r.cells[0].text.strip().startswith(tag))
                    for k in range(len(rows) - 1, 1, -1):
                        if not start <= k < start + 6:
                            tbl.remove(rows[k]._tr)
                    sh.height = sum(r.height for r in sh.table.rows)
        elif t == f"ADV MOPO {tag}: Investment Ideas" and s.shapes.title is not None:
            pass
    # a grid slide titled 'Investment Ideas' by mistake (no 'Holding' column): plain 'ADV MOPO <ccy>:' title
    for s in slides[1:]:
        t = s.shapes.title.text.strip() if s.shapes.title is not None else ""
        if t.endswith("Investment Ideas") and not any(
                sh.has_table and sh.table.cell(0, 0).text.strip() == "Holding" for sh in s.shapes):
            set_runs(s.shapes.title.text_frame.paragraphs[0], f"ADV MOPO {tag}:")
    prs.save(dst)
    return len(prs.slides)


if __name__ == "__main__":
    src, out = sys.argv[1], sys.argv[2]
    prefix = sys.argv[3] if len(sys.argv) > 3 else "ADV_MOPO_Grid_TAA"
    os.makedirs(out, exist_ok=True)
    for c, label, tag in CCY:
        d = os.path.join(out, f"{prefix}_{c}.pptx")
        print(d, make(src, c, label, tag, d), "slides")
