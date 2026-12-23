"""Add an 'ISIN' column after 'Holding' on the Investment Ideas slides of the team's deck.

usage: python3 add_isin_column.py deck_in.pptx deck_out.pptx
ISINs are those of the ISIN list / Focus List used for the Bloomberg workbooks (build_perf_bbg.SECURITIES),
by portfolio currency where a currency class is known. Cash, lines still to be selected and index proxies
show '-'; private alternatives with no ISIN show 'n/a'; structured products show 'various'.
An ISIN whose class currency differs from the share class shown (hedged class still to confirm) is
starred, with a note under the table. The table keeps its width: the Holding column gives up the room.
Run it last (the other deck scripts expect the table without this column).
"""
import copy
import sys

from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from apply_quanto_sp import replace_text
from build_perf_bbg import ILLIQUID, LINE_SEC, SEC
from build_pptx import GREY, text
from mopo_saa import CCYS, HOME
from saa_exact_deck import best, ideas_ccy

NOTE = ("ISIN: class from the Focus List / ISIN list. * ISIN of a class in another currency than the share "
        "class shown: the right class is to be confirmed.")


def wanted_ccy(share_class, c):
    """Currency of the class the share-class column asks for: '<ccy>-hedged' -> home; else its first word."""
    sc = share_class.strip()
    if "-hedged" in sc:
        return HOME[c]
    w = sc.split(" ")[0].split("/")[0]
    return w if len(w) == 3 and w.isupper() else None


def isin_for(name, c, share_class=""):
    if name == "Cash" or "to be selected" in name:
        return "-", False
    if name.startswith("Structured products"):
        return "various", False
    if name in ILLIQUID:
        return "n/a", False
    sid = LINE_SEC.get(name)
    sid = sid.get(c) if isinstance(sid, dict) else sid
    if not sid or not SEC[sid][2] or " " in SEC[sid][2]:
        return "-", False
    want = wanted_ccy(share_class, c)
    return SEC[sid][2], bool(want) and SEC[sid][4] != want


def main(src, dst):
    prs = Presentation(src)
    names = list(LINE_SEC) + ["Cash", "Structured products"] + ILLIQUID
    for s in prs.slides:
        c = ideas_ccy(s)
        gfs = [sh for sh in s.shapes if sh.has_table]
        if not c or not gfs or gfs[0].table.cell(0, 0).text.strip() != "Holding":
            continue
        gf = gfs[0]
        t = gf.table
        if t.cell(0, 1).text.strip() == "ISIN":
            continue
        tbl = t._tbl
        grid = tbl.find(qn("a:tblGrid"))
        cols = grid.findall(qn("a:gridCol"))
        w_isin = int(Inches(0.92))
        take_hold, take_sc = int(Inches(0.56)), w_isin - int(Inches(0.56))
        cols[0].set("w", str(int(cols[0].get("w")) - take_hold))
        cols[-1].set("w", str(int(cols[-1].get("w")) - take_sc))
        newcol = copy.deepcopy(cols[0])
        newcol.set("w", str(w_isin))
        cols[0].addnext(newcol)
        star = False
        for k, tr in enumerate(tbl.findall(qn("a:tr"))):
            tcs = tr.findall(qn("a:tc"))
            new = copy.deepcopy(tcs[0])
            tcs[0].addnext(new)
        last = len(t.rows) - 1
        for k, r in enumerate(t.rows):
            cell = r.cells[1]
            if k == 0:
                replace_text(cell, "ISIN")
            elif k == last:
                replace_text(cell, " ")
            else:
                n = best(r.cells[0].text.strip(), names) or r.cells[0].text.strip()
                v, other = isin_for(n, c, r.cells[len(r.cells) - 1].text)
                hold = r.cells[0].text.strip()
                if hold.endswith(f"({v})"):  # the ISIN now has its own column
                    replace_text(r.cells[0], hold[: -len(v) - 2].rstrip())
                replace_text(cell, v + ("*" if other else ""))
                star |= other
                for run in cell.text_frame.paragraphs[0].runs:
                    run.font.italic = False
            cell.text_frame.word_wrap = False
            for x in (r.cells[0], r.cells[len(r.cells) - 1]):
                x.text_frame.word_wrap = False
            if len(r.cells[0].text) > 50:  # longest fund names: one size down to stay on one line
                for run in r.cells[0].text_frame.paragraphs[0].runs:
                    run.font.size = Pt(5.5)
            cell.margin_left = cell.margin_right = Emu(int(Inches(0.03)))
        if star:
            notes = [sh for sh in s.shapes if sh.has_text_frame and
                     sh.text_frame.text.startswith("Structured products are issued quanto")]
            y = (gf.top + gf.height) / 914400 + 0.03 + (0.16 if notes else 0)
            text(s, 0.73, y, 10.28, 0.2, [{"t": NOTE, "size": 6.5, "color": GREY}])
    prs.save(dst)


if __name__ == "__main__":
    main(*sys.argv[1:3])
