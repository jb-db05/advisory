"""
QC for a SYZ deck: geometry, fonts, then a render to PDF and a PNG contact sheet.

    python scripts/qc.py deck.pptx [--out folder] [--no-render]

Checks (exit code 1 if any ERROR):
  ERROR  a shape runs off the slide
  ERROR  a font other than the Nunito family / Maison Neue
  WARN   a shape crosses the footnote line (7.55 in) on a content slide
  WARN   text under 8 pt
  WARN   more than 3 of the Syz secondary colours on one slide
Render needs LibreOffice (soffice) and pdftoppm (poppler-utils).
"""
import argparse
import shutil
import subprocess
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Emu

OK_FONTS = ("Nunito", "Maison Neue")
EMU_IN = 914400
SECONDARY = {"3BAF90", "9DD9D2", "79D6FF", "E6A4AD", "AC5D85"}


def check(path):
    pr = Presentation(path)
    W, H = pr.slide_width, pr.slide_height
    errs, warns = [], []
    n = len(pr.slides)
    for i, sl in enumerate(pr.slides, 1):
        last_pages = i > n - 2
        sec = set()
        for sh in sl.shapes:
            if sh.left is None:
                continue
            name = f"slide {i} '{sh.name}'"
            if sh.left < -Emu(9144) or sh.top < -Emu(9144) or sh.left + sh.width > W + 9144 or sh.top + sh.height > H + 9144:
                errs.append(f"{name}: outside the slide")
            bottom = (sh.top + sh.height) / EMU_IN
            if not last_pages and i > 1 and sh.top / EMU_IN < 7.4 and bottom > 7.56 and not sh.is_placeholder:
                warns.append(f"{name}: bottom at {bottom:.2f} in crosses the footnote line")
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        f = r.font.name
                        if f and not f.startswith(OK_FONTS):
                            errs.append(f"{name}: font {f!r}")
                        if r.font.size and r.font.size.pt < 8 and r.text.strip():
                            warns.append(f"{name}: {r.font.size.pt:.1f} pt text '{r.text[:30]}'")
            xml = sh._element.xml
            sec |= {c for c in SECONDARY if c in xml}
        if len(sec) > 3:
            warns.append(f"slide {i}: {len(sec)} secondary colours, keep the palette tight")
    return n, errs, warns


def render(path, out):
    if not shutil.which("soffice"):
        print("render skipped: LibreOffice (soffice) not found")
        return
    out.mkdir(parents=True, exist_ok=True)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(out), str(path)],
                   check=True, capture_output=True)
    pdf = out / (Path(path).stem + ".pdf")
    print(f"PDF   {pdf}")
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm", "-r", "60", "-png", str(pdf), str(out / "page")], check=True)
        pages = sorted(out.glob("page-*.png"))
        try:
            from PIL import Image
            ims = [Image.open(p) for p in pages]
            w, h = ims[0].size
            cols = 3
            sheet = Image.new("RGB", (w * cols, h * (-(-len(ims) // cols))), "white")
            for k, im in enumerate(ims):
                sheet.paste(im, ((k % cols) * w, (k // cols) * h))
            sheet.save(out / "contact_sheet.png")
            print(f"SHEET {out / 'contact_sheet.png'}  (look at every page before handing over)")
        except ImportError:
            print(f"PNGs  {out}/page-*.png")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("--out")
    ap.add_argument("--no-render", action="store_true")
    a = ap.parse_args()
    n, errs, warns = check(a.deck)
    for e in errs:
        print("ERROR", e)
    for w in warns:
        print("WARN ", w)
    print(f"{n} slides, {len(errs)} errors, {len(warns)} warnings")
    if not a.no_render:
        render(a.deck, Path(a.out) if a.out else Path(a.deck).with_suffix("") .parent / (Path(a.deck).stem + "_qc"))
    sys.exit(1 if errs else 0)
