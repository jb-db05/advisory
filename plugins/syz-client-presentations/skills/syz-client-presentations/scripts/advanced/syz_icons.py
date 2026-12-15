"""SYZ advanced-style icons: Material Symbols Rounded glyphs in the SYZ
orange -> amber -> gold gradient.

  python syz_icons.py shield trending_down send          # -> icons/<name>_g.png
  python syz_icons.py --circle info timer                # -> icons/<name>_c.png
  python syz_icons.py --list | grep -i calendar          # find a name

_g = gradient glyph (rows, card headers); _c = white glyph on a gradient disc
(headline KPI rows). 192 x 192 px RGBA, like the reference deck.

The font (Apache-2.0, Google) is downloaded once from GitHub into
fonts/ next to this file; icons already in icons/ need no download.
"""
from __future__ import annotations
import argparse, os, sys, urllib.request
from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
FONT_DIR = os.path.join(HERE, "fonts")
OUT_DIR = os.path.join(HERE, "icons")
BASE = ("https://raw.githubusercontent.com/google/material-design-icons/master/"
        "variablefont/MaterialSymbolsRounded%5BFILL,GRAD,opsz,wght%5D")
TTF = os.path.join(FONT_DIR, "MaterialSymbolsRounded.ttf")
CPS = os.path.join(FONT_DIR, "MaterialSymbolsRounded.codepoints")
# Gradient measured on the reference icons: left -> right on glyphs,
# top-left -> bottom-right on discs.
STOPS = [(0.0, (255, 108, 14)), (0.5, (255, 164, 0)), (1.0, (255, 197, 69))]
SIZE, SS = 192, 4  # output px, supersampling


def _fetch():
    os.makedirs(FONT_DIR, exist_ok=True)
    for url, path in ((BASE + ".ttf", TTF), (BASE + ".codepoints", CPS)):
        if not os.path.exists(path):
            urllib.request.urlretrieve(url, path)


def codepoints() -> dict[str, int]:
    _fetch()
    out = {}
    for line in open(CPS, encoding="utf-8"):
        name, cp = line.split()
        out[name] = int(cp, 16)
    return out


def _gradient(n: int, diagonal: bool = True) -> Image.Image:
    g = Image.new("RGBA", (n, n))
    px = g.load()
    for y in range(n):
        for x in range(n):
            t = (x + y) / (2 * (n - 1)) if diagonal else x / (n - 1)
            for (t0, c0), (t1, c1) in zip(STOPS, STOPS[1:]):
                if t <= t1:
                    k = (t - t0) / (t1 - t0)
                    px[x, y] = tuple(round(a + (b - a) * k) for a, b in zip(c0, c1)) + (255,)
                    break
    return g


def _glyph_mask(name: str, n: int, scale: float, fill: int) -> Image.Image:
    cp = codepoints().get(name)
    if cp is None:
        sys.exit(f"unknown icon '{name}': try --list")
    font = ImageFont.truetype(TTF, int(n * scale))
    font.set_variation_by_axes([fill, 0, 48, 500])
    m = Image.new("L", (n, n), 0)
    d = ImageDraw.Draw(m)
    ch = chr(cp)
    l, t, r, b = d.textbbox((0, 0), ch, font=font)
    d.text(((n - (r - l)) / 2 - l, (n - (b - t)) / 2 - t), ch, font=font, fill=255)
    return m


def make(name: str, circle: bool = False, fill: int = 1, out_dir: str = OUT_DIR) -> str:
    n = SIZE * SS
    if circle:
        grad = _gradient(n // 8).resize((n, n), Image.BILINEAR)
        disc = Image.new("L", (n, n), 0)
        ImageDraw.Draw(disc).ellipse((0, 0, n - 1, n - 1), fill=255)
        im = Image.new("RGBA", (n, n), (0, 0, 0, 0))
        im.paste(grad, (0, 0), disc)
        white = Image.new("RGBA", (n, n), (255, 255, 255, 255))
        im.paste(white, (0, 0), _glyph_mask(name, n, 0.55, fill))
    else:
        mask = _glyph_mask(name, n, 0.95, fill)
        l, t, r, b = mask.getbbox()
        side = max(r - l, b - t)  # gradient spans the glyph, not the canvas
        g = _gradient(side // 8, diagonal=False).resize((r - l, b - t), Image.BILINEAR)
        im = Image.new("RGBA", (n, n), (0, 0, 0, 0))
        im.paste(g, (l, t), mask.crop((l, t, r, b)))
    im = im.resize((SIZE, SIZE), Image.LANCZOS)
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, f"{name}_{'c' if circle else 'g'}.png")
    im.save(path)
    return path


def icon(name: str, circle: bool = False) -> str:
    """Path of an icon, generated on first use."""
    path = os.path.join(OUT_DIR, f"{name}_{'c' if circle else 'g'}.png")
    return path if os.path.exists(path) else make(name, circle)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("names", nargs="*")
    ap.add_argument("--circle", action="store_true", help="white glyph on a gradient disc")
    ap.add_argument("--outline", action="store_true", help="outlined instead of filled glyph")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--out", default=OUT_DIR)
    a = ap.parse_args()
    if a.list:
        print("\n".join(sorted(codepoints())))
    for nm in a.names:
        print(make(nm, a.circle, 0 if a.outline else 1, a.out))
