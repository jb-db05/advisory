"""Render the Syz brand kit icons (assets/brand-icons/*/*.svg) to the PNG variants HugoDeck uses.

    pip install cairosvg pillow
    python .claude/skills/hugo-syz-presentation/scripts/render_brand_icons.py

Writes assets/brand-icons/png/<name>_<variant>.png, name = file name without its number
('05-bank.svg' -> 'bank', 'F03-piggy-bank.svg' -> 'piggy-bank'). Variants, as in syz-advanced-design:
g gradient glyph, c white glyph in a Tiger -> Mango circle, w white glyph, b Blueberry glyph.
Run again after adding SVGs from a newer brand kit.
"""
import io
import re
import sys
from pathlib import Path

try:
    import cairosvg
    from PIL import Image, ImageDraw
except ImportError:
    sys.exit("Needs cairosvg and pillow: pip install cairosvg pillow")

ROOT = Path(__file__).resolve().parents[1] / "assets" / "brand-icons"
OUT = ROOT / "png"
PX = 192            # same size as the Material icons of syz-advanced-design
TIGER, MANGO, BLUEBERRY = (255, 108, 14), (255, 164, 0), "#4B5F80"


def glyph(svg_text, box):
    """SVG -> RGBA image fitted in a box x box square, centred, aspect kept."""
    png = cairosvg.svg2png(bytestring=svg_text.encode(), output_width=box * 4)
    im = Image.open(io.BytesIO(png)).convert("RGBA")
    im.thumbnail((box, box), Image.LANCZOS)
    sq = Image.new("RGBA", (box, box), (0, 0, 0, 0))
    sq.paste(im, ((box - im.width) // 2, (box - im.height) // 2), im)
    return sq


def circle_ground(px):
    """Tiger -> Mango vertical gradient disc, like the 'c' buttons."""
    grad = Image.new("RGBA", (px, px))
    d = ImageDraw.Draw(grad)
    for y in range(px):
        t = y / (px - 1)
        d.line([(0, y), (px, y)], fill=tuple(int(a + (b - a) * t) for a, b in zip(TIGER, MANGO)) + (255,))
    mask = Image.new("L", (px * 4, px * 4), 0)
    ImageDraw.Draw(mask).ellipse([0, 0, px * 4 - 1, px * 4 - 1], fill=255)
    out = Image.new("RGBA", (px, px), (0, 0, 0, 0))
    out.paste(grad, (0, 0), mask.resize((px, px), Image.LANCZOS))
    return out


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    ground = circle_ground(PX)
    names = []
    for grad_svg in sorted(ROOT.glob("*/gradient/*.svg")):
        name = re.sub(r"^F?\d+-", "", grad_svg.stem)
        base = grad_svg.parents[1]
        white = (base / "white" / grad_svg.name).read_text(encoding="utf-8")
        flat = (base / "flat" / grad_svg.name).read_text(encoding="utf-8")
        glyph(grad_svg.read_text(encoding="utf-8"), PX).save(OUT / f"{name}_g.png")
        glyph(white, PX).save(OUT / f"{name}_w.png")
        glyph(re.sub(r"#FF6C0E", BLUEBERRY, flat, flags=re.I), PX).save(OUT / f"{name}_b.png")
        c = ground.copy()
        inner = int(PX * 0.54)
        g = glyph(white, inner)
        c.paste(g, ((PX - inner) // 2, (PX - inner) // 2), g)
        c.save(OUT / f"{name}_c.png")
        names.append(name)
    print(f"{len(names)} brand icons rendered to {OUT}:\n" + ", ".join(names))


if __name__ == "__main__":
    main()
