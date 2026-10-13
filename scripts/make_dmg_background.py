"""The Mac installer window's background (David 2026-10-12): a disk image people open and drag SlideFluid into
Applications from. Running the app straight from the disk image or Downloads leaves it on a read-only copy that
can't update itself (Squirrel.Mac: "Cannot update while running on a read-only volume"), so the window says where
it goes and why.

Layout matches package.json build.dmg: app icon at (175, 245), Applications at (385, 245). The design fits in
540×380, but the window is 480 tall: Finder on macOS 26 shows the toolbar + status bar on DMG windows despite the
.DS_Store saying not to (96px of chrome), which clipped the bottom lines. The canvas runs to 480 so a Finder that
does hide the chrome shows navy instead of a blank strip.
The logo mark is lifted from the renderer header SVG so there's one source of truth; rasterizing it needs
rsvg-convert (brew install librsvg). Writes build/dmg-bg.png and build/dmg-bg@2x.png.
    /Users/horton/slidefluid/venv/bin/python3 scripts/make_dmg_background.py
"""
import io
import os
import re
import subprocess
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
BG, TEXT, DIM, ACCENT = (7, 9, 16), (221, 226, 240), (138, 155, 191), (61, 255, 204)
FONT = Path(os.environ.get("BRAND_FONT", Path.home() / "Library/Fonts/Montserrat-VariableFont_wght.ttf"))


def font(size, weight="Bold"):
    f = ImageFont.truetype(str(FONT), size)
    try:
        f.set_variation_by_name(weight)
    except (OSError, ValueError):
        pass
    return f


def logo_mark(height: int) -> Image.Image:
    html = (ROOT / "src/renderer/index.html").read_text()
    svg = re.search(r'<div class="header-logo">\s*(<svg.*?</svg>)', html, re.S).group(1)
    png = subprocess.run(["rsvg-convert", "-h", str(height)], input=svg.encode(), capture_output=True, check=True).stdout
    img = Image.open(io.BytesIO(png)).convert("RGBA")
    # The viewBox has empty room on the right; trim so the wordmark gap is real.
    return img.crop(img.getbbox())


def draw(scale: int) -> Image.Image:
    W, H = 540 * scale, 480 * scale
    img = Image.new("RGB", (W, H), BG)
    d = ImageDraw.Draw(img)

    # Lockup: mark + "Slide" bold / "Fluid" light accent, same treatment as the app header.
    mark = logo_mark(56 * scale)
    fs, ff = font(30 * scale, "Bold"), font(30 * scale, "ExtraLight")
    ws, wf = d.textlength("Slide", font=fs), d.textlength("Fluid", font=ff)
    gap = 14 * scale
    total = mark.width + gap + ws + wf
    x = (W - total) / 2
    top = 40 * scale
    img.paste(mark, (int(x), top), mark)
    ty = top + mark.height / 2
    tx = x + mark.width + gap
    d.text((tx, ty), "Slide", font=fs, fill=TEXT, anchor="lm")
    d.text((tx + ws, ty), "Fluid", font=ff, fill=ACCENT, anchor="lm")

    head = "Drag SlideFluid into Applications"
    f = font(19 * scale)
    d.text(((W - d.textlength(head, font=f)) / 2, 128 * scale), head, font=f, fill=TEXT)
    # Arrow from the app icon to Applications (icons are centred at x 175 and 385, y 245).
    y, x0, x1 = 245 * scale, 238 * scale, 322 * scale
    d.line([(x0, y), (x1 - 6 * scale, y)], fill=ACCENT, width=4 * scale)
    d.polygon([(x1, y), (x1 - 14 * scale, y - 9 * scale), (x1 - 14 * scale, y + 9 * scale)], fill=ACCENT)
    note = "Open it from Applications, so it can update itself."
    f2 = font(12 * scale, "Medium")
    d.text(((W - d.textlength(note, font=f2)) / 2, 328 * scale), note, font=f2, fill=DIM)
    brand = "Visual Entropy Productions"
    f3 = font(9 * scale, "Medium")
    d.text(((W - d.textlength(brand, font=f3)) / 2, 356 * scale), brand, font=f3, fill=(74, 88, 120))
    return img


if __name__ == "__main__":
    (ROOT / "build").mkdir(exist_ok=True)
    draw(1).save(ROOT / "build/dmg-bg.png")
    draw(2).save(ROOT / "build/dmg-bg@2x.png")
    print("wrote build/dmg-bg.png and build/dmg-bg@2x.png")
