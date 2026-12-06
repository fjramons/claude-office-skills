# /// script
# requires-python = ">=3.10"
# dependencies = ["pillow>=10,<13"]
# ///
"""deck_preview - one PNG with every slide of a deck (numbered), rendered by oo_render
(ONLYOFFICE first: the closest to PowerPoint), to look at a whole deck in one image.

Usage: deck_preview.py DECK.(pptx|odp|pdf) OUT.png [--cols 3] [--width 1800] [--slides 1-12]
Last line: RESULT_OK {json} or RESULT_ERROR {json}.
"""
import argparse
import json
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw

HERE = Path(__file__).resolve().parent
PLUGIN = HERE.parents[2]


def result(ok, **kw):
    print(("RESULT_OK " if ok else "RESULT_ERROR ") + json.dumps(kw, ensure_ascii=False))
    sys.exit(0 if ok else 1)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck")
    ap.add_argument("output")
    ap.add_argument("--cols", type=int, default=3)
    ap.add_argument("--width", type=int, default=1800)
    ap.add_argument("--slides", default="", help="range of slides, e.g. 1-12 (default: all, at most 30)")
    a = ap.parse_args()
    deck, out = Path(a.deck).resolve(), Path(a.output).resolve()
    if out.suffix.lower() != ".png":
        result(False, error="OUT must be a .png")
    cache = Path.home() / ".cache" / "claude-office-skills"   # sandboxed engines cannot see /tmp
    cache.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=cache) as t:
        t = Path(t)
        if deck.suffix.lower() == ".pdf":
            pdf, engine = deck, "pdf"
        else:
            pdf = t / "deck.pdf"
            r = subprocess.run([sys.executable, "-I", str(PLUGIN / "scripts" / "oo_render"), str(deck), str(pdf)],
                               capture_output=True, text=True)
            last = (r.stdout.strip().splitlines() or [""])[-1]
            if not last.startswith("RESULT_OK"):
                result(False, error=f"render failed: {last or r.stderr.strip()[-300:]}")
            engine = json.loads(last.split(" ", 1)[1]).get("engine")
        first, lastp = 1, 30
        if a.slides:
            lo, _, hi = a.slides.partition("-")
            first, lastp = int(lo), int(hi or lo)
        cell_w = a.width // a.cols
        subprocess.run(["pdftoppm", "-png", "-f", str(first), "-l", str(lastp), "-scale-to-x", str(cell_w),
                        "-scale-to-y", "-1", str(pdf), str(t / "s")], check=True, capture_output=True)
        pages = sorted(t.glob("s-*.png"), key=lambda p: int(p.stem.split("-")[-1]))
        if not pages:
            result(False, error="no pages rendered")
        ims = [Image.open(p).convert("RGB") for p in pages]
        ch = max(im.height for im in ims)
        rows = (len(ims) + a.cols - 1) // a.cols
        pad, label = 8, 22
        sheet = Image.new("RGB", (a.cols * (cell_w + pad) + pad, rows * (ch + label + pad) + pad), "#9a9a9a")
        draw = ImageDraw.Draw(sheet)
        for k, im in enumerate(ims):
            x = pad + (k % a.cols) * (cell_w + pad)
            y = pad + (k // a.cols) * (ch + label + pad)
            draw.text((x + 2, y + 4), str(first + k), fill="black")
            sheet.paste(im, (x, y + label))
        sheet.save(out)
    result(True, output=str(out), slides=len(ims), first=first, engine=engine)


if __name__ == "__main__":
    main()
