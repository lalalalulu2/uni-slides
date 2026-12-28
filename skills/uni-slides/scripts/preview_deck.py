#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "pymupdf>=1.24.0",
#   "Pillow>=10.4.0",
# ]
# ///
"""Render a built deck to PNG images so the agent can LOOK at every slide before delivering.

Accepts a .pptx (converted to PDF through LibreOffice `soffice --headless`) or a .pdf
(e.g. a compiled Beamer deck). Writes one PNG per slide plus a contact sheet.

Usage:
    uv run preview_deck.py work/output/deck.pptx --out work/output/preview
    uv run preview_deck.py work/output/deck.pdf  --out work/output/preview --dpi 80

Prints JSON: {"ok", "pdf", "slides": [png...], "contact_sheet", "error"?}
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

SOFFICE_CANDIDATES = (
    "soffice",
    "libreoffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    r"C:\Program Files\LibreOffice\program\soffice.exe",
)


def find_soffice() -> str | None:
    env = os.environ.get("UNI_SLIDES_SOFFICE")
    if env and Path(env).exists():
        return env
    for c in SOFFICE_CANDIDATES:
        p = shutil.which(c) or (c if Path(c).exists() else None)
        if p:
            return p
    return None


def pptx_to_pdf(pptx: Path, out_dir: Path) -> Path:
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError(
            "LibreOffice (soffice) not found. Install it (macOS: `brew install --cask libreoffice`) "
            "or set UNI_SLIDES_SOFFICE=/path/to/soffice."
        )
    pdf = out_dir / (pptx.stem + ".pdf")
    base = ["--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx)]
    # Use the user's normal LibreOffice profile first: a brand-new profile lacks the font
    # fallback configuration and renders CJK text with Latin-only fonts (blank glyphs).
    proc = subprocess.run([soffice, *base], capture_output=True, text=True, timeout=240)
    if proc.returncode != 0 or not pdf.exists():
        # Typical cause: another LibreOffice instance holds the profile lock -> isolated profile.
        with tempfile.TemporaryDirectory(prefix="unislides_lo_") as profile:
            proc = subprocess.run(
                [soffice, f"-env:UserInstallation=file://{Path(profile).as_posix()}", *base],
                capture_output=True,
                text=True,
                timeout=240,
            )
    if proc.returncode != 0 or not pdf.exists():
        raise RuntimeError(f"soffice conversion failed: {proc.stderr.strip() or proc.stdout.strip()}")
    return pdf


def render_pdf(pdf: Path, out_dir: Path, dpi: int, cols: int) -> tuple[list[Path], Path]:
    import pymupdf
    from PIL import Image

    doc = pymupdf.open(str(pdf))
    pngs: list[Path] = []
    for i, page in enumerate(doc, start=1):
        p = out_dir / f"slide_{i:02d}.png"
        page.get_pixmap(dpi=dpi).save(str(p))
        pngs.append(p)
    if not pngs:
        raise RuntimeError("PDF has no pages")
    thumbs = [Image.open(p).convert("RGB") for p in pngs]
    tw = 480
    th = int(thumbs[0].height * tw / thumbs[0].width)
    rows = (len(thumbs) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * tw + (cols + 1) * 8, rows * th + (rows + 1) * 8), "#9A9A9A")
    for i, im in enumerate(thumbs):
        im = im.resize((tw, th))
        sheet.paste(im, (8 + (i % cols) * (tw + 8), 8 + (i // cols) * (th + 8)))
    sheet_path = out_dir / "contact_sheet.png"
    sheet.save(sheet_path)
    return pngs, sheet_path


def main() -> int:
    ap = argparse.ArgumentParser(description="Render a .pptx/.pdf deck to PNGs + contact sheet for visual QA.")
    ap.add_argument("deck", type=Path, help="Path to .pptx or .pdf")
    ap.add_argument("--out", type=Path, default=None, help="Output dir (default: <deck_dir>/preview)")
    ap.add_argument("--dpi", type=int, default=110, help="Per-slide PNG resolution (default 110)")
    ap.add_argument("--cols", type=int, default=4, help="Contact sheet columns (default 4)")
    args = ap.parse_args()

    deck = args.deck.expanduser().resolve()
    out_dir = (args.out or deck.parent / "preview").expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    try:
        if deck.suffix.lower() == ".pdf":
            pdf = deck
        elif deck.suffix.lower() in (".pptx", ".potx", ".ppt"):
            pdf = pptx_to_pdf(deck, out_dir)
        else:
            raise RuntimeError(f"Unsupported file type: {deck.suffix}")
        pngs, sheet = render_pdf(pdf, out_dir, args.dpi, max(1, args.cols))
        res = {"ok": True, "pdf": str(pdf), "slides": [str(p) for p in pngs], "contact_sheet": str(sheet)}
    except Exception as exc:  # noqa: BLE001
        res = {"ok": False, "error": str(exc)}
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
