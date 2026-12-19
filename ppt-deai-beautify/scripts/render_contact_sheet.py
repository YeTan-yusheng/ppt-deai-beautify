#!/usr/bin/env python3
"""Render a PPTX deck into a single contact sheet PNG for fast Gate B visual QA.

Backend priority:
1. Windows PowerPoint COM (via PowerShell, zero pywin32 dependency).
2. LibreOffice (soffice --headless) + pdftoppm.

Output: 1 stitched contact sheet (default 4 columns) with slide numbers and borders,
so visual inspection takes 1 image instead of N full-resolution PNGs.
"""

from __future__ import annotations

import argparse
import math
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def _export_via_powerpoint_com(pptx_path: Path, out_dir: Path, width_px: int) -> list[Path]:
    """Export every slide to PNG using Windows PowerPoint COM via PowerShell."""
    ps_script = f"""
$ErrorActionPreference = 'Stop'
$pptx = '{str(pptx_path.resolve()).replace("'", "''")}'
$outDir = '{str(out_dir.resolve()).replace("'", "''")}'
$app = $null
$pres = $null
try {{
    $app = New-Object -ComObject PowerPoint.Application
    $pres = $app.Presentations.Open($pptx, [Microsoft.Office.Core.MsoTriState]::msoTrue, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse)
    $i = 1
    foreach ($slide in $pres.Slides) {{
        $target = Join-Path $outDir ("slide_{{0:D3}}.png" -f $i)
        $h = [int]({width_px} * 9 / 16)
        $slide.Export($target, 'PNG', {width_px}, $h)
        $i++
    }}
}} finally {{
    if ($pres -ne $null) {{ $pres.Close() }}
    if ($app -ne $null) {{ $app.Quit() }}
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}}
"""
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
        capture_output=True, text=True, timeout=180,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"PowerPoint COM failed: {proc.stderr.strip() or proc.stdout.strip()}")
    return sorted(out_dir.glob("slide_*.png"))


def _export_via_libreoffice(pptx_path: Path, out_dir: Path, dpi: int = 110) -> list[Path]:
    soffice = shutil.which("soffice")
    if not soffice:
        win_path = Path(r"C:\Program Files\LibreOffice\program\soffice.exe")
        if win_path.exists():
            soffice = str(win_path)
    pdftoppm = shutil.which("pdftoppm")
    if not soffice or not pdftoppm:
        raise RuntimeError("LibreOffice (soffice) or pdftoppm not found")

    subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
        check=True, capture_output=True, text=True, timeout=180,
    )
    pdf_path = out_dir / f"{pptx_path.stem}.pdf"
    if not pdf_path.exists():
        raise RuntimeError(f"PDF not created: {pdf_path}")
    prefix = out_dir / "slide"
    subprocess.run(
        [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)],
        check=True, capture_output=True, text=True, timeout=180,
    )
    return sorted(out_dir.glob("slide-*.png"))


def stitch_contact_sheet(
    slide_pngs: list[Path],
    output_path: Path,
    cols: int = 4,
    thumb_w: int = 640,
    pad: int = 24,
) -> Path:
    from PIL import Image, ImageDraw, ImageFont

    if not slide_pngs:
        raise RuntimeError("No slide images to stitch")

    cols = max(1, min(cols, len(slide_pngs)))
    rows = math.ceil(len(slide_pngs) / cols)
    label_h = 28

    first = Image.open(slide_pngs[0])
    aspect = first.height / max(1, first.width)
    thumb_h = int(round(thumb_w * aspect))

    canvas_w = pad + cols * (thumb_w + pad)
    canvas_h = pad + rows * (thumb_h + label_h + pad)
    canvas = Image.new("RGB", (canvas_w, canvas_h), (238, 238, 234))
    draw = ImageDraw.Draw(canvas)
    font = ImageFont.load_default()

    for idx, img_path in enumerate(slide_pngs):
        r, c = divmod(idx, cols)
        x = pad + c * (thumb_w + pad)
        y = pad + r * (thumb_h + label_h + pad)
        im = Image.open(img_path).convert("RGB")
        im = im.resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
        canvas.paste(im, (x, y))
        draw.rectangle([x - 1, y - 1, x + thumb_w, y + thumb_h], outline=(180, 180, 174), width=1)
        draw.text((x + 2, y + thumb_h + 6), f"Slide {idx + 1:02d}", fill=(60, 60, 56), font=font)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(output_path, "PNG", optimize=True)
    return output_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PPTX into a single contact sheet PNG")
    parser.add_argument("deck", help="Path to .pptx file")
    parser.add_argument("-o", "--output", help="Output PNG path (default: <deck>_sheet.png)")
    parser.add_argument("--cols", type=int, default=4, help="Columns in contact sheet (default: 4)")
    parser.add_argument("--width", type=int, default=640, help="Per-slide thumbnail width px (default: 640)")
    parser.add_argument("--backend", choices=("auto", "com", "libreoffice"), default="auto")
    args = parser.parse_args()

    pptx_path = Path(args.deck).resolve()
    if not pptx_path.exists():
        print(f"[render] file not found: {pptx_path}", file=sys.stderr)
        return 2
    out_path = Path(args.output).resolve() if args.output else pptx_path.with_name(f"{pptx_path.stem}_sheet.png")

    with tempfile.TemporaryDirectory(prefix="ppt_sheet_") as tmp:
        tmp_dir = Path(tmp)
        pngs: list[Path] = []
        used = ""
        errors: list[str] = []

        if args.backend in ("auto", "com") and sys.platform == "win32":
            try:
                pngs = _export_via_powerpoint_com(pptx_path, tmp_dir, args.width * 2)
                used = "powerpoint-com"
            except Exception as exc:
                errors.append(f"COM: {exc}")

        if not pngs and args.backend in ("auto", "libreoffice"):
            try:
                pngs = _export_via_libreoffice(pptx_path, tmp_dir)
                used = "libreoffice"
            except Exception as exc:
                errors.append(f"LibreOffice: {exc}")

        if not pngs:
            print("[render] failed to export slides: " + " | ".join(errors), file=sys.stderr)
            return 1

        stitch_contact_sheet(pngs, out_path, cols=args.cols, thumb_w=args.width)
        print(f"[render] backend={used} | slides={len(pngs)} | output={out_path}")
        return 0


if __name__ == "__main__":
    sys.exit(main())
