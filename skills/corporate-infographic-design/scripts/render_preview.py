"""Render a .pptx to crisp PNG slides + a labeled contact sheet (_contact.jpg, plus a lossless _contact.png) on any OS.

Usage:
    python scripts/render_preview.py deck.pptx preview_dir [width]

Renderer priority:
  1. Windows + Microsoft PowerPoint -> render_pptx.ps1 (COM export; highest fidelity & exact Arabic RTL)
  2. LibreOffice (soffice) -> PDF -> PNG via PyMuPDF (or pdftoppm fallback)
  3. Otherwise: fail explicitly (never deliver an unrendered deck).
"""

from __future__ import annotations

import glob
import os
import re
import shutil
import pathlib
import subprocess
import tempfile
import sys


def _slide_sort_key(path: str) -> int:
    m = re.search(r"(\d+)\.png$", os.path.basename(path))
    return int(m.group(1)) if m else 0


def _clear_stale_pngs(out_dir: str):
    """Delete previous slideNN.png renders so shorter rebuilt decks never leak stale slides."""
    for p in glob.glob(os.path.join(out_dir, "slide*.png")):
        try:
            os.remove(p)
        except OSError:
            pass


def contact_sheet(out_dir: str, cols: int = 3, w: int = 800):
    from PIL import Image, ImageDraw, ImageFont

    fs = sorted(glob.glob(os.path.join(out_dir, "slide*.png")), key=_slide_sort_key)
    if not fs:
        return None
    im0 = Image.open(fs[0])
    h = int(round(w * im0.height / max(im0.width, 1)))
    pad = 16
    lbl_h = 28
    rows = (len(fs) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * (w + pad) + pad, rows * (h + lbl_h + pad) + pad), "#E5E7EB")
    draw = ImageDraw.Draw(sheet)
    try:
        font = ImageFont.truetype("arial.ttf", 16)
    except Exception:
        font = ImageFont.load_default()

    for i, f in enumerate(fs):
        x0 = pad + (i % cols) * (w + pad)
        y0 = pad + (i // cols) * (h + lbl_h + pad)
        draw.rectangle((x0, y0, x0 + w, y0 + lbl_h), fill="#111827")
        draw.text((x0 + 10, y0 + 5), f"Slide {i + 1:02d}", fill="#FFFFFF", font=font)
        thumb = Image.open(f).convert("RGB").resize((w, h), Image.LANCZOS)
        sheet.paste(thumb, (x0, y0 + lbl_h))

    p = os.path.join(out_dir, "_contact.jpg")
    sheet.save(p, quality=88)
    sheet.save(os.path.join(out_dir, "_contact.png"))  # lossless copy for sharing / reports
    return p


def find_powerpoint() -> str | None:
    if os.name != "nt":
        return None
    candidates = [
        r"C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\POWERPNT.EXE",
        r"C:\Program Files\Microsoft Office\Office16\POWERPNT.EXE",
        r"C:\Program Files\Microsoft Office\Office15\POWERPNT.EXE",
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    return shutil.which("POWERPNT.EXE")


def find_soffice() -> str | None:
    for c in [
        "soffice",
        "libreoffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ]:
        p = shutil.which(c) or (c if os.path.exists(c) else None)
        if p:
            return p
    return None


def main(pptx: str, out_dir: str, width: int = 1600) -> str:
    """Render every slide to out_dir. Returns the program that did it."""
    try:                                   # fonts installed this session must be loaded before rendering
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import install_fonts
        install_fonts.load_session_fonts()
    except Exception:
        pass
    os.makedirs(out_dir, exist_ok=True)
    _clear_stale_pngs(out_dir)
    here = os.path.dirname(os.path.abspath(__file__))
    pptx, out_dir = os.path.abspath(pptx), os.path.abspath(out_dir)   # relative paths break soffice/PowerShell
    if not os.path.isfile(pptx):
        sys.exit(f"Deck not found: {pptx}\nSave the deck first (prs.save(...)), then pass that path.")
    os.makedirs(out_dir, exist_ok=True)

    done = False
    if find_powerpoint():
        cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", os.path.join(here, "render_pptx.ps1"),
               "-Pptx", pptx, "-OutDir", out_dir, "-Width", str(width)]
        for last in (False, True):                             # in a sandbox the first start of PowerPoint often fails, the second works
            try:
                subprocess.run(cmd, check=True, timeout=300, stderr=None if last else subprocess.DEVNULL)
                done = True
                break
            except (OSError, subprocess.SubprocessError) as e:
                _clear_stale_pngs(out_dir)
                if last and not find_soffice():
                    sys.exit(f"PowerPoint could not render the deck here ({type(e).__name__}) and LibreOffice is not installed. In a sandbox, run "
                             "this command again outside it (ask for approval), or render the deck with another tool you have and look at every slide.")
        if not done:
            print("PowerPoint could not start here, so LibreOffice renders the preview.")
    if not done:
        so = find_soffice()
        if not so:
            sys.exit("No renderer found: install Microsoft PowerPoint (Windows) or LibreOffice (macOS/Linux).")
        with tempfile.TemporaryDirectory(prefix="cid_lo_", ignore_cleanup_errors=True) as prof:
            # a private profile, so several previews can render at the same time
            subprocess.run([so, f"-env:UserInstallation={pathlib.Path(prof).as_uri()}", "--headless",
                            "--convert-to", "pdf", "--outdir", out_dir, pptx], check=True)
        pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
        if not os.path.isfile(pdf):
            sys.exit(f"LibreOffice did not produce {pdf}. Close any open LibreOffice window and retry; "
                     "if the deck opens in PowerPoint, it may contain a shape LibreOffice cannot convert.")
        try:
            import pymupdf
            doc = pymupdf.open(pdf)
            for i, page in enumerate(doc, 1):
                z = width / max(page.rect.width, 1.0)
                page.get_pixmap(matrix=pymupdf.Matrix(z, z)).save(os.path.join(out_dir, f"slide{i:02d}.png"))
        except ImportError:
            pdftoppm = shutil.which("pdftoppm")
            if not pdftoppm:
                sys.exit("Neither pymupdf nor pdftoppm is installed to rasterize the LibreOffice PDF.")
            subprocess.run([pdftoppm, "-png", "-r", "150", pdf, os.path.join(out_dir, "slide")], check=True)
            # Normalize slide-1.png -> slide01.png
            for p in sorted(glob.glob(os.path.join(out_dir, "slide-*.png"))):
                m = re.search(r"slide-(\d+)\.png$", p)
                if m:
                    os.replace(p, os.path.join(out_dir, f"slide{int(m.group(1)):02d}.png"))

    sheet = contact_sheet(out_dir)
    if not sheet:
        sys.exit(
            "Render produced no slides. PowerPoint likely rejected invalid XML: "
            "run scripts/qa_check.py to pinpoint the bad slide."
        )
    print("contact sheet:", sheet)
    return "PowerPoint" if done else "LibreOffice"


if __name__ == "__main__":
    import facts
    facts.cli_text()
    if len(sys.argv) < 3:
        sys.exit("Usage: python render_preview.py deck.pptx out_dir [width]")
    main(sys.argv[1], sys.argv[2], int(sys.argv[3]) if len(sys.argv) > 3 else 1600)
