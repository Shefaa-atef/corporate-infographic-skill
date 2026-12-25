#!/usr/bin/env python3
"""What this computer still needs before a deck can be built. Usage: python scripts/check_setup.py (exit 1: something required is missing)"""
import importlib.util
import os
import sys

NEEDED = {"pptx": "python-pptx", "PIL": "pillow", "lxml": "lxml", "numpy": "numpy", "fontTools": "fonttools", "pymupdf": "pymupdf"}


def missing() -> list:
    """The pip names of required packages that are not installed."""
    return [pip for module, pip in NEEDED.items() if importlib.util.find_spec(module) is None]


def preview():
    """Render one real slide and return (program, None) or (None, reason): a program that is installed may still not be allowed to run."""
    import contextlib
    import io
    import tempfile
    from pptx import Presentation
    import render_preview
    if not (render_preview.find_powerpoint() or render_preview.find_soffice()):
        return None, "install LibreOffice (free), or render the deck with another tool you have"
    with tempfile.TemporaryDirectory(prefix="cid_setup_", ignore_cleanup_errors=True) as td:
        prs, deck = Presentation(), os.path.join(td, "probe.pptx")
        prs.slides.add_slide(prs.slide_layouts[0]).shapes.title.text = "≤ 10"
        prs.save(deck)
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                return render_preview.main(deck, os.path.join(td, "png"), 320), None
        except (Exception, SystemExit) as e:
            return None, str(e).splitlines()[0] if str(e) else type(e).__name__


def main() -> int:
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import facts
    facts.cli_text()
    lack = missing()
    print("MISSING  run: pip install " + " ".join(lack) if lack else "ok       Python packages")
    if importlib.util.find_spec("rembg") is None:
        print('optional pip install "rembg[cpu]" to cut objects out of photos')
    if not lack:
        program, why = preview()
        print(f"ok       slide preview: {program} rendered a test slide" if program else f"MISSING  a slide preview that works: {why}")
        import visuals
        tool = visuals.ai_tool()
        print(f"ok       image generator: {tool}" if tool else "optional no image generator found by the scripts; use your own image tool for the cover if you have one")
    return 1 if lack else 0


if __name__ == "__main__":
    sys.exit(main())
