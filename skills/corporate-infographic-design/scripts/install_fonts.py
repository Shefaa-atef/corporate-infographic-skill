"""Install the skill's free (SIL Open Font License) type families on any machine.

Every Style DNA type system (see references/design-dna.md) uses only these families, so a deck built
on Windows, macOS, Linux or a cloud sandbox renders the same. Variable fonts are split into static
weights with PowerPoint-friendly family names ("Inter Tight Light", "Manrope ExtraBold", ...), because
PowerPoint only knows bold on/off and ignores variable axes.

    python scripts/install_fonts.py            # download + install for the current user
    python scripts/install_fonts.py --check    # list which families are installed / missing
    python scripts/install_fonts.py --dest fonts_out   # only write the .ttf files into a folder

Needs: fontTools (pip install fonttools). Downloads from github.com/google/fonts (raw.githubusercontent.com).
Recipients of a .pptx need the same fonts to see the intended type; send them this script or the
folder written with --dest (all fonts are OFL, free to share and embed).
"""
from __future__ import annotations

import argparse
import io
import os
import shutil
import sys
import urllib.request
from pathlib import Path

RAW = "https://raw.githubusercontent.com/google/fonts/main/"

# family -> (path in google/fonts, {instance_name: axis_location}, fixed axes)
# instance_name "Regular" / "Bold" stay in the base family (style-linked); other weights get their
# own family name so PowerPoint can select them, e.g. "Inter Tight Light".
FAMILIES: dict[str, dict] = {
    "Inter Tight": {"path": "ofl/intertight/InterTight[wght].ttf",
                    "weights": {"Light": 300, "Regular": 400, "Medium": 500, "SemiBold": 600, "Bold": 700,
                                "ExtraBold": 800}},
    "Manrope": {"path": "ofl/manrope/Manrope[wght].ttf",
                "weights": {"Light": 300, "Regular": 400, "Medium": 500, "SemiBold": 600, "Bold": 700,
                            "ExtraBold": 800}},
    "Space Grotesk": {"path": "ofl/spacegrotesk/SpaceGrotesk[wght].ttf",
                      "weights": {"Light": 300, "Regular": 400, "Medium": 500, "Bold": 700}},
    "Oswald": {"path": "ofl/oswald/Oswald[wght].ttf",
               "weights": {"Light": 300, "Regular": 400, "Medium": 500, "SemiBold": 600, "Bold": 700}},
    "Unbounded": {"path": "ofl/unbounded/Unbounded[wght].ttf",
                  "weights": {"Light": 300, "Regular": 400, "Medium": 500, "Bold": 700}},
    "Fraunces": {"path": "ofl/fraunces/Fraunces[SOFT,WONK,opsz,wght].ttf",
                 "weights": {"Light": 300, "Regular": 400, "SemiBold": 600, "Bold": 700},
                 "fixed": {"opsz": 72, "SOFT": 0, "WONK": 0}},
    "Newsreader": {"path": "ofl/newsreader/Newsreader[opsz,wght].ttf",
                   "weights": {"Light": 300, "Regular": 400, "Medium": 500, "Bold": 700},
                   "fixed": {"opsz": 24}},
    "JetBrains Mono": {"path": "ofl/jetbrainsmono/JetBrainsMono[wght].ttf",
                       "weights": {"Regular": 400, "Medium": 500, "Bold": 700}},
    # Arabic: static files already exist upstream
    "IBM Plex Sans Arabic": {"static": ["ofl/ibmplexsansarabic/IBMPlexSansArabic-Light.ttf",
                                        "ofl/ibmplexsansarabic/IBMPlexSansArabic-Regular.ttf",
                                        "ofl/ibmplexsansarabic/IBMPlexSansArabic-Medium.ttf",
                                        "ofl/ibmplexsansarabic/IBMPlexSansArabic-SemiBold.ttf",
                                        "ofl/ibmplexsansarabic/IBMPlexSansArabic-Bold.ttf"]},
    "Tajawal": {"static": ["ofl/tajawal/Tajawal-Regular.ttf", "ofl/tajawal/Tajawal-Medium.ttf",
                           "ofl/tajawal/Tajawal-Bold.ttf", "ofl/tajawal/Tajawal-ExtraBold.ttf"]},
}


def user_font_dir() -> Path:
    if sys.platform.startswith("win"):
        return Path(os.environ.get("LOCALAPPDATA", Path.home())) / "Microsoft" / "Windows" / "Fonts"
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Fonts"
    return Path(os.environ.get("XDG_DATA_HOME", Path.home() / ".local" / "share")) / "fonts"


def _get(path: str) -> bytes:
    url = RAW + path.replace("[", "%5B").replace("]", "%5D")
    with urllib.request.urlopen(url, timeout=60) as r:
        return r.read()


def _rename(font, family: str, sub: str, ps: str):
    name = font["name"]
    for rec in list(name.names):
        if rec.nameID in (16, 17, 21, 22, 25):
            name.removeNames(nameID=rec.nameID)
    full = family if sub == "Regular" else f"{family} {sub}"
    for nid, val in ((1, family), (2, sub), (3, ps), (4, full), (6, ps)):
        name.setName(val, nid, 3, 1, 0x409)
        name.setName(val, nid, 1, 0, 0)
    if "STAT" in font:
        del font["STAT"]
    os2 = font["OS/2"]
    os2.fsSelection &= ~(1 | 32 | 64)
    if sub == "Bold":
        os2.fsSelection |= 32
        font["head"].macStyle = 1
    else:
        os2.fsSelection |= 64
        font["head"].macStyle = 0


def build_family(family: str, spec: dict, out: Path) -> list[Path]:
    from fontTools.ttLib import TTFont
    written = []
    if "static" in spec:
        for p in spec["static"]:
            dst = out / Path(p).name
            dst.write_bytes(_get(p))
            written.append(dst)
        return written
    from fontTools.varLib import instancer
    blob = _get(spec["path"])
    for wname, wval in spec["weights"].items():
        vf = TTFont(io.BytesIO(blob))
        loc = {"wght": wval, **spec.get("fixed", {})}
        axes = {a.axisTag for a in vf["fvar"].axes}
        loc = {k: v for k, v in loc.items() if k in axes}
        for a in vf["fvar"].axes:  # pin any axis we did not name at its default
            loc.setdefault(a.axisTag, a.defaultValue)
        inst = instancer.instantiateVariableFont(vf, loc)
        compact = family.replace(" ", "")
        if wname in ("Regular", "Bold"):
            fam, sub = family, wname
        else:
            fam, sub = f"{family} {wname}", "Regular"
        _rename(inst, fam, sub, f"{compact}-{wname}")
        dst = out / f"{compact}-{wname}.ttf"
        inst.save(str(dst))
        written.append(dst)
    return written


def _register_windows(files: list[Path]):
    try:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows NT\CurrentVersion\Fonts", 0,
                             winreg.KEY_SET_VALUE)
        for f in files:
            winreg.SetValueEx(key, f.stem + " (TrueType)", 0, winreg.REG_SZ, str(f))
        winreg.CloseKey(key)
    except Exception as e:  # pragma: no cover - Windows only
        print(f"note: could not register fonts in the Windows registry ({e}); double-click them to install.")


def load_session_fonts(files=None) -> int:
    """Windows: make freshly installed per-user fonts usable right now, without a log-off. Writing the
    file and the registry key is not enough for an already-running session: PowerPoint (and the render
    step) would silently fall back to a default sans. AddFontResourceW + WM_FONTCHANGE fixes that.
    Returns how many files were loaded. No-op elsewhere."""
    if not sys.platform.startswith("win"):
        return 0
    try:
        import ctypes
        files = files if files is not None else [p for p in user_font_dir().glob("*") if p.suffix.lower() in (".ttf", ".otf")]
        n = sum(1 for f in files if ctypes.windll.gdi32.AddFontResourceW(str(f)) > 0)
        HWND_BROADCAST, WM_FONTCHANGE, SMTO_ABORTIFHUNG = 0xFFFF, 0x001D, 0x0002
        res = ctypes.c_ulong()
        ctypes.windll.user32.SendMessageTimeoutW(HWND_BROADCAST, WM_FONTCHANGE, 0, 0, SMTO_ABORTIFHUNG, 2000,
                                                 ctypes.byref(res))
        return n
    except Exception:  # pragma: no cover - Windows only
        return 0


def _known_to_system() -> str:
    """What the system itself lists as installed (Windows registry, fc-list) plus the font files by name, as one text. This finds
    fonts without fontTools and in folders this script does not know."""
    import subprocess
    seen = [p.name for d in _font_dirs() for p in Path(d).rglob("*") if p.suffix.lower() in (".ttf", ".otf", ".ttc")]
    if sys.platform.startswith("win"):  # pragma: no cover - Windows only
        import winreg
        for root in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            try:
                with winreg.OpenKey(root, r"Software\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
                    seen += [" ".join(map(str, winreg.EnumValue(key, i)[:2])) for i in range(winreg.QueryInfoKey(key)[1])]
            except OSError:
                pass
    elif shutil.which("fc-list"):
        try:
            seen.append(subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True, timeout=30).stdout)
        except (OSError, subprocess.SubprocessError):
            pass
    return "\n".join(seen).lower().replace(" ", "")


def _font_dirs() -> list:
    sys.path.insert(0, str(Path(__file__).parent))
    import pptx_helpers as h
    return h._FONT_DIRS()


def installed_families() -> set[str]:
    sys.path.insert(0, str(Path(__file__).parent))
    import pptx_helpers as h
    fams = {fam for fam, _sub in {**h.font_families("*.ttf"), **h.font_families("*.otf")}.values() if fam}
    system = _known_to_system()
    return fams | {f for f in FAMILIES if f.lower().replace(" ", "") in system}


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--dest", help="write .ttf files here instead of installing")
    ap.add_argument("--check", action="store_true", help="only report installed / missing families")
    ap.add_argument("--only", nargs="*", help="limit to these family names")
    a = ap.parse_args(argv)
    fams = {k: v for k, v in FAMILIES.items() if not a.only or k in a.only}
    if a.check:
        have = installed_families()
        missing = [f for f in fams if f not in have]
        for f in fams:
            print(("ok      " if f in have else "MISSING ") + f)
        n = load_session_fonts()
        if n:
            print(f"loaded {n} font file(s) into this Windows session (close PowerPoint first if it was open)")
        return 1 if missing else 0
    try:
        import fontTools  # noqa: F401
    except ImportError:
        sys.exit("fontTools is required: pip install fonttools")
    out = Path(a.dest) if a.dest else user_font_dir()
    out.mkdir(parents=True, exist_ok=True)
    all_files = []
    for fam, spec in fams.items():
        try:
            files = build_family(fam, spec, out)
            all_files += files
            print(f"{fam}: {len(files)} file(s) -> {out}")
        except Exception as e:
            print(f"{fam}: FAILED ({e})")
    if not a.dest:
        if sys.platform.startswith("win"):
            _register_windows(all_files)
            load_session_fonts(all_files)
        elif shutil.which("fc-cache"):
            os.system("fc-cache -f >/dev/null 2>&1")
    print("Done. Fonts are loaded for this session; restart PowerPoint / LibreOffice if they were already open.")
    return 0


if __name__ == "__main__":
    import facts
    facts.cli_text()
    sys.exit(main())
