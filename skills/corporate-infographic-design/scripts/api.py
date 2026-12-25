#!/usr/bin/env python3
"""Look up one function instead of reading a whole script: the signature and the notes, straight from the code.

    python scripts/api.py                      every recipe and shape, one line each
    python scripts/api.py process head card    how to call these (rc.*, le.*, sd.*, sl.*, props.*, scenery.* ...)
    python scripts/api.py S                    colours, fonts and numbers on the style object
"""
from __future__ import annotations

import inspect
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import drawings  # noqa: E402
import kit  # noqa: E402
import lessons  # noqa: E402
import materials  # noqa: E402
import pptx_helpers  # noqa: E402
import props  # noqa: E402
import recipes  # noqa: E402
import scenery  # noqa: E402
import shape_library  # noqa: E402
import stage  # noqa: E402
import style_dna  # noqa: E402
import visuals  # noqa: E402

MODULES = (("rc", recipes), ("le", lessons), ("sd", style_dna), ("sl", shape_library), ("props", props), ("drawings", drawings), ("scenery", scenery), ("visuals", visuals),
           ("materials", materials), ("kit", kit), ("stage", stage), ("h", pptx_helpers))

STYLE = """S = sd.roll_style(...): slots are theme names, so a colour is always "accent1" .. "accent6", "dk1", "lt1", "dk2", "lt2"
  S.ink, S.muted, S.faint      text, secondary text, hairlines on the page
  S.accent_text()              accent that reads as large text on the page
  S.on(slot)                   readable text colour on a shape filled with that slot
  S.pop                        the one standout colour, at most once a slide
  S.margin, S.radius           page margin and card radius in inches; the slide is 13.333 x 7.5
  S.fonts[role]                title | strong | body | label | numeral | code | arabic (sd.text(..., role=...))
  S.shapes_for(job)            the deck's own shape order for a job: process, numbers, compare, structure ..."""


def _public(mod):
    return [(n, f) for n, f in vars(mod).items() if inspect.isfunction(f) and not n.startswith("_") and f.__module__ == mod.__name__]


def _first(doc) -> str:
    line = re.sub(r"\s+", " ", (doc or "").strip())
    cut = re.split(r"(?<=[a-z)])[.:](?= )", re.sub(r"^SL-\d+ | \([bB]oard: [^)]*\)", "", line), maxsplit=1)[0]
    return cut if len(cut) <= 110 else cut[:107].rsplit(" ", 1)[0] + " ..."


def index() -> str:
    out = []
    for alias, mod in (("rc", recipes), ("le", lessons), ("sl", shape_library)):
        out.append(f"\n{alias} = {mod.__name__}")
        for n, f in _public(mod):
            if n in ("series", "P", "Q", "to_pdf") or alias != "sl" and next(iter(inspect.signature(f).parameters), "") != "d":
                continue
            out.append(f"  {n}: {_first(f.__doc__)}" if f.__doc__ else f"  {n}")
    out.append("\nsd = style_dna: head, text, card, label, pill, footer, paint_background, blank, roll_style")
    out.append("props.NAMES: " + ", ".join(props.NAMES))
    return "\n".join(out).strip()


def lookup(name: str) -> str:
    if name in ("S", "style", "Style"):
        return STYLE
    want = name.split(".")[-1].rstrip("()")
    hits = []
    for alias, mod in MODULES:
        if hits and alias == "h":                          # the low-level helper of the same name only confuses
            continue
        if "." in name and not name.startswith((alias + ".", mod.__name__ + ".")):
            continue
        f = vars(mod).get(want)
        if inspect.isclass(f) and f.__module__ == mod.__name__:
            sig, doc = str(inspect.signature(f)), f.__init__.__doc__ or f.__doc__
        elif inspect.isfunction(f) and f.__module__ == mod.__name__:
            sig, doc = str(inspect.signature(f)), f.__doc__
        else:
            continue
        sig = sig.replace("'", '"').replace("<MSO_VERTICAL_ANCHOR.TOP: 1>", "MSO_ANCHOR.TOP")
        sig = re.sub(r": \"[^\"]*\"(?=\s*[=,)])", "", sig)
        sig = re.sub(r": (Optional\[[\w.\[\], ]+\]|Sequence(\[[\w.]+\])?|[\w.\"']+)(?=[,)= ])", "", sig)
        sig = re.sub(r" -> .*$", "", sig).replace(" = ", "=")
        hits.append(f"{alias}.{want}{sig}\n  " + "\n  ".join(ln.strip() for ln in (doc or "").strip().split("\n")))
    if not hits:
        near = [f"{a}.{n}" for a, m in MODULES[:7] for n, _ in _public(m) if want.lower() in n.lower()]
        return f"No function '{name}'." + (f" Close: {', '.join(near[:8])}" if near else " Run api.py with no name for the list.")
    return "\n".join(hits)


def main(argv=None):
    names = sys.argv[1:] if argv is None else argv
    if names and names[0] in ("-h", "--help"):
        print(__doc__)
        return
    print("\n\n".join(lookup(n) for n in names) if names else index())


if __name__ == "__main__":
    main()
