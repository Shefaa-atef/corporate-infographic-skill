"""Rebuild every README preview image from the repo (decks, covers, lessons, drawings, scenes).

Usage:
    python scripts/build_previews.py [docs/previews] [--work /tmp/previews]

Needs LibreOffice (or PowerPoint on Windows) for rendering, and the OFL fonts (scripts/install_fonts.py).
"""
from __future__ import annotations

import argparse
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
sys.path.insert(0, HERE)

DECK_SEEDS = (12, 44)                                       # the same brief in two looks


def _render(pptx: str, out_dir: str):
    subprocess.run([sys.executable, os.path.join(HERE, "render_preview.py"), pptx, out_dir],
                   check=True, capture_output=True)


def _grid(paths, cols, out, cell_w=800, gap=10, bg=(232, 233, 236)):
    from PIL import Image
    ims = [Image.open(p).convert("RGB") for p in paths]
    ims = [im.resize((cell_w, int(im.height * cell_w / im.width)), Image.LANCZOS) for im in ims]
    ch = ims[0].height
    rows = (len(ims) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * cell_w + (cols + 1) * gap, rows * ch + (rows + 1) * gap), bg)
    for i, im in enumerate(ims):
        r, c = divmod(i, cols)
        sheet.paste(im, (gap + c * (cell_w + gap), gap + r * (ch + gap)))
    sheet.save(out, quality=86)
    return out


def _thumb(src, out, width=1800):
    from PIL import Image
    im = Image.open(src).convert("RGB")
    im.thumbnail((width, width * 2), Image.LANCZOS)
    im.save(out, quality=86)


# (palette, topic, title, second line, subtitle, figure, picture): twelve fictional briefs, one recipe call each
COVERS = [
    ("royal-lime", "bus", "Run night buses", "until 2 am", "Proposal to the city council", ("$1.8M", "a year"), "city bus"),
    ("crimson-cream", "library", "Open the library", "on Sundays", "Budget request", ("$96k", "a year"), None),
    ("cocoa-blush", "coffee", "Open six kiosks", "at commuter stations", "For the investment committee", ("$1.1M", "to open all six"),
     "ai: reusable coffee cup"),
    ("teal-coral", "museum", "Keep the museum open", "on Thursday nights", "Pilot proposal", ("$600", "a night"), None),
    ("sun-ink", "delivery van", "Switch deliveries", "to electric vans", "Fleet plan 2027", ("$620k", "one depot"), "delivery van"),
    ("plum-peach", "ambulance", "Reach rural callers", "in ten minutes", "Emergency care board", ("13 min", "today"), None),
    ("ice-glass", "bicycle", "Double the shared bikes", "by summer 2028", "Transport board", ("120", "new stations"), "bicycle"),
    ("leaf-navy", "park", "Turn the old railway", "into a park", "Vision and funding", ("4.2 km", "of new path"), None),
    ("noir-neon", "phone repair", "Fix a phone", "over a coffee", "Seed proposal", ("$500k", "seed round"), "smartphone"),
    ("emerald-forest", "water leaks in the pipe network", "Cut water leaks", "by a third", "Utility board", ("20%", "lost today"), None),
    ("redline-editorial", "tomato farm", "Sell the harvest", "within a day", "Growers' co-operative", ("24 h", "field to shop"), None),
    ("wine-apricot", "rural clinics", "Put a nurse", "in every village", "Health board", ("38", "villages"), "stethoscope"),
]


def _recipe_covers(a):
    import recipes as rc
    import style_dna as sd
    shots = []
    for i, (pal, topic, t, e, sub, fig, pic) in enumerate(COVERS):
        S = sd.roll_style(seed=101 + 7 * i, palette=pal)
        d = rc.Deck(S, footer=topic[0].upper() + topic[1:], topic=topic)
        rc.cover(d, t, e, sub, figure=fig, picture=pic,
                 screen=["Repair desk", "Screen replaced", "Ready for pickup"] if pic == "smartphone" else ())
        f = os.path.join(a.work, f"cover_{i:02d}.pptx")
        d.prs.save(f)
        out = os.path.join(a.work, f"cover_{i:02d}")
        _render(f, out)
        shots.append(next(os.path.join(out, n) for n in sorted(os.listdir(out)) if n.startswith("slide") and n.endswith(".png")))
    _grid(shots, 3, os.path.join(a.out, "covers-12-seeds.jpg"))


def _lessons(a):
    """Lesson slides, one per recipe, across styles."""
    import demo_lessons
    import style_dna as sd
    shots = []
    for seed, pages in ((12, (1, 6)), (28, (2, 4)), (100, (3, 7)), (5, (5,)), (31, (1, 4))):
        d = os.path.join(a.work, f"l{seed}")
        _render(demo_lessons.build(sd.roll_style(seed=seed), os.path.join(a.work, f"lesson_{seed}.pptx")), d)
        shots += [os.path.join(d, f"slide{k:02d}.png") for k in pages]
    _grid(shots, 3, os.path.join(a.out, "lesson-slides.jpg"))


def _framework(a):
    """The governance slides in three styles."""
    import demo_framework
    import style_dna as sd
    shots = []
    for seed in (12, 5, 44):
        d = os.path.join(a.work, f"f{seed}")
        _render(demo_framework.build(sd.roll_style(seed=seed), os.path.join(a.work, f"framework_{seed}.pptx")), d)
        shots += [os.path.join(d, f"slide{k:02d}.png") for k in (1, 2, 3)]
    _grid(shots, 3, os.path.join(a.out, "governance-slides.jpg"))


def _drawings(a):
    """The heart lesson across styles, plus the other bundled drawings."""
    import demo_lessons
    import lessons as le
    import recipes as rc
    import style_dna as sd
    shots = []
    for seed, pages in ((28, (1, 2)), (7, (4,)), (5, (2, 3)), (61, (1,))):
        d = os.path.join(a.work, f"h{seed}")
        _render(demo_lessons.build_heart(sd.roll_style(seed=seed), os.path.join(a.work, f"heart_{seed}.pptx")), d)
        shots += [os.path.join(d, f"slide{k:02d}.png") for k in pages]
    others = ((12, "volcano", ("Volcanoes", "Pressure below", "drives magma to the surface"),
               [("magma chamber", "Molten rock and gas gather here"), ("vent", "The pipe to the surface"), ("lava", "Magma, once it is outside"), ("ash cloud", "Fine rock and gas")]),
              (31, "plant", ("Plants", "Every part of a plant", "has one main job"),
               [("roots", "Take in water and minerals"), ("stem", "Carries water up and sugar down"), ("leaf", "Makes sugar from light"), ("flower", "Makes the seeds")]),
              (100, "earth", ("Inside the earth", "We live on a crust", "as thin as an apple's skin"),
               [("crust", "5 to 70 km thick"), ("mantle", "About 2,900 km of hot rock"), ("outer core", "Liquid iron and nickel"), ("inner core", "Solid metal, about 5,000 °C")]))
    for seed, name, head, parts in others:
        d = rc.Deck(sd.roll_style(seed=seed), footer="Science", topic=name, kind="lesson")
        le.anatomy(d, *head, name, parts)
        out = os.path.join(a.work, f"d_{name}")
        _render(d.save(os.path.join(a.work, f"{name}.pptx")), out)
        shots.append(os.path.join(out, "slide01.png"))
    _grid(shots, 3, os.path.join(a.out, "drawings.jpg"))


def main(argv=None):
    import demo_recipes
    ap = argparse.ArgumentParser()
    ap.add_argument("out", nargs="?", default=os.path.join(REPO, "docs", "previews"))
    ap.add_argument("--work", default="/tmp/previews_work")
    a = ap.parse_args(argv)
    os.makedirs(a.out, exist_ok=True)
    for seed in DECK_SEEDS:
        d = os.path.join(a.work, f"r{seed}")
        _render(demo_recipes.build(a.work, seed), d)
        _thumb(os.path.join(d, "_contact.jpg"), os.path.join(a.out, f"recipes-seed-{seed}.jpg"))
    _recipe_covers(a)
    _lessons(a)
    _framework(a)
    _drawings(a)
    print("previews written to", a.out)


if __name__ == "__main__":
    main()
