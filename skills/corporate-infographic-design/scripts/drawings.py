"""Cutaway drawings of a subject, built from named parts, so a lesson can show the thing itself on every slide and
light up the part it is talking about. Native shapes in the deck's palette.

    import drawings
    drawings.draw(s, S, "heart", x, y, size, focus=["right atrium", "right ventricle"])   # returns {part: (x, y)} in inches
    drawings.NAMES                                                                       # heart, valve, plant, earth, volcano

Your own subject is a dict: {"parts": [(name, shape, tone), ...], "at": {name: (x, y)}} on a 100 x 100 board, y down,
painted in order. shape: ("blob", [(x, y), ...]) smooth closed outline | ("poly", [...]) straight corners |
("tube", [(x, y), ...], width) a pipe along a smooth line | ("disc", cx, cy, r) | ("rect", x, y, w, h).
tone: a | b (two different strong colours), c (quiet), d (dark), l (light), p (the accent). "warm": "p" (optional) keeps the warmer colour for p. at: where a label points
(the middle of the part when left out). Names may repeat: they light up together.
"""
from __future__ import annotations

import os
import re
import sys
from typing import Optional, Sequence, Union

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import pptx_helpers as h  # noqa: E402
import props  # noqa: E402

LIBRARY = {
    # seen from the front, as in every textbook: the heart's right side is on the left of the picture
    "heart": {
        "parts": [
            ("veins from the body", ("tube", [(24, 2), (24, 18), (26, 34)], 9), "a"),
            ("veins from the lungs", ("tube", [(97, 31), (84, 33), (74, 36)], 6), "p"),
            ("veins from the lungs", ("tube", [(97, 43), (84, 43), (74, 42)], 6), "p"),
            ("muscle", ("blob", [(22, 27), (38, 24), (50, 30), (64, 25), (80, 29), (88, 45), (84, 65), (72, 84), (60, 96), (47, 87), (30, 76), (17, 59), (14, 41)]), "c"),
            # the lower vein passes beside the ventricle and opens into the atrium; the aorta leaves the left ventricle
            ("veins from the body", ("tube", [(12, 98), (11, 80), (13, 60), (18, 49), (26, 43)], 7), "a"),
            ("aorta", ("tube", [(65, 68), (57, 55), (51, 40), (48, 20), (56, 8), (67, 11), (70, 24)], 8.5), "p"),
            ("right atrium", ("blob", [(22, 33), (34, 30), (42, 36), (42, 47), (32, 51), (21, 49), (17, 41)]), "a"),
            ("right ventricle", ("blob", [(23, 57), (36, 54), (46, 57), (50, 70), (54, 84), (44, 80), (31, 71)]), "a"),
            ("left atrium", ("blob", [(58, 34), (70, 31), (80, 36), (80, 46), (70, 50), (59, 48), (56, 41)]), "p"),
            ("left ventricle", ("blob", [(58, 57), (69, 54), (77, 58), (76, 69), (68, 81), (62, 85), (57, 72)]), "p"),
            ("right atrium", ("rect", 28, 47, 8, 10), "a"),
            ("left atrium", ("rect", 65, 46, 7, 11), "p"),
            ("lung artery", ("tube", [(42, 64), (43, 48), (40, 34), (36, 22), (44, 14), (58, 17)], 8), "a"),
            ("valves", ("poly", [(28, 51), (32.6, 56), (32, 57.2), (27, 53)]), "d"), ("valves", ("poly", [(36.5, 51), (32.4, 56), (33, 57.2), (37.5, 53)]), "d"),
            ("valves", ("poly", [(65, 50.5), (68.8, 55.5), (68.2, 56.8), (64, 52.5)]), "d"), ("valves", ("poly", [(72, 50.5), (68.6, 55.5), (69.2, 56.8), (73, 52.5)]), "d"),
        ],
        "warm": "p",                                         # blood rich in oxygen takes the warmer colour, as in textbooks
        "at": {"veins from the body": (24, 8), "veins from the lungs": (92, 37), "aorta": (60, 9), "lung artery": (38, 27), "muscle": (52, 91), "valves": (32, 54),
               "right atrium": (26, 41), "right ventricle": (34, 66), "left atrium": (73, 41), "left ventricle": (68, 68)},
    },
    "plant": {
        "parts": [
            ("soil", ("rect", 0, 66, 100, 34), "d"),
            ("roots", ("tube", [(50, 64), (48, 78), (51, 96)], 3), "l"), ("roots", ("tube", [(50, 70), (38, 77), (26, 90)], 2.4), "l"),
            ("roots", ("tube", [(50, 72), (63, 80), (75, 91)], 2.4), "l"), ("roots", ("tube", [(48, 82), (39, 88), (36, 97)], 1.8), "l"),
            ("stem", ("tube", [(50, 67), (49, 48), (51, 26)], 4), "a"),
            ("leaf", ("blob", [(49, 53), (38, 42), (20, 38), (9, 44), (20, 53), (36, 57)]), "a"),
            ("leaf", ("blob", [(51, 45), (62, 33), (78, 28), (90, 33), (80, 43), (64, 49)]), "a"),
            ("flower", ("disc", 51, 10, 6.5), "p"), ("flower", ("disc", 60, 16, 6.5), "p"), ("flower", ("disc", 57, 26, 6.5), "p"),
            ("flower", ("disc", 45, 26, 6.5), "p"), ("flower", ("disc", 42, 16, 6.5), "p"), ("flower", ("disc", 51, 18.5, 5.5), "b"),
        ],
        "at": {"leaf": (80, 36), "roots": (30, 85), "soil": (88, 88), "stem": (50, 58), "flower": (60, 16)},
    },
    "earth": {
        "parts": [("crust", ("disc", 50, 50, 48), "d"), ("mantle", ("disc", 50, 50, 45), "a"), ("outer core", ("disc", 50, 50, 26), "p"),
                  ("inner core", ("disc", 50, 50, 11), "l")],
        "at": {"crust": (84, 16.7), "mantle": (82, 66), "outer core": (32, 60), "inner core": (50, 50)},
    },
    # two moments of the same valve: pushed open from below, pressed shut from above
    "valve": {
        "parts": [
            ("blood moving on", ("rect", 8, 3, 32, 94), "a"), ("blood pushing back", ("poly", [(60, 3), (92, 3), (92, 58), (76, 45), (60, 58)]), "a"),
            ("vessel wall", ("rect", 4, 3, 4, 94), "c"), ("vessel wall", ("rect", 40, 3, 4, 94), "c"),
            ("vessel wall", ("rect", 56, 3, 4, 94), "c"), ("vessel wall", ("rect", 92, 3, 4, 94), "c"),
            ("open valve", ("blob", [(7, 63), (11, 60), (14, 44), (13, 31), (10, 40), (7, 52)]), "p"),
            ("open valve", ("blob", [(41, 63), (37, 60), (34, 44), (35, 31), (38, 40), (41, 52)]), "p"),
            ("closed valve", ("poly", [(60, 56), (76, 42.5), (76, 49), (60, 62.5)]), "p"),
            ("closed valve", ("poly", [(92, 56), (76, 42.5), (76, 49), (92, 62.5)]), "p"),
            ("blood moving on", ("poly", [(21.5, 88), (26.5, 88), (26.5, 26), (32, 26), (24, 14), (16, 26), (21.5, 26)]), "l"),
            ("blood pushing back", ("poly", [(73.5, 10), (78.5, 10), (78.5, 25), (84, 25), (76, 36), (68, 25), (73.5, 25)]), "l"),
        ],
        "at": {"open valve": (11, 47), "closed valve": (84, 52.5), "blood moving on": (24, 72), "blood pushing back": (66, 16), "vessel wall": (6, 85)},
    },
    "volcano": {
        "parts": [
            ("ash cloud", ("disc", 50, 12, 10), "c"), ("ash cloud", ("disc", 37, 15, 8), "c"), ("ash cloud", ("disc", 63, 14, 9), "c"),
            ("ash cloud", ("poly", [(46, 14), (54, 14), (53, 34), (47, 34)]), "c"),
            ("rock layers", ("rect", 0, 72, 100, 28), "d"), ("cone", ("poly", [(44, 31), (56, 31), (94, 72), (6, 72)]), "a"),
            ("cone", ("poly", [(38, 41), (62, 41), (67, 46.5), (33, 46.5)]), "b"), ("cone", ("poly", [(27, 53), (73, 53), (79, 59.5), (21, 59.5)]), "b"),
            ("lava", ("blob", [(45, 31), (57, 31), (66, 42), (74, 55), (70, 56), (60, 45), (52, 36)]), "p"),
            ("vent", ("poly", [(47, 31), (53, 31), (54, 84), (46, 84)]), "p"),
            ("magma chamber", ("blob", [(50, 80), (70, 82), (77, 89), (66, 96), (48, 97), (30, 95), (24, 88), (34, 82)]), "p"),
        ],
        "at": {"ash cloud": (66, 13), "cone": (24, 63), "lava": (68, 48), "vent": (50, 66), "magma chamber": (66, 90), "rock layers": (92, 84)},
    },
}
NAMES = tuple(LIBRARY)
_TOPICS = (("valve", r"heart valves?|valves? (keep|stop|open|close|shut)|صمامات? القلب"),
           ("heart", r"\bhearts?\b(?! of)|cardi(ac|o)|blood (flow|circul)|القلب"), ("volcano", r"volcan|\blava\b|magma|بركان|براكين"),
           ("earth", r"earth.?s (layers?|core|crust|mantle|interior)|layers of the earth|inside the earth|طبقات الأرض"),
           ("plant", r"photosynth|\b(parts of a|flowering|how) (a )?plants?\b|plants? (grow|cell|make|drink)|\broots?\b.*\b(stem|leaf|leaves)\b|البناء الضوئي|أجزاء النبات"))


def for_topic(text: str) -> Optional[str]:
    """The bundled drawing that shows this subject, or None."""
    return next((n for n, rx in _TOPICS if re.search(rx, (text or "").lower())), None)


def _curve(pts, closed: bool, steps: int = 7):
    """Catmull-Rom: a smooth line through the points."""
    n = len(pts)
    out = []
    for i in range(n if closed else n - 1):
        p = [pts[(i + k) % n] if closed else pts[min(max(i + k, 0), n - 1)] for k in (-1, 0, 1, 2)]
        for q in range(steps):
            t = q / steps
            out.append(tuple(0.5 * (2 * p[1][a] + (p[2][a] - p[0][a]) * t + (2 * p[0][a] - 5 * p[1][a] + 4 * p[2][a] - p[3][a]) * t * t
                                    + (3 * p[1][a] - p[0][a] - 3 * p[2][a] + p[3][a]) * t ** 3) for a in (0, 1)))
    return out if closed else out + [tuple(pts[-1])]


def _tube(pts, width: float):
    line = _curve(pts, False)
    left, right = [], []
    for i, (x, y) in enumerate(line):
        (x0, y0), (x1, y1) = line[max(0, i - 1)], line[min(len(line) - 1, i + 1)]
        n = ((x1 - x0) ** 2 + (y1 - y0) ** 2) ** 0.5 or 1
        dx, dy = -(y1 - y0) / n * width / 2, (x1 - x0) / n * width / 2
        left.append((x + dx, y + dy))
        right.append((x - dx, y - dy))
    return left + right[::-1]


def _middle(shape):
    kind = shape[0]
    if kind == "disc":
        return shape[1], shape[2]
    if kind == "rect":
        return shape[1] + shape[3] / 2, shape[2] + shape[4] / 2
    pts = shape[1]
    return (pts[len(pts) // 2] if kind == "tube" else (sum(p[0] for p in pts) / len(pts), sum(p[1] for p in pts) / len(pts)))


def tones(S, on: str, spec: Optional[dict] = None) -> dict:
    """Slots for a, b, c, d, l, p that stay apart from each other and from the page. A drawing with "warm": "p" gets
    the warmer of its two strong colours there."""
    pal = S.palette
    far = lambda u, v: S._dist(pal[u], pal[v])
    k = props.colours(S, on)
    taken = [on, k["a"]]
    strong = [c for c in ("accent2", "accent6", "accent1", "accent3", "accent5", "accent4")
              if far(c, on) > 70 and far(c, k["a"]) > 110]
    warm = lambda c: int(pal[c][0:2], 16) - int(pal[c][4:6], 16)
    p = k["p"] if far(k["p"], k["a"]) > 110 and k["p"] != k["d"] else (max(strong, key=warm) if strong else k["d"])
    taken.append(p)
    soft = [c for c in ("accent5", "accent4", "lt2", "accent3", "dk2", "lt1", "dk1") if all(far(c, t) > 45 for t in taken)]
    c = soft[0] if soft else k["b"]
    a = k["a"]
    if (spec or {}).get("warm") == "p" and warm(a) > warm(p):
        a, p = p, a
    return {**k, "a": a, "p": p, "c": c}


def draw(s, S, drawing: Union[str, dict], x: float, y: float, size: float, focus: Sequence[str] = (), on: Optional[str] = None) -> dict:
    """Draw a subject in the square (x, y, size). focus: the part names to light up; the others turn quiet. on: the
    palette slot behind it. Returns where each part can be pointed at, in inches."""
    if isinstance(drawing, str) and drawing not in LIBRARY:
        raise ValueError(f"No drawing '{drawing}'. Use one of: {', '.join(NAMES)}, or pass your own parts (see drawings.py)")
    spec = LIBRARY[drawing] if isinstance(drawing, str) else drawing
    names = {p[0] for p in spec["parts"]}
    lost = [f for f in focus if f not in names]
    if lost:
        raise ValueError(f"No part {lost} in this drawing. Parts: {', '.join(sorted(names))}")
    back = on or (S.bg if isinstance(S.bg, str) else "lt1")
    k = tones(S, back, spec)
    quiet = ("lt1", None, None, 24) if S.on(back) == "lt1" else ("dk1", None, None, 16)
    c = props._Pen(s, x, y, size)
    at = {}
    for name, shape, tone in sorted(spec["parts"], key=lambda q: bool(focus) and q[0] in focus):      # the lit parts lie on top
        f = quiet if focus and name not in focus else k["p"] if focus and tone in "cl" else k[tone]
        if focus and name in focus and S._dist(S.palette[f], S.palette[back]) < 115:      # too close to the page to stand out
            f = "lt1" if quiet[0] == "dk1" else "dk1"
        kind = shape[0]
        if kind == "disc":
            c.disc(shape[1], shape[2], shape[3], f)
        elif kind == "rect":
            c.rect(*shape[1:5], f)
        else:
            c.poly(_tube(shape[1], shape[2]) if kind == "tube" else _curve(shape[1], True) if kind == "blob" else shape[1], f)
        at.setdefault(name, _middle(shape))
    at.update(spec.get("at", {}))
    c.group.shapes._recalculate_extents()
    c.group.name = "Infographic_drawing"
    h.describe_shape(c.group, "Drawing of " + (drawing if isinstance(drawing, str) else spec.get("name", "the subject")) + " with its parts")
    return {n: (x + px * size / 100, y + py * size / 100) for n, (px, py) in at.items()}
