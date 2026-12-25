"""Recipes for lessons, lectures, manuals and technical talks: how a thing works, drawn from the thing itself.

    import style_dna as sd, recipes as rc, lessons as le
    d = rc.Deck(S, footer="Programming 101", topic="computer programming", kind="lesson")
    le.anatomy(d, ...)     the subject itself, cut open, with its parts named or numbered (heart, plant, volcano, your own)
    le.system(d, ...)      what goes in, what works on it, what comes out (hardware, a platform, an organ)
    le.pipeline(d, ...)    a thing passes through machines and changes at each one (source file -> program)
    le.narrowing(d, ...)   what is left after every step (binary search, sieving, a shortlist)
    le.flows(d, ...)       1-3 small flowcharts side by side, with tests, loops back and exits
    le.states(d, ...)      the same container after every operation (stack, queue, shelf, tank)
    le.tree(d, ...)        nodes and branches, with the orders in which they are read
    le.code(d, ...)        real code with the lines that matter explained beside it

kind="lesson" tells qa_check that the deck teaches: it asks for no budget, and a structural drawing needs no figure.
Every recipe takes `source=` and `notes=`, uses the deck's Style DNA and mirrors itself in Arabic decks (code and
trees keep their left-to-right order).
"""
from __future__ import annotations

import os
import re
import sys
from typing import Optional, Sequence

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402

import drawings  # noqa: E402
import pptx_helpers as h  # noqa: E402
import props  # noqa: E402
import recipes as rc  # noqa: E402
import style_dna as sd  # noqa: E402
from style_dna import H, W  # noqa: E402

MID, CENTER = MSO_ANCHOR.MIDDLE, PP_ALIGN.CENTER


# --------------------------------------------------------------------------- shared pieces
def _contrast_slot(S) -> str:
    """The neutral slot that stands out most from the page: the panel for code, tests and tools."""
    return "lt1" if S.on(S.bg) == "lt1" else "dk1"


def _soft_slot(S, *avoid) -> str:
    """A quiet palette slot that still shows on the page and differs from the slots named."""
    pal = S.palette
    ok = lambda c, far: S._dist(pal[c], pal[S.bg]) > 38 and all(S._dist(pal[c], pal[a]) > far for a in avoid)
    for far in (75, 45):
        for c in ("accent5", "accent4", "lt2", "accent3", "dk2", "accent6"):
            if ok(c, far):
                return c
    return _contrast_slot(S)


def _arrow(s, x0, y0, x1, y1, fill, w=0.16, head=0.36, both=False):
    """A solid block arrow along one axis."""
    n = ((x1 - x0) ** 2 + (y1 - y0) ** 2) ** 0.5
    ux, uy = (x1 - x0) / n, (y1 - y0) / n
    head = min(head, n * (0.45 if both else 0.7))
    at = lambda a, b: (x0 + ux * a - uy * b, y0 + uy * a + ux * b)
    pts = [at(head if both else 0, -w / 2), at(n - head, -w / 2), at(n - head, -head / 2), at(n, 0),
           at(n - head, head / 2), at(n - head, w / 2), at(head if both else 0, w / 2)]
    if both:
        pts += [at(head, head / 2), at(0, 0), at(head, -head / 2)]
    a = h.freeform(s, pts, f=fill)
    a.name = "Arrow"
    return a


def _path(s, pts, color, w=2.5):
    p = h.freeform(s, pts, ln=color, lw=w, closed=False, arrow=True)
    p.name = "Flow_path"
    return p


def _label_in(s, S, x, y, w, hgt, txt, color, hi=18.0, role="strong", lo=11.0):
    sd.text(s, S, x, y, w, hgt, txt, size=rc._fit(S, [txt], w, lo, hi, role), role=role, color=color, align=CENTER,
            anchor=MID, line=1.0)


def _named(item):
    """"Keyboard" or ("Keyboard", "keyboard") -> (label, object name or None)."""
    if isinstance(item, (tuple, list)):
        return item[0], item[1] if len(item) > 1 and item[1] in props.NAMES else props.for_text(item[0])
    return item, props.for_text(item)


def _head(d, kicker, title, emphasis):
    s = d.slide(title=title)
    return s, sd.head(s, d.S, kicker, title, emphasis, w=W - 2 * d.S.margin)


# --------------------------------------------------------------------------- recipes
@rc._moment
def anatomy(d, kicker: str, title: str, emphasis: str, drawing, parts: Sequence, focus: Sequence[str] = (), steps: bool = False,
            key: Sequence = (), insight: str = "", source: str = "", notes: str = ""):
    """The thing itself, drawn large, with its parts named. drawing: "heart", "plant", "earth", "volcano" or your own
    parts (scripts/drawings.py shows the format; twelve outlines on a 100 x 100 board are enough). parts: 2-8 (part of
    the drawing, text) or (part, label, text) when the label differs or the deck is not English. focus: parts to light
    up while the rest goes quiet: draw the same subject on every slide of the lesson and move the focus. steps=True:
    the parts are visited in order, numbered on the drawing with the list beside it. key: up to 3 (part, meaning) for
    what the colours say."""
    S = d.S
    m, full = S.margin, W - 2 * S.margin
    s = d.slide(title=title)
    y0 = sd.head(s, S, kicker, title, emphasis, w=full - 5.6 if steps else full)     # with steps, the drawing takes the slide's height
    top = y0 + 0.1
    bot = H - 1.0 - (0.55 if insight else 0)
    its = [(p[0], p[1], p[2]) if len(p) > 2 else (p[0], p[0][:1].upper() + p[0][1:], p[1]) for p in parts][:8]
    kh = 0.42 if key else 0
    dt = 0.75 if steps else top
    size = min(bot - dt - kh, 5.35 if steps else 5.0)
    x = W - m - size if steps else (W - size) / 2
    y = dt + (bot - dt - kh - size) / 2
    at = drawings.draw(s, S, drawing, x, y, size, focus=focus)
    s.shapes[-1].name = f"Infographic_anatomy_{S.type_name}"
    lost = [p[0] for p in its if p[0] not in at]
    if lost:
        raise ValueError(f"No part {lost} in this drawing. Parts: {', '.join(at)}")
    if d.rtl:                                               # the slide is mirrored at the end, the drawing only moves
        g = s.shapes[-1]
        both = (2 * g.left + g.width) / 914400
        at = {n: (both - px, py) for n, (px, py) in at.items()}
    tone = _contrast_slot(S)
    if steps:
        lx, lw = m, x - m - 0.35
        r = (bot - top) / len(its)
        big = rc._fit(S, [p[1] for p in its], lw - 0.85, 14, 24, "strong")
        hs, bs = next(((min(big, u), z) for u, z in ((24, 17), (22, 16), (20, 15), (18, 14), (17, 13), (16, 12.5), (15, 12))
                       if all(rc._tall(S, p[2], lw - 0.85, z) + min(big, u) / 72 * 1.35 <= r - 0.12 for p in its)), (14, 11.5))
        taken = []
        for i, (name, lab, txt) in enumerate(its):
            ry = top + i * r
            if i:
                sd.card(s, S, lx, ry, lw, 0.014, fill=S.faint, radius=0, shadow=False)
            bh = hs / 72 * 1.35 + rc._tall(S, txt, lw - 0.85, bs)
            ty = ry + max(0.05, (r - bh) / 2)
            px, py = at[name]
            while any(abs(px - a) < 0.42 and abs(py - b) < 0.42 for a, b in taken):      # a part visited twice
                py += 0.44
            taken.append((px, py))
            for bx, by, z in ((lx, ty, 0.5), (px - 0.2, py - 0.2, 0.4)):
                h.shape(s, MSO_SHAPE.OVAL, bx, by, z, z, f=tone, ln=S.bg, lw=1.5).name = "Part_number"
                sd.text(s, S, bx, by, z, z, str(i + 1), size=17 if z == 0.5 else 14, role="strong", color=S.on(tone), align=CENTER, anchor=MID, line=1.0)
            sd.text(s, S, lx + 0.75, ty, lw - 0.8, hs / 72 * 1.35, lab, size=hs, role="strong", color=S.ink, line=1.0)
            sd.text(s, S, lx + 0.75, ty + hs / 72 * 1.35, lw - 0.8, bh - hs / 72 * 1.35 + 0.04, txt, size=bs, color=S.muted, line=1.18)
    else:
        lw = x - m - 0.75
        half = -(-len(its) // 2)
        order = sorted(its, key=lambda p: at[p[0]][0])
        nl = min(max(sum(at[p[0]][0] < x + size / 2 for p in order), len(its) - 4, len(its) // 2), 4, half)
        sides = (sorted(order[:nl], key=lambda p: at[p[0]][1]), sorted(order[nl:], key=lambda p: at[p[0]][1]))
        hs = rc._fit(S, [p[1] for p in its], lw, 13, 22, "strong")
        r = (bot - top) / max(len(q) for q in sides)
        bs = next((z for z in (16, 15, 14, 13, 12) if all(rc._tall(S, p[2], lw, z) + hs / 72 * 1.35 + 0.1 <= r for p in its)), 11.5)
        for k, group in enumerate(sides):
            gx = m if k == 0 else W - m - lw
            step = (bot - top) / max(1, len(group))
            for i, (name, lab, txt) in enumerate(group):
                bh = hs / 72 * 1.35 + rc._tall(S, txt, lw, bs) + 0.08
                ty = top + i * step + (step - bh) / 2
                ly = ty + hs / 72 * 1.35 + 0.04
                px, py = at[name]
                edge = gx + lw + 0.3 if k == 0 else gx - 0.3
                h.freeform(s, [(edge, ly), (px, py)], ln=S.bg if isinstance(S.bg, str) else "lt1", lw=4, closed=False).name = "Leader_casing"
                h.freeform(s, [(gx if k == 0 else gx + lw, ly), (edge, ly), (px, py)], ln=S.ink, lw=1.25, closed=False).name = "Leader"
                h.shape(s, MSO_SHAPE.OVAL, px - 0.075, py - 0.075, 0.15, 0.15, f=S.ink, ln=S.bg, lw=1.25).name = "Leader_dot"
                sd.text(s, S, gx, ty, lw, hs / 72 * 1.35, lab, size=hs, role="strong", color=S.ink, line=1.0)
                sd.text(s, S, gx, ly + 0.05, lw, bh - hs / 72 * 1.35, txt, size=bs, color=S.muted, line=1.18)
    if key:
        spec = drawings.LIBRARY[drawing] if isinstance(drawing, str) else drawing
        tn = {p[0]: p[2] for p in spec["parts"][::-1]}
        k4 = drawings.tones(S, S.bg if isinstance(S.bg, str) else "lt1", spec)
        ws = [0.34 + rc._wide(S, t, 14, "strong") + 0.35 for _, t in key[:3]]
        kx = x + size / 2 - sum(ws) / 2
        kx = max(m, kx) if steps else kx
        for (name, t), w in zip(key[:3], ws):
            sd.card(s, S, kx, bot - 0.3, 0.24, 0.24, fill=k4[tn[name]], radius=0, shadow=False).name = "Legend"
            sd.text(s, S, kx + 0.34, bot - 0.36, w - 0.3, 0.36, t, size=14, role="strong", color=S.ink, anchor=MID)
            kx += w
    if insight:
        sd.text(s, S, m, H - 1.5, full, 0.42, insight, size=17, role="strong", color=S.ink, anchor=MID)
    return d.finish(s, notes, source)


def system(d, kicker: str, title: str, emphasis: str, inputs: Sequence, core: Sequence, outputs: Sequence,
           store: Optional[tuple] = None, labels: Optional[Sequence[str]] = None, flow: Optional[bool] = None, source: str = "", notes: str = ""):
    """What goes in, what works on it, what comes out. inputs, outputs: 1-4 things each, "Keyboard" or ("Keyboard",
    "keyboard") with an object from props.NAMES; core: 1-3 (part, what it does); store: (name, what it does[, object]),
    a place the core both writes to and reads from. flow: the parts work one after another, so an arrow leads in at the
    first, down through each and out of the last (default: on when there is one thing in, one out and no store)."""
    S = d.S
    d.lang(title)
    labels = labels or d.L("in_out")
    if flow is None:
        flow = len(inputs) == 1 and len(outputs) == 1 and len(core) > 1 and not store
    s, y0 = _head(d, kicker, title, emphasis)
    slot = rc._field(d)
    m, full, top, bot = S.margin, W - 2 * S.margin, y0 + 0.15, H - 1.05
    side, gap = (3.05, 0.85) if max(len(inputs), len(outputs)) > 1 else (2.45, 0.95)
    cx, cw = m + side + gap, full - 2 * (side + gap)
    sh = 0.95 if store else 0
    ch = bot - top - (sh + 0.62 if store else 0)
    F = rc._on_field(S, slot)
    c = sd.card(s, S, cx, top, cw, ch, fill=slot, shadow=False)
    c.name = f"Infographic_system_{S.type_name}"
    parts = [tuple(p) for p in core][:3]
    rh = (ch - 0.3) / len(parts)
    names = [p[2] if len(p) > 2 and p[2] in props.NAMES else props.for_text(p[0]) for p in parts]
    drawn = all(names) and len(set(names)) == len(names)
    for i, p in enumerate(parts):
        y = top + 0.15 + i * rh
        ps = min(1.35, rh - 0.3) if drawn else 0
        tx = cx + 0.25 + (ps + 0.2 if ps else 0)
        tw = cw - (tx - cx) - 0.15
        if i:
            sd.card(s, S, cx + 0.25, y, cw - 0.5, 0.014, fill=F.ink, radius=0, shadow=False)
        if ps:
            props.draw(s, S, names[i], cx + 0.25, y + (rh - ps) / 2, ps, on=slot)
        hi = rc._fit(S, [q[0] for q in parts], tw, 13, 24, "strong")
        size, body = next(((u, z) for z in (15, 14, 13, 12, 11) for u in (hi, min(hi, 18), min(hi, 14))
                           if rc._tall(S, p[1], tw, z) + u / 72 * 1.4 <= rh - 0.06), (min(hi, 13), 11))
        bh, hh = rc._tall(S, p[1], tw, body), size / 72 * 1.4
        ty = y + max(0.04, (rh - hh - bh) / 2)
        sd.text(s, F, tx, ty, tw, hh, p[0], size=size, role="strong", color=F.ink)
        sd.text(s, F, tx, ty + hh, tw, bh, p[1], size=body, color=F.ink, line=1.15)
    for items, x, lab in ((inputs, m, labels[0]), (outputs, W - m - side, labels[1])):
        it = [_named(t) for t in items][:4]
        sd.text(s, S, x, top - 0.05, side, 0.45, lab, size=22, role="strong", color=S.ink)
        y, hgt = top + 0.5, bot - top - 0.5
        if all(n for _, n in it) and len(it) == 2:          # two things: each with its name beside it
            r, ps = hgt / 2, min(hgt / 2 - 0.25, 1.5)
            size = rc._fit(S, [w for t, _ in it for w in t.split()], side - ps - 0.2, 12, 20, "strong")
            for k, (t, n) in enumerate(it):
                props.draw(s, S, n, x, y + k * r + (r - ps) / 2, ps)
                sd.text(s, S, x + ps + 0.12, y + k * r, side - ps - 0.12, r, t, size=size, role="strong", color=S.ink, anchor=MID, line=1.05)
        elif all(n for _, n in it):                        # two columns of drawn objects
            cols = 1 if len(it) <= 2 else 2
            rows = -(-len(it) // cols)
            w, r = side / cols, hgt / rows
            ps = min(w - 0.25, r - 0.5, 1.75 if len(it) > 1 else 2.3)
            size = rc._fit(S, [t for t, _ in it], w - 0.1, 11.5, 15, "body")
            for k, (t, n) in enumerate(it):
                px, py = x + (k % cols) * w, y + (k // cols) * r + (r - ps - 0.42) / 2
                if len(it) == 1 and flow:                      # beside the part it goes into, or comes out of
                    py = min(max(y, top + 0.15 + rh * (0.5 if x < cx else len(parts) - 0.5) - ps / 2), bot - ps - 0.42)
                props.draw(s, S, n, px + 0.02, py, ps)
                sd.text(s, S, px - 0.08, py + ps + 0.06, w, 0.36, t, size=size, color=S.ink)
        elif len(it) == 1 and flow:                         # one word: level with the arrow it belongs to
            ay = max(top + 0.45, top + 0.15 + rh * (0.5 if x < cx else len(parts) - 0.5) - 0.5)
            sd.text(s, S, x, ay, side - 0.05, 1.0, it[0][0], size=rc._fit(S, it[0][0].split(), side - 0.1, 16, 26, "strong"), role="strong", color=S.ink,
                    anchor=MID, line=1.05)
        else:
            r = hgt / len(it)
            for k, (t, _) in enumerate(it):
                sd.card(s, S, x, y + k * r, side, 0.014, fill=S.faint, radius=0, shadow=False)
                sd.text(s, S, x, y + k * r, side, r, t, size=rc._fit(S, [q for q, _ in it], side, 13, 20, "strong"),
                        role="strong", color=S.ink, anchor=MID)
    a_in = a_out = top + ch / 2
    if flow:
        a_in, a_out = top + 0.15 + rh / 2, top + 0.15 + rh * (len(parts) - 0.5)
        for i in range(1, len(parts)):                          # part to part, across the dividing line
            _arrow(s, cx + cw - 0.55, top + 0.15 + i * rh - 0.24, cx + cw - 0.55, top + 0.15 + i * rh + 0.24, F.ink, 0.14, 0.34)
    tone = _contrast_slot(S)
    _arrow(s, cx - gap + 0.12, a_in, cx - 0.12, a_in, tone, 0.2, 0.44)
    _arrow(s, cx + cw + 0.12, a_out, cx + cw + gap - 0.12, a_out, tone, 0.2, 0.44)
    if store:
        sy = bot - sh
        soft = _soft_slot(S, slot)
        ink = S.on(soft)
        _arrow(s, cx + cw / 2, top + ch + 0.05, cx + cw / 2, sy - 0.05, tone, 0.16, 0.26, both=True)
        c = sd.card(s, S, cx, sy, cw, sh, fill=soft, shadow=False)
        c.name = "Infographic_store"
        n = store[2] if len(store) > 2 and store[2] in props.NAMES else props.for_text(store[0])
        tx = cx + 0.25 + (0.95 if n else 0)
        if n:
            props.draw(s, S, n, cx + 0.22, sy + 0.12, sh - 0.24, on=soft)
        tw = cx + cw - tx - 0.1
        sd.text(s, S, tx, sy + 0.08, tw, 0.36, store[0], size=rc._fit(S, [store[0]], tw, 12, 17, "strong"), role="strong", color=ink)
        sd.text(s, S, tx, sy + 0.42, tw, sh - 0.44, store[1], size=12, color=ink, line=1.05)
    return d.finish(s, notes, source)


@rc._moment
def pipeline(d, kicker: str, title: str, emphasis: str, items: Sequence, insight: str = "", source: str = "", notes: str = ""):
    """A thing goes through machines and comes out changed. items (3, 5 or 7) take turns: thing, tool, thing, tool,
    thing. thing: (name, body[, content]) where content is 1-4 short lines printed on the sheet, or an object from
    props.NAMES; tool: (name, body)."""
    S = d.S
    items = [tuple(t) for t in items]
    if len(items) not in (3, 5, 7):
        raise ValueError("pipeline needs 3, 5 or 7 items: thing, tool, thing, tool, thing")
    s, y0 = _head(d, kicker, title, emphasis)
    slot = rc._field(d)
    tone = _contrast_slot(S)
    n = len(items)
    m, full = S.margin, W - 2 * S.margin
    cw = full / n
    bot = H - 1.02 - (0.5 if insight else 0)
    body = 14 if n < 7 else 12
    bh = max(rc._tall(S, t[1], cw - 0.18, body) for t in items)
    nm = rc._fit(S, [t[0] for t in items], cw - 0.12, 11.5, 18, "strong")
    gy = bot - bh - 0.5 - 0.3
    tall = min(gy - y0 - 0.1, 2.9)
    bx = m if S.frame == "rail" else 0                      # the rail frame writes the deck name down the left edge
    belt = sd.card(s, S, bx, gy, W - bx, 0.16, fill=tone, radius=0, shadow=False)
    belt.name = f"Infographic_pipeline_{S.type_name}"
    sheet = "lt1" if S._dist(S.palette["lt1"], S.palette[S.bg]) > 60 else _soft_slot(S, slot)
    code = S.fonts.get("code", S.fonts["label"])
    k = 0
    for i, t in enumerate(items):
        x = m + i * cw
        w = cw - 0.14
        if i % 2:                                           # the tool: a machine the belt runs through
            k += 1
            F = rc._on_field(S, slot)
            mh = tall
            h.freeform(s, [(x + w * .3, gy - mh + .32), (x + w * .38, gy - mh), (x + w * .62, gy - mh), (x + w * .7, gy - mh + .32)], f=slot).name = "Machine_hopper"
            c = sd.card(s, S, x, gy - mh + 0.3, w, mh - 0.3, fill=slot, radius=0.08, shadow=False)
            c.name = "Infographic_machine"
            _label_in(s, F, x + 0.02, gy - mh + 0.3, w - 0.04, mh - 0.3 - 0.5, t[0], F.ink, hi=22)
            for q in range((n - 1) // 2):                  # a lamp per tool, lit up to this one
                lamp = h.shape(s, MSO_SHAPE.OVAL, x + w / 2 - 0.15 * (n - 1) / 2 + q * 0.3 + 0.06, gy - 0.42, 0.18, 0.18,
                               f=F.ink if q < k else None, ln=F.ink, lw=1.25)
                lamp.name = "Machine_lamp"
        else:
            obj = t[2] if len(t) > 2 and isinstance(t[2], str) and t[2] in props.NAMES else None
            if not obj and len(t) < 3:
                obj = props.for_text(t[0])
            if obj:
                ps = min(w, tall * 0.8)
                props.draw(s, S, obj, x + (w - ps) / 2, gy - ps, ps)
            else:
                dw, dh, f = min(w, 1.7), min(tall * 0.8, 2.1), 0.28
                dx, dy = x + (w - dw) / 2, gy - min(tall * 0.8, 2.1)
                p = h.freeform(s, [(dx, dy), (dx + dw - f, dy), (dx + dw, dy + f), (dx + dw, gy), (dx, gy)], f=sheet)
                p.name = "Infographic_sheet"
                h.freeform(s, [(dx + dw - f, dy), (dx + dw, dy + f), (dx + dw - f, dy + f)], f=slot).name = "Sheet_fold"
                raw = t[2] if len(t) > 2 else ""
                lines = (raw.split("\n") if isinstance(raw, str) else list(raw))[:5]
                size = max(9.5, min(14.0, (dw - 0.3) * 72 / (max(len(q) for q in lines + ["12345678"]) * 0.62),
                                    (dh - f - 0.15) * 72 / (len(lines) * 1.62)))
                tf = h.textbox(s, dx + 0.12, dy + f + 0.06, dw - 0.16, dh - f - 0.1, MSO_ANCHOR.TOP)
                if sd.is_arabic(*lines):                    # a code face has no real Arabic letters
                    for q, ln in enumerate(lines):
                        par = tf.paragraphs[0] if q == 0 else tf.add_paragraph()
                        h.line_spacing(par, 1.2)
                        sd.srun(S, par, ln, S.on(sheet), size=max(size, 12), font=S.fonts["body"])
                else:
                    _code_lines(S, tf, lines, size, S.on(sheet), code)
                    s.shapes[-1].name = "Code_line"
        sd.text(s, S, x, gy + 0.3, cw - 0.04, 0.42, t[0] if not i % 2 else f"{d.L('step')} {k}", size=nm, role="strong", color=S.ink)
        sd.text(s, S, x, gy + 0.72, cw - 0.1, bh + 0.05, t[1], size=body, color=S.muted, line=1.18)
    if insight:
        sd.text(s, S, m, H - 1.5, full, 0.42, insight, size=17, role="strong", color=S.ink, anchor=MID)
    return d.finish(s, notes, source)


@rc._moment
def narrowing(d, kicker: str, title: str, emphasis: str, values: Sequence, lead: tuple, facts: Sequence = (),
              legend: Optional[Sequence[str]] = None, axis: str = "", insight: str = "",
              source: str = "", notes: str = ""):
    """What is left after every step. values: 3-12 falling amounts, 1,000 first; or (label, amount) pairs; lead: (big
    figure, what it says); facts: up to 2 more (value, label); legend: the kept and the dropped share of each bar."""
    S = d.S
    s, y0 = _head(d, kicker, title, emphasis)
    legend = legend or d.L("kept")
    slot = rc._field(d)
    soft = _soft_slot(S, slot)
    vals = [(t if isinstance(t, (tuple, list)) else (str(i + 1), t)) for i, t in enumerate(values)][:12]
    m = S.margin
    side = 3.3
    span = W - 2 * m - side - 0.55
    top, bot = y0 + 0.55, H - 1.42 - (0.34 if axis else 0)
    n = len(vals)
    cw = span / n
    bw = cw * 0.8
    big = float(vals[0][1])
    fs = rc._fit(S, [f"{float(v):,.0f}" for _, v in vals], cw + 0.12, 12, 24, "numeral")
    ls = rc._fit(S, [q for q, _ in vals], cw + 0.1, 11, 15, "strong")
    ys = []
    for i, (lab, v) in enumerate(vals):
        x = m + i * cw
        nxt = float(vals[i + 1][1]) if i + 1 < n else 0.0
        a, b = (bot - top) * float(v) / big, (bot - top) * nxt / big
        if i + 1 == n:                                       # the last one is what the search ends on
            a = b = max(a, 0.05)
        if a - b > 0.015:
            sd.card(s, S, x, bot - a, bw, a - b, fill=soft, radius=0, shadow=False).name = "Bar_dropped"
        c = sd.card(s, S, x, bot - max(b, 0.05), bw, max(b, 0.05), fill=slot, radius=0, shadow=False)
        if i == 0:
            c.name = f"Infographic_narrowing_{S.type_name}"
        ys.append(bot - a)
        sd.text(s, S, x - 0.12, bot - a - fs / 72 * 1.35, bw + 0.24, fs / 72 * 1.3, f"{float(v):,.0f}", size=fs, role="numeral",
                color=S.ink, align=CENTER, line=0.95)
        sd.text(s, S, x - 0.12, bot + 0.05, bw + 0.24, 0.34, lab, size=ls, role="strong", color=S.muted, align=CENTER)
    lx = m + cw * max(2, round(n * 0.42))                    # the key stands in the empty corner over the short bars
    for k, (f, t) in enumerate(((slot, legend[0]), (soft, legend[1]))):
        y = y0 + 0.2 + k * 0.42
        sd.card(s, S, lx, y + 0.06, 0.24, 0.24, fill=f, radius=0, shadow=False).name = "Legend"
        sd.text(s, S, lx + 0.32, y, m + span - lx - 0.32, 0.36, t, size=14, color=S.ink, anchor=MID)
    if axis:
        sd.text(s, S, m, bot + 0.4, span, 0.32, axis, size=12, color=S.muted)
    x, y = W - m - side, y0 + 0.05
    lh = rc._tall(S, lead[1], side, 17, "strong")
    ih = rc._tall(S, insight, side - 0.2, 14, "strong") + 0.16 if insight else 0
    room = H - 1.0 - y - lh - 0.17 - (1.42 if facts else 0) - (ih + 0.1 if insight else 0)      # the figure takes what the words leave
    size = max(34.0, min(rc._fit(S, [lead[0]], side, 48, 118, "numeral"), room * 72 / 1.15))
    sd.text(s, S, x, y, side, size / 72 * 1.15, lead[0], size=size, role="numeral", color=S.accent_text(), line=0.92)
    y += size / 72 * 1.15 + 0.05
    sd.text(s, S, x, y, side, lh, lead[1], size=17, role="strong", color=S.ink, line=1.12)
    y += lh + 0.12
    if facts:
        fw = side / len(facts[:2])
        sd.card(s, S, x, y, side, 0.02, fill=S.ink, radius=0, shadow=False)
        z = rc._fit(S, [f[0] for f in facts[:2]], fw - 0.1, 18, 32, "numeral")
        for k, f in enumerate(facts[:2]):
            sd.text(s, S, x + k * fw, y + 0.1, fw, 0.6, f[0], size=z, role="numeral", color=S.ink, line=0.95)
            sd.text(s, S, x + k * fw, y + 0.68, fw - 0.04, 0.75, f[1], size=12, color=S.muted, line=1.1)
        y += 1.42
    if insight:
        panel = _contrast_slot(S)
        sd.card(s, S, x, H - 1.0 - ih, side, ih, fill=panel, radius=min(0.1, S.radius), shadow=False)
        sd.text(s, S, x + 0.1, H - 1.0 - ih, side - 0.2, ih, insight, size=14, role="strong", color=S.on(panel), anchor=MID, line=1.1)
    return d.finish(s, notes, source)


def _flow_line(d, s, y0, c, slot, exit_label):
    """One flowchart alone runs across the whole slide: the loop goes over the top, the exit drops out below."""
    S = d.S
    st, n = list(c["steps"]), len(c["steps"])
    m, full = S.margin, W - 2 * S.margin
    top, bot = y0 + 0.2, H - 1.05
    fig, note = c.get("figure"), c.get("note", "")
    loop = c.get("back") is not None
    sd.text(s, S, m, top - 0.05, full, 0.5, c["name"], size=22, role="strong", color=S.ink)
    gap = 0.5
    bw = (full - gap * (n - 1)) / n
    bh = 1.2 if loop else 1.35
    y = top + (1.25 if loop else 0.85)
    size = min(24.0, max(13.0, min(rc._fit(S, [q for q in t.split()], bw - 0.5, 13, 24, "strong") for t in st)))
    while size > 13 and any(rc._tall(S, t, bw - 0.45, size, "strong", 1.1) > bh - 0.1 for t in st):
        size -= 1
    for k, t in enumerate(st):
        x = m + k * (bw + gap)
        test = t.rstrip().endswith(("?", "؟"))
        fill = _contrast_slot(S) if test else slot
        if test:
            q = h.freeform(s, [(x, y + bh / 2), (x + 0.3, y), (x + bw - 0.3, y), (x + bw, y + bh / 2), (x + bw - 0.3, y + bh), (x + 0.3, y + bh)], f=fill)
        else:
            q = sd.card(s, S, x, y, bw, bh, fill=fill, radius=min(0.12, S.radius), shadow=False)
        q.name = f"Infographic_flow_line_{S.type_name}" if k == 0 else "Infographic_step"
        sd.text(s, S, x + 0.2, y, bw - 0.4, bh, t, size=size, role="strong", color=S.on(fill), align=CENTER, anchor=MID, line=1.05)
        if k:
            _path(s, [(x - gap, y + bh / 2), (x - 0.03, y + bh / 2)], S.ink)
    if loop:
        xa, xb = m + (n - 1) * (bw + gap) + bw / 2, m + c["back"] * (bw + gap) + bw / 2
        _path(s, [(xa, y), (xa, y - 0.45), (xb, y - 0.45), (xb, y - 0.03)], S.ink)
    ex = c.get("exit")
    low = y + bh + 0.2
    if ex is not None:
        x = m + ex * (bw + gap) + bw / 2
        _path(s, [(x, y + bh), (x, y + bh + 0.6)], S.ink)
        sd.text(s, S, x - 0.74, y + bh + 0.62, 1.48, 0.36, exit_label, size=rc._fit(S, [exit_label], 1.48, 11, 15, "strong"), role="strong", color=S.ink, align=CENTER)
    left, right = m, W - m                                   # figure and note stand beside the exit, on its roomier side
    if ex is not None:
        if x - m > W - m - x:
            right = x - 0.75
        else:
            left = x + 0.75
    room = bot - low
    if fig:
        z = rc._fit(S, [fig], 3.6, 32, min(72, room * 46) if right - left > 8 or not note else 40, "numeral")
        fw = min(3.8, rc._wide(S, fig, z, "numeral") + 0.35)
        sd.text(s, S, left, low, fw, room, fig, size=z, role="numeral", color=S.accent_text(), line=0.95, anchor=MID)
        left += fw + 0.1
        if c.get("figure_label"):
            lw = min(2.2 if right - left > 4.5 else 1.5, right - left)
            sd.text(s, S, left, low, lw, room, c["figure_label"], size=16, role="strong", color=S.ink, anchor=MID, line=1.1)
            left += lw + 0.2
    if note:
        z = next((q for q in (18, 17, 16, 15, 14, 13) if rc._tall(S, note, right - left, q) <= room), 12)
        sd.text(s, S, left, low, right - left, room, note, size=z, color=S.ink, line=1.2, anchor=MID)


def flows(d, kicker: str, title: str, emphasis: str, charts: Sequence, lead: int = -1, exit_label: str = "", source: str = "",
          notes: str = ""):
    """1-3 small flowcharts side by side, one of them in the spotlight (lead). charts: dicts with name, steps (2-5 words
    or short phrases; a step ending in "?" is drawn as a test), back (index the last step returns to, None for no loop),
    exit (index of the step the flow leaves from), figure and figure_label (optional), note."""
    S = d.S
    s, y0 = _head(d, kicker, title, emphasis)
    slot = rc._field(d)
    charts = [dict(c) for c in charts][:3]
    n = len(charts)
    if n == 1:
        _flow_line(d, s, y0, charts[0], slot, exit_label or d.L("exit"))
        return d.finish(s, notes, source)
    lead = lead % n
    m, top, bot = S.margin, y0 + 0.12, H - 1.05
    cw = (W - 2 * m) / n
    nmax = max(len(c["steps"]) for c in charts)
    code = S.fonts.get("code", S.fonts["strong"])
    for i, c in enumerate(charts):
        x, hot = m + i * cw, i == lead and n > 1
        T = rc._on_field(S, slot) if hot else S
        ink = T.ink if hot else S.ink
        if hot:
            p = sd.card(s, S, x, top, cw - 0.14, bot - top, fill=slot, shadow=False)
            p.name = f"Infographic_flows_{S.type_name}"
        px, pw = x + 0.22, cw - 0.58
        nh_ = 0.52
        techy = re.fullmatch(r"[\w\-<>()+=;.*&! ]+", c["name"]) and c.get("code", False)
        sd.text(s, T, px, top + 0.1, pw, nh_, c["name"], size=rc._fit(S, [q["name"] for q in charts], pw, 16, 25, "title"),
                role="code" if techy and "code" in S.fonts else "strong", color=ink, bold=bool(techy))
        note_h = rc._tall(S, c.get("note", ""), pw, 14) if c.get("note") else 0
        st = list(c["steps"])
        a, b = top + 1.05, bot - note_h - 0.25
        bh = min(0.55 if n > 2 else 0.68, (b - a) / (nmax + (nmax - 1) * 0.55))
        gap = min(1.05, (b - a - len(st) * bh) / max(1, len(st) - 1))
        fig = c.get("figure")
        nw = min(2.4 if n > 2 else 3.3, pw - 0.55 - (1.35 if fig else 0.75))   # box width: room for the loop on the left, the figure on the right
        bx = px + 0.5 if fig or c.get("exit") is not None else px + (pw - nw) / 2      # alone, the chart stands in the middle
        cx = bx + nw / 2
        ys = [a + k * (bh + gap) for k in range(len(st))]
        size = rc._fit(S, [q.rstrip("?") for ch in charts for q in ch["steps"]], nw - 0.35, 11, 17 if n > 2 else 21, "strong")
        h.shape(s, MSO_SHAPE.OVAL, cx - 0.08, a - 0.4, 0.16, 0.16, f=ink).name = "Flow_start"      # the chart starts here, not at its name
        _path(s, [(cx, a - 0.26), (cx, a - 0.03)], ink)
        for k in range(len(st) - 1):
            _path(s, [(cx, ys[k] + bh), (cx, ys[k + 1] - 0.03)], ink)
        if c.get("back") is not None:
            lx = bx - 0.4
            y1, y2 = ys[-1] + bh / 2, ys[c["back"]] + bh / 2
            _path(s, [(bx, y1), (lx, y1), (lx, y2), (bx - 0.03, y2)], ink)
        ex = c.get("exit")
        if ex is not None:
            e = ys[ex] + bh / 2
            _path(s, [(bx + nw, e), (bx + nw + 0.42, e)], ink)
            sd.text(s, T, bx + nw + 0.42, e - 0.17, max(0.6, px + pw - bx - nw - 0.4), 0.34, exit_label or d.L("exit"), size=13, color=ink, anchor=MID)
        for k, t in enumerate(st):
            test = t.rstrip().endswith(("?", "؟"))
            fill = (T.ink if hot else _contrast_slot(S)) if test else (_soft_slot(S, slot) if hot else slot)
            if test:
                q = h.freeform(s, [(bx, ys[k] + bh / 2), (bx + 0.2, ys[k]), (bx + nw - 0.2, ys[k]), (bx + nw, ys[k] + bh / 2),
                                   (bx + nw - 0.2, ys[k] + bh), (bx + 0.2, ys[k] + bh)], f=fill)
                q.name = "Infographic_test"
            else:
                sd.card(s, S, bx, ys[k], nw, bh, fill=fill, radius=0.08, shadow=False).name = "Infographic_step"
            sd.text(s, S, bx, ys[k], nw, bh, t, size=size, role="strong", color=S.on(fill), align=CENTER, anchor=MID, line=1.0)
        if fig:
            free = [k for k in range(len(st)) if k != ex] or [0]
            fy = ys[free[-1] if ex == 0 or len(st) > 2 else free[0]]
            fx = bx + nw + 0.18
            fw = px + pw - fx + 0.12
            z = rc._fit(S, [fig], fw, 22, 40, "numeral")
            fy = min(max(top + 0.75, fy + bh / 2 - 0.55), b - 1.15)
            if ex is not None and abs(fy + 0.5 - (ys[ex] + bh / 2)) < 0.75:
                fy = ys[ex] + bh / 2 + 0.25 if ys[ex] < (a + b) / 2 else ys[ex] + bh / 2 - 1.45
            lab = c.get("figure_label", "")
            fh = rc._tall(S, lab, fw, 12, "strong", 1.0)
            fy = min(fy, bot - note_h - 0.8 - fh)
            if ex is not None and fy + 0.68 > ys[ex] + bh / 2:      # below the exit: its label keeps its own line
                z = max(18.0, min(z, (fy + 0.68 - ys[ex] - bh / 2 - 0.2) * 60))
            sd.text(s, T, fx, fy + 0.68 - z / 72 * 1.2, fw, z / 72 * 1.2, fig, size=z, role="numeral", color=ink, line=0.95)
            sd.text(s, T, fx, fy + 0.68, fw, fh, lab, size=12, role="strong", color=ink, line=1.0)
        if c.get("note"):
            sd.text(s, T, px, bot - note_h - 0.08, pw, note_h, c["note"], size=14, color=ink if hot else S.muted, line=1.15)
    return d.finish(s, notes, source)


@rc._moment
def states(d, kicker: str, title: str, emphasis: str, steps: Sequence, capacity: int = 0, phases: Sequence = (), lead: Optional[int] = None,
           source: str = "", notes: str = ""):
    """The same container after every operation. steps (3-8): (operation, contents from the bottom up, state line), e.g.
    ("push('K')", "EK", "top = 2"); capacity: how many fit; phases: (first step, last step, what happens there); lead: the
    step to point at (the fullest one by default)."""
    S = d.S
    steps = [tuple(t) for t in steps][:8]
    n = len(steps)
    cap = max(capacity, max(len(t[1]) for t in steps), 1)
    s, y0 = _head(d, kicker, title, emphasis)
    slot = rc._field(d)
    m = S.margin
    cw = (W - 2 * m) / n
    base = H - 1.05 - 1.05
    top = y0 + 0.2 + (0.85 if phases else 0)
    ph = min(0.95, (base - top) / cap)
    lead = max(range(n), key=lambda i: len(steps[i][1])) if lead is None else lead
    values = []
    for t in steps:
        values += [v for v in t[1] if v not in values]
    fills = [f for f in rc._fills(d, 6)]
    tone = {v: fills[i % len(fills)] for i, v in enumerate(values)}
    c = sd.card(s, S, m - 0.1, base, W - 2 * m + 0.2, 0.09, fill=_contrast_slot(S), radius=0, shadow=False)
    c.name = f"Infographic_states_{S.type_name}"
    op = rc._fit(S, [t[0] for t in steps], cw, 11, 16, "body")
    code = "code" if "code" in S.fonts and any("(" in t[0] for t in steps) and not sd.is_arabic(*[t[0] for t in steps]) else "strong"
    if code == "code":
        op = min(op, (cw - 0.05) * 72 / (max(len(t[0]) for t in steps) * 0.64))
    st = rc._fit(S, [t[2] for t in steps if len(t) > 2] or [""], cw, 12, 22, "numeral")
    for i, t in enumerate(steps):
        x, w = m + i * cw + 0.08, cw - 0.16
        for k in range(cap):
            y = base - (k + 1) * ph + 0.06
            if k < len(t[1]):
                v = t[1][k]
                b = sd.card(s, S, x, y, w, ph - 0.08, fill=tone[v], radius=0.06, shadow=False)
                b.name = "Infographic_cell"
                sd.text(s, S, x, y, w, ph - 0.08, str(v), size=rc._fit(S, [str(q) for q in values], w - 0.1, 12, 26, "strong"), role="strong",
                        color=S.on(tone[v]), align=CENTER, anchor=MID, line=1.0)
            else:
                b = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, ph - 0.08, ln=S.muted, lw=1, dash="dash", radius=0.06)
                b.name = "Empty_cell"
        sd.text(s, S, x - 0.1, base + 0.18, cw + 0.04, 0.36, t[0], size=op, role=code, color=S.ink, align=CENTER, bold=code == "code")
        if len(t) > 2:
            sd.text(s, S, x - 0.1, base + 0.54, cw + 0.04, 0.42, t[2], size=st, role="numeral",
                    color=S.accent_text() if i == lead else S.ink, align=CENTER)
    for a, z, txt in phases:
        xa, xb = m + a * cw + 0.08, m + (z + 1) * cw - 0.1
        sd.text(s, S, xa, y0 + 0.08, xb - xa, 0.42, txt, size=rc._fit(S, [p[2] for p in phases], xb - xa, 13, 20, "strong"), role="strong", color=S.ink)
        _arrow(s, xa, y0 + 0.68, xb, y0 + 0.68, slot, 0.07, 0.24)
    return d.finish(s, notes, source)


@rc._moment
def tree(d, kicker: str, title: str, emphasis: str, root, orders: Sequence = (), lead: str = "", empty: bool = False, insight: str = "",
         source: str = "", notes: str = ""):
    """Nodes and branches. root: (label, [children]) with None for an empty branch, a leaf may be just its label; orders:
    up to 3 (name, rule, [labels in reading order]) drawn as rows of beads; lead: the label to colour (the root by
    default); empty: mark the empty branches."""
    S = d.S
    s, y0 = _head(d, kicker, title, emphasis)
    slot = rc._field(d)
    node = lambda t: (str(t[0]), list(t[1]) if len(t) > 1 else []) if isinstance(t, (tuple, list)) else (str(t), [])
    out, edges, stubs = [], [], []
    leaf = [0.0]

    def place(t, depth):
        name, kids = node(t)
        i = len(out)
        out.append([name, 0.0, depth])
        if not kids:
            out[i][1] = leaf[0]
            leaf[0] += 1
            return i
        xs = []
        for side, k in enumerate(kids):
            if k is None:
                xs.append(leaf[0])
                stubs.append((i, leaf[0], depth + 1))
                leaf[0] += 1
            else:
                j = place(k, depth + 1)
                edges.append((i, j))
                xs.append(out[j][1])
        out[i][1] = sum(xs) / len(xs)
        return i
    place(root, 0)
    m, top, bot = S.margin, y0 + 0.2, H - 1.1 - (0.55 if insight else 0)
    tw = 5.9 if orders else W - 2 * m
    wide = max(1.0, leaf[0])
    deep = max(q[2] for q in out) + 1
    if deep == 1:
        raise ValueError("tree needs at least one branch")
    long = max(len(q[0]) for q in out) > 4                 # words sit in boxes, short values in discs
    r = min(0.62, tw / wide * 0.46, (bot - top) / deep * 0.36)
    bw = min(tw / wide * 0.92, 2.6) if long else 2 * r
    px = lambda u: m + bw / 2 + (tw - bw) * (u / (wide - 1) if wide > 1 else 0.5)
    if d.rtl:                                              # left stays left: the finished slide is mirrored
        flip = px
        px = lambda u: 2 * m + tw - flip(u)
    py = lambda dep: top + r + (bot - top - 2 * r) * dep / (deep - 1)
    lead = lead or out[0][0]
    tone = _contrast_slot(S)
    for a, b in edges:
        h.connector(s, px(out[a][1]), py(out[a][2]), px(out[b][1]), py(out[b][2]), c=S.ink, w=3)
    if empty:
        for a, u, dep in stubs:
            xa, ya = px(out[a][1]), py(out[a][2])
            xb, yb = xa + (px(u) - xa) * 0.5, ya + min(r + 0.4, (bot - top) / deep * 0.5)
            yb = min(yb, bot + 0.02)
            h.connector(s, xa, ya, xb, yb, c=S.muted, w=1.5)
            sd.card(s, S, xb - 0.09, yb, 0.18, 0.08, fill=tone, radius=0, shadow=False).name = "Empty_branch"
    fs = rc._fit(S, [q[0] for q in out], bw - (0.1 if long else 0.02), 11, 17 if long else 26, "strong" if long else "numeral")
    for i, (name, u, dep) in enumerate(out):
        f = slot if name == lead else tone
        o = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE if long else MSO_SHAPE.OVAL, px(u) - bw / 2, py(dep) - r, bw, 2 * r, f=f, radius=0.1 if long else None)
        o.name = f"Infographic_tree_{S.type_name}" if i == 0 else "Infographic_node"
        sd.text(s, S, px(u) - bw / 2 - 0.1, py(dep) - r, bw + 0.2, 2 * r, name, size=fs, role="strong" if long else "numeral", color=S.on(f), align=CENTER, anchor=MID,
                line=1.0)
    if orders:
        x = m + tw + 0.7
        w = W - m - x
        rows = [tuple(o) for o in orders][:3]
        rh = (bot - top) / len(rows)
        for k, (name, rule, seq) in enumerate(rows):
            y = top + k * rh
            sd.text(s, S, x, y, w * 0.45, 0.42, name, size=20, role="strong", color=S.ink)
            sd.text(s, S, x + w * 0.42, y + 0.04, w * 0.58, 0.36, rule, size=14, color=S.muted, align=PP_ALIGN.RIGHT)
            bp = w / len(seq)
            br = min(0.38, bp * 0.44, (rh - 0.55) / 2)
            cy = y + 0.5 + br + 0.02
            sd.card(s, S, x + bp / 2, cy - 0.03, w - bp, 0.06, fill=_soft_slot(S, slot), radius=0, shadow=False)
            z = rc._fit(S, [str(v) for v in seq], 2 * br + 0.05, 10.5, 18, "numeral")
            for j, v in enumerate(seq):
                cx = x + bp * (j + 0.5)
                f = slot if str(v) == lead else tone
                h.shape(s, MSO_SHAPE.OVAL, cx - br, cy - br, 2 * br, 2 * br, f=f).name = "Infographic_bead"
                sd.text(s, S, cx - br - 0.1, cy - br, 2 * br + 0.2, 2 * br, str(v), size=z, role="numeral", color=S.on(f), align=CENTER, anchor=MID, line=1.0)
    if insight:
        sd.text(s, S, m, H - 1.55, W - 2 * m, 0.42, insight, size=17, role="strong", color=S.ink, anchor=MID)
    return d.finish(s, notes, source)


_TOKENS = re.compile(r"(?P<comment>//.*|#(?!include|define|if|end).*|/\*.*?\*/|--\s.*)|(?P<string>\"[^\"]*\"|'[^']*')|(?P<word>\b(?:if|else|elif|for|while|do|"
                     r"switch|case|return|break|continue|def|class|import|from|include|using|namespace|public|private|const|new|int|"
                     r"float|double|char|bool|void|string|var|let|function|try|except|catch|throw|in|not|and|or|None|True|False|"
                     r"true|false|null|SELECT|FROM|WHERE|JOIN|ON|GROUP|ORDER|BY|INSERT|UPDATE|DELETE|CREATE|TABLE)\b)")


def _code_lines(S, tf, lines, size, ink, font, tones=None, line=1.2):
    """Lines of code in the deck's code face, one paragraph each: keywords bold, strings and comments toned."""
    tones = tones or {}
    for i, t in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        h.line_spacing(p, line)
        pos = 0
        t = t.replace("\t", "    ")
        for q in list(_TOKENS.finditer(t)) + [None]:
            a, b = q.span() if q else (len(t), len(t))
            if a > pos:
                h.run(p, t[pos:a].replace(" ", "\u00a0"), ink, size=size, font=font)
            if q:
                kind = q.lastgroup
                h.run(p, t[a:b].replace(" ", "\u00a0"), tones.get(kind, ink), size=size, font=font, bold=kind == "word")
            pos = b
        if not t:
            h.run(p, "\u00a0", ink, size=size, font=font)


def code(d, kicker: str, title: str, emphasis: str, lines, marks: Sequence, output: str = "", name: str = "", source: str = "",
         notes: str = ""):
    """Real code with the lines that matter explained beside it. lines: the code (a string or a list, up to 16 lines);
    marks (1-4): (line number or (first, last), heading, explanation), top to bottom; output: what it prints; name: the
    file name on the tab."""
    S = d.S
    lines = lines.strip("\n").split("\n") if isinstance(lines, str) else list(lines)
    if len(lines) > 16:
        raise ValueError(f"{len(lines)} lines of code: show the 16 or fewer that the title is about")
    s, y0 = _head(d, kicker, title, emphasis)
    slot = rc._field(d)
    m, top, bot = S.margin, y0 + 0.15, H - 1.05
    pw = 7.2
    panel = _contrast_slot(S)
    ink = S.on(panel)
    font = S.fonts.get("code", S.fonts["label"])
    c = sd.card(s, S, m, top, pw, bot - top, fill=panel, radius=min(0.14, S.radius), shadow=False)
    c.name = f"Infographic_code_{S.type_name}"
    bar = 0.44 if name else 0.16
    if name:
        sd.text(s, S, m + 0.25, top + 0.05, pw - 0.5, 0.36, name, size=12, role="code" if "code" in S.fonts else "body", color=ink, anchor=MID).name = "Code_name"
    oh = 0.38 + 0.27 * (output.count("\n") + 1) if output else 0
    x, y, hgt = m + 0.72, top + bar, bot - top - bar - 0.16 - oh
    longest = max(len(t.replace("\t", "    ")) for t in lines)
    size = max(9.5, min(18.0, (pw - 0.95) * 72 / (longest * 0.605), hgt * 72 / (len(lines) * 1.45)))
    lh = min(size * 1.75 / 72, hgt / len(lines))
    marks = [((q[0], q[0]) if isinstance(q[0], int) else tuple(q[0]), q[1], q[2] if len(q) > 2 else "") for q in marks][:4]
    tones = {}
    good = [k for k in ("accent1", "accent2", "accent3", "accent5", "accent6") if S.contrast(k, panel) >= 4.5]
    if good:
        tones["string"] = good[0]
        tones["comment"] = good[-1] if len(good) > 1 else ink
    at = (lambda u, wide: 2 * m + pw - u - wide) if d.rtl else (lambda u, wide: u)      # numbers stay left of the code when mirrored
    show = S._dist(S.palette[slot], S.palette[panel]) > 80
    band = slot if show else _soft_slot(S, panel)
    for (a, b), _, _ in marks:
        q = sd.card(s, S, m, y + (a - 1) * lh, pw, (b - a + 1) * lh, fill=band, radius=0, shadow=False)
        q.name = "Code_mark"
    marked = {k for (a, b), _, _ in marks for k in range(a, b + 1)}
    for i, t in enumerate(lines):                          # one box per line: the marks and the words always line up
        on = S.on(band) if i + 1 in marked else ink
        n = h.textbox(s, at(m + 0.12, 0.5), y + i * lh, 0.5, lh, MID)
        n.paragraphs[0].alignment = PP_ALIGN.RIGHT
        h.run(n.paragraphs[0], str(i + 1), on, size=max(9.5, size * 0.72), font=font)
        tf = h.textbox(s, at(x, pw - 0.8), y + i * lh, pw - 0.8, lh, MID)
        _code_lines(S, tf, [t], size, on, font, None if i + 1 in marked else tones, line=1.0)
    for sp in s.shapes:
        if sp.has_text_frame and sp.text_frame.text.strip() and sp.left >= h.Inches(m) - 1 and sp.left < h.Inches(m + pw) \
                and sp.top >= h.Inches(top) - 1 and not sp.name.startswith("Infographic"):
            sp.name = "Code_line"                          # keeps its left edge in right-to-left decks
    if output:
        oy = bot - oh - 0.02
        sd.card(s, S, m + 0.2, oy - 0.02, pw - 0.4, 0.014, fill=ink, radius=0, shadow=False)
        tf = h.textbox(s, m + 0.2, oy + 0.04, pw - 0.4, oh - 0.08, MID)
        _code_lines(S, tf, [("> " if i == 0 else "  ") + t for i, t in enumerate(output.split("\n"))], 14, ink, font, line=1.1)
        s.shapes[-1].name = "Code_line"
    nx, nw = m + pw + 0.75, W - m - (m + pw + 0.75)
    n = len(marks)
    rh = (bot - top) / n
    hs = rc._fit(S, [q[1] for q in marks], nw, 15, 22, "strong")
    body = next((z for z in (16, 15, 14, 13) if all(hs / 72 * 1.4 + rc._tall(S, q[2], nw, z) <= rh - 0.1 for q in marks)), 12)
    want = [y + ((a + b) / 2 - 0.5) * lh for (a, b), _, _ in marks]
    need = [hs / 72 * 1.4 + (rc._tall(S, q[2], nw, body) if q[2] else 0) for q in marks]
    ty = []
    for k in range(n):                                     # beside its line when there is room, never on a neighbour
        ty.append(max(want[k] - hs / 72 * 0.7, ty[-1] + need[k - 1] + 0.22 if k else top))
    over = ty[-1] + need[-1] - bot
    for k in reversed(range(n)):
        if over > 0:
            ty[k] = min(ty[k], (ty[k + 1] - 0.22 if k + 1 < n else bot) - need[k])
    for k, ((a, b), head_, txt) in enumerate(marks):
        my = ty[k] + hs / 72 * 0.7
        line = S.ink if not show else (slot if S.contrast(slot, S.bg) > 1.8 else S.ink)
        mid = m + pw + 0.2 + 0.09 * k
        pts = [(m + pw, want[k]), (mid, want[k]), (mid, my), (nx - 0.08, my)]
        h.freeform(s, pts, ln=line, lw=2, closed=False).name = "Code_leader"
        sd.text(s, S, nx, ty[k], nw, hs / 72 * 1.4, head_, size=hs, role="strong", color=S.ink)
        if txt:
            sd.text(s, S, nx, ty[k] + hs / 72 * 1.4, nw, rc._tall(S, txt, nw, body), txt, size=body, color=S.muted, line=1.18)
    return d.finish(s, notes, source)


rc.fx.guard(sys.modules[__name__])
