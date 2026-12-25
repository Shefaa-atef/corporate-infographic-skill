"""Layouts in which the topic's own object carries the slide: it stands across a colour split, breaks out of its card, stands on
the figures or runs over several cells, and the information hangs on it.

The recipes choose these by themselves when the slide has a cut-out (picture=, or the deck's kit, see kit.py); nobody has to
call them. Each takes the deck first and returns the finished slide or draws on the one it is given.
"""
from __future__ import annotations

import math
import os
import re
import sys
from typing import Optional, Sequence

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import kit as _kit  # noqa: E402
import pptx_helpers as h  # noqa: E402
import recipes as rc  # noqa: E402
import style_dna as sd  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402
from style_dna import H, W  # noqa: E402

MID, TOP, BOT = MSO_ANCHOR.MIDDLE, MSO_ANCHOR.TOP, MSO_ANCHOR.BOTTOM


def aspect(path: str) -> float:
    from PIL import Image
    with Image.open(path) as im:
        return im.width / max(1, im.height)


def is_cut(S, path: str) -> bool:
    """A person or arm that ends in a straight cut: it has to stand on an edge, never float."""
    kit = getattr(S, "kit", None)
    own = next((i for i in kit.items if os.path.abspath(i["path"]) == os.path.abspath(path)), None) if kit else None
    if own is not None:
        return bool(own.get("cut"))
    import numpy as np
    from PIL import Image
    with Image.open(path) as im:
        a = np.asarray(im.convert("RGBA").getchannel("A")) > 128
    return bool(a[-3:].any(axis=0).mean() > 0.06)               # it runs out of its own picture at the bottom


def edge_of(path: str, box, lo: float, hi: float, side: str = "top") -> float:
    """Where the object itself begins between two lines of the slide (inches): words may use the empty corners of its picture.
    side "top": its highest point between x = lo and hi; "right" / "left": its outermost point between y = lo and hi."""
    import numpy as np
    from PIL import Image
    x, y, w, hgt = box
    with Image.open(path) as im:
        im = im.convert("RGBA").getchannel("A")
        im.thumbnail((400, 400))
        a = np.asarray(im) > 60
    rows, cols = a.shape
    if side == "top":
        c0, c1 = (int(max(0, min(cols, (v - x) / w * cols))) for v in (lo, hi))
        hit = np.nonzero(a[:, c0:c1].any(axis=1))[0] if c1 > c0 else []
        return y + hgt * hit[0] / rows if len(hit) else y + hgt
    r0, r1 = (int(max(0, min(rows, (v - y) / hgt * rows))) for v in (lo, hi))
    hit = np.nonzero(a[r0:r1].any(axis=0))[0] if r1 > r0 else []
    if not len(hit):
        return x + w / 2
    return x + w * (hit[-1] + 1 if side == "right" else hit[0]) / cols


def dot(s, S, x, y, fill, ring=None, r=0.075):
    """A small node with a thin ring around it: the end of a callout."""
    if ring:
        o = h.shape(s, MSO_SHAPE.OVAL, x - r * 2.1, y - r * 2.1, r * 4.2, r * 4.2, f=S.bg if isinstance(S.bg, str) else "lt1", ln=ring, lw=1)
        o.name = "Marker"
        h.describe_shape(o, None)
    c = h.shape(s, MSO_SHAPE.OVAL, x - r, y - r, 2 * r, 2 * r, f=fill)
    c.name = "Marker"
    h.describe_shape(c, None)


def arc(s, S, cx, cy, rx, ry, a0, a1, c, lw=1.0, steps=48):
    pts = [(cx + rx * math.cos(math.radians(a0 + (a1 - a0) * i / steps)), cy + ry * math.sin(math.radians(a0 + (a1 - a0) * i / steps))) for i in range(steps + 1)]
    a = h.freeform(s, pts, ln=c, lw=lw, closed=False)
    a.name = "Orbit"
    h.describe_shape(a, None)
    return a


def leaf(S) -> str:
    """A sheet lying on the page: white on a light or strongly coloured page, one step lighter than a dark one. Words on it take
    _on_leaf(S)."""
    page = S.__dict__.get("_ground") or (S.bg if isinstance(S.bg, str) else "lt1")
    if S._lum(S.palette[page]) > 0.08:
        return "lt1"
    return next((c for c in ("dk2", "accent3", "accent4") if S.contrast("lt1", c) >= 5 and S._dist(S.palette[c], S.palette[page]) > 14), page)


def _on_leaf(S):
    """The style for words on a leaf: on a coloured page its white sheets need the dark ink back."""
    fill = leaf(S)
    return rc._on_field(S, fill) if S.__dict__.get("_ground") or isinstance(S.ink, str) and S.contrast(S.ink, fill) < 4.5 else S


def lead_of(points, center):
    """The figure that leads the slide: center, else the first point that brings its own. The other points stay points."""
    pts = [tuple(p) for p in points]
    if center:
        return (str(center[0]), str(center[1]), ""), pts
    k = next((i for i, p in enumerate(pts) if len(p) > 2 and p[2]), None)
    if k is None or len(pts) < 4:
        return None, pts
    p = pts.pop(k)
    rest = re.sub(rf"^\s*{re.escape(str(p[2]))}\s*[,:]?\s*", "", str(p[1] or ""))       # the figure is not said twice
    return (str(p[2]), str(p[0]), rest), pts


def claim(title: str, emphasis: str) -> str:
    """Title and emphasis as one sentence, to be broken where it reads best."""
    return f"{title} {emphasis}".strip() if emphasis and emphasis not in title else title


def flow(s, S, x, y, w, hgt, parts, align=None, anchor=TOP):
    """Several paragraphs of different sizes in one text box, so nothing drifts apart when a font runs wider or the words are
    edited. parts: (text, size, role, colour, line spacing)."""
    tf = h.textbox(s, x, y, w, hgt, anchor)
    parts = [q for q in parts if q[0]]
    for i, (t, size, role, color, line) in enumerate(parts):
        par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align is not None:
            par.alignment = align
        h.line_spacing(par, line)
        if i:
            h.para_spacing(par, before_pt=2)
        bold = S.type_name == "brand" and role in ("strong", "numeral", "title") or role == "numeral" and S.fonts[role] == S.fonts.get("arabic")
        sd.srun(S, par, sd._glue(str(t)), color, size=size, font=S.fonts[role], bold=bold)
    return tf


def _figure(p) -> str:
    """A point's figure, unless its own sentence starts with it ("280 km" / "280 km on one charge"): then it is not said twice."""
    fig = str(p[2]).strip() if len(p) > 2 and p[2] else ""
    return "" if fig and len(p) > 1 and str(p[1] or "").strip().lower().startswith(fig.lower()) else fig


def callout(s, S, x, y, w, p, hs, bs, color=None, muted=None, align=None):
    """A point as text only: its figure (if it has one), head and body, centred on y."""
    fig = _figure(p)
    need = tall(S, p, w, hs, bs)
    flow(s, S, x, y - need / 2, w, need, [(fig, hs * 1.35, "numeral", color or S.accent_text(), 0.95), (p[0], hs, "strong", color or S.ink, 1.05),
                                          (p[1] if len(p) > 1 else "", bs, "body", muted or S.muted, 1.2)], align=align, anchor=MID)


def tall(S, p, w, hs, bs) -> float:
    fig = _figure(p)
    return (hs * 1.35 / 72 * 1.22 + 0.02 if fig else 0) + rc._tall(S, p[0], w, hs, "strong", 1.05) - 0.06 + (rc._tall(S, p[1], w, bs, line=1.2) if len(p) > 1 and p[1] else 0)


SIZES = ((19, 15), (18, 14.5), (17, 14), (16, 13.5), (15.5, 13), (15, 12.5), (14, 12), (13, 11.5))


def sizes(S, pts, widths, room) -> tuple:
    """(head, body) type sizes at which every point fits its height."""
    return next(((a, b) for a, b in SIZES if all(tall(S, p, w, a, b) <= room for p, w in zip(pts, widths))), SIZES[-1])


# ------------------------------------------------------------------------------------------- one object, 3-6 points
def split(d, kicker, title, emphasis, points, path, center=None, source="", notes="", credit="", screen=()):
    """The object stands across the edge of a colour field. Left the claim and the lead figure in display size, right the points on
    an arc around the object."""
    S = d.S
    slot = rc._field(d)
    F = rc._on_field(S, slot)
    s = d.slide(background="flat", title=title)
    ar = aspect(path)
    cut, path = is_cut(S, path), _kit.facing(S, path)
    wide = ar > 1.15
    sx = 5.7
    c = sd.card(s, S, 0, 0, sx, H, fill=slot, radius=0, shadow=False)
    c.name = f"Infographic_object_split_{S.type_name}"
    lead, pts = lead_of(points, center)
    pts = pts[:6]
    n = len(pts)
    ow = min(5.8, 4.4 * ar) if wide else min(4.9 if cut else 3.6, (5.6 if cut else 5.75) * ar)
    oh = ow / ar
    cx = sx + (0.75 if wide else 0.35)
    base = H if cut else H - (1.0 if wide else 0.62)
    if wide and not cut:                                    # a wide object sits lower than the middle, not on the floor
        base = min(H - 0.75, 4.35 + oh / 2)
    left = cx - ow / 2
    box = (left, base - oh, ow, oh)
    halo = max(ow * 0.42, 2.15)
    gl = h.shape(s, MSO_SHAPE.OVAL, cx + 0.15 - halo + (0.5 if wide else 0.35), 3.95 - halo, 2 * halo, 2 * halo, f=S.faint)
    gl.name = "Decor_halo"
    h.describe_shape(gl, None)
    f2 = sd.card(s, S, 0, 0, sx, H, fill=slot, radius=0, shadow=False)          # the field covers the halo's left half
    f2.name = "Field"
    c._element.getparent().remove(c._element)
    f2.name = f"Infographic_object_split_{S.type_name}"
    # the points, on an arc around the object: as round as possible, but no point behind an elbow or a bumper
    cy = 3.95
    reach = 0 if n == 1 else min(2.2, 0.72 * (n - 1))
    for span in (56, 46, 38, 30, 22, 14):
        ry = reach / math.sin(math.radians(span)) if reach else 1.0
        angs = [0] if n == 1 else [math.degrees(math.asin(reach * (2 * i / (n - 1) - 1) / ry)) for i in range(n)]
        ys = [cy + ry * math.sin(math.radians(a)) for a in angs]
        rx = max([ow / 2 + 0.3] + [(edge_of(path, box, y - 0.35, y + 0.35, "right") + 0.4 - cx) / math.cos(math.radians(a)) for a, y in zip(angs, ys)])
        if rx <= ow / 2 + 1.0:
            break
    nodes = [(cx + rx * math.cos(math.radians(a)), y) for a, y in zip(angs, ys)]
    arc(s, S, cx, cy, rx, ry, -span - span * 0.25, span + span * 0.25, (S.ink, None, None, 45))
    tx = [x + 0.32 for x, _ in nodes]
    widths = [W - S.margin - x for x in tx]
    room = min([(nodes[i + 1][1] - nodes[i][1]) for i in range(n - 1)] or [2.0]) - 0.06
    hs, bs = sizes(S, pts, widths, room)
    for p, (x, y), xx, ww in zip(pts, nodes, tx, widths):
        dot(s, S, x, y, S.accent_text() if S.accent_text() != S.ink else slot, ring=(S.ink, None, None, 60))
        callout(s, S, xx, y, ww, p, hs, bs)
    # the claim and the lead figure
    tw = sx - S.margin - 0.35
    if left - S.margin > 4.0:                               # a slim object: the words stay beside it, all the way down
        tw = min(tw, left - S.margin - 0.12)
    say = claim(title, emphasis)
    top = 0.82 if S.deck_head != "plain" else 0.6
    cap = min(3.0 if lead else 5.0, edge_of(path, box, S.margin, S.margin + tw) - top - 0.12)
    size, th, bw = rc._big_title(S, say, "", tw, 38 if lead else 54, max(1.5, cap), bool(d.rtl), lines=4)
    sd.eyebrow(s, F, S.margin, 0.5, tw, kicker)
    sd.title(s, F, say, "", move="plain", x=S.margin, y=top, w=bw, hgt=th, size=size, fitted=True)
    if lead:
        fw = max(2.2, min(edge_of(path, box, 4.9, H - 0.8, "left"), sx) - S.margin - 0.2)
        ls = rc._fit(S, [lead[0]], fw, 36, 150, "numeral")
        lh = ls / 72 * 1.12
        room = max(1.0, H - 0.85 - top - th - lh - 0.2)
        lz, tz = next(((a, b) for a, b in SIZES if rc._tall(S, lead[1], fw, a, "strong", 1.1) + (rc._tall(S, lead[2], fw, b) if lead[2] else 0) <= min(1.75, room)), SIZES[-1])
        nh = rc._tall(S, lead[1], fw, lz, "strong", 1.1)
        bh = rc._tall(S, lead[2], fw, tz) if lead[2] else 0
        yb = H - 0.85 - nh - bh
        sd.text(s, F, S.margin, yb - lh, fw, lh, lead[0], size=ls, role="numeral", color=F.ink, line=0.9)
        s.shapes[-1].name = f"Infographic_lead_figure_{S.type_name}"
        told = lead[2].strip()                                 # "280 km" / "on one charge": the sentence runs on, its name follows
        runs_on = bool(told) and told[:1].islower()
        parts = [(lead[1], lz, "strong", F.ink, 1.1), (told, tz, "body", F.ink, 1.2)]
        flow(s, F, S.margin, yb, fw, nh + bh, parts[::-1] if runs_on else parts)
    pic = _kit.stand(s, S, path, cx - ow / 2, base - oh, ow, oh, on=slot, shadow="" if cut else "ground", alt=title)
    pic.name = f"Infographic_object_{S.type_name}"
    rc._device_screen(d, s, path, screen)
    if credit:
        rc.sl.photo_credit(s, S, credit, W - 4.2, H - 0.12, 4.0)
    if source:
        qx = max(cx + ow / 2 + 0.25, tx[-1])
        d.cite(s, S, source, min(qx, W - S.margin - 2.6), max(2.6, W - S.margin - qx))
    return rc._ask_close(d, s, F, S.margin, tw, "", notes)


def cascade(d, kicker, title, emphasis, points, path, center=None, source="", notes="", credit="", screen=()):
    """The object large at one side, running off the slide; 3-4 cards step down towards it."""
    S = d.S
    slot = rc._field(d)
    F = rc._on_field(S, slot)
    s = d.slide(title=title)
    ar = aspect(path)
    cut, path = is_cut(S, path), _kit.facing(S, path)
    pts = [tuple(p) for p in points][:4]
    n = len(pts)
    y0 = sd.head(s, S, kicker, title, emphasis, w=7.6, size=min(S.type_spec["title_size"][0], rc._fit(S, [title, emphasis], 7.6, 24, 60)))
    ow = min(7.4, 6.4 * ar) if ar > 1.15 else min(5.4, 6.7 * ar)
    oh = min(ow / ar, 6.2 if getattr(S, "frame", "") == "topline" and not cut else 9)      # the deck name keeps its corner
    ow = oh * ar
    base = H if cut else H - 0.5 if ar <= 1.15 else min(H - 0.6, 4.6 + oh / 2)
    x = W - ow * (0.93 if ar > 1.15 and not cut else 1.0) + (0.0 if cut else 0.05)
    disc = min(3.1, max(2.3, oh * 0.5))
    halo = h.shape(s, MSO_SHAPE.OVAL, min(W - disc * 1.1, x + ow / 2 - disc), base - (oh + 2 * disc) / 2 - 0.1, 2 * disc, 2 * disc, f=slot)
    halo.name = f"Infographic_object_cascade_{S.type_name}"
    pic = _kit.stand(s, S, path, x, base - oh, ow, oh, on=slot, shadow="" if cut else "ground", alt=title)
    pic.name = f"Infographic_object_{S.type_name}"
    rc._device_screen(d, s, path, screen)
    top, bot = y0 + 0.1, H - 0.95
    rows = n > 3                                               # four cards: the name stands beside its words, so the type stays large
    gap = 0.14 if rows else 0.3
    pad = 0.24 if rows else 0.34
    most = (bot - top - gap * (n - 1)) / n - pad               # the words a card may hold: cards never cover each other
    if rows:
        cw = 5.5
        for hs, bs in ((20, 15.5), (19, 15), (18, 14.5), (17, 14), (16, 13.5), (15, 13), (14, 12.5)):
            lab = min(2.3, max(rc._wide(S, q, hs, "strong") for p in pts for q in p[0].split() + ([p[0]] if len(p[0]) < 15 else [])) + 0.3)
            chs = [max(rc._tall(S, p[0], lab, hs, "strong", 1.05), rc._tall(S, " ".join(q for q in (_figure(p), p[1] if len(p) > 1 else "") if q), cw - 0.5 - lab, bs, line=1.2)) for p in pts]
            if max(chs) <= most:
                break
        chs = [max(max(chs) + pad, 0.8)] * n
    else:
        for cw in (3.7, 4.0, 4.3, 4.6):
            hs, bs = sizes(S, pts, [cw - 0.5] * n, min(1.35, most))
            if hs >= 15 and all(tall(S, p, cw - 0.5, hs, bs) <= most for p in pts):
                break
        chs = [max(0.9, tall(S, p, cw - 0.5, hs, bs) + pad) for p in pts]
    gap = min(0.5, (bot - top - sum(chs)) / max(1, n - 1))
    last = edge_of(path, (x, base - oh, ow, oh), bot - chs[-1], bot, "left") - cw + 0.75      # the last card lies over the object's edge
    last = max(S.margin + (n - 1) * (0.35 if rows else 0.7), min(last, W - S.margin - cw - 2.2))
    y = top + max(0.0, (bot - top - sum(chs) - gap * (n - 1)) * 0.4)
    for i, p in enumerate(pts):
        cxx = S.margin + (last - S.margin) * i / max(1, n - 1)
        strong = i == n - 1
        T = F if strong else _on_leaf(S)
        c = sd.card(s, S, cxx, y, cw, chs[i], fill=slot if strong else leaf(S), outline=None if strong else S.faint, shadow=False)
        c.name = "Infographic_card"
        h.shadow(c, blur=20, dist=6, alpha=16 if not S.dark else 45)
        if rows:
            flow(s, T, cxx + 0.25, y, lab, chs[i], [(p[0], hs, "strong", T.ink, 1.05)], anchor=MID)
            flow(s, T, cxx + 0.25 + lab, y, cw - 0.45 - lab, chs[i], [(_figure(p), hs, "numeral", T.ink if strong else T.accent_text(), 1.0),
                                                                      (p[1] if len(p) > 1 else "", bs, "body", T.ink if strong else T.muted, 1.2)], anchor=MID)
        else:
            callout(s, T, cxx + 0.25, y + chs[i] / 2, cw - 0.5, p, hs, bs, color=T.ink if strong else None, muted=T.ink if strong else None)
        y += chs[i] + gap
    return d.finish(s, notes, source)


def dome(d, kicker, title, emphasis, points, path, center=None, source="", notes="", credit="", screen=()):
    """The object (best: a person) rises from a half disc at the foot of the slide; the points sit on two thin orbits around it."""
    S = d.S
    slot = rc._field(d)
    s = d.slide(background="flat", title=title)
    full = W - 2 * S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    pts = [tuple(p) for p in points][:6]
    n = len(pts)
    nl = (n + 1) // 2
    ar = aspect(path)
    cut, path = is_cut(S, path), _kit.facing(S, path)
    floor = H - (0 if cut else 0.55)
    r = 2.35
    cx = W / 2
    orbit = [(3.3, 4.85), (2.75, 4.3)]                          # two tall arches: the points follow the outer one from top to foot
    for (rx, ry), a in zip(orbit, (62, 34)):
        arc(s, S, cx, H, rx, ry, 180, 360, (S.ink, None, None, a), 1.0)
    half = [(cx + r * math.cos(math.radians(180 + 180 * i / 60)), H + r * math.sin(math.radians(180 + 180 * i / 60))) for i in range(61)]
    h.freeform(s, half, f=slot).name = f"Infographic_object_dome_{S.type_name}"
    oh = min(floor - y0 - 0.05, 4.9)
    ow = min(4.4, oh * ar)
    oh = ow / ar
    pic = _kit.stand(s, S, path, cx - ow / 2, floor - oh, ow, oh, on=slot, shadow="" if cut else "ground", alt=title)
    pic.name = f"Infographic_object_{S.type_name}"
    rc._device_screen(d, s, path, screen)
    rx, ry = orbit[0]
    low = H - (1.25 if source else 0.95)
    for k, group in enumerate((pts[:nl], pts[nl:])):
        m = len(group)
        if not m:
            continue
        first = max(y0 + 0.35, H - ry + 0.45)
        ys = [(first + low) / 2] if m == 1 else [first + (low - first) * (i + (0.25 if m == 2 else 0)) / (m - 0.5 if m == 2 else m - 1) for i in range(m)]
        sign = -1 if k == 0 else 1
        nodes = [(cx + sign * rx * math.sqrt(max(0.0, 1 - ((H - y) / ry) ** 2)), y) for y in ys]
        w = [(x - 0.32 - S.margin) if k == 0 else (W - S.margin - x - 0.32) for x, _ in nodes]
        hs, bs = sizes(S, group, w, min(1.6, (ys[1] - ys[0] if m > 1 else 2.0) - 0.05))
        for p, (x, y), ww in zip(group, nodes, w):
            dot(s, S, x, y, S.accent_text() if S.accent_text() != S.ink else slot, ring=(S.ink, None, None, 60))
            need = tall(S, p, ww, hs, bs)
            yy = min(max(y, y0 + need / 2), H - (1.0 if source else 0.72) - need / 2)
            callout(s, S, S.margin if k == 0 else x + 0.32, yy, ww, p, hs, bs, align=PP_ALIGN.RIGHT if k == 0 else PP_ALIGN.LEFT)      # towards the node
    return d.finish(s, notes, source)


# ------------------------------------------------------------------------------------------- 3-5 steps, each with its object
def _step_text(s, T, x, y, w, room, t, hs, bs, ms, soft=None, ink=None):
    """Head and body, and at the foot of the room the step's figure."""
    met = str(t[2]) if len(t) > 2 and t[2] else ""
    mh = ms / 72 * 1.25 if met else 0
    flow(s, T, x, y, w, room - mh, [(t[0], hs, "strong", ink or T.ink, 1.08), (t[1], bs, "body", soft or T.muted, 1.2)])
    if met:
        sd.text(s, T, x, y + room - mh, w, mh, met, size=ms, role="numeral", color=ink or T.ink, line=0.95)


def thing(s, S, name, x, y, w, hgt, on=None):
    """An object of the deck's kit as large as it fits, standing on the box's lower edge; without a kit the flat drawing."""
    if S.kit and S.kit.item(name):
        return S.kit.place(s, S, name, x, y, w, hgt, on=on)
    import props
    q = min(w, hgt)
    return props.draw(s, S, name, x + (w - q) / 2, y + hgt - q, q, on=on)


def _runs(S, name) -> bool:
    """An object that is cut off (a person at the waist): its box has to end on an edge."""
    own = S.kit.item(name) if S.kit else None
    return bool(own and own.get("cut"))


def _step_sizes(S, steps, w, room, mw=None):
    """(head, body, figure) sizes at which every step fits its room."""
    mets = [str(t[2]) for t in steps if len(t) > 2 and t[2]]
    ms = rc._fit(S, mets, mw or w, 14, 26, "numeral") if mets else 0
    mh = ms / 72 * 1.25 + 0.06 if mets else 0
    for hs, bs in ((25, 19), (24, 18), (22.5, 17), (21, 16), (20, 15), (19, 15), (18, 14.5), (17, 14), (16, 13.5), (15, 13), (14.5, 12.5), (14, 12), (13, 11.5))[0 if w > 3 else 3:]:
        if all(rc._tall(S, t[0], w, hs, "strong", 1.08) + rc._tall(S, t[1], w, bs, line=1.22) + mh <= room and
               all(rc._wide(S, q, hs, "strong") < w - 0.1 for q in t[0].split()) for t in steps):
            break
    return hs, bs, ms


def pop_cards(d, s, y0, steps, names):
    """One card per step; its object stands on the coloured upper half and breaks out of the card's top edge."""
    S = d.S
    slot = rc._field(d)
    n = len(steps)
    full, gap = W - 2 * S.margin, 0.2
    cw = (full - gap * (n - 1)) / n
    bot = H - 0.98
    tw = cw - 0.4
    out = 0.75                                               # how far the objects rise above their cards
    need = next((q for q in (2.3, 2.05, 1.85) if bot - y0 - out - 1.35 >= q), 1.7)
    hs, bs, ms = _step_sizes(S, steps, tw, need - 0.3)
    need = min(need, max(rc._tall(S, t[0], tw, hs, "strong", 1.08) + rc._tall(S, t[1], tw, bs, line=1.22) for t in steps) + (ms / 72 * 1.25 + 0.12 if ms else 0) + 0.34)
    top = y0 + out + 0.05
    zone = min(2.3, bot - need - top)
    top = max(top, bot - need - zone - 0.25) if zone >= 2.3 else top
    base = top + zone
    r = min(0.22, S.radius)
    ground = S.__dict__.get("_ground")
    for i, (t, name) in enumerate(zip(steps, names)):
        x = S.margin + i * (cw + gap)
        last = i == n - 1
        fill = slot if last else leaf(S)
        c = sd.card(s, S, x, top, cw, zone + need, fill=fill, outline=None if last else S.faint, radius=r, shadow=not S.dark and not ground)
        if i == 0:
            c.name = f"Infographic_process_popout_{S.type_name}"
        F = rc._on_field(S, slot) if last else _on_leaf(S)
        up = h.shape(s, MSO_SHAPE.ROUND_2_SAME_RECTANGLE if r > 0.03 else MSO_SHAPE.RECTANGLE, x, top, cw, zone,
                     f=(F.ink, None, None, 14) if last else (ground, None, None, 24) if ground and fill == "lt1" else soft(S))
        if r > 0.03:
            up.adjustments[0], up.adjustments[1] = r / min(cw, zone), 0
        up.name = "Panel"
        h.describe_shape(up, None)
        sd.text(s, F, x + 0.18, top + 0.1, 0.45, 0.45, f"{i + 1}", size=22, role="numeral", color=F.ink)
        thing(s, S, name, x + 0.5, y0 + 0.05, cw - 0.62, base - y0 - 0.05, on=slot if last else None)
        _step_text(s, F, x + 0.2, base + 0.16, tw, need - 0.3, t, hs, bs, ms, soft=F.ink if last else None)


def soft(S):
    """A light wash of the deck's main colour, for the ground an object stands on."""
    if S.__dict__.get("_ground") or S.dark:
        return S.faint
    main = "accent1" if S._dist(S.palette["accent1"], S.palette["dk1"]) > 60 else "accent2"
    return (main, None, None, 22 if S._lum(S.palette[main]) < 0.45 else 38)


def checker(d, s, y0, steps, names):
    """A chessboard of words and objects: every step has its words in one row and its object in the other."""
    S = d.S
    slot = rc._field(d)
    n = len(steps)
    full = W - 2 * S.margin
    top, bot = y0 + 0.12, H - 0.98
    rh, cw = (bot - top) / 2, full / n
    tw = cw - 0.45
    hs, bs, ms = _step_sizes(S, steps, tw, rh - 0.42, tw - 0.75)
    for i, (t, name) in enumerate(zip(steps, names)):
        x = S.margin + i * cw
        up = i % 2 == 0                                      # words above, object below; then the other way round
        ty, oy = (top, top + rh) if up else (top + rh, top)
        last = i == n - 1
        c = sd.card(s, S, x, oy, cw, rh, fill=slot if last else soft(S), radius=0, shadow=False)
        c.name = f"Infographic_process_checker_{S.type_name}" if i == 0 else "Panel"
        thing(s, S, name, x + cw * 0.1, oy + 0.16, cw * 0.8, rh - (0.16 if _runs(S, name) else 0.34), on=slot if last else None)
        sd.card(s, S, x, ty if up else ty + rh - 0.03, cw, 0.03, fill=S.ink if last else S.faint, radius=0, shadow=False).name = "Rule"
        _step_text(s, S, x + 0.16, ty + 0.2, tw, rh - 0.4, (f"{i + 1}  {t[0]}", *t[1:]), hs, bs, ms)


def podium(d, s, kicker, title, emphasis, steps, names, dated: bool = False):
    """Blocks that climb to the right past the title, the object of each step standing on its own block; the last block carries
    the colour. dated: steps are (when, title, body)."""
    S = d.S
    slot = rc._field(d)
    F = rc._on_field(S, slot)
    n = len(steps)
    full, gap = W - 2 * S.margin, 0.1
    cw = (full - gap * (n - 1)) / n
    under = 3 if n > 4 else 2                                 # the blocks below the title; the others climb beside it
    hw = under * (cw + gap) - 0.35
    y0 = sd.head(s, S, kicker, title, emphasis, w=hw, size=min(S.type_spec["title_size"][0], rc._fit(S, [title, emphasis], hw, 24, 60)))
    bot = H - 0.98
    tw = cw - 0.4
    rows = [((t[1], t[2], t[0]) if dated else tuple(t)) for t in steps]
    for room in (2.35, 2.2, 2.05, 1.9):
        hs, bs, ms = _step_sizes(S, rows, tw, room - 0.3)
        need = min(room, max(rc._tall(S, t[0], tw, hs, "strong", 1.08) + rc._tall(S, t[1], tw, bs, line=1.22) for t in rows) + (ms / 72 * 1.25 + 0.14 if ms else 0) + 0.34)
        if bot - need - y0 >= 2.0:
            break
    rise = 0.42 if n < 5 else 0.3
    size = min(2.2, bot - need - rise * (under - 1) - y0 - 0.05)
    rise = max(rise, min(0.62, (bot - need - size - 0.75) / (n - 1), (bot - need - size - y0) / (under - 1)))      # as steep as the title lets it
    for i, (t, name) in enumerate(zip(rows, names)):
        x = S.margin + i * (cw + gap)
        top = bot - need - i * rise
        last = i == (d.lead_date if dated and d.lead_date is not None else n - 1)
        T = F if last else S
        c = sd.card(s, S, x, top, cw, bot - top, fill=slot if last else soft(S), radius=0, shadow=False)
        c.name = f"Infographic_{'timeline' if dated else 'process'}_podium_{S.type_name}" if i == 0 else "Panel"
        thing(s, S, name, x + 0.12, top - size, cw - 0.24, size)
        if dated:                                            # the date leads, over title and body
            mh = ms / 72 * 1.25
            sd.text(s, T, x + 0.2, top + 0.14, tw, mh, t[2], size=ms, role="numeral", color=T.ink, line=0.95)
            _step_text(s, T, x + 0.2, top + 0.2 + mh, tw, need - 0.3 - mh, t[:2], hs, bs, 0, soft=T.ink if last else None)
        else:
            _step_text(s, T, x + 0.2, top + 0.16, tw, need - 0.3, t, hs, bs, ms, soft=T.ink if last else None)


def ride(d, s, y0, items, names, lead, span, foot=0.0):
    """Bars true to scale, each option's object standing on the end of its bar like a vehicle on a road; figure and name beside it.
    items: (label, value, value_text[, note]); names: one object per item, None where it has none (its row is lower then)."""
    S = d.S
    slot = rc._field(d)
    n = len(items)
    top, bot = y0 + 0.1, H - 1.08 - foot
    share = [1.75 if q else 1.0 for q in names]
    rows = [(bot - top) * q / sum(share) for q in share]
    low = min(rows)
    th = min(0.62, low * 0.28)
    word = lambda t, k: str(t[k]) if len(t) > k and t[k] else ""
    vw = min(3.6 if span > 9 else 2.9, max([rc._wide(S, t[0], 17, "strong") for t in items] + [rc._wide(S, word(t, 3), 14, "body") for t in items] + [2.9 if n <= 2 else 1.6]) * 1.04 + 0.1)
    fs = rc._fit(S, [t[2] for t in items], vw, 22, min(62, (low - 0.72) * 60), "numeral")
    vw = max(vw, max(rc._wide(S, t[2], fs, "numeral") for t in items) * 1.03 + 0.1)
    most = max(float(t[1]) for t in items) or 1.0
    base = top
    for i, t in enumerate(items):
        base += rows[i]                                          # the foot of the bar
        bw = max(0.1, (span - vw - 0.35) * float(t[1]) / most)
        c = sd.card(s, S, S.margin, base - 0.06 - th, bw, th, fill=slot if i == lead else S.faint, radius=0, shadow=False)
        c.name = f"Infographic_compare_ride_{S.type_name}" if i == 0 else "Bar"
        end = S.margin + bw
        if names[i]:
            oh = min(2.3, rows[i] - th - 0.14)
            ow = min(oh * aspect(S.kit.item(names[i])["path"]), max(2.4, span * 0.4))
            thing(s, S, names[i], max(S.margin, end - ow), base - 0.06 - th - oh, ow, oh)
            end = max(end, S.margin + ow)
        note = word(t, 3)
        nh = 0.34 + (rc._tall(S, note, vw, 14, line=1.15) if note else 0)
        yy = base - 0.06 - nh - fs / 72 * 1.12
        sd.text(s, S, end + 0.3, yy, vw + 0.1, fs / 72 * 1.2, t[2], size=fs, role="numeral", color=S.accent_text() if i == lead else S.ink, line=0.95)
        sd.text(s, S, end + 0.3, base - 0.06 - nh, vw + 0.1, 0.34, t[0], size=17, role="strong", color=S.ink)
        if note:
            sd.text(s, S, end + 0.3, base - 0.06 - nh + 0.32, vw + 0.1, nh - 0.3, note, size=14, color=S.muted, line=1.15)


def plinth_room(S, items, y0, foot):
    """(object height, highest column, lowest column) for plinths()."""
    noted = any(len(t) > 3 and t[3] for t in items)
    bot = H - (1.95 if noted else 1.6) - foot
    oh = min(2.2, (bot - y0) * 0.5)
    high = bot - y0 - 0.1 - oh
    return oh, high, high * min(float(t[1]) for t in items) / (max(float(t[1]) for t in items) or 1.0)


def plinths(d, s, y0, items, names, lead, foot=0.0):
    """Columns true to scale with each option's object standing on top, its figure on the column's face, its name underneath."""
    S = d.S
    slot = rc._field(d)
    F = rc._on_field(S, slot)
    n = len(items)
    oh, high, low = plinth_room(S, items, y0, foot)
    bot = y0 + 0.1 + oh + high
    gap = 0.35
    cw = (W - 2 * S.margin - gap * (n - 1)) / n
    most = max(float(t[1]) for t in items) or 1.0
    fs = rc._fit(S, [t[2] for t in items], cw - 0.6, 20, min(66, low * 72 / 1.35), "numeral")
    for i, t in enumerate(items):
        x = S.margin + i * (cw + gap)
        bh = high * float(t[1]) / most
        T = F if i == lead else S
        c = sd.card(s, S, x, bot - bh, cw, bh, fill=slot if i == lead else soft(S), radius=0, shadow=False)
        c.name = f"Infographic_compare_plinths_{S.type_name}" if i == 0 else "Column"
        if names[i]:
            thing(s, S, names[i], x + 0.15, bot - bh - oh + 0.04, cw - 0.3, oh, on=None)
        sd.text(s, S, x + 0.3, bot - bh, cw - 0.5, min(bh, fs / 72 * 1.9), t[2], size=fs, role="numeral", color=T.ink, line=0.95, anchor=MSO_ANCHOR.MIDDLE)
        sd.text(s, S, x, bot + 0.1, cw, 0.36, t[0], size=17, role="strong", color=S.ink)
        if len(t) > 3 and t[3]:
            sd.text(s, S, x, bot + 0.45, cw, 0.5, t[3], size=14, color=S.muted, line=1.15)


def shelf(d, s, y0, items, names, lead, foot=0.0):
    """Four or five bars true to scale; the objects stand in a column of their own at the left, the name over each bar."""
    S = d.S
    slot = rc._field(d)
    n = len(items)
    top, bot = y0 + 0.05, H - 1.08 - foot
    rh = (bot - top) / n
    ow = 1.75
    x0 = S.margin + ow + 0.3
    bh = min(0.55, rh - 0.55)
    fs = rc._fit(S, [t[2] for t in items], 3.0, 18, min(44, bh * 72), "numeral")
    vw = max(rc._wide(S, t[2], fs, "numeral") for t in items) * 1.03 + 0.12
    span = W - S.margin - x0 - vw - 0.2
    most = max(float(t[1]) for t in items) or 1.0
    for i, t in enumerate(items):
        y = top + i * rh
        note = f"{'،' if d.rtl else ','} {t[3]}" if len(t) > 3 and t[3] else ""
        thing(s, S, names[i], S.margin, y + 0.06, ow, rh - 0.12)
        by = y + rh - 0.06 - bh
        sd.text(s, S, x0, by - 0.4, W - S.margin - x0, 0.36, t[0] + note, size=16, role="strong", color=S.ink)
        bw = max(0.08, span * float(t[1]) / most)
        c = sd.card(s, S, x0, by, bw, bh, fill=slot if i == lead else S.faint, radius=0, shadow=False)
        c.name = f"Infographic_compare_shelf_{S.type_name}" if i == 0 else "Bar"
        sd.text(s, S, x0 + bw + 0.18, by, vw, bh, t[2], size=fs, role="numeral", color=S.accent_text() if i == lead else S.ink, anchor=MSO_ANCHOR.MIDDLE, line=0.95)


def named(d, *texts) -> Optional[str]:
    """The kit's object these words name, for a slide that can also do without one; None when there is none or it has carried the
    deck often enough already."""
    own = getattr(d.S, "kit", None)
    return next((q for q in map(own.find, texts) if q and own.used.get(q, 0) < 2.5), None) if own else None


def bill(d, s, y0, factors, signs, result, insight, name):
    """A sum written like a bill, its answer on a colour band; the thing it is about stands on the band and rises past the lines."""
    S = d.S
    slot = rc._field(d)
    F = rc._on_field(S, slot)
    n = len(factors)
    full, floor = W - 2 * S.margin, H - 1.05
    lw = min(7.2, full - 4.4)
    ox = S.margin + lw + 0.35
    ow = W - S.margin - ox
    lz = next((z for z in (22, 20, 18, 16) if rc._tall(S, result[1], lw - 0.7, z, "strong", 1.1) < 0.7), 15)
    lh = rc._tall(S, result[1], lw - 0.7, lz, "strong", 1.1)
    ih = rc._tall(S, insight, lw - 0.7, 15) if insight else 0
    rs = rc._fit(S, [result[0]], lw - 0.8, 34, 92, "numeral")
    room = lambda z: floor - y0 - 0.15 - (z / 72 * 1.15 + lh + ih + 0.4)
    while rs > 36 and room(rs) < n * 0.56:
        rs -= 2
    band = rs / 72 * 1.15 + lh + ih + 0.4
    rh = min(0.85, room(rs) / n)
    top = floor - band - n * rh - max(0.0, room(rs) - n * rh) * 0.45
    vw = lw * 0.44
    fs = rc._fit(S, [v for v, _ in factors], vw, 18, min(40, rh * 72 * 0.62, rs * 0.6), "numeral")
    ls = rc._fit(S, [l for _, l in factors], lw - 0.85 - vw, 13, 20, "strong")
    for i, (v, l) in enumerate(factors):
        y = top + i * rh
        if i:
            sd.card(s, S, S.margin, y, lw, 0.014, fill=S.faint, radius=0, shadow=False).name = "Rule"
            sd.text(s, S, S.margin, y, 0.6, rh, signs[i - 1], size=28, role="strong", color=S.accent_text(), anchor=MID, line=0.95)
        sd.text(s, S, S.margin + 0.7, y, vw, rh, v, size=fs, role="numeral", color=S.ink, anchor=MID, line=0.95)
        sd.text(s, S, S.margin + 0.8 + vw, y, lw - 0.8 - vw, rh, l, size=ls, role="strong", color=S.ink, anchor=MID, line=1.05)
    bx = S.margin - 0.15 if S.frame == "rail" else 0             # the rail frame writes the deck's name down the left edge
    y = floor - band
    sd.card(s, S, bx, y, W - bx, band, fill=slot, radius=0, shadow=False).name = f"Infographic_equation_bill_{S.type_name}"
    sd.text(s, F, S.margin, y + 0.15, 0.6, rs / 72 * 1.15, "=", size=min(40, rs), role="strong", color=F.ink, anchor=MID, line=0.95)
    sd.text(s, F, S.margin + 0.7, y + 0.15, lw - 0.6, rs / 72 * 1.15, result[0], size=rs, role="numeral", color=F.ink, anchor=MID, line=0.95)
    sd.text(s, F, S.margin + 0.7, y + 0.17 + rs / 72 * 1.15, lw - 0.7, lh + 0.05, result[1], size=lz, role="strong", color=F.ink, line=1.1)
    if insight:
        sd.text(s, F, S.margin + 0.7, y + 0.2 + rs / 72 * 1.15 + lh, lw - 0.7, ih + 0.05, insight, size=15, color=F.ink, line=1.2)
    up = 0.6 if rc._free_head(s, S)[1] >= ow else y0 + 0.05       # a short title leaves the object the header's height too
    base = floor - (0 if _runs(S, name) else min(0.3, band * 0.2))
    oh = min(base - up, 4.9)
    thing(s, S, name, ox, base - oh, ow, oh, on=slot)


def road(d, s, y0, pts, limit, end, name) -> bool:
    """Values of one measure on a road that starts at zero: the object has come as far as the title's figure, the other values are
    marked under the road. False when the words have no room this way."""
    from itertools import product
    S = d.S
    slot = rc._field(d)
    full = W - 2 * S.margin
    lead = next((p for p in pts if p[0] == limit), None)
    rest = [p for p in pts if p is not lead]
    if lead is None or not rest:
        return False
    X = lambda v: S.margin + full * v / end
    th, ly = 0.42, H - 1.05 - 1.42
    for zs, bz in ((32, 16), (28, 15), (24, 14.5), (20, 14)):    # the marks under the road: each text right or left of its tick
        wide = [min(3.4, max(rc._wide(S, t, zs, "numeral"), rc._wide(S, l, bz, "strong")) * 1.04 + 0.12) for _, t, l in rest]
        spots = []
        for sides in product((0, 1), repeat=len(rest)):
            at = sorted((X(p[0]) - w_ - 0.08 if q else X(p[0]) + 0.08, w_) for p, w_, q in zip(rest, wide, sides))
            if at[0][0] >= S.margin - 0.02 and at[-1][0] + at[-1][1] <= W - S.margin + 0.02 and all(a[0] + a[1] + 0.12 <= b[0] for a, b in zip(at, at[1:])):
                spots.append((sum(sides), sides))
        if spots:
            break
    else:
        return False
    sides = min(spots)[1]
    ar, gx = aspect(S.kit.item(name)["path"]), X(limit)
    oh = min(3.2, ly - y0 - 0.1)
    need = max(2.4, min(4.6, rc._wide(S, lead[2], 18, "strong") * 0.62 + 0.1))
    while True:                                              # the object stands at the road's coloured end, the figure on its freer side
        ow = min(oh * ar, 5.0)
        ox = max(S.margin, gx - ow)
        left, right = ox - S.margin - 0.35, W - S.margin - max(gx, ox + ow) - 0.35
        if max(left, right) >= need or oh < 1.3:
            break
        oh -= 0.1
    if max(left, right) < 2.0:
        return False
    tw = min(max(left, right), 5.4)
    tx = S.margin if left >= right else max(gx, ox + ow) + 0.35
    b = sd.card(s, S, S.margin, ly, full, th, fill=S.faint, radius=0, shadow=False)
    b.name = f"Infographic_scale_road_{S.type_name}"
    sd.card(s, S, S.margin, ly, gx - S.margin, th, fill=slot, radius=0, shadow=False).name = "Infographic_road_run"
    lh = rc._tall(S, lead[2], tw, 18, "strong", 1.1)
    fs = min(rc._fit(S, [lead[1]], tw, 30, 104, "numeral"), (ly - 0.25 - lh - y0 - 0.1) * 72 / 1.16)
    ty = ly - 0.25 - lh - fs / 72 * 1.16
    sd.text(s, S, tx, ty, tw + 0.1, fs / 72 * 1.18, lead[1], size=fs, role="numeral", color=S.accent_text(), line=0.95)
    sd.text(s, S, tx, ty + fs / 72 * 1.16, tw, lh + 0.05, lead[2], size=18, role="strong", color=S.ink, line=1.1)
    thing(s, S, name, ox, ly - oh + 0.05, ow, oh)
    for (v, t, l), w_, q in zip(rest, wide, sides):
        x = X(v)
        sd.card(s, S, x - 0.02, ly, 0.04, th + 0.5, fill=S.ink, radius=0, shadow=False).name = "Tick"
        bx, al = (x - w_ - 0.1, PP_ALIGN.RIGHT) if q else (x + 0.1, None)
        sd.text(s, S, bx, ly + th + 0.12, w_, zs / 72 * 1.18, t, size=zs, role="numeral", color=S.ink, align=al, line=0.95)
        sd.text(s, S, bx, ly + th + 0.12 + zs / 72 * 1.15, w_, 0.36, l, size=bz, role="strong", color=S.ink, align=al, line=1.1)
    return True


def risk_strips(d, s, y0, items, names, heads):
    """One strip per risk: the thing at risk stands over the strip's left edge and rises above it, the answer on the colour block."""
    S = d.S
    slot = rc._field(d)
    F = rc._on_field(S, slot)
    n = len(items)
    top, bot = y0 + 0.3, H - 1.02
    gap = 0.22 if n < 4 else 0.18
    rh = (bot - top - gap * (n - 1)) / n
    edge, ow = S.margin + 0.8, 1.95 if n < 4 else 1.6
    ax = W - S.margin - 3.9
    tx, tw = S.margin + ow + 0.25, ax - S.margin - ow - 0.5
    aw = W - S.margin - ax - 0.5
    for u, v, z in ((22, 17, 20), (21, 16, 19), (20, 15, 18), (19, 14.5, 17), (18, 14, 16), (17, 13.5, 15), (16, 13, 14.5), (15, 12.5, 14), (14, 12, 13)):
        if all(rc._tall(S, t[0], tw, u, "strong", 1.08) + rc._tall(S, t[1], tw, v, line=1.2) <= rh - 0.16 and rc._tall(S, t[2], aw, z, "strong", 1.15) <= rh - 0.16 for t in items):
            break
    sd.label(s, S, ax + 0.25, top - 0.36, aw, heads[2])
    for i, (t, name) in enumerate(zip(items, names)):
        y = top + i * (rh + gap)
        c = sd.card(s, S, edge, y, ax - edge, rh, fill=soft(S), radius=0, shadow=False)
        c.name = f"Infographic_risk_strips_{S.type_name}" if i == 0 else "Strip"
        sd.card(s, S, ax, y, W - S.margin - ax, rh, fill=slot, radius=0, shadow=False).name = "Answer"
        rise = gap * 0.8 if i else 0.3
        thing(s, S, name, S.margin, y - rise, ow, rh + rise - (0 if _runs(S, name) else 0.08))
        th = rc._tall(S, t[0], tw, u, "strong", 1.08)
        full = th + rc._tall(S, t[1], tw, v, line=1.2)
        level = str(t[3]) if len(t) > 3 and t[3] else ""
        flow(s, S, tx, y + max(0.1, (rh - full) / 2 - 0.04), tw, full + 0.12, [(t[0], u, "strong", S.ink, 1.08), (t[1], v, "body", S.muted if S._lum(S.palette["lt1"]) else S.ink, 1.2)])
        if level and rc._wide(S, t[0], u, "strong") < tw - 1.3:
            sd.label(s, S, ax - 1.35, y + 0.16, 1.2, level, align=PP_ALIGN.RIGHT)
        sd.text(s, F, ax + 0.25, y, aw, rh, t[2], size=z, role="strong", color=F.ink, anchor=MID, line=1.15)


def _slice(S, path, a, b, tall, strong, out_dir, k):
    """One cut of the object between a and b (0-1 along its length, from the left or from the foot): the lead in its own colours, the
    others in one quiet tone each."""
    import hashlib
    from PIL import Image, ImageOps

    folder = os.path.join(out_dir or ".", "cutouts")
    os.makedirs(folder, exist_ok=True)
    ground = S.__dict__.get("_ground") or (S.bg if isinstance(S.bg, str) else "lt1")
    tone = None if strong else S.palette[S.ink] + S.palette[ground]
    out = os.path.join(folder, "slice_" + hashlib.sha1(f"{os.path.abspath(path)}{os.path.getmtime(path)}{a:.4f}{b:.4f}{tall}{tone}{k}".encode()).hexdigest()[:14] + ".png")
    if os.path.isfile(out):
        return out
    with Image.open(path) as im:
        im = im.convert("RGBA")
        w, g = im.size
        im = im.crop((0, round(g * (1 - b)), w, round(g * (1 - a)))) if tall else im.crop((round(w * a), 0, round(w * b), g))
        if tone:
            alpha, grey = im.getchannel("A"), ImageOps.autocontrast(ImageOps.grayscale(im.convert("RGB")), cutoff=1)
            rgb = tuple(int(tone[q:q + 2], 16) for q in (0, 2, 4))
            page = tuple(int(tone[q:q + 2], 16) for q in (6, 8, 10))
            keep = (0.72, 0.46, 0.3, 0.2)[min(k - 1, 3)]           # each further part is one step quieter
            deep, pale = (tuple(int(p + (c - p) * z) for c, p in zip(rgb, page)) for z in (keep, keep * 0.3))
            im = ImageOps.colorize(grey, *((deep, pale) if S._lum(tone[:6]) < S._lum(tone[6:]) else (pale, deep))).convert("RGBA")
            im.putalpha(alpha)
        h.replace_when_done(out, lambda tmp: im.save(tmp, "PNG"))
    return out


def slices(d, s, y0, parts, insight, name) -> bool:
    """The whole is the thing itself, cut to scale along its length; every part's figure stands at its cut."""
    S = d.S
    path = _kit.facing(S, S.kit.item(name)["path"])
    ar = aspect(path)
    total = sum(float(p[1]) for p in parts) or 1.0
    shares = [float(p[1]) / total for p in parts]
    n = len(parts)
    full, gap = W - 2 * S.margin, 0.07
    pct = [f"{100 * q:.0f}%" for q in shares]
    if ar >= 1.15:                                           # a long thing is cut from left to right, figures under it
        under = 1.62 if any(len(p) > 2 and p[2] for p in parts) else 1.2
        hx, hw, _ = rc._free_head(s, S)
        floor = H - 1.05 - under
        ow = min((floor - 0.6) * ar, full - 0.4)
        while ow > 4:                                        # as large as the title lets it be
            box = (W - S.margin - ow, floor - ow / ar, ow, ow / ar)
            if box[1] >= y0 or edge_of(path, box, box[1], y0 + 0.05, "left") > hx - 0.45:
                break
            ow -= 0.15
        if min(shares) * ow < 0.5 or ow < 4.5:
            return False
        x = box[0] - gap * (n - 1) / 2
        zs = [44] + [30] * (n - 1)
        minw = min(1.5, ow / n)
        end = W - S.margin
        lx = x
        for i, (p, q) in enumerate(zip(parts, shares)):
            w_ = ow * q
            pic = _kit.turned(S, s.shapes.add_picture(_slice(S, path, sum(shares[:i]), sum(shares[:i + 1]), False, i == 0, d.out_dir, i), h.Inches(x), h.Inches(box[1]), h.Inches(w_), h.Inches(box[3])), path)
            pic.name = f"Infographic_share_slices_{S.type_name}" if i == 0 else "Slice"
            h.describe_shape(pic, f"{p[0]}: {pct[i]} of the {name}")
            sd.card(s, S, x + 0.02, floor + 0.12, w_ - 0.04, 0.05, fill=rc._field(d) if i == 0 else S.ink, radius=0, shadow=False).name = "Cut"
            lx = min(max(lx, x), end - minw * (n - i))
            lw = max(w_, minw) if i < n - 1 else end - lx
            sd.text(s, S, lx, floor + 0.2, lw, 0.72, pct[i], size=zs[i], role="numeral", color=S.accent_text() if i == 0 else S.ink, anchor=BOT, line=0.95)
            sd.text(s, S, lx, floor + 0.94, lw - 0.05, 0.36, p[0], size=min(17, rc._fit(S, [p[0]], lw - 0.1, 12, 17, "strong")), role="strong", color=S.ink)
            if len(p) > 2 and p[2]:
                sd.text(s, S, lx, floor + 1.26, lw - 0.1, 0.5, p[2], size=13, color=S.muted, line=1.15)
            lx += lw
            x += w_ + gap
        left = edge_of(path, box, y0 + 0.2, floor, "left") - S.margin - 0.4
        if insight and left > 2.2:
            sd.text(s, S, S.margin, floor - min(2.4, floor - y0) + 0.1, min(left, 3.6), min(2.4, floor - y0), insight, size=18, color=S.ink, line=1.3, anchor=BOT)
        elif insight:
            rc._standfirst(d, s, y0, insight)
    else:                                                    # a tall thing is filled from the foot, figures beside it
        floor = H - 1.0
        oh = min(5.75, floor - 0.6)
        ow = min(oh * ar, 4.4)
        oh = ow / ar
        ox = W - S.margin - ow - 0.35
        if min(shares) * oh < 0.55:
            return False
        lx, y = max(S.margin + 4.0, ox - 4.3), floor
        for i, (p, q) in enumerate(zip(parts, shares)):
            g = (oh - gap * (n - 1)) * q
            y -= g
            pic = _kit.turned(S, s.shapes.add_picture(_slice(S, path, sum(shares[:i]), sum(shares[:i + 1]), True, i == 0, d.out_dir, i), h.Inches(ox), h.Inches(y), h.Inches(ow), h.Inches(g)), path)
            pic.name = f"Infographic_share_slices_{S.type_name}" if i == 0 else "Slice"
            h.describe_shape(pic, f"{p[0]}: {pct[i]} of the {name}")
            near = edge_of(path, (ox, floor - oh, ow, oh), y, y + g, "left")
            sd.card(s, S, lx, y + g - 0.02, near - lx - 0.12, 0.02, fill=rc._field(d) if i == 0 else S.ink, radius=0, shadow=False).name = "Cut"
            z = min(48 if i == 0 else 32, (g - 0.1) * 72 / 1.15)
            vw = rc._wide(S, pct[i], z, "numeral") * 1.05 + 0.15
            sd.text(s, S, lx, y + g - 0.06 - z / 72 * 1.15, vw, z / 72 * 1.15, pct[i], size=z, role="numeral", color=S.accent_text() if i == 0 else S.ink, line=0.95)
            tail = f"{p[0]}" + (f": {p[2]}" if len(p) > 2 and p[2] else "")
            sd.text(s, S, lx + vw, y + g - 0.08 - min(g, 0.6), near - lx - vw - 0.2, min(g, 0.6), tail, size=min(17, rc._fit(S, [tail], (near - lx - vw - 0.25) * 1.9, 12, 17, "strong")), role="strong", color=S.ink, anchor=BOT, line=1.05)
            y -= gap
        if insight:
            sd.text(s, S, S.margin, y0 + 0.3, lx - S.margin - 0.5, floor - y0 - 0.4, insight, size=19, color=S.ink, line=1.3)
    return True


def drive(d, s, y0, stops, name, insight="") -> bool:
    """A line with its stops that climbs across the slide; what travels on it stands at the start. False when it needs more room."""
    S = d.S
    slot = rc._field(d)
    n = len(stops)
    word = lambda t, k: str(t[k]) if len(t) > k and t[k] else ""
    low = H - 1.0 - 1.22
    high = max(y0 + 0.95, low - 0.62 * (n - 1))
    ar = aspect(S.kit.item(name)["path"])
    ow = min(3.9 if n < 5 else 2.9, (low - y0 - 0.25) * ar)
    x0 = S.margin + ow + 0.45
    cw = (W - S.margin - x0) / n
    if cw < 1.75:
        return False
    rise = (low - high) / max(1, n - 1)
    tw = cw - 0.12
    for zs, bs in ((19, 15), (18, 14.5), (17, 14), (16, 13), (15, 12.5), (14, 12)):
        if all(rc._tall(S, t[0], tw, zs, "strong", 1.05) + rc._tall(S, word(t, 1), tw, bs, line=1.15) <= 1.1 for t in stops):
            break
    else:
        return False
    xs = [x0 + i * cw for i in range(n)]
    ys = [low - i * rise for i in range(n)]
    pts = [(S.margin, low)]
    for i in range(1, n):                                    # level past each stop, then up at 45 degrees just before the next
        pts += [(xs[i] - 0.28 - rise, ys[i - 1]), (xs[i] - 0.28, ys[i])]
    pts.append((W - S.margin, ys[-1]))
    h.freeform(s, pts, ln=slot, lw=15, closed=False).name = f"Infographic_route_drive_{S.type_name}"
    oh = min(ow / ar, low - y0 - 0.2)
    thing(s, S, name, S.margin, low - 0.1 - oh, ow, oh + 0.04)
    ts = min(34, rc._fit(S, [word(t, 2) for t in stops], tw, 16, 34, "numeral")) if any(word(t, 2) for t in stops) else 0
    for i, t in enumerate(stops):
        end = i in (0, n - 1)
        r = 0.25 if end else 0.19
        m = h.shape(s, MSO_SHAPE.OVAL, xs[i] - r + 0.2, ys[i] - r, 2 * r, 2 * r, f=S.bg if isinstance(S.bg, str) else "lt1", ln=S.ink, lw=4 if end else 3)
        m.name = "Marker"
        if ts and word(t, 2):
            sd.text(s, S, xs[i], ys[i] - 0.32 - ts / 72 * 1.18, tw, ts / 72 * 1.18, word(t, 2), size=ts, role="numeral", color=S.accent_text() if end else S.ink, line=0.95)
        flow(s, S, xs[i], ys[i] + 0.3, tw, 1.15, [(t[0], zs, "strong", S.ink, 1.05), (word(t, 1), bs, "body", S.muted, 1.15)])
    if insight and not rc._standfirst(d, s, y0, insight):
        sd.text(s, S, S.margin, y0 + 0.05, min(5.4, ow + cw), 0.7, insight, size=16, color=S.ink, line=1.25)
    return True


# ------------------------------------------------------------------------------------------- pictures as part of the layout
def _light(path: str, part: str = "") -> float:
    """How bright a picture is (0-255), or its foot only (part="foot")."""
    from PIL import Image, ImageStat
    with Image.open(path) as im:
        im = im.convert("L")
        im.thumbnail((300, 300))
        return ImageStat.Stat(im.crop((0, int(im.height * 0.6), im.width, im.height)) if part == "foot" else im).mean[0]


def _covered(path: str, w: float, hgt: float, out_dir: str, focus=(0.5, 0.5)) -> str:
    """The picture cropped to w : hgt, as its own file (later crops for glass cards then match it to the pixel)."""
    import hashlib

    from PIL import Image
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, "fit_" + hashlib.md5(f"{os.path.abspath(path)}{os.path.getmtime(path)}{w:.2f}{hgt:.2f}{focus}".encode()).hexdigest()[:10] + ".jpg")
    if not os.path.isfile(out):
        with Image.open(path) as im:
            im = im.convert("RGB")
            r = w / hgt
            if im.width / im.height > r:
                q = round(im.height * r)
                x = round((im.width - q) * focus[0])
                im = im.crop((x, 0, x + q, im.height))
            else:
                q = round(im.width / r)
                y = round((im.height - q) * focus[1])
                im = im.crop((0, y, im.width, y + q))
            im.thumbnail((2400, 2400))
            im.save(out, quality=92)
    return out


def glass(s, S, path: str, box, x, y, w, hgt, out_dir: str, radius: float = 0.16, dark: Optional[bool] = None, round_: bool = False,
          lift: bool = False):
    """A frosted glass card (round_: a disc) over a picture that lies in `box`: the picture behind it, blurred and tinted until words
    on it read well. lift: it lies on a light page. Returns the ink for those words."""
    import hashlib

    from PIL import Image, ImageFilter
    bx, by, bw, bh = box
    with Image.open(path) as im:
        im = im.convert("RGB")
        k = im.width / bw
        cut = im.crop(tuple(int(v * k) for v in (x - bx, y - by, x - bx + w, y - by + hgt)))
    small = cut.resize((max(8, cut.width // 4), max(8, cut.height // 4))).filter(ImageFilter.GaussianBlur(max(3, cut.width / 90)))
    lums = sorted(S._lum("%02X%02X%02X" % q) for q in small.resize((16, 12)).getdata())
    low, high = lums[6], lums[-7]
    ends = sorted(("dk1", "lt1", "dk2"), key=lambda c: S._lum(S.palette[c]))
    dark = dark if dark is not None else (low + high) / 2 < 0.42
    tint, ink = (ends[0], ends[-1]) if dark else (ends[-1], ends[0])
    mix = lambda lum, t, a: lum * (1 - a) + S._lum(S.palette[t]) * a
    ratio = lambda a: (S._lum(S.palette[ink]) + 0.05) / (mix(high, tint, a) + 0.05) if dark else (mix(low, tint, a) + 0.05) / (S._lum(S.palette[ink]) + 0.05)
    alpha = next((a / 100 for a in range(34 if dark else 46, 90, 4) if ratio(a / 100) >= 7), 0.9)
    rgb = tuple(int(S.palette[tint][i:i + 2], 16) for i in (0, 2, 4))
    small = Image.blend(small, Image.new("RGB", small.size, rgb), alpha)
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, "glass_" + hashlib.md5(f"{path}{x:.2f}{y:.2f}{w:.2f}{hgt:.2f}{alpha}{rgb}".encode()).hexdigest()[:10] + ".png")
    small.save(out)
    pic = _kit.turned(S, s.shapes.add_picture(out, h.Inches(x), h.Inches(y), h.Inches(w), h.Inches(hgt)), path)
    pic.auto_shape_type = MSO_SHAPE.OVAL if round_ else MSO_SHAPE.ROUNDED_RECTANGLE
    if not round_:
        av = pic._element.spPr.find(h.qn("a:prstGeom")).find(h.qn("a:avLst"))
        if av is None:
            av = h.etree.SubElement(pic._element.spPr.find(h.qn("a:prstGeom")), h.qn("a:avLst"))
        h.etree.SubElement(av, h.qn("a:gd"), name="adj", fmla=f"val {int(radius / min(w, hgt) * 100000)}")
    pic.line.width = h.Pt(1)
    if lift:                                                  # on a light page: a fine edge and a soft shadow, or the glass melts into it
        h.line(pic, ("dk1", None, None, 16), 0.75)
        h.shadow(pic, blur=26, dist=9, alpha=20, angle=90)
    else:
        h.line(pic, ("lt1", None, None, 55), 1.0)
    pic.name = "Infographic_glass_card"
    h.describe_shape(pic, None)
    return ink


def _light_foot(d, s, ink, source: str, x: float, w: float, notes: str):
    """Source, deck name and page on a picture that runs to the slide's lower edge."""
    S = d.S
    if source:
        d.cite(s, S, source, x, w, color=ink)
    sd.deck_line(s, S, x, H - 0.42, w, d.footer, d.page, color=ink)
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    if d.rtl:
        rc._mirror_slide(s, S)
    return s


def frame(d, title, emphasis, picture, points=(), figure=None, text="", kicker="", credit="", source="", notes="", cover=False,
          subtitle="", focus=(0.5, 0.5)):
    """The picture in a soft frame that makes room for the title: the frame steps back line by line where the words stand. The points
    lie on frosted glass over the picture's foot."""
    S = d.S
    s = d.slide(background="flat", title=title)
    say = claim(title, emphasis)
    x0, x1 = S.margin, W - S.margin
    top = 0.5 + (0.12 if getattr(S, "frame", "") == "topline" else 0)
    bot = H - (0.98 if source else 0.72)
    lead = 1.45 if d.rtl else 1.08
    upper = S.type_spec["title_case"] == "upper"
    for size in range(60 if cover else 40, 23, -1):          # at most three lines and half the picture's width
        most = 7.6 if cover else 6.6
        lines = rc._wrap(S, say.upper() if upper else say, size, most)
        if emphasis and emphasis not in title:               # the author's own break reads best, when each half keeps to one line
            own = [q.upper() if upper else q for q in (title, emphasis)]
            if len(lines) == 2 and all(rc._wide(S, q, size, "title") * 1.04 <= most - 0.2 for q in own):
                lines = own
        if len(lines) <= 3 and len(lines) * size * lead / 72 <= (2.7 if cover else 1.75):
            break
    if len(lines) > 1 and len(lines[-1].split()) == 1 and lines[-1] != emphasis:         # no word alone on the last line
        for w in (x / 10 for x in range(76 if cover else 66, 30, -1)):
            got = rc._wrap(S, say.upper() if upper else say, size, w)
            if len(got) > len(lines):
                break
            if len(got[-1].split()) > 1:
                lines = got
                break
    lh = size * lead / 72
    pad = 0.3
    ends = [x0 + rc._wide(S, q, size, "title") * 1.03 + pad for q in lines]
    for i in range(1, len(ends)):                            # steps of a real size, or none
        if abs(ends[i] - ends[i - 1]) < 0.55:
            ends[i] = ends[i - 1] = max(ends[i], ends[i - 1])
    for i in range(len(ends) - 2, -1, -1):
        if ends[i] - ends[i + 1] < 0.55:                       # the frame only steps back going down, never forward over a line
            ends[i] = max(ends[i], ends[i + 1])
            if ends[i] - ends[i + 1] < 0.55:
                ends[i + 1] = ends[i]
    head_h = 0.4 if cover else 0
    y = top + head_h
    out = [(x1, top), (x1, bot), (x0, bot)]
    ys = [y + lh * (i + 1) + (0.2 if i == len(lines) - 1 else 0.06) for i in range(len(lines))]
    out.append((x0, ys[-1]))
    for i in range(len(lines) - 1, -1, -1):
        out.append((ends[i], ys[i]))
        out.append((ends[i], ys[i - 1] if i else top))
    # a second step at the lower right carries the subtitle, as the title's counterpart
    if cover and subtitle:
        sz = next((z for z in (17, 16, 15, 14) if rc._tall(S, subtitle, 4.4, z, "strong", 1.2) <= 0.75), 13)
        sh = rc._tall(S, subtitle, 4.4, sz, "strong", 1.2) + 0.25
        sw = min(4.8, max(rc._wide(S, q, sz, "strong") for q in rc._wrap(S, subtitle, sz, 4.4, "strong")) + 0.5)
        out = [(x1, top), (x1, bot - sh), (x1 - sw, bot - sh), (x1 - sw, bot)] + out[2:]
    dir_ = os.path.join(d.out_dir, "frames")
    pw, ph = x1 - x0, bot - top
    path = _covered(_kit.facing(S, picture), pw, ph, dir_, focus)
    if S.__dict__.get("mirror"):
        S.__dict__.setdefault("_turned_files", set()).add(path)
    pic = _kit.turned(S, s.shapes.add_picture(path, h.Inches(x0), h.Inches(top), h.Inches(pw), h.Inches(ph)), path)
    clean = [q for i, q in enumerate(out) if q != out[i - 1]]
    h.soft_outline(pic, clean, 0.2 if S.radius > 0.02 else 0)
    pic.name = f"Infographic_{'cover_' if cover else ''}picture_frame_{S.type_name}"
    h.describe_shape(pic, f"Picture: {title}")
    if cover:
        d.cover_name(s, S, x0, top - 0.02)
    tf = h.textbox(s, x0, y, max(ends) - x0, len(lines) * lh + 0.05)
    told, plain = 0, len(title.split()) if S.title_move in ("accent", "color_word") and emphasis and emphasis not in title else 999
    if S.title_move == "accent" and not cover:
        plain = 0
    for i, q in enumerate(lines):                             # the emphasis keeps the deck's accent colour, wherever the line breaks fall
        par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        h.line_spacing(par, 0.98 if not d.rtl else 1.2)
        words = q.split()
        cut_ = max(0, min(len(words), plain - told))
        for part, col in ((" ".join(words[:cut_]), S.ink), (" ".join(words[cut_:]), S.accent_text())):
            if part:
                sd.srun(S, par, (" " if col != S.ink and cut_ else "") + part, col, size=size, font=S.fonts["title"], bold=S.type_name == "brand")
        told += len(words)
    s.shapes[-1].name = "Title_text"
    cards = [tuple(p) for p in points][:4]
    if figure and not cards:                                  # one figure: large, on one card
        cw = min(4.4, max(3.0, rc._wide(S, figure[1], 17, "strong") + 0.55))
        fz = rc._fit(S, [figure[0]], cw - 0.5, 34, 66 if cover else 58, "numeral")
        rows = [(figure[0], fz, "numeral", 0.95), (figure[1], 17, "strong", 1.08), (text, 14.5, "body", 1.22)]
        ch = fz / 72 * 1.2 + rc._tall(S, figure[1], cw - 0.5, 17, "strong", 1.08) + (rc._tall(S, text, cw - 0.5, 14.5, line=1.22) if text else 0) + 0.36
        cx, cy = (x0 + 0.28 if cover else x1 - 0.28 - cw), bot - 0.28 - ch
        ink = glass(s, S, path, (x0, top, pw, ph), cx, cy, cw, ch, dir_)
        flow(s, S, cx + 0.25, cy + 0.12, cw - 0.45, ch - 0.24, [(t, z, r, ink, ln) for t, z, r, ln in rows], anchor=MID)
    if cards:
        n = len(cards)
        gap = 0.2
        m = 0.28
        lim = x1 - (4.9 if cover and subtitle else 0) - (0.1 if cover and subtitle else m)
        cw = min(4.2, (lim - x0 - m - gap * (n - 1)) / n)
        tw = cw - 0.5
        hs, bs = sizes(S, cards, [tw] * n, 1.95 if n > 1 else 2.5)
        ch = max(tall(S, p, tw, hs, bs) for p in cards) + 0.42
        cy = bot - m - ch
        cx0 = x0 + m if n > 1 or cover else x1 - m - cw
        for i, p in enumerate(cards):
            cx = cx0 + i * (cw + gap)
            ink = glass(s, S, path, (x0, top, pw, ph), cx, cy, cw, ch, dir_, dark=None)
            callout(s, S, cx + 0.25, cy + 0.2 + tall(S, p, tw, hs, bs) / 2, tw, p, hs, bs, color=ink, muted=ink)
    if credit:
        rc.sl.photo_credit(s, S, credit, x1 - 4.2, bot + 0.02, 4.1)
    if cover and subtitle:
        sd.text(s, S, x1 - sw + 0.22, bot - sh + 0.17, sw - 0.2, sh - 0.12, subtitle, size=sz, role="strong", color=S.ink, line=1.2)
    if cover:
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        if d.rtl:
            rc._mirror_slide(s, S)
        return s
    return d.finish(s, notes, source)


_PLAIN_DATE = re.compile(r"^(?P<a>.*?)[\s,]*(?P<year>(?:19|20)\d\d|[\u0660-\u0669]{4})$")


def split_date(when: str) -> tuple:
    """("Mar", "2027") from "Mar 2027", ("12", "March") from "12 March", ("3", "Week") from "Week 3": the part to set large, the rest small."""
    w = str(when).strip()
    m = _PLAIN_DATE.match(w)
    if m and m.group("a"):
        return m.group("a").strip(), m.group("year")
    if re.fullmatch(r"\S+", w):
        return w, ""
    m = re.match(r"^([^\d]*?)\s*(\d[\d\s\u2013:.-]*)\s*(.*)$", w)
    if m:
        return m.group(2).strip(), " ".join(q for q in (m.group(1).strip(), m.group(3).strip()) if q)
    return w, ""


def horizon(d, kicker, title, emphasis, phases, path, source="", notes="", credit=""):
    """The dates rise at display size from behind a cut-out landscape along the slide's foot; the work of each date stands above it,
    between dashed rules."""
    S = d.S
    slot = rc._field(d)
    s = d.slide(background="flat", title=title)
    full = W - 2 * S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    n = len(phases)
    cw = full / n
    edge = 0.62 if getattr(S, "frame", "") == "rail" else 0
    pw = W - edge
    path = _kit.facing(S, path)
    ph = pw / aspect(path)
    # the land: as low as its highest hill allows, at most 3.3 in tall, running off the slide's foot
    from PIL import Image
    with Image.open(path) as im:
        a = im.convert("RGBA").getchannel("A").point(lambda v: 255 if v > 60 else 0).getbbox() or (0, 0, im.width, im.height)
        t0, b0 = a[1] / im.height, a[3] / im.height
    land = (b0 - t0) * ph
    show = min(land, 2.6)
    py = H - show - t0 * ph                                    # the picture's upper edge; what hangs below the slide is cropped
    parts = [split_date(p[0]) for p in phases]
    tw = cw - 0.35
    top = y0 + 0.1
    for tz, bz in ((20, 15), (19, 14.5), (18, 14), (17, 13.5), (16, 13), (15, 12.5), (14, 12)):
        th = max(rc._tall(S, p[1], tw, tz, "strong", 1.1) for p in phases)
        bh = max(rc._tall(S, p[2], tw, bz, line=1.25) for p in phases)
        if th + bh <= 1.55:
            break
    big = min(rc._fit(S, [p[0] for p in parts], tw - (0.05 if not any(p[1] for p in parts) else 0.1), 30, 150, "numeral"), 150)
    lines = [edge_of(path, (edge, py, pw, ph), S.margin + i * cw, S.margin + i * cw + tw * 0.8, "top") for i in range(n)]
    word = 0.34 if any(p[1] for p in parts) and any(rc._wide(S, b, big, "numeral") + rc._wide(S, q, 16, "strong") + 0.18 > cw - 0.2 for b, q in parts if q) else 0
    ceil = top + th + bh + 0.3 + word                         # the words end here
    unit = max(rc._glyphs(S, p[0], 100)[1] for p in parts) / 100      # letter height per point
    ch = max(0.5, min([big * unit] + [(q - ceil) / 0.9 for q in lines]))      # the land hides a tenth of each date
    big = ch / unit
    feet = [min(q + 0.1 * ch, H - 1.0) for q in lines]
    for i, (p, (b, small), foot) in enumerate(zip(phases, parts, feet)):
        x = S.margin + i * cw
        if i:
            ln = h.connector(s, x - 0.18, top + 0.05, x - 0.18, foot + 0.4, c=(S.ink, None, None, 60), w=1, dash="dash")
            ln.name = "Rule"
        flow(s, S, x, top, tw, th + bh, [(p[1], tz, "strong", S.ink, 1.08), (p[2], bz, "body", S.muted, 1.22)])
        bh_ = big / 72 * 1.2
        col = S.accent_text()
        sd.text(s, S, x - 0.03, foot - rc._glyphs(S, b, big)[0], tw + 0.3, bh_, b, size=big, role="numeral", color=col, line=1.0)
        s.shapes[-1].name = f"Infographic_timeline_date_{S.type_name}"
        if small:
            bw = rc._wide(S, b, big, "numeral")
            sw = rc._wide(S, small, 16, "strong") + 0.12
            if not word:
                sd.text(s, S, x + bw + 0.06, foot - ch - 0.02, sw, 0.32, small, size=16, role="strong", color=S.ink)
            else:
                sd.text(s, S, x, foot - ch - 0.36, tw, 0.32, small, size=16, role="strong", color=S.ink)
    pic = _kit.turned(S, s.shapes.add_picture(path, h.Inches(edge), h.Inches(py), h.Inches(pw), h.Inches(ph)), path)
    over = py + ph - H                                         # crop what lies below the slide, and the empty sky
    pic.crop_bottom = max(0.0, over / ph)
    pic.crop_top = max(0.0, t0 - 0.01)
    pic.top, pic.height = h.Inches(py + (t0 - 0.01) * ph), h.Inches(ph - max(0, over) - (t0 - 0.01) * ph)
    pic.name = f"Infographic_timeline_horizon_{S.type_name}"
    h.describe_shape(pic, f"Landscape: {title}")
    ends = sorted(("dk1", "lt1", "dk2"), key=lambda c: S._lum(S.palette[c]))
    veil = sd.card(s, S, edge, H - 1.25, pw, 1.25, fill=ends[0], radius=0, shadow=False)
    veil.name = "Background_tint_veil"
    h.gradn(veil, [(ends[0], None, None, 0), (ends[0], None, None, 80)], ang=90, positions=[0, 62])
    if credit:
        rc.sl.photo_credit(s, S, credit, W - 4.2, H - 0.12, 4.0, on_photo=True)
    return _light_foot(d, s, ends[-1], source, S.margin, full - 1, notes)


# ------------------------------------------------------------------------------------------- 3-5 figures
def showcase(d, s, kicker, title, emphasis, stats, insight, points, names, source, notes):
    """The lead figure on a colour tile whose object breaks out of its top; the other figures on a mosaic under the title."""
    S = d.S
    slot = rc._field(d)
    F = rc._on_field(S, slot)
    full = W - 2 * S.margin
    lw = 4.75
    lx = W - S.margin - lw
    bot = H - 0.98
    hw = full - lw - 0.45
    y0 = sd.head(s, S, kicker, title, emphasis, w=hw, size=min(S.type_spec["title_size"][0], rc._fit(S, [title, emphasis], hw, 24, 60))) + 0.1
    ty = 2.3
    c = sd.card(s, S, lx, ty, lw, bot - ty, fill=slot, shadow=False)
    c.name = f"Infographic_number_showcase_{S.type_name}"
    val, lab = str(stats[0][0]), str(stats[0][1])
    fz = rc._fit(S, [val], lw - 0.6, 48, 104, "numeral")
    lz = next((z for z in (19, 18, 17, 16, 15) if rc._tall(S, lab, lw - 0.6, z, "strong", 1.1) <= 0.75), 14)
    fh = fz / 72 * 1.1 + rc._tall(S, lab, lw - 0.6, lz, "strong", 1.1)
    head_ = 0.62 if getattr(S, "frame", "") == "topline" else 0.45
    thing(s, S, names[0], lx - 0.3, head_, lw + 0.3 + min(0.25, S.margin - 0.1), bot - fh - 0.3 - head_, on=slot)
    flow(s, F, lx + 0.3, bot - fh - 0.2, lw - 0.55, fh + 0.05, [(val, fz, "numeral", F.ink, 0.9), (lab, lz, "strong", F.ink, 1.1)])
    cells = [(str(t[0]), str(t[1])) for t in stats[1:]] + [(str(p[0]), str(p[1])) if isinstance(p, (tuple, list)) else ("", str(p)) for p in points]
    cells = cells[:4]
    if insight and len(cells) < 4:
        cells.append(("", insight))
    elif insight:
        iz = 15
        ih = rc._tall(S, insight, hw, iz, line=1.25)
        sd.text(s, S, S.margin, y0, hw, ih, insight, size=iz, color=S.ink, line=1.25)
        y0 += ih + 0.15
    n = len(cells)
    rows = [cells] if n <= 2 and bot - y0 < 2.6 else [[q] for q in cells] if n <= 2 else [cells[:2], cells[2:]]
    if n == 3:
        rows = [cells[:2], cells[2:]]
    g = 0.16
    share = [1.0 if any(v for v, _ in row) else 0.55 for row in rows]
    heights = [(bot - y0 - g * (len(rows) - 1)) * q / sum(share) for q in share]
    own = dict(zip([str(t[1]) for t in stats[1:]], names[1:]))
    k = 0
    for i, row in enumerate(rows):
        rh = heights[i]
        for j, (v, l) in enumerate(row):
            tw = (hw - g * (len(row) - 1)) / len(row)
            tx, yy = S.margin + j * (tw + g), y0 + sum(heights[:i]) + i * g
            k += 1
            plain = not v
            strong = k == n and not plain and n > 1             # one tile in the opposite tone keeps the mosaic from fading
            T = S
            if strong:
                T = rc._on_field(S, S.ink if isinstance(S.ink, str) else "dk1")
            if not plain:
                sd.card(s, S, tx, yy, tw, rh, fill=(S.ink if isinstance(S.ink, str) else "dk1") if strong else soft(S), shadow=False).name = "Infographic_tile"
            name = own.get(l)
            ow = min(tw * 0.42, rh * 0.95) if name and tw > 2.6 else 0
            if ow and v:                                      # the figure keeps its line: the object beside it gives way
                ow = min(ow, tw - 0.45 - rc._wide(S, v, 30, "numeral") * 1.06)
                ow = ow if ow > 0.75 else 0
            ww = tw - 0.45 - (ow - 0.1 if ow else 0)
            if ow:
                thing(s, S, name, tx + tw - ow - 0.12, yy + 0.12, ow, rh - (0.12 if _runs(S, name) else 0.27), on=(S.ink if isinstance(S.ink, str) else "dk1") if strong else None)
            high = bool(v) and rh > 1.75
            vz = min(rc._fit(S, [v], ww, 24, 88 if high else 60, "numeral"), rh * 34) if v else 0
            room = rh - 0.3 - vz / 72 * 1.2
            z = next((q for q in (20, 19, 18, 17, 16, 15, 14, 13) if (q < 19 or plain or high) and rc._tall(S, l, ww, q, line=1.2) <= room), 12.5)
            if high:                                          # a tall tile: the figure at its top, large, the words at its foot
                flow(s, T, tx + 0.24, yy + 0.14, ww, vz / 72 * 1.2, [(v, vz, "numeral", T.ink, 0.95)])
                lh = rc._tall(S, l, ww, z, line=1.18)
                flow(s, T, tx + 0.24, yy + rh - 0.16 - lh, ww, lh, [(l, z, "body", T.ink, 1.18)], anchor=BOT)
            else:
                flow(s, T, tx + (0.24 if not plain else 0), yy + 0.14, ww + (0.2 if plain else 0), rh - 0.28,
                     [(v, vz, "numeral", T.ink, 0.95), (l, z, "body", T.ink, 1.18)], anchor=TOP if v else MID)
    return d.finish(s, notes, source)


def bubbles(d, s, kicker, title, emphasis, stats, insight, points, path, source, notes, shares=None):
    """The object in the middle and the figures on frosted glass discs that lie over it, the lead figure on the largest."""
    from PIL import Image, ImageDraw, ImageFilter
    S = d.S
    slot = rc._field(d)
    full = W - 2 * S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full * 0.62)
    n = len(stats)
    ar = aspect(path)
    cx = W * 0.56
    foot = H - 0.7
    line = max(rc._wide(S, q, S.type_spec["title_size"][0], "title") for q in ((title, emphasis) if emphasis else sd._balanced(S, title, S.type_spec["title_size"][0], full * 0.62)) if q)
    ow = min(6.2, 5.6 * ar)
    head_room = 0.6 if S.margin + line < cx - ow / 2 - 0.1 else y0      # beside a short title the object may rise to the slide's top
    oh = min(5.6, 6.2 / ar, foot - head_room)
    ow = oh * ar
    box = (cx - ow / 2, foot - oh if is_cut(S, path) else max(head_room, min(foot - oh, 4.0 - oh / 2)), ow, oh)
    path = _kit.facing(S, path)
    halo = 2.7
    hc = h.shape(s, MSO_SHAPE.OVAL, cx - halo, 4.0 - halo, 2 * halo, 2 * halo, f=slot)
    hc.name = f"Infographic_number_bubbles_{S.type_name}"
    pic = _kit.stand(s, S, path, *box, on=slot, shadow="", alt=title)
    pic.name = f"Infographic_object_{S.type_name}"
    # the same scene as pixels, for the glass to blur
    k = 90
    page = S.palette[S.bg if isinstance(S.bg, str) else "lt1"]
    im = Image.new("RGB", (int(W * k), int(H * k)), "#" + page)
    dr = ImageDraw.Draw(im)
    dr.ellipse([(cx - halo) * k, (4.0 - halo) * k, (cx + halo) * k, (4.0 + halo) * k], fill="#" + S.palette[slot])
    with Image.open(path) as o:
        o = o.convert("RGBA").resize((max(1, int(ow * k)), max(1, int(oh * k))))
        im.paste(o, (int(box[0] * k), int(box[1] * k)), o)
    import hashlib
    os.makedirs(os.path.join(d.out_dir, "frames"), exist_ok=True)
    scene = os.path.join(d.out_dir, "frames", "scene_" + hashlib.md5(f"{path}{page}{S.palette[slot]}{box}".encode()).hexdigest()[:10] + ".png")
    im.save(scene)
    if S.__dict__.get("mirror"):
        S.__dict__.setdefault("_turned_files", set()).add(scene)
    big = 1.72
    r = {3: 1.32, 4: 1.24, 5: 1.12}.get(n, 1.3)
    spots = {2: [(-2.75, 5.0), (2.7, 3.0)], 3: [(-2.6, 4.75), (2.55, 2.45), (2.75, 5.2)], 4: [(-2.6, 4.75), (2.35, 1.95), (3.15, 4.2), (1.15, 5.75)],
             5: [(-2.55, 4.6), (1.95, 1.65), (3.2, 3.3), (3.0, 5.55), (0.45, 5.75)]}[n]
    if shares:                                               # the same measure: areas to scale
        rs = [big * math.sqrt(max(0.12, q / max(shares))) for q in shares]
    else:
        rs = [big] + [r] * (n - 1)
    for (dx, yy), rr, (v, l) in zip(spots, rs, [(str(t[0]), str(t[1])) for t in stats]):
        xx = cx + dx
        yy = min(yy, H - 0.62 - rr)
        ink = glass(s, S, scene, (0, 0, W, H), xx - rr, yy - rr, 2 * rr, 2 * rr, os.path.join(d.out_dir, "frames"), round_=True, dark=bool(S.dark), lift=not S.dark)
        ww = rr * 1.5
        vz = rc._fit(S, [v], ww, 18, 60 if rr > 1.5 else 36, "numeral")
        z = next((q for q in (16, 15, 14, 13, 12) if rc._tall(S, l, ww, q, line=1.1) <= rr * 0.72), 11.5)
        flow(s, S, xx - ww / 2, yy - rr * 0.8, ww, rr * 1.6, [(v, vz, "numeral", ink, 0.95), (l, z, "body", ink, 1.1)], align=PP_ALIGN.CENTER, anchor=MID)
    say = ([insight] if insight else []) + [p if isinstance(p, str) else f"{p[0]} {p[1]}" for p in points]
    tw = cx - 2.6 - big - S.margin - 0.25
    if say and tw > 1.9:
        flow(s, S, S.margin, y0 + 0.25, tw, H - 1.15 - y0, [(q, 15 if i == 0 else 13.5, "body", S.ink if i == 0 else S.muted, 1.25) for i, q in enumerate(say[:3])])
    return d.finish(s, notes, source)


def flank(d, kicker, title, emphasis, points, path, center=None, source="", notes="", credit="", screen=()):
    """The object (best: a person) in the middle of the slide's foot, in front of two columns of bars that carry the points."""
    S = d.S
    slot = rc._field(d)
    s = d.slide(background="flat", title=title)
    full = W - 2 * S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    pts = [tuple(p) for p in points][:8]
    n = len(pts)
    nl = (n + 1) // 2
    ar = aspect(path)
    cut, path = is_cut(S, path), _kit.facing(S, path)
    floor = H - 0.98
    longest = max(rc._wide(S, q, S.type_spec["title_size"][0], "title") for q in (title, emphasis) if q) if emphasis else full
    free = S.margin + longest < W / 2 - 0.9                    # a short title leaves room for a head beside it
    oh = min(5.0, floor - (max(0.75, y0 - 1.0) if free else y0), 4.6 / ar)
    ow = oh * ar
    cx = W / 2 + 0.25
    box = (cx - ow / 2, floor - oh, ow, oh)
    top = y0 + 0.25
    g = 0.14
    rh = (floor - top - g * (nl - 1)) / nl
    half = (full - 0.3) / 2
    widths = []
    for i, p in enumerate(pts):
        k = i if i < nl else i - nl
        y = top + k * (rh + g)
        if i < nl:
            widths.append(max(1.6, min(half, edge_of(path, box, y, y + rh, "left") - S.margin) - 0.75))
        else:
            widths.append(max(1.6, W - S.margin - max(W / 2 + 0.15, edge_of(path, box, y, y + rh, "right")) - 0.75))
    hs, bs = sizes(S, pts, widths, rh - 0.14)
    for i, p in enumerate(pts):
        left = i < nl
        k = i if left else i - nl
        y = top + k * (rh + g)
        x = S.margin if left else W / 2 + 0.15
        c = sd.card(s, S, x, y, half, rh, fill=soft(S), shadow=False)
        c.name = f"Infographic_object_flank_{S.type_name}" if i == 0 else "Infographic_row"
        if left:
            dot(s, S, x + 0.32, y + rh / 2, slot if S._dist(S.palette[slot], S.palette["lt1"]) > 40 else S.ink, r=0.085)
            callout(s, S, x + 0.6, y + rh / 2, widths[i], p, hs, bs)
        else:
            dot(s, S, x + half - 0.32, y + rh / 2, slot if S._dist(S.palette[slot], S.palette["lt1"]) > 40 else S.ink, r=0.085)
            callout(s, S, x + half - 0.6 - widths[i], y + rh / 2, widths[i], p, hs, bs, align=PP_ALIGN.RIGHT)
    r = min(1.9, oh * 0.42)
    pic = _kit.stand(s, S, path, *box, shadow="" if cut else "ground", alt=title)
    pic.name = f"Infographic_object_{S.type_name}"
    rc._device_screen(d, s, path, screen)
    return d.finish(s, notes, source)


def cells(d, kicker, title, emphasis, phases, path, source="", notes="", credit=""):
    """A history as a grid over the whole slide: the title in the first cells, a date in each of the others, and the object standing
    across the cells at the right."""
    S = d.S
    slot = rc._field(d)
    F = rc._on_field(S, slot)
    s = d.slide(background="flat", title=title)
    n = len(phases)
    foot = H - (0.95 if source else 0.62)
    edge = 0.62 if getattr(S, "frame", "") == "rail" else 0
    cw, rh = (W - edge) / 4, foot / 3
    spots = [(0, 1), (1, 1), (0, 2), (1, 2)][:n] if n <= 4 else [(0, 1), (1, 1), (0, 2), (1, 2), (2, 2)] if n == 5 else [(0, 1), (1, 1), (0, 2), (1, 2), (2, 2), (3, 2)]
    for c_ in range(4):                                      # the tinted fields of the grid
        for r_ in range(3):
            if (c_ + r_) % 2 and (c_, r_) != (1, 0) and not (r_ == 2 and c_ > 1 and n > 4):
                q = sd.card(s, S, edge + c_ * cw, r_ * rh, cw, rh, fill=soft(S), radius=0, shadow=False)
                q.name = "Panel"
    if n > 4:                                                # the last date is the ground the object stands on
        c, r = spots[-1]
        q = sd.card(s, S, edge + c * cw, r * rh, W - edge - c * cw, rh, fill=slot, radius=0, shadow=False)
        q.name = "Infographic_cell"
    named = d.lead_date if n <= 4 else n - 1                  # the date that stands on colour
    if n <= 4 and named is not None:
        c, r = spots[named]
        sd.card(s, S, edge + c * cw, r * rh, cw, rh, fill=slot, radius=0, shadow=False).name = "Infographic_cell"
    m = max(S.margin - edge, 0.3)
    hw = 2 * cw - m - 0.3
    size = min(S.type_spec["title_size"][0], rc._fit(S, [title, emphasis], hw, 22, 60), (rh - 0.75) * 36 / (1.5 if d.rtl else 1.22))
    sd.head(s, S, kicker, title, emphasis, x=edge + m, w=hw, size=size)
    ar = aspect(path)
    cut, path = is_cut(S, path), _kit.facing(S, path)
    room_w = 2 * cw - (0.2 if n < 6 else 0.0)
    base = 2 * rh + (0 if cut or n == 6 else 0.12) if n > 4 else foot - (0 if cut else 0.15)
    oh = min(base - (0.62 if getattr(S, "frame", "") == "topline" else 0.4), room_w * 1.02 / ar)
    ow = oh * ar
    ox = W - 2 * cw + (room_w - ow) / 2
    pic = _kit.stand(s, S, path, ox, base - oh, ow, oh, on=slot if n > 4 else None, shadow="" if cut else "ground", alt=title)
    pic.name = f"Infographic_timeline_cells_{S.type_name}"
    tw = cw - m - 0.15
    dz = min(34, rc._fit(S, [p[0] for p in phases], tw, 18, 40, "numeral"))
    room = rh - 0.35 - dz / 72 * 1.2
    wide = lambda i: 2 * cw - 0.6 if n == 5 and i == 4 else tw      # the last date of five has two cells
    for hs, bs in ((18, 14.5), (17, 14), (16, 13.5), (15, 13), (14, 12.5), (13.5, 12)):
        if all(rc._tall(S, p[1], tw, hs, "strong", 1.08) + rc._tall(S, p[2], tw, bs, line=1.2) <= room for p in phases):
            break
    for i, (p, (c, r)) in enumerate(zip(phases, spots)):
        T = F if i == named else S
        flow(s, T, edge + c * cw + (m if c == 0 else 0.3), r * rh + (0.2 if i < 4 else 0.26), wide(i), rh - 0.3,
             [(p[0], dz, "numeral", T.ink if T is F else S.accent_text(), 0.95), (p[1], hs, "strong", T.ink, 1.08), (p[2], bs, "body", T.ink if T is F else S.muted, 1.2)])
    if credit:
        rc.sl.photo_credit(s, S, credit, W - 4.2, foot + 0.02, 4.0)
    return d.finish(s, notes, source)


def giant(d, title, emphasis, subtitle, figs, path, notes=""):
    """Cover: the headline figure (or the key word) as large as the slide, the object standing in front of its end."""
    S = d.S
    slot = rc._field(d)
    F = rc._on_field(S, slot)
    s = d.slide(background="flat", title=title)
    sd.paint_background(s, S, "flat", fill_role=slot)
    val, lab = str(figs[0][0]), str(figs[0][1])
    ar = aspect(path)
    cut, path = is_cut(S, path), _kit.facing(S, path)
    size, th, bw = rc._big_title(S, claim(title, emphasis), "", 7.4, 40, 1.45, bool(d.rtl), lines=2)
    top = 0.62
    d.cover_name(s, F)
    sd.title(s, F, claim(title, emphasis), "", move="plain", x=S.margin, y=0.85, w=bw, hgt=th, size=size, fitted=True)
    # the figure as large as height and width allow; the object stands in front of its last part, never of more than a quarter
    wide = ar >= 1.15
    low = 0.0 if d.rtl else rc._tail(S, val, 72)               # a comma or the foot of a "$" stays clear of the line below
    fz = min(rc._fit(S, [val], 7.6 if wide else 9.0, 90, 460, "numeral"), (H - 0.85 - th - 1.1) * 72 / (0.86 + low))
    fw = rc._wide(S, val, fz, "numeral")
    end = fw - rc._wide(S, val[:-1], fz, "numeral") if len(val) > 1 else fw
    floor = H if cut else H - 0.55
    ox = S.margin + fw - min(0.16 * fw, 0.3 * end)            # it covers a corner of the last letter, which stays readable
    ow = min(W - ox + (0.3 if wide else -0.3), 9.2, (6.3 if not cut else 6.8) * ar)
    if not wide:                                              # a slim object: in the middle of the room that is left
        ox = max(ox, min(W - ow - 0.35, ox + (W - ox - ow) / 2))
    oh = ow / ar
    fh = fz / 72 * 1.2
    yy = H - 1.1 - max(0.12, low * fz / 72) - rc._glyphs(S, val, fz)[0]
    sd.text(s, F, S.margin - fz / 72 * 0.04, yy, fw * 1.1 + 0.3, fh, val, size=fz, role="numeral", color=F.ink, line=1.0)
    s.shapes[-1].name = f"Infographic_cover_giant_{S.type_name}"
    pic = _kit.stand(s, S, path, ox, floor - oh, ow, oh, on=slot, shadow="" if cut else "ground", alt=title)
    pic.name = f"Infographic_cover_object_{S.type_name}"
    lw = max(3.0, edge_of(path, (ox, floor - oh, ow, oh), H - 1.0, H - 0.4, "left") - S.margin - 0.2)
    sd.text(s, F, S.margin, H - 0.98, lw, 0.6, lab + (f"  /  {subtitle}" if subtitle else ""), size=17, role="strong", color=F.ink, line=1.1)
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    if d.rtl:
        rc._mirror_slide(s, S)
    return s


# ------------------------------------------------------------------------------------------- the closing slide
def closing(d, title, emphasis, decision, figures, steps, kicker, source, notes, path):
    """The ask on the deck's colour with the deck's own object standing large beside it, as the cover's counterpart."""
    S = d.S
    slot = rc._field(d)
    F = rc._on_field(S, slot)
    s = d.slide(background="flat", title=title)
    ar = aspect(path)
    cut, path = is_cut(S, path), _kit.facing(S, path)
    sd.paint_background(s, S, "flat", fill_role=slot)
    wide = ar > 1.15
    ow = 6.6 if wide else min(4.6, 6.4 * ar)
    oh = ow / ar
    floor = H if cut else H - 0.6 if not wide else min(H - 0.7, 4.5 + oh / 2)
    ox = W - ow + (0.45 if wide else -0.4)
    box = (ox, floor - oh, ow, oh)
    r = max(2.5, oh * 0.5)
    halo = h.shape(s, MSO_SHAPE.OVAL, ox + ow / 2 - r + (0.2 if wide else 0), min(floor - oh / 2, 4.1) - r, 2 * r, 2 * r, f=(F.ink, None, None, 10))
    halo.name = "Decor_halo"
    h.describe_shape(halo, None)
    pic = _kit.stand(s, S, path, *box, on=slot, shadow="" if cut else "ground", alt=title)
    pic.name = f"Infographic_ask_object_{S.type_name}"
    lw = min(8.4, ox - S.margin - 0.15) if not wide else 6.3
    sd.label(s, F, S.margin, 0.6, lw, kicker)
    say, more = claim(title, emphasis), ""
    room = min(8.2, edge_of(path, box, 0.9, 2.6, "left") - S.margin - 0.15)
    size, th, bw = rc._big_title(S, say, "", room, 54, 1.9, bool(d.rtl))
    if emphasis and emphasis not in title:                     # broken where the author broke it, when that costs little size
        own = rc._big_title(S, title, emphasis, room, 54, 1.9, bool(d.rtl))
        if own[0] >= 0.85 * size:
            (size, th, bw), say, more = own, title, emphasis
    sd.title(s, F, say, more, move="plain", x=S.margin, y=0.98, w=bw, hgt=th, size=size, fitted=True)
    y = 0.98 + th + 0.1
    figs, st = list(figures)[:3], list(steps)[:4]
    dz = next((z for z in (20, 19, 18, 17, 16, 15) if rc._tall(S, decision, lw - 0.2, z, line=1.25) <= 1.3), 14)
    dh = rc._tall(S, decision, lw - 0.2, dz, line=1.25)
    sd.text(s, F, S.margin, y, lw - 0.2, dh, decision, size=dz, color=F.ink, line=1.25)
    y += dh + 0.2
    n = max(1, len(st))
    foot = H - (0.95 if source else 0.65)
    sh = min(0.74, (foot - y - (1.35 if figs else 0)) / n)
    ty = foot - sh * n
    if figs:
        fw = lw / len(figs)
        fz = min(rc._fit(S, [str(f[0]) for f in figs], fw - 0.25, 22, 60, "numeral"), max(22, (ty - y - 0.75) * 72 / 1.15))
        for i, (v, l) in enumerate(figs):
            flow(s, F, S.margin + i * fw, y, fw - 0.15, ty - y - 0.15, [(v, fz, "numeral", F.ink, 0.95), (l, 15, "strong", F.ink, 1.1)], anchor=MID)
    wz = rc._fit(S, [str(q[0]) for q in st] or ["-"], 1.75, 13, 22, "numeral")
    for i, (when, what) in enumerate(st):
        yy = ty + i * sh
        sd.card(s, F, S.margin, yy, lw - 0.3, 0.014, fill=F.ink, radius=0, shadow=False).name = "Rule"
        sd.text(s, F, S.margin, yy, 1.85, sh, when, size=wz, role="numeral", color=F.ink, anchor=MID, line=1.0)
        z = next((q for q in (18, 17, 16, 15, 14, 13) if rc._tall(S, what, lw - 2.3, q, line=1.1) <= sh), 12.5)
        sd.text(s, F, S.margin + 1.95, yy, lw - 2.25, sh, what, size=z, color=F.ink, anchor=MID, line=1.0)
    return rc._ask_close(d, s, F, S.margin, lw, source, notes)
