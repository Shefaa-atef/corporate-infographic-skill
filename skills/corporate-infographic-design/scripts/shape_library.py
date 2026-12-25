"""Infographic shape library: the 'shapes that hold information' from the infographic reference board,
drawn as native, editable PowerPoint shapes in the active Style DNA.

Every function takes the slide, the Style (from style_dna.roll_style) and a box, plus plain data:
    items = [("01", "Title", "One-line body"), ...]   # most functions
    stats = [("85%", "label", weight), ...]           # value shapes
All colours are theme slots; all text is real text. Functions return the list of created shapes.

Catalogue (see references/shape-catalogue.md for when to use each):
  process / journey : winding_road, staircase, spine_list, numeral_rows, fan_steps
  structure / parts : orbit_hub, honeycomb, ring_cycle, layer_stack, half_dome, venn_chain, petal_quad
  numbers           : bubble_cluster, stat_columns, tube_bars, gauge, harvey_row
  compare / judge   : balance, heat_matrix, target_rings
  media             : photo_or_art
  cutout objects    : cutout_hero (+badges), cutout_callouts, cutout_row, cutout_cards  (scripts/cutout.py makes the PNGs)
  scenes & people  : scene, object_split, person_hub, team_cards, risk_map; sticker, hex_badge, ghost_type
"""
from __future__ import annotations

import math
import re
import os
import sys
import tempfile
from typing import Optional, Sequence

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import pptx_helpers as h  # noqa: E402
import style_dna as sd  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402

L, C, R = PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.RIGHT


# --------------------------------------------------------------------------- shared helpers
def series(S, n: int, start: int = 0, min_ratio: float = 1.35):
    """n harmonious fills for multi-item shapes (theme slots), rotated by the style seed.
    Slots too close to the slide background are skipped so every shape stays visible."""
    if S.dark:
        base = ["accent1", "accent2", "lt2", "accent4", "accent3", "dk2", "lt1"]
    else:
        base = ["accent1", "accent2", "accent3", "dk2", "accent4", "lt2", "dk1"]
    bg = "dk1" if S.dark else "lt1"
    seen, ok = set(), []
    for k in base:
        hx = S.palette[k]
        if hx in seen or S.contrast(k, bg) < min_ratio:
            continue
        seen.add(hx)
        ok.append(k)
    ok = ok or ["accent1", "accent2"]
    off = (S.seed + start) % 2 if n <= 3 and len(ok) > 2 else 0
    seq = ok[off:] + ok[:off]
    return [seq[i % len(seq)] for i in range(n)]


def P(S):
    """Primary fill that is visible on this style's background."""
    return series(S, 1)[0]


def Q(S):
    """Secondary / pop fill, distinct from P."""
    sq = series(S, 3)
    return sq[1] if len(set(sq)) > 1 else sq[0]


def _ar(S, *texts) -> bool:
    """Should this shape lay itself out right to left? Not when the whole slide gets mirrored afterwards
    (recipes.py sets S.mirror), or it would be reversed twice."""
    return sd.is_arabic(*texts) and not getattr(S, "mirror", False)


def _on(S, fill):
    return S.on(fill) if isinstance(fill, str) else S.ink


def _pt_fit(txt: str, w_in: float, max_pt: float, min_pt: float = 8.0, k: float = 0.52) -> float:
    """Largest size (pt) at which a single line of txt fits w_in (rough average glyph width)."""
    n = max(1, len(txt))
    pt = w_in * 72 / (n * k)
    return max(min_pt, min(max_pt, pt))


def _num_fit(S, txt: str, w_in: float, max_pt: float, min_pt: float = 8.0) -> float:
    """_pt_fit for the numeral face, measured with the real font when it is installed (wide digits and "%"
    differ a lot between faces); a word that is wider than its box is split by PowerPoint."""
    from qa_check import _pil_font
    f = _pil_font(S.fonts["numeral"], False, 100)
    if f is None:                                            # font not installed: assume a wide fallback face
        return _pt_fit(txt, w_in, max_pt, min_pt, max(_k(S), 0.58))
    em = f.getlength(str(txt)) / 400
    return max(min_pt, min(_pt_fit(txt, w_in, max_pt, min_pt, _k(S)), (w_in - 0.05) * 72 / (em * 1.06)))


def icon(s, S, name: str, cx: float, cy: float, size: float, on=None, tier: str = "supporting"):
    """Place a built-in line icon (pptx_helpers' built-in set, 46 icons; sl.ICON_NAMES lists them) centred at (cx, cy), coloured to read on
    the fill `on` (a theme slot) or on the slide background. Unknown names are skipped with a warning."""
    col = S.on(on) if isinstance(on, str) else S.ink
    try:
        pic = h.svg_icon(s, name, cx - size / 2, cy - size / 2, size=size, primary=col, tier=tier)
    except KeyError as e:
        print(f"shape_library: {e}", file=sys.stderr)
        return None
    h.describe_shape(pic, None)
    return pic


ICON_NAMES = sorted(h._BUILTIN_SVG_ICONS)


def _k(S, role="numeral") -> float:
    """Average glyph width (em) of the style's display face, for fitting numbers on one line."""
    t = S.type_name
    return {"wide-display": 0.78, "condensed-caps": 0.44, "geometric-heavy": 0.62, "tech-mono": 0.6}.get(t, 0.56)


BODY_FLOOR = 11.5     # pt: no label body inside a shape goes below this


def _block(s, S, x, y, w, hgt, head, body="", align=None, head_pt=14, body_pt=11.5, color=None, muted=None,
           anchor=MSO_ANCHOR.TOP, head_role="strong"):
    if align is None:                       # natural alignment: left for Latin, right for Arabic
        align = R if _ar(S, head, body) else L
    head_pt, body_pt = max(head_pt, 13.0), max(body_pt, BODY_FLOOR)   # readable from the back of a room
    tf = h.textbox(s, x, y, w, hgt, anchor)
    p = tf.paragraphs[0]
    p.alignment = align
    h.line_spacing(p, 1.05)
    sd.srun(S, p, head, color or S.ink, size=head_pt, font=S.fonts[head_role])
    if body:
        q = tf.add_paragraph()
        q.alignment = align
        h.line_spacing(q, 1.18)
        h.para_spacing(q, before_pt=3)
        sd.srun(S, q, body, muted or S.muted, size=body_pt, font=S.fonts["body"])
    return tf


def _polar(cx, cy, r, deg):
    a = math.radians(deg)
    return cx + r * math.cos(a), cy - r * math.sin(a)


def _sector(s, cx, cy, r_out, r_in, a0, a1, f, ln=None, steps=None):
    steps = steps or max(8, int(abs(a1 - a0) / 4))
    pts = [_polar(cx, cy, r_out, a0 + (a1 - a0) * i / steps) for i in range(steps + 1)]
    if r_in > 0:
        pts += [_polar(cx, cy, r_in, a1 - (a1 - a0) * i / steps) for i in range(steps + 1)]
    else:
        pts.append((cx, cy))
    return h.freeform(s, pts, f=f, ln=ln)


def _circle_text(s, S, cx, cy, r, big, small="", fill="accent1", big_pt=None, color=None, role="numeral"):
    tf = h.textbox(s, cx - r * 0.86, cy - r * 0.7, r * 1.72, r * 1.4, MSO_ANCHOR.MIDDLE)
    p = tf.paragraphs[0]
    p.alignment = C
    h.line_spacing(p, 0.95)
    col = color or _on(S, fill)
    fit = _num_fit(S, big, r * 1.45, r * 40, 10)
    sd.srun(S, p, big, col, size=min(big_pt, fit) if big_pt else fit, font=S.fonts[role])
    if small:
        q = tf.add_paragraph()
        q.alignment = C
        h.line_spacing(q, 1.1)
        h.para_spacing(q, before_pt=2)
        sd.srun(S, q, small, col, size=max(10.0, min(12, r * 9)), font=S.fonts["body"])
    return tf


def _tagged(kind):
    """Name the first created shape Infographic_<kind>_<style> (qa_check counts it as a visual exhibit)."""
    def deco(fn):
        import functools

        @functools.wraps(fn)
        def wrap(s, S, *a, **k):
            out = fn(s, S, *a, **k)
            first = out[0] if isinstance(out, (list, tuple)) and out else out
            if isinstance(first, (list, tuple)) and first:
                first = first[0]
            try:
                first.name = f"Infographic_{kind}_{S.type_name}"
            except Exception:
                pass
            return out
        return wrap
    return deco


# --------------------------------------------------------------------------- process / journey
@_tagged("winding_road")
def winding_road(s, S, x, y, w, hgt, items, turns: float = 1.5, road_w: float = 0.34,
                 icons: Optional[Sequence[str]] = None, vehicle: Optional[str] = None,
                 out_dir: str = "work/cutouts"):
    """Thick road with a dashed centre line snaking left-to-right; numbered stops with alternating
    labels above / below. items: (tag, title, body[, metric]); metric (e.g. "-8 min", "+12%") sits in a
    chip on the road beside the stop, so the journey carries data, not just names. Board: roadmap pins.
    vehicle=cutout path (tram, van, bus...): the object drives ON the road at its start, so the topic's
    own thing sits inside the diagram rather than beside it."""
    out = []
    n = len(items)
    lead = min(2.1, w * 0.17) if vehicle else 0.0
    mid = y + hgt * 0.5
    amp = hgt * 0.16
    pts = []
    steps = 60
    for i in range(steps + 1):
        t = i / steps
        pts.append((x + w * t, mid + amp * math.sin(t * turns * 2 * math.pi + math.pi * 0.15)))
    road_c = "dk2" if not S.dark else ("lt1", None, None, 18)
    out.append(h.freeform(s, pts, ln=road_c, lw=road_w * 72, closed=False))
    out.append(h.freeform(s, pts, ln=("lt1", None, None, 85) if not S.dark else ("lt1", None, None, 60),
                          lw=1.4, closed=False, dash="dash"))
    fills = series(S, n)
    rtl = _ar(S, *[t for it in items for t in it])     # Arabic journeys run right to left
    for i, it in enumerate(items):
        tag, head, body = it[0], it[1], it[2]
        metric = it[3] if len(it) > 3 else ""
        t = (i + 0.5) / n
        sx, sw = (x, w - lead) if rtl else (x + lead, w - lead)     # stops leave room for the vehicle
        px = sx + sw * ((1 - t) if rtl else t)
        tt = (px - x) / w
        py = mid + amp * math.sin(tt * turns * 2 * math.pi + math.pi * 0.15)
        d = road_w * 1.55
        node = h.shape(s, MSO_SHAPE.OVAL, px - d / 2, py - d / 2, d, d, f=fills[i],
                       ln=S.bg, lw=2.5)
        out.append(node)
        if icons and i < len(icons) and icons[i]:
            icon(s, S, icons[i], px, py, d * 0.58, on=fills[i])
            if tag and tag not in head:            # the icon replaces the tag in the node: keep it in the label
                head = f"{tag}\u2003{head}"
        else:
            _circle_text(s, S, px, py, d / 2, tag, fill=fills[i], big_pt=_pt_fit(tag, d * 0.7, 15, 9))
        bw = min((w - lead) / n * 0.96, 2.6)
        above = (i % 2 == 0)
        band_top = mid - amp - road_w / 2 - 0.12       # labels never cross the road band
        band_bot = mid + amp + road_w / 2 + 0.12
        lab_h = 1.2
        by = band_top - lab_h if above else band_bot      # all labels above share one baseline, all below one top
        bx = px - bw / 2
        h.connector(s, px, py - d / 2 if above else py + d / 2, px, by + lab_h if above else by,
                    c=S.muted, w=1, dash="sysDot")
        _block(s, S, bx, by, bw, lab_h, head, body, align=C, head_pt=16, body_pt=13,
               anchor=MSO_ANCHOR.BOTTOM if above else MSO_ANCHOR.TOP)
        if metric:                                   # the data point, on the far side of the node
            cw_ = max(0.75, len(metric) * 0.11 + 0.35)
            cy_ = py + d / 2 + 0.12 if above else py - d / 2 - 0.12 - 0.34
            chip = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, px - cw_ / 2, cy_, cw_, 0.34, f=S.pop, radius=0.17)
            chip.name = "Badge_card"
            sd.text(s, S, px - cw_ / 2, cy_ + 0.02, cw_, 0.3, metric, size=11.5, role="strong",
                    color=S.on(S.pop), align=C)
    if vehicle:
        vt = (lead * 0.5) / w if not rtl else 1 - (lead * 0.5) / w
        vx = x + w * vt
        vy = mid + amp * math.sin(vt * turns * 2 * math.pi + math.pi * 0.15)
        vw, vh = lead * 0.95, min(hgt * 0.42, lead * 0.8)
        _soft_ground(s, S, vx, vy + road_w * 0.35, vw * 0.75)
        pic, _ = _place_cutout(s, S, vehicle, vx - vw / 2, vy + road_w * 0.35 - vh, vw, vh, out_dir, True,
                               "Vehicle on the road", "rocket", on=S.bg)
        out.append(pic)
    return out


@_tagged("staircase")
def staircase(s, S, x, y, w, hgt, items):
    """Rising blocks (a step up per item) with the number on the tread and text on the riser.
    items: (number, title, body[, value]); with values (e.g. clinics covered, cumulative spend) the step
    heights are proportional to them, so the height means something."""
    out = []
    n = len(items)
    gap = 0.08
    bw = (w - gap * (n - 1)) / n
    fills = series(S, n)
    max_h = hgt - 0.05
    min_h = min(max_h * 0.8, max(hgt * 0.32, 1.75 if any(it[2] for it in items) else 0))  # first step keeps its text
    vals = [it[3] for it in items if len(it) > 3 and isinstance(it[3], (int, float))]
    vmax = max(vals) if len(vals) == n else None
    for i, it in enumerate(items):
        num, head, body = it[0], it[1], it[2]
        bh = (max(min_h, max_h * it[3] / vmax) if vmax else min_h + (max_h - min_h) * (i / max(1, n - 1)))
        bx = x + ((n - 1 - i) if _ar(S, num, head, body) else i) * (bw + gap)
        by = y + hgt - bh
        f = fills[i]
        blk = h.shape(s, MSO_SHAPE.RECTANGLE, bx, by, bw, bh, f=f)
        out.append(blk)
        col = _on(S, f)
        short = bh < 1.6
        npt = _pt_fit(str(num), bw * 0.7, 30 if short else 40, 18)
        sd.text(s, S, bx + 0.16, by + 0.1, bw - 0.3, npt / 72 * 1.1, str(num), size=npt,
                role="numeral", color=col, line=0.9)
        ty = by + 0.14 + npt / 72 * 1.05                     # text starts right under the number
        if short and body and bh < 1.15:
            import warnings
            warnings.warn(f"staircase: step {num} is {bh:.2f} in tall, too short for its body text; "
                          "give the shape more height or fewer words", stacklevel=2)
        _block(s, S, bx + 0.16, ty, bw - 0.3, max(0.6, by + bh - ty - 0.08), head, body if bh >= 1.15 else "",
               head_pt=13, body_pt=10 if short else 11, color=col, muted=col)
    return out


@_tagged("spine_list")
def spine_list(s, S, x, y, w, hgt, items, band_w: float = 1.25):
    """Central vertical band with stacked giant numerals; items alternate left and right of it.
    items: (number, title, body[, metric]); the metric stands large on the free side of the band.
    Board: 'audience/targeting 01-05' spine."""
    out = []
    n = len(items)
    cx = x + w / 2
    band = h.shape(s, MSO_SHAPE.RECTANGLE, cx - band_w / 2, y, band_w, hgt, f=P(S))
    out.append(band)
    row = hgt / n
    side_w = (w - band_w) / 2 - 0.25
    col = _on(S, P(S))
    for i, it in enumerate(items):
        num, head, body = it[:3]
        ry = y + i * row
        sd.text(s, S, cx - band_w / 2, ry + row * 0.1, band_w, row * 0.8, str(num),
                size=_num_fit(S, str(num), band_w - 0.2, min(row * 46, 54), 10), role="numeral", color=col, align=C, anchor=MSO_ANCHOR.MIDDLE, line=0.9)
        if i % 2 == 0:
            _block(s, S, x, ry + row * 0.12, side_w, row * 0.8, head, body, align=R, anchor=MSO_ANCHOR.MIDDLE,
                   head_pt=17, body_pt=13)
        else:
            _block(s, S, cx + band_w / 2 + 0.25, ry + row * 0.12, side_w, row * 0.8, head, body,
                   anchor=MSO_ANCHOR.MIDDLE, head_pt=17, body_pt=13)
        if len(it) > 3 and it[3]:
            sd.text(s, S, cx + band_w / 2 + 0.25 if i % 2 == 0 else x, ry + row * 0.12, side_w, row * 0.8, str(it[3]),
                    size=_num_fit(S, it[3], side_w - 0.2, min(34, row * 34), 14), role="numeral", color=S.accent_text(),
                    align=L if i % 2 == 0 else R, anchor=MSO_ANCHOR.MIDDLE, line=0.95)
    return out


@_tagged("numeral_rows")
def numeral_rows(s, S, x, y, w, hgt, items, side: str = "right"):
    """List rows with a giant outlined/solid numeral cropped behind each row (board: '01-04' rows
    beside a hero render). items: (number, title, body)."""
    out = []
    n = len(items)
    row = hgt / n
    for i, (num, head, body) in enumerate(items):
        ry = y + i * row
        if i:
            out.append(h.connector(s, x, ry, x + w, ry, c=S.faint, w=0.75))
        nw = min(2.2, row * 1.9)
        nx = x + w - nw if side == "right" else x
        fit = _pt_fit(str(num), nw * 0.92, 96, 20, _k(S) * 1.08)
        sd.big_numeral(s, S, nx, ry + row * 0.02, num, size=min(row * 62, 96, fit), w=nw,
                       kind="outlined" if S.numeral != "solid" else "solid",
                       color=(S.accent_text() if S.numeral == "solid" else S.muted), align=R if side == "right" else L)
        tx = x if side == "right" else x + nw + 0.2
        _block(s, S, tx, ry + row * 0.12, w - nw - 0.3, row * 0.86, head, body, head_pt=20 if row >= 0.85 else 18, body_pt=16 if row >= 0.85 else 14.5,
               anchor=MSO_ANCHOR.TOP)
    return out


@_tagged("fan_steps")
def fan_steps(s, S, cx, base_y, r_max, items, label_w: float = 2.3):
    """Semicircle of wedges whose radius grows step by step (board: 'sample text' sunburst fan).
    items: (tag, title, body); 3-7 items. Labels sit outside each wedge."""
    out = []
    n = len(items)
    span = 180.0
    gap = 1.2
    fills = series(S, n)
    r_min = r_max * 0.55
    hub = r_max * 0.28
    for i, (tag, head, body) in enumerate(items):
        a0 = 180 - i * span / n - gap / 2
        a1 = 180 - (i + 1) * span / n + gap / 2
        r = r_min + (r_max - r_min) * (i / max(1, n - 1))
        out.append(_sector(s, cx, base_y, r, hub + 0.06, a1, a0, f=fills[i]))
        am = (a0 + a1) / 2
        tx, ty = _polar(cx, base_y, (hub + r) / 2 + 0.05, am)
        sd.text(s, S, tx - 0.45, ty - 0.22, 0.9, 0.44, tag, size=13, role="strong", color=_on(S, fills[i]),
                align=C, anchor=MSO_ANCHOR.MIDDLE)
        lx, ly = _polar(cx, base_y, r + 0.18, am)
        cosv = math.cos(math.radians(am))
        if cosv < -0.3:
            bx, al = lx - label_w, R
        elif cosv > 0.3:
            bx, al = lx, L
        else:
            bx, al = lx - label_w / 2, C
        by = ly - 0.55 if abs(cosv) <= 0.3 else ly - 0.4
        _block(s, S, bx, by - (0.25 if abs(cosv) <= 0.3 else 0), label_w, 0.8, head, body, align=al,
               head_pt=12.5, body_pt=10.5, anchor=MSO_ANCHOR.BOTTOM if abs(cosv) <= 0.3 else MSO_ANCHOR.MIDDLE)
    out.append(h.shape(s, MSO_SHAPE.OVAL, cx - hub, base_y - hub, hub * 2, hub * 2, f=S.bg))
    return out


# --------------------------------------------------------------------------- structure / parts
@_tagged("orbit_hub")
def orbit_hub(s, S, cx, cy, r, center: str, items, center_sub: str = "", node_d: float = 0.62,
              label_w: float = 2.2, start_deg: float = 90, icons: Optional[Sequence[str]] = None,
              center_src: Optional[str] = None, out_dir: str = "work/cutouts"):
    """Central disc, a thin orbit ring and numbered nodes on it, labels outside.
    items: (tag, title, body). center_src=cutout path: the topic's object stands in the hub and breaks
    out of its top (the centre text then goes on a pill under the hub)."""
    out = []
    n = len(items)
    out.append(h.shape(s, MSO_SHAPE.OVAL, cx - r, cy - r, r * 2, r * 2, ln=S.faint if not S.dark else
                       ("lt1", None, None, 30), lw=1.0, dash="sysDash"))
    hub = r * 0.52
    hb = h.shape(s, MSO_SHAPE.OVAL, cx - hub, cy - hub, hub * 2, hub * 2, f=P(S))
    if S.shadow:
        h.shadow(hb, blur=22, dist=6, alpha=18)
    out.append(hb)
    if center_src:
        ow, oh = hub * 2.3, hub * 2.5
        pic, _ = _place_cutout(s, S, center_src, cx - ow / 2, cy + hub * 0.78 - oh, ow, oh, out_dir, True,
                               center, "spark", on=P(S))
        out.append(pic)
        if center:
            pw_ = max(1.2, min(2.4, len(center) * 0.11 + 0.5))
            pill = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, cx - pw_ / 2, cy + hub * 0.62, pw_, 0.36, f=S.card_fill)
            pill.adjustments[0] = 0.5
            h.shadow(pill, blur=14, dist=3, alpha=18)
            tf = pill.text_frame
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = C
            sd.srun(S, p, center, S.card_ink, size=11, font=S.fonts["strong"])
            pill.name = "Badge_card"
    else:
        _circle_text(s, S, cx, cy, hub, center, center_sub, fill=P(S), role="title",
                     big_pt=_pt_fit(center, hub * 1.5, 26, 12, 0.5))
    fills = series(S, n, start=1)
    for i, (tag, head, body) in enumerate(items):
        a = start_deg - i * 360 / n
        px, py = _polar(cx, cy, r, a)
        f = fills[i]
        nd = h.shape(s, MSO_SHAPE.OVAL, px - node_d / 2, py - node_d / 2, node_d, node_d, f=f, ln=S.bg, lw=2)
        out.append(nd)
        if icons and i < len(icons) and icons[i]:
            icon(s, S, icons[i], px, py, node_d * 0.56, on=f)
        else:
            _circle_text(s, S, px, py, node_d / 2, tag, fill=f, big_pt=12, role="strong")
        lx, ly = _polar(cx, cy, r + node_d * 0.7, a)
        cosv, sinv = math.cos(math.radians(a)), math.sin(math.radians(a))
        if cosv > 0.25:
            bx, al = lx, L
        elif cosv < -0.25:
            bx, al = lx - label_w, R
        else:
            bx, al = lx - label_w / 2, C
        by = ly - (0.95 if sinv > 0.5 else (0 if sinv < -0.5 else 0.45))
        _block(s, S, bx, by, label_w, 0.95, head, body, align=al, head_pt=13, body_pt=11,
               anchor=MSO_ANCHOR.BOTTOM if sinv > 0.5 else (MSO_ANCHOR.TOP if sinv < -0.5 else MSO_ANCHOR.MIDDLE))
    return out


@_tagged("honeycomb")
def honeycomb(s, S, x, y, w, hgt, items, cols: Optional[int] = None, icons: Optional[Sequence[str]] = None):
    """Hexagon cluster, two staggered rows; each hex holds a short title (+ tiny body).
    items: (title, body)."""
    out = []
    n = len(items)
    cols = cols or math.ceil(n / 2)
    hex_w = min(w / (cols + 0.5), hgt / 1.55 * 1.1547)
    hex_h = hex_w * 0.866 * 1.0
    fills = series(S, n)
    for i, (head, body) in enumerate(items):
        rrow, ccol = divmod(i, cols)
        hx = x + ccol * hex_w + (hex_w / 2 if rrow % 2 else 0)
        hy = y + rrow * hex_h * 0.78
        f = fills[i]
        sp = h.shape(s, MSO_SHAPE.HEXAGON, hx + 0.03, hy, hex_w - 0.06, hex_h, f=f)
        sp.rotation = 0
        out.append(sp)
        col = _on(S, f)
        ic = icons[i] if icons and i < len(icons) else None
        if ic:
            icon(s, S, ic, hx + hex_w / 2, hy + hex_h * 0.24, hex_w * 0.17, on=f if isinstance(f, str) else None)
        _block(s, S, hx + hex_w * 0.2, hy + hex_h * (0.32 if ic else 0.18), hex_w * 0.6, hex_h * (0.54 if ic else 0.64),
               head, body, align=C,
               head_pt=_pt_fit(head, hex_w * 0.62, 14, 10.5), body_pt=10, color=col,
               muted=("lt1", 82, None) if col == "lt1" else ("dk1", 70, 30), anchor=MSO_ANCHOR.MIDDLE)
    return out


@_tagged("ring_cycle")
def ring_cycle(s, S, cx, cy, r, items, center: str = "", thickness: float = 0.55, label_w: float = 2.3,
               gap_deg: float = 6.0, arrows: bool = True):
    """Donut split into n segments with gaps (a cycle); segment number on the ring, labels outside.
    items: (tag, title, body)."""
    out = []
    n = len(items)
    fills = series(S, n)
    for i, (tag, head, body) in enumerate(items):
        a0 = 90 - i * 360 / n - gap_deg / 2
        a1 = 90 - (i + 1) * 360 / n + gap_deg / 2
        out.append(_sector(s, cx, cy, r, r - thickness, a1, a0, f=fills[i]))
        if arrows:                       # a small chevron in each gap shows the direction of the cycle
            ag = a1 - gap_deg / 2
            ax, ay = _polar(cx, cy, r - thickness / 2, ag)
            tri = h.shape(s, MSO_SHAPE.ISOSCELES_TRIANGLE, ax - 0.13, ay - 0.13, 0.26, 0.26, f=S.ink if not S.dark else "lt1")
            tri.rotation = (90 - ag + 90) % 360
        am = (a0 + a1) / 2
        tx, ty = _polar(cx, cy, r - thickness / 2, am)
        sd.text(s, S, tx - 0.35, ty - 0.2, 0.7, 0.4, tag, size=12, role="strong", color=_on(S, fills[i]),
                align=C, anchor=MSO_ANCHOR.MIDDLE)
        lx, ly = _polar(cx, cy, r + 0.3, am)
        cosv, sinv = math.cos(math.radians(am)), math.sin(math.radians(am))
        if cosv > 0.2:
            bx, al = lx, L
        elif cosv < -0.2:
            bx, al = lx - label_w, R
        else:
            bx, al = lx - label_w / 2, C
        by = ly - (0.85 if sinv > 0.85 else (0.0 if sinv < -0.85 else 0.42))
        _block(s, S, bx, by, label_w, 0.85, head, body, align=al, head_pt=13, body_pt=11,
               anchor=MSO_ANCHOR.BOTTOM if sinv > 0.85 else (MSO_ANCHOR.TOP if sinv < -0.85 else MSO_ANCHOR.MIDDLE))
    if center:
        ri = r - thickness - 0.15
        sd.text(s, S, cx - ri, cy - 0.5, ri * 2, 1.0, center, size=_pt_fit(center, ri * 1.6, 24, 11, 0.5),
                role="title", align=C, anchor=MSO_ANCHOR.MIDDLE, line=0.95)
    return out


@_tagged("layer_stack")
def layer_stack(s, S, x, y, w, hgt, items, pyramid: bool = False, label_w: float = 3.4):
    """Stacked layers (platform layers or a pyramid) with labels on leader lines. Flat bars, seen from
    the front. items: top-to-bottom (title, body)."""
    out = []
    n = len(items)
    art_w = w - label_w - 0.4
    slab_gap = hgt / n
    fills = series(S, n)
    for k in range(n - 1, -1, -1):  # draw bottom first so upper slabs overlap
        head, body = items[k]
        scale = (0.42 + 0.58 * (k + 1) / n) if pyramid else 1.0
        sw = art_w * scale
        sx = x + (art_w - sw) / 2
        top_y = y + k * slab_gap + slab_gap * 0.25
        f = fills[k]
        bh = min(slab_gap * 0.62, 0.9)
        out.append(h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, sx, top_y, sw, bh, f=f, radius=min(0.12, bh / 3)))
        sd.text(s, S, sx, top_y, sw, bh, f"{k + 1:02d}", size=14, role="numeral", color=_on(S, f),
                align=C, anchor=MSO_ANCHOR.MIDDLE)
        ly0 = top_y + bh / 2
        h.connector(s, sx + sw + 0.05, ly0, x + art_w + 0.35, ly0, c=S.faint, w=0.75, dash="sysDot")
        out.append(h.shape(s, MSO_SHAPE.OVAL, x + art_w + 0.3, ly0 - 0.05, 0.1, 0.1, f=Q(S)))
        _block(s, S, x + art_w + 0.5, ly0 - 0.28, label_w - 0.1, slab_gap, head, body, head_pt=13.5, body_pt=11)
    return out


@_tagged("half_dome")
def half_dome(s, S, x, y, w, hgt, center: str, items, center_sub: str = ""):
    """Half disc on the baseline with satellite nodes on an arc above it (board: HRM / project dome).
    items: (title, body)."""
    out = []
    n = len(items)
    cx = x + w / 2
    base = y + hgt
    r_dome = min(w * 0.2, hgt * 0.42)
    r_arc = r_dome + min(1.25, hgt * 0.32)
    out.append(_sector(s, cx, base, r_dome, 0, 0, 180, f=P(S)))
    sd.text(s, S, cx - r_dome * 0.85, base - r_dome * 0.72, r_dome * 1.7, r_dome * 0.6, center,
            size=_pt_fit(center, r_dome * 1.5, 24, 11, 0.5), role="title", color=_on(S, P(S)), align=C,
            anchor=MSO_ANCHOR.MIDDLE, line=0.95)
    arc = h._arc_pts(cx, base, r_arc, 180, 360, steps=40)
    out.append(h.freeform(s, arc, ln=S.faint if not S.dark else ("lt1", None, None, 30), lw=1, closed=False,
                          dash="sysDash"))
    nd = 0.5
    for i, (head, body) in enumerate(items):
        a = 180 - (i + 0.5) * 180 / n
        px, py = _polar(cx, base, r_arc, a)
        f = Q(S) if i % 2 == 0 else P(S)
        out.append(h.shape(s, MSO_SHAPE.OVAL, px - nd / 2, py - nd / 2, nd, nd, f=f, ln=S.bg, lw=2))
        sd.text(s, S, px - nd / 2, py - nd / 2, nd, nd, f"{i + 1:02d}", size=10.5, role="strong",
                color=_on(S, f), align=C, anchor=MSO_ANCHOR.MIDDLE)
        cosv = math.cos(math.radians(a))
        lw_ = 2.1
        if cosv > 0.35:
            bx, al, by = px + nd * 0.7, L, py - 0.42
        elif cosv < -0.35:
            bx, al, by = px - nd * 0.7 - lw_, R, py - 0.42
        else:
            bx, al, by = px - lw_ / 2, C, py - nd / 2 - 0.95
        _block(s, S, bx, by, lw_, 0.9, head, body, align=al, head_pt=12.5, body_pt=10.5,
               anchor=MSO_ANCHOR.BOTTOM if abs(cosv) <= 0.35 else MSO_ANCHOR.MIDDLE)
    return out


@_tagged("venn_chain")
def venn_chain(s, S, x, y, w, hgt, items, overlap: float = 0.18):
    """Row of overlapping translucent circles (linear venn), title inside, body below.
    items: (title, body)."""
    out = []
    n = len(items)
    d = min(hgt * 0.68, w / (n - (n - 1) * overlap))
    total = d * n - d * overlap * (n - 1)
    x0 = x + (w - total) / 2
    fills = series(S, n)
    for i, (head, body) in enumerate(items):
        cx = x0 + d / 2 + i * d * (1 - overlap)
        f = fills[i]
        base = f if isinstance(f, str) else f[0]
        c = h.shape(s, MSO_SHAPE.OVAL, cx - d / 2, y, d, d, f=(base, None, None, 82),
                    ln=("lt1", None, None, 60), lw=1.2)
        out.append(c)
        _circle_text(s, S, cx, y + d / 2, d / 2 * 0.8, head, fill=base, role="strong",
                     big_pt=_pt_fit(head, d * 0.55, 15, 10, 0.55))
        if body:
            _block(s, S, cx - d * 0.45, y + d + 0.15, d * 0.9, hgt - d - 0.15, "", body, align=C, body_pt=11)
    return out


@_tagged("petal_quad")
def petal_quad(s, S, cx, cy, size, items, hub: str = "", label_w: float = 2.75):
    """Four leaf petals around a hub (SWOT, 4 pillars). items: 4 x (letter_or_tag, title, body);
    titles/bodies are placed in the four outer corners."""
    import infographic_helpers as ih
    labels = [(t[0], t[1]) for t in items[:4]]
    cols = series(S, 4)
    n0 = len(s.shapes)
    ih.leaf_swot(s, cx, cy, size, labels=labels, colors=cols, hub_title=hub, dark=S.dark,
                        font_heavy=S.fonts["title"], font_mono=S.fonts["label"])
    out = list(s.shapes)[n0:]
    o = label_w + 0.25
    pos = [(cx - size / 2 - o, cy - size / 2, R), (cx + size / 2 + 0.25, cy - size / 2, L),
           (cx - size / 2 - o, cy + 0.15, R), (cx + size / 2 + 0.25, cy + 0.15, L)]
    for (bx, by, al), it in zip(pos, items[:4]):
        if len(it) > 2 and it[2]:
            _block(s, S, bx, by + 0.1, label_w, size / 2 - 0.2, it[1], it[2], align=al, head_pt=13,
                   body_pt=11)
    return out


# --------------------------------------------------------------------------- numbers
@_tagged("bubble_cluster")
def bubble_cluster(s, S, x, y, w, hgt, stats, glass: bool = False):
    """Overlapping stat bubbles sized by weight (board: chrome / teal bubble stats).
    stats: (value, label, weight) ; the biggest bubble takes the primary colour.
    glass=True: satellites are frosted glass (translucent white with a light rim) so a photo or a
    scene placed behind them shows through; only the lead bubble is solid colour."""
    out = []
    n = len(stats)
    stats = [tuple(st) + (1.0,) * (3 - len(st)) for st in stats]   # weight optional: equal sizes
    order = sorted(range(n), key=lambda i: -stats[i][2])
    wmax = max(st[2] for st in stats)
    unit = min(w / 5.6, hgt / 4.3)
    # deterministic petal layout around the largest bubble
    # petal layout: the largest bubble in the centre, the rest kissing it with a light overlap
    layout = {2: [(-0.45, 0.0), (0.75, -0.3)], 3: [(0.0, 0.1), (1.0, -0.55), (-1.0, -0.5)],
              4: [(0.0, 0.0), (1.0, -0.62), (-1.0, 0.64), (1.05, 0.66)]}.get(
        n, [(0.0, 0.0), (1.0, -0.62), (1.05, 0.66), (-1.0, 0.64), (-0.98, -0.6), (0.05, 1.12)])
    cx0, cy0 = x + w * 0.5, y + hgt * 0.5
    fills = series(S, 6)
    placed = []
    for rank, i in enumerate(order):
        val, lab, wt = stats[i]
        r = unit * max(0.5, 1.12 * math.sqrt(wt / wmax))         # area to scale
        ox, oy = layout[rank % len(layout)]
        placed.append((rank, cx0 + ox * unit * 1.68, cy0 + oy * unit * 1.36, r, val, lab))
    # satellites first, the lead number last so it is never covered
    for rank, cx, cy, r, val, lab in sorted(placed, key=lambda p: -p[0]):
        f = fills[rank % len(fills)]
        if glass and rank:
            b = h.shape(s, MSO_SHAPE.OVAL, cx - r, cy - r, r * 2, r * 2,
                        f=(S.bg, None, None, 66) if S.dark else ("lt1", None, None, 62),
                        ln=(S.ink, None, None, 40) if S.dark else ("lt1", None, None, 75), lw=1.25)
            h.shadow(b, blur=30, dist=8, alpha=12 if not S.dark else 35)
            out.append(b)
            _circle_text(s, S, cx, cy, r, val, lab, color=S.ink, big_pt=_num_fit(S, val, r * 1.4, r * 34, 14))
            continue
        b = h.shape(s, MSO_SHAPE.OVAL, cx - r, cy - r, r * 2, r * 2,
                    f=(f, None, None, 90) if rank else f, ln=S.bg, lw=2)
        if S.shadow or rank == 0:
            h.shadow(b, blur=24, dist=6, alpha=16 if not S.dark else 40)
        out.append(b)
        _circle_text(s, S, cx, cy, r, val, lab, fill=f, big_pt=_num_fit(S, val, r * 1.4, r * 34, 14))
    return out


@_tagged("stat_columns")
def stat_columns(s, S, x, y, w, hgt, stats, gap: float = 0.12, label_pt: float = 12):
    """Tall editorial columns with the number set big at the top of each (board: 'AI at work' bars).
    stats: (value, label, height_0_1); heights are drawn to scale from a shared zero line."""
    out = []
    n = len(stats)
    cw = (w - gap * (n - 1)) / n
    fills = series(S, n)
    for i, (val, lab, frac) in enumerate(stats):
        ch = max(0.04, (hgt - 0.1) * max(0.0, min(1.0, frac)))
        cx = x + i * (cw + gap)
        cy = y + hgt - ch
        f = fills[i]
        col = h.shape(s, MSO_SHAPE.RECTANGLE, cx, cy, cw, ch, f=f)
        out.append(col)
        size = _num_fit(S, val, cw - 0.25, 54, 18)
        vh = size / 72 * 1.15
        inside = ch > vh + 0.2                                # a short column carries its number on top
        ly = cy - 0.06 - (0 if inside else vh)
        sd.text(s, S, cx, ly - 0.62, cw, 0.62, lab, size=label_pt, role="strong", color=S.ink, align=L,
                anchor=MSO_ANCHOR.BOTTOM, line=1.1)
        sd.text(s, S, cx + (0.12 if inside else 0), cy + 0.12 if inside else ly, cw - 0.2, vh, val, size=size,
                role="numeral", color=_on(S, f) if inside else S.ink, line=0.9)
    return out


@_tagged("tube_bars")
def tube_bars(s, S, x, y, w, hgt, items, tube_w: float = 0.55, label_pt: float = 11.5,
              groups: Optional[Sequence[str]] = None):
    """Vertical rounded tubes filled to a level (board: test-tube %, thermometers).
    items: (value_text, fraction_0_1, label). groups: names for equal runs of items (e.g. 4 items +
    ["Guest score", "Repeat stays"] = two pairs, now vs target); pairs get a gap and a group label below,
    so two different measures never read as one evenly spaced row."""
    out = []
    n = len(items)
    G = len(groups) if groups else 1
    k = max(1, n // G)
    gap = 0.8 if groups else 0.0
    unit = w / (n + (G - 1) * gap)
    slot = unit
    glab = 0.45 if groups else 0.0
    if groups:
        for g, name in enumerate(groups):
            gx = x + (g * k + g * gap) * unit
            sd.label(s, S, gx, y + hgt - 0.05, k * unit, name.upper(), align=C)
            h.shape(s, MSO_SHAPE.RECTANGLE, gx + 0.15, y + hgt - 0.12, k * unit - 0.3, 0.012, f=S.faint)
        hgt -= glab
    for i, (val, frac, lab) in enumerate(items):
        x0 = x + (i + (i // k) * gap) * unit - i * slot     # group offset (slot math below stays per item)
        tx = x0 + i * slot + (slot - tube_w) / 2
        th = hgt - 0.9
        out.append(h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, tx, y + 0.45, tube_w, th, f=S.faint,
                           radius=tube_w / 2))
        fh = max(tube_w, th * max(0.0, min(1.0, frac)))
        f = P(S) if i % 2 == 0 else Q(S)
        out.append(h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, tx, y + 0.45 + th - fh, tube_w, fh, f=f,
                           radius=tube_w / 2))
        sd.text(s, S, x0 + i * slot, y, slot, 0.4, val, size=18, role="numeral", align=C)
        sd.text(s, S, x0 + i * slot + 0.05, y + hgt - 0.38, slot - 0.1, 0.4, lab, size=label_pt, color=S.muted, align=C)
    return out


@_tagged("gauge")
def gauge(s, S, cx, cy, r, frac: float, value: str, label: str = "", ticks: int = 5, thickness: float = 0.38,
          needle=None, target: Optional[float] = None, scale=("0", "100%")):
    """Semicircle gauge with a needle (board: break-even dial). frac 0..1 runs left (0) to right (1).
    target: optional 0..1 mark (a short bar in the pop colour across the ring), e.g. a limit or goal.
    scale: labels under the two ends (None to hide), so a low value never reads as a stray dash."""
    out = []
    frac = max(0.0, min(1.0, frac))
    out.append(_sector(s, cx, cy, r, r - thickness, 0, 180, f=S.faint))
    a_end = 180 - 180 * max(frac, 0.02)             # a sliver stays visible at very low values
    out.append(_sector(s, cx, cy, r, r - thickness, a_end, 180, f=P(S)))
    for k in range(1, ticks):                        # inner ticks only: end ticks look like loose dashes
        a = 180 - k * 180 / ticks
        p1 = _polar(cx, cy, r + 0.06, a)
        p2 = _polar(cx, cy, r + 0.18, a)
        h.connector(s, p1[0], p1[1], p2[0], p2[1], c=S.muted, w=1)
    if target is not None:
        at = 180 - 180 * max(0.0, min(1.0, target))
        q1, q2 = _polar(cx, cy, r - thickness - 0.1, at), _polar(cx, cy, r + 0.14, at)
        out.append(h.freeform(s, [q1, q2], ln=S.pop, lw=4, closed=False))
    tip = _polar(cx, cy, r - thickness - 0.08, 180 - 180 * frac)
    out.append(h.freeform(s, [(cx, cy), tip], ln=needle or S.ink, lw=3.5, closed=False))
    out.append(h.shape(s, MSO_SHAPE.OVAL, cx - 0.12, cy - 0.12, 0.24, 0.24, f=S.ink))
    if scale:
        sd.text(s, S, cx - r - 0.1, cy + 0.04, thickness + 0.2, 0.25, scale[0], size=9.5, color=S.muted, align=C)
        sd.text(s, S, cx + r - thickness - 0.1, cy + 0.04, thickness + 0.2, 0.25, scale[1], size=9.5,
                color=S.muted, align=C)
    vpt = _num_fit(S, value, r * 1.2, 44, 18)
    vh = vpt / 72 * 1.15
    sd.text(s, S, cx - r + thickness, cy + 0.14, 2 * (r - thickness), vh, value, size=vpt, role="numeral",
            align=C, line=0.95)
    if label:
        sd.text(s, S, cx - r, cy + 0.2 + vh, r * 2, 0.4, label, size=11.5, color=S.muted, align=C)
    return out


@_tagged("harvey_row")
def harvey_row(s, S, x, y, w, items, d: float = 0.95):
    """Row of Harvey balls with a value under each. items: (fraction_0_1, label)."""
    out = []
    n = len(items)
    slot = w / n
    for i, (frac, lab) in enumerate(items):
        cx = x + i * slot + slot / 2
        cy = y + d / 2
        out.append(h.shape(s, MSO_SHAPE.OVAL, cx - d / 2, y, d, d, f=S.faint, ln=S.ink, lw=1))
        if frac > 0:
            out.append(_sector(s, cx, cy, d / 2, 0, 90 - 360 * min(frac, 0.999), 90, f=S.ink))
        sd.text(s, S, x + i * slot, y + d + 0.12, slot, 0.5, lab, size=11.5, color=S.muted, align=C)
    return out


@_tagged("kpi_strip")
def kpi_strip(s, S, x, y, w, hgt, stats, rule: bool = True, lead: Optional[int] = 0):
    """Editorial row of headline numbers that are NOT comparable (money, counts, %), separated by hairline
    rules; no sizes implied. stats: (value, label[, note]). lead = index set in the primary colour (None: all ink)."""
    out = []
    n = len(stats)
    cw = w / n
    vpt = min(_num_fit(S, max((st[0] for st in stats), key=len), cw - 0.35, 60, 22), hgt * 30)
    need = vpt / 72 * 1.25 + 0.95                        # numeral + label + one note line
    if hgt > need + 0.5:                                 # a tall box: centre the strip instead of top-hugging
        y += (hgt - need) / 2
        hgt = need
    top = h.shape(s, MSO_SHAPE.RECTANGLE, x, y - 0.22, w, 0.02, f=S.ink)      # editorial top rule
    out.append(top)
    for i, st in enumerate(stats):
        val, lab = st[0], st[1]
        note = st[2] if len(st) > 2 else ""
        cx = x + i * cw
        if rule and i:
            out.append(h.connector(s, cx, y + 0.05, cx, y + hgt - 0.05, c=S.faint if not S.dark else
                                   ("lt1", None, None, 25), w=0.9))
        col = S.accent_text() if (lead is not None and i == lead) else S.ink
        sd.text(s, S, cx + (0.25 if i else 0), y, cw - 0.3, vpt / 72 * 1.2, val, size=vpt, role="numeral",
                     color=col, line=0.92)
        _block(s, S, cx + (0.25 if i else 0), y + vpt / 72 * 1.25, cw - 0.35, hgt - vpt / 72 * 1.25, lab, note,
               head_pt=13, body_pt=11)
    return out


@_tagged("donut")
def donut(s, S, cx, cy, r, parts, center: str = "", center_sub: str = "", thickness: Optional[float] = None,
          legend_x: Optional[float] = None, legend_w: float = 3.6, gap_deg: float = 1.5,
          emphasis_first: bool = True, hero: Optional[str] = None,
          legend_y: Optional[float] = None, row: Optional[float] = None):
    """Part-to-whole ring (shares that add up to 100). parts: (label, share, note=""), the part the story
    is about FIRST: it starts at 12 o'clock in the brightest colour (hero, default S.accent_text()) and the
    other parts step back in muted tints (emphasis_first=False: a plain colour series). Legend rows with
    big percentages sit to the right; the legend needs legend_w (3.6in) of free space. Do not repeat the
    centre number in the title AND the legend: say it once big, use the space for what it means."""
    out = []
    total = sum(p[1] for p in parts) or 1
    # the first part is the story: it gets the brightest colour; the rest step back in muted tints
    rest = [((S.ink if isinstance(S.ink, str) else "dk1"), None, None, a) for a in (66, 36, 17, 10, 6)] \
        if S.dark else [("dk1", None, None, a) for a in (66, 34, 15, 8, 5)]
    fills = [hero or S.accent_text()] + rest[:len(parts) - 1] if emphasis_first else series(S, len(parts))
    th = thickness or r * 0.36
    a = 90.0
    for i, p in enumerate(parts):
        span = 360 * p[1] / total
        out.append(_sector(s, cx, cy, r, r - th, a - span + gap_deg / 2, a - gap_deg / 2, f=fills[i]))
        a -= span
    if center:
        ri = r - th - 0.1
        sd.text(s, S, cx - ri, cy - 0.55, ri * 2, 0.75, center, size=_num_fit(S, center, ri * 1.6, 36, 14),
                role="numeral", align=C, anchor=MSO_ANCHOR.BOTTOM, line=0.9)
        if center_sub:
            sd.text(s, S, cx - ri, cy + 0.22, ri * 2, 0.5, center_sub, size=11, color=S.muted, align=C)
    lx = legend_x if legend_x is not None else cx + r + 0.6
    roomy = legend_w > 5                                      # a wide legend is set large: it carries the slide's words
    row = row or min(1.15 if roomy else 0.95, (2 * r) / max(1, len(parts)))
    px, tx = (0.45, 2.15) if roomy else (0.4, 1.65)
    y0 = legend_y if legend_y is not None else cy - row * len(parts) / 2
    for i, p in enumerate(parts):
        yy = y0 + i * row
        out.append(h.shape(s, MSO_SHAPE.OVAL, lx, yy + 0.16, 0.22, 0.22, f=fills[i]))
        pct = f"{round(100 * p[1] / total)}%"
        sd.text(s, S, lx + px, yy, tx - px - 0.05, row, pct, size=_num_fit(S, "88%", tx - px - 0.15, min(40 if roomy else 30, row * 38), 14),
                role="numeral", line=0.9)
        _block(s, S, lx + tx, yy + 0.04, legend_w - tx, row, p[0], p[2] if len(p) > 2 else "", head_pt=min(20, row * 21) if roomy else 13,
               body_pt=max(12, min(15, row * 15)) if roomy else 11)
    return out


# --------------------------------------------------------------------------- compare / judge
@_tagged("balance")
def balance(s, S, x, y, w, hgt, left, right, tilt: float = 7.0):
    """Seesaw comparison: a beam on a fulcrum, two weighted discs (board: profit vs loss).
    left/right: (value, label); the heavier side (tilt > 0 means left heavier) sits lower."""
    out = []
    cx = x + w / 2
    beam_y = y + hgt * 0.62
    half = w * 0.42
    a = math.radians(tilt)
    lx, ly = cx - half * math.cos(a), beam_y + half * math.sin(a)
    rx, ry = cx + half * math.cos(a), beam_y - half * math.sin(a)
    out.append(h.freeform(s, [(cx, beam_y), (cx - 0.55, y + hgt), (cx + 0.55, y + hgt)], f="dk2" if not S.dark
                          else "lt2"))
    out.append(h.freeform(s, [(lx, ly), (rx, ry)], ln=S.ink, lw=6, closed=False))
    out.append(h.shape(s, MSO_SHAPE.OVAL, cx - 0.13, beam_y - 0.13, 0.26, 0.26, f=Q(S)))
    for (px, py, (val, lab), f, big) in ((lx, ly, left, P(S), tilt >= 0), (rx, ry, right, Q(S), tilt < 0)):
        r = min(hgt * 0.27, w * 0.13) * (1.0 if big else 0.82)
        disc = h.shape(s, MSO_SHAPE.OVAL, px - r, py - 2 * r - 0.05, 2 * r, 2 * r, f=f)
        if S.shadow:
            h.shadow(disc, blur=18, dist=5, alpha=16)
        out.append(disc)
        _circle_text(s, S, px, py - r - 0.05, r, val, lab, fill=f)
    return out


@_tagged("heat_matrix")
def heat_matrix(s, S, x, y, w, hgt, rows: Sequence[str], cols: Sequence[str], values, row_head_w: float = 1.6,
                cell_text=None, cell_pt: float = 12.0, head_pt: float = 10.5):
    """Risk / priority heat map. values[r][c] in 0..1 -> colour intensity in four bands: > 0.75 full colour,
    > 0.5 strong tint, > 0.25 light tint, else faint. Words work too: "High", "Medium", "Low" (and
    "Critical"/"Very high" -> full), so cells with the same label always get the same shade."""
    words = {"critical": 0.95, "very high": 0.9, "high": 0.8, "medium": 0.6, "med": 0.6, "moderate": 0.6,
             "low": 0.35, "very low": 0.1, "none": 0.0}
    values = [[words.get(v.strip().lower(), 0.5) if isinstance(v, str) else v for v in row] for row in values]
    out = []
    nr, nc = len(rows), len(cols)
    head_h = 0.42
    cw = (w - row_head_w) / nc
    rh = (hgt - head_h) / nr
    for j, cname in enumerate(cols):
        sd.text(s, S, x + row_head_w + j * cw, y, cw, head_h, cname, size=head_pt, role="label", align=C,
                anchor=MSO_ANCHOR.MIDDLE)
    for i, rname in enumerate(rows):
        sd.text(s, S, x, y + head_h + i * rh, row_head_w - 0.1, rh, rname, size=max(11.0, head_pt), role="strong",
                anchor=MSO_ANCHOR.MIDDLE)
        for j in range(nc):
            v = max(0.0, min(1.0, values[i][j]))
            hot = P(S)                       # one-hue intensity scale in the deck's primary colour
            if v > 0.75:
                f = hot
            elif v > 0.5:
                f = (hot, None, None, 68)
            elif v > 0.25:
                f = (hot, None, None, 36)
            else:
                f = S.faint
            cell = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + row_head_w + j * cw + 0.04,
                           y + head_h + i * rh + 0.04, cw - 0.08, rh - 0.08, f=f, radius=0.06)
            out.append(cell)
            if cell_text:
                t = cell_text[i][j]
                if t:
                    sd.text(s, S, x + row_head_w + j * cw, y + head_h + i * rh, cw, rh, t, size=cell_pt,
                            color=_on(S, f) if isinstance(f, str) else S.ink, align=C, anchor=MSO_ANCHOR.MIDDLE)
    return out


@_tagged("risk_map")
def risk_map(s, S, x, y, w, hgt, risks, grid_frac: float = 0.52, axis=("Likelihood", "Impact")):
    """SL-32 Likelihood x impact map: a 3 x 3 grid whose zones warm toward the top-right, numbered risk
    bubbles placed by score, and a numbered list with owners beside it. Reads as a picture of exposure,
    not a table. risks = [(name, likelihood, impact[, owner[, action]])]; likelihood / impact are 0..1,
    1..3, or words (Low / Medium / High)."""
    words = {"very low": 0.1, "low": 0.2, "medium": 0.5, "med": 0.5, "moderate": 0.5, "high": 0.82,
             "very high": 0.92, "critical": 0.95}

    def val(v):
        if isinstance(v, str):
            return words.get(v.strip().lower(), 0.5)
        if isinstance(v, int) or (v >= 1 and float(v).is_integer()):
            return (max(1, min(3, v)) - 0.5) / 3          # 1..3 scale: 1 = low, 3 = high
        return v

    out = []
    gw = min(w * grid_frac, hgt - 0.45)
    list_w = min(5.2, w - gw - 1.05)
    gx, gy = x + 0.45 + max(0.0, (w - (0.45 + gw + 0.6 + list_w)) / 2), y   # centre the pair in the box
    cell = gw / 3
    for r in range(3):              # r = impact row from the top
        for c in range(3):          # c = likelihood column from the left
            heat = (c + (2 - r)) / 4                  # one ramp of the pop colour: low -> high exposure
            f = (S.pop, None, None, (5, 11, 20, 30, 40)[int(round(heat * 4))])
            out.append(h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, gx + c * cell + 0.03, gy + r * cell + 0.03,
                               cell - 0.06, cell - 0.06, f=f, radius=0.08))
    sd.text(s, S, gx + 0.65, gy + gw + 0.08, gw - 1.3, 0.3, axis[0] + "  →", size=10, role="label", align=C)
    sd.text(s, S, gx, gy + gw + 0.08, 0.6, 0.3, "Low", size=10, color=S.muted)
    sd.text(s, S, gx + gw - 0.6, gy + gw + 0.08, 0.6, 0.3, "High", size=10, color=S.muted, align=sd.PP_ALIGN.RIGHT)
    tb = h.textbox(s, gx - 0.5, gy, 0.4, gw)
    tb.word_wrap = False
    bp = tb._txBody.find(qn("a:bodyPr"))
    bp.set("vert", "vert270")
    tb.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tb.paragraphs[0]
    p.alignment = C
    sd.srun(S, p, (axis[1] + "  →").upper() if S.type_spec.get("label_case") == "upper" else axis[1] + "  →",
            S.muted, size=10, font=S.fonts["label"], spc=60)
    d = min(0.62, cell * 0.36)
    cells = {}
    pos = []
    for i, rk in enumerate(risks):                 # snap each risk into the centre of its cell
        lk, im = max(0.0, min(1.0, val(rk[1]))), max(0.0, min(1.0, val(rk[2])))
        key = (min(2, int(lk * 3)), 2 - min(2, int(im * 3)))
        cells.setdefault(key, []).append(i)
        pos.append((lk, im, key))
    for i, (lk, im, (c, r)) in enumerate(pos):
        mates = cells[(c, r)]
        k, j = len(mates), mates.index(i)
        step = min(d * 1.12, (cell - 0.15) / max(1, k))      # several risks in one cell sit side by side
        cx = gx + c * cell + cell / 2 + (j - (k - 1) / 2) * step
        cy = gy + r * cell + cell / 2
        hot = lk * im >= 0.4
        f = S.pop if hot else P(S)
        dd = min(d, step * 0.92)
        b = h.shape(s, MSO_SHAPE.OVAL, cx - dd / 2, cy - dd / 2, dd, dd, f=f, ln=S.bg, lw=2)
        h.shadow(b, blur=14, dist=4, alpha=18 if not S.dark else 40)
        out.append(b)
        _circle_text(s, S, cx, cy, dd / 2, str(i + 1), fill=f, big_pt=16 if dd > 0.45 else 12)
    lx = gx + gw + 0.6
    lw_ = list_w
    rh = min(1.05, (gw + 0.3) / max(1, len(risks)))
    for i, rk in enumerate(risks):
        ry = gy + i * rh
        lk, im = val(rk[1]), val(rk[2])
        f = S.pop if lk * im >= 0.4 else P(S)
        dd = 0.4
        h.shape(s, MSO_SHAPE.OVAL, lx, ry + 0.04, dd, dd, f=f)
        _circle_text(s, S, lx + dd / 2, ry + 0.04 + dd / 2, dd / 2, str(i + 1), fill=f, big_pt=11)
        body = "; ".join(str(v).rstrip(".") for v in rk[3:5] if v)
        _block(s, S, lx + dd + 0.2, ry, lw_ - dd - 0.2, rh - 0.05, rk[0], body, head_pt=13.5, body_pt=11)
    return out


@_tagged("target_rings")
def target_rings(s, S, cx, cy, r, items, label_x: Optional[float] = None, label_w: float = 3.6):
    """Concentric target; each ring is one level (outer = broad, centre = the goal) with labels on
    leader lines to the right. items: outer-to-inner (title, body)."""
    out = []
    n = len(items)
    fills = series(S, n)[::-1]
    for i in range(n):
        rr = r * (1 - i / (n + 0.6))
        f = fills[i]
        out.append(h.shape(s, MSO_SHAPE.OVAL, cx - rr, cy - rr, rr * 2, rr * 2, f=f, ln=S.bg, lw=2))
    lx = label_x if label_x is not None else cx + r + 0.5
    for i, (head, body) in enumerate(items):
        rr = r * (1 - i / (n + 0.6))
        ring_mid = rr - r / (n + 0.6) / 2
        py = cy - ring_mid * 0.75
        ly = cy - r + i * (2 * r / n) + 0.05
        px = cx + math.sqrt(max(0.0, ring_mid ** 2 - (py - cy) ** 2))
        out.append(h.shape(s, MSO_SHAPE.OVAL, px - 0.06, py - 0.06, 0.12, 0.12, f=S.ink))
        h.path_arrow(s, [(px, py), (lx - 0.25, ly + 0.2), (lx - 0.05, ly + 0.2)], c=S.muted, w=0.75, head=False)
        _block(s, S, lx, ly, label_w, 2 * r / n, head, body, head_pt=13, body_pt=11)
    return out


# --------------------------------------------------------------------------- media
_MASKS = {
    "pill": (MSO_SHAPE.ROUNDED_RECTANGLE, [0.5]),
    "arch": (MSO_SHAPE.ROUND_2_SAME_RECTANGLE, [0.5, 0.0]),
    "circle": (MSO_SHAPE.OVAL, None),
    "rounded": (MSO_SHAPE.ROUNDED_RECTANGLE, [0.08]),
    "tab": (MSO_SHAPE.ROUND_2_DIAG_RECTANGLE, [0.22, 0.0]),
    "rect": (MSO_SHAPE.RECTANGLE, None),
}


def photo_or_art(s, S, x, y, w, hgt, photo: Optional[str] = None, mask: Optional[str] = None, alt: str = "", out_dir: str = "work/art",
                 art: Optional[str] = None):
    """Place a real photo, cropped into the style's mask shape and kept in its own colours.
    Masks: pill | arch | circle | rounded | tab | rect (default: the style's photo_mask).
    art: "light_streaks", "aurora" or "rings" draws a flat light picture in the palette instead (hero_art.py).
    photo = the user's, one you created, or web_photo.find("<concrete scene>")[0]["path"]."""
    if art and not photo:
        import hero_art
        photo = hero_art.render(art, S, w, hgt, os.path.join(out_dir, f"{art}_{S.seed}_{w:.1f}x{hgt:.1f}.png"))
    if not photo or not os.path.isfile(photo):
        raise ValueError(f"photo_or_art needs a real photo, got {photo!r}. "
                         "Fetch one: python scripts/web_photo.py \"<concrete scene>\". No fitting photo? Use sl.scene or a chart.")
    kind, adj = _MASKS[mask or S.photo_mask]
    if mask in (None,) and S.photo_mask == "circle" and abs(w - hgt) > 0.4:
        kind, adj = _MASKS["rounded"]
    pic = h.masked_picture(s, photo, x, y, w, hgt, kind=kind, adj=adj)
    h.describe_shape(pic, alt or None)
    return pic


# --------------------------------------------------------------------------- cutout objects (SL-24..26)
def _soft_ground(s, S, cx, base_y, w, depth: float = 0.16, alpha: int = 28):
    """Soft contact shadow (an editable oval with soft edges) under a standing cutout."""
    from lxml import etree
    from pptx.oxml.ns import qn
    on_dark = S.dark
    sp = h.shape(s, MSO_SHAPE.OVAL, cx - w / 2, base_y - depth / 2, w, depth,
                 f=("dk1" if not on_dark else "lt1", None, None, alpha if not on_dark else 18))
    se = etree.Element(qn("a:softEdge"), rad=str(int(depth * 0.45 * 914400)))
    h._upsert_effect(sp._element.spPr, "softEdge", se)
    h.describe_shape(sp, None)
    sp.name = "Decor_ground_shadow"
    return sp


def _blob_pts(cx, cy, rx, ry, seed: int, wobble: float = 0.07, n: int = 72):
    import random
    rnd = random.Random(seed)
    k = [(rnd.uniform(-wobble, wobble), rnd.uniform(0, 6.283)) for _ in range(3)]
    pts = []
    for i in range(n):
        t = 6.283185 * i / n
        f = 1 + sum(a * math.sin((j + 2) * t + ph) for j, (a, ph) in enumerate(k))
        pts.append((cx + rx * f * math.cos(t), cy + ry * f * math.sin(t)))
    return pts


def _backdrop(s, S, kind, x, y, w, hgt, fill):
    if kind is None or kind == "none":
        return None
    if kind == "circle":
        d = min(w, hgt)
        return h.shape(s, MSO_SHAPE.OVAL, x + (w - d) / 2, y + hgt - d, d, d, f=fill)
    if kind == "arch":
        sp = h.shape(s, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, x, y, w, hgt, f=fill)
        sp.adjustments[0], sp.adjustments[1] = 0.5, 0.0
        return sp
    if kind == "pill":
        return h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, hgt, f=fill, radius=min(w, hgt) / 2)
    if kind == "rounded":
        return h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, hgt, f=fill, radius=0.22)
    if kind == "blob":
        return h.freeform(s, _blob_pts(x + w / 2, y + hgt / 2, w / 2, hgt / 2, S.seed), f=fill)
    if kind == "slab":                      # low podium the object stands on
        return h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, y + hgt * 0.62, w, hgt * 0.38, f=fill, radius=0.18)
    raise ValueError(f"unknown backdrop {kind!r}: circle | arch | pill | rounded | blob | slab | none")


def photo_credit(s, S, credit: str, x: float, y: float, w: float, on_photo: bool = False):
    """Small credit line for a web photo (web_photo.find gives the text). Put it under the photo, or
    on_photo=True for a chip in the photo's corner. Every web photo on a slide needs one."""
    if on_photo:
        cw = min(w, len(credit) * 0.062 + 0.3)
        chip = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + w - cw - 0.1, y - 0.38, cw, 0.28,
                       f=("dk1", None, None, 55), radius=0.14)
        chip.name = "Badge_card"
        return sd.text(s, S, x + w - cw - 0.1, y - 0.37, cw, 0.26, credit, size=8, color="lt1", align=C)
    return sd.text(s, S, x, y, w, 0.25, credit, size=8, color=S.muted)


def _place_cutout(s, S, src, x, y, w, hgt, out_dir, shadow=True, alt="", icon_fallback=None, on=None):
    """Fit a cutout inside (x, y, w, hgt), bottom-centred. Returns (picture, (px, py, pw, ph))."""
    import cutout
    if not src or not os.path.isfile(src):
        print(f"shape_library: cutout source missing ({src}); using icon fallback. "
              f"Find one: python scripts/cutout.py find \"<object>\" out/", file=sys.stderr)
        d = min(w, hgt) * 0.6
        pic = icon(s, S, icon_fallback or "spark", x + w / 2, y + hgt - d / 2 - hgt * 0.12, d, on=on)
        return pic, (x + (w - d) / 2, y + hgt - d - hgt * 0.12, d, d)
    path = cutout.prepare(src, out_dir)
    ar = cutout.aspect(path)
    pw, ph = (w, w / ar) if w / ar <= hgt else (hgt * ar, hgt)
    px, py = x + (w - pw) / 2, y + hgt - ph
    pic = s.shapes.add_picture(path, h.Inches(px), h.Inches(py), h.Inches(pw), h.Inches(ph))
    if shadow:
        h.shadow(pic, blur=18, dist=7, alpha=22, color="tx1", angle=95)
    cr = cutout.credit(src)                         # CC BY: the credit travels in the picture's alt text
    h.describe_shape(pic, (alt or "Cutout object") + (f". {cr}" if cr else ""))
    return pic, (px, py, pw, ph)


def _behind(S, src, fill: str) -> str:
    """The backdrop slot, or another one when the object is as dark or as pale as it and would vanish."""
    if not src or not os.path.isfile(src) or not src.lower().endswith((".png", ".webp")):
        return fill
    from PIL import Image, ImageStat
    with Image.open(src) as im:
        im = im.convert("RGBA")
        im.thumbnail((200, 200))
        mask = im.getchannel("A").point(lambda v: 255 if v > 128 else 0)
        if not mask.getbbox():
            return fill
        tone = ImageStat.Stat(im.convert("L"), mask).mean[0]
    grey = lambda v: 0.299 * int(v[:2], 16) + 0.587 * int(v[2:4], 16) + 0.114 * int(v[4:], 16)
    apart = lambda c: abs(grey(S.palette[c]) - tone)
    if apart(fill) >= 45:
        return fill
    page = S.bg if isinstance(S.bg, str) else "lt1"
    return max((c for c in ("accent1", "accent2", "accent3", "accent4", "accent5", "lt2") if S._dist(S.palette[c], S.palette[page]) > 40), key=apart, default=fill)


@_tagged("cutout_hero")
def cutout_hero(s, S, x, y, w, hgt, src: Optional[str] = None, backdrop: Optional[str] = "circle",
                fill: Optional[str] = None, pop: float = 0.22, out_dir: str = "work/cutouts",
                shadow: bool = True, ground: bool = True, alt: str = "", icon_fallback: str = "spark",
                badges: Optional[Sequence] = None):
    """SL-24 The topic's own object as a cutout breaking out of a theme backdrop.
    The backdrop fills the lower (1-pop) of the box; the object's top rises `pop` above it.
    badges = [(value, label), ...] (up to 3): floating stat cards that overlap the object's edges."""
    fill = _behind(S, src, fill or P(S))
    bd_y = y + hgt * pop
    bd = _backdrop(s, S, backdrop, x, bd_y, w, hgt - hgt * pop, fill)
    out = [bd] if bd is not None else []
    inset = hgt * 0.07 if backdrop not in (None, "none", "slab") else hgt * 0.02
    obj_h = hgt - inset - (hgt * 0.05 if backdrop == "circle" else 0)
    obj_w = w * (0.78 if backdrop in ("circle", "arch", "pill", "blob") else 0.92)
    ox, oy = x + (w - obj_w) / 2, y + hgt - inset - obj_h
    if ground:                                              # as wide as the object itself, or it reads as a smudge
        import cutout
        real = min(obj_w, obj_h * cutout.aspect(src)) if src and os.path.isfile(src) else obj_w * 0.6
        _soft_ground(s, S, x + w / 2, y + hgt - inset - 0.04, real * 0.94, depth=min(0.42, real * 0.055))
    pic, box = _place_cutout(s, S, src, ox, oy, obj_w, obj_h, out_dir, shadow, alt, icon_fallback, on=fill)
    out.append(pic)
    if badges:
        out += float_badges(s, S, box, badges, bounds=(x, y, w, hgt))
    return out if out[0] is not None else out[1:]


def float_badges(s, S, box, badges, bounds=None):
    """Floating stat cards pinned to an object's box (px, py, pw, ph): top-left, mid-right, bottom-left.
    Each badge = (value, label). They sit on the card colour with a soft shadow so they read on any fill."""
    px, py, pw, ph = box
    spots = [(px - 0.55, py + ph * 0.12, "l"), (px + pw - 0.35, py + ph * 0.42, "r"),
             (px - 0.35, py + ph * 0.7, "l")]
    out = []
    for (val, lab), (bx, by, side) in zip(badges[:3], spots):
        bw = max(1.55, min(2.6, 0.2 + max(len(val) * 0.2, len(lab) * 0.085)))
        if side == "l":
            bx = bx - bw + 0.9
        if bounds:
            x0, y0, w0, h0 = bounds
            bx = min(max(bx, x0 - 0.3), x0 + w0 - bw + 0.3)
        bh = 0.92
        c = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, bx, by, bw, bh, f="lt1", radius=min(0.22, S.radius + 0.06))
        h.shadow(c, blur=20, dist=6, alpha=22 if not S.dark else 45)
        c.name = "Badge_card"
        tf = h.textbox(s, bx + 0.18, by + 0.1, bw - 0.3, bh - 0.16, MSO_ANCHOR.MIDDLE)
        s.shapes[-1].name = "Badge_text"
        p = tf.paragraphs[0]
        h.line_spacing(p, 0.95)
        sd.srun(S, p, val, "dk1", size=_num_fit(S, val, bw - 0.4, 22, 14), font=S.fonts["numeral"])
        q = tf.add_paragraph()
        sd.srun(S, q, lab, "dk2", size=10.5, font=S.fonts["body"])
        out += [c]
    return out


@_tagged("cutout_callouts")
def cutout_callouts(s, S, x, y, w, hgt, src: Optional[str], items, backdrop: Optional[str] = "circle",
                    fill: Optional[str] = None, obj_frac: float = 0.42, out_dir: str = "work/cutouts",
                    numbered: bool = True, icon_fallback: str = "spark"):
    """SL-25 Product-with-callouts: a cutout object in the middle, labels left and right with leader
    lines to points on the object. items = [(head, body) | (head, body, (fx, fy))]; fx, fy in 0..1 of
    the object's box set the anchor (default: spread down the object's left/right edges)."""
    fill = _behind(S, src, fill or P(S))
    n = len(items)
    ow = w * obj_frac
    ox = x + (w - ow) / 2
    out = cutout_hero(s, S, ox, y, ow, hgt, src, backdrop, fill, out_dir=out_dir, icon_fallback=icon_fallback)
    pic = out[-1]
    px, py = pic.left / 914400, pic.top / 914400
    pw, ph = pic.width / 914400, pic.height / 914400
    left = [i for i in range(n) if i % 2 == 0]
    right = [i for i in range(n) if i % 2 == 1]
    lab_w = (w - ow) / 2 - 0.35
    acc = Q(S)
    for side, idx in (("l", left), ("r", right)):
        m = len(idx)
        for j, i in enumerate(idx):
            it = items[i]
            head, body = it[0], it[1] if len(it) > 1 else ""
            if len(it) > 2:
                fx, fy = it[2]
            else:
                fx = 0.18 if side == "l" else 0.82
                fy = 0.22 + 0.6 * (j + 0.5) / m
            ax, ay = px + pw * fx, py + ph * fy
            ly = y + hgt * (j + 0.5) / m - 0.5
            lx = x if side == "l" else x + w - lab_w
            ex = lx + lab_w + 0.12 if side == "l" else lx - 0.12
            h.path_arrow(s, [(ex, ly + 0.2), ((ex + ax) / 2, ly + 0.2), (ax, ay)], c=S.muted, w=0.9, head=False)
            out.append(h.shape(s, MSO_SHAPE.OVAL, ax - 0.08, ay - 0.08, 0.16, 0.16, f=acc, ln=S.bg, lw=1.5))
            head_txt = f"{i + 1:02d}  {head}" if numbered else head
            al = R if side == "l" else L
            if _ar(S, head, body):
                al = L if side == "l" else R
            _block(s, S, lx, ly, lab_w, 1.0, head_txt, body, align=al, head_pt=15, body_pt=12.5)
    return out


@_tagged("cutout_row")
def cutout_row(s, S, x, y, w, hgt, items, backdrop: Optional[str] = "circle", out_dir: str = "work/cutouts",
               label_h: float = 1.05, gap: float = 0.35):
    """SL-26 A line-up of cutout objects, each on its own backdrop with a value + label underneath.
    items = [(src, value, label) | (src, value, label, icon_fallback)]. Good for product ranges,
    menu items, before/after kits, 'what you get' slides."""
    n = len(items)
    cw = (w - gap * (n - 1)) / n
    fills = series(S, n)
    out = []
    for i, it in enumerate(items):
        src, val, lab = it[0], it[1], it[2]
        fb = it[3] if len(it) > 3 else "spark"
        cx = x + i * (cw + gap)
        out += cutout_hero(s, S, cx, y, cw, hgt - label_h, src, backdrop, fills[i], pop=0.25,
                           out_dir=out_dir, icon_fallback=fb)
        tf = h.textbox(s, cx, y + hgt - label_h + 0.12, cw, label_h - 0.12)
        p = tf.paragraphs[0]
        p.alignment = C
        sd.srun(S, p, val, S.ink, size=_num_fit(S, val, cw * 0.9, 26, 14), font=S.fonts["numeral"])
        if lab:
            q = tf.add_paragraph()
            q.alignment = C
            sd.srun(S, q, lab, S.muted, size=13, font=S.fonts["body"])
    return out


@_tagged("cutout_cards")
def cutout_cards(s, S, x, y, w, hgt, items, gap: float = 0.3, pop: float = 0.42, out_dir: str = "work/cutouts",
                 fill_lead: bool = True):
    """SL-27 Bento tiles, each with its object breaking out of the tile's top edge, a big value, a label and
    an optional bar. items = [(src, value, label[, frac 0..1])]. The first tile is filled in the primary
    colour (fill_lead) so the row has one focal point."""
    n = len(items)
    cw = (w - gap * (n - 1)) / n
    obj_h = min(hgt * 0.62, cw * 1.05)
    card_y = y + obj_h * pop
    out = []
    for i, it in enumerate(items):
        src, val, lab = it[0], it[1], it[2]
        frac = it[3] if len(it) > 3 else None
        cx = x + i * (cw + gap)
        lead = fill_lead and i == 0
        f = P(S) if lead else None
        c = sd.card(s, S, cx, card_y, cw, y + hgt - card_y, fill=f, shadow=True)
        out.append(c)
        ink = S.on(f) if lead else S.card_ink
        mut = S.on(f) if lead else S.card_muted
        _soft_ground(s, S, cx + cw / 2, y + obj_h - 0.02, cw * 0.45, depth=0.12, alpha=22)
        pic, _ = _place_cutout(s, S, src, cx + cw * 0.12, y, cw * 0.76, obj_h, out_dir, True, lab, "spark", on=f)
        out.append(pic)
        ty = y + obj_h + 0.15
        tf = h.textbox(s, cx + 0.25, ty, cw - 0.5, y + hgt - ty - (0.55 if frac is not None else 0.25))
        p = tf.paragraphs[0]
        sd.srun(S, p, val, ink, size=_num_fit(S, val, cw - 0.6, 34, 16), font=S.fonts["numeral"])
        q = tf.add_paragraph()
        h.para_spacing(q, before_pt=2)
        sd.srun(S, q, lab, mut, size=12, font=S.fonts["body"])
        if frac is not None:
            by = y + hgt - 0.42
            out.append(h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, cx + 0.25, by, cw - 0.5, 0.1,
                               f=(S.on(f) if lead else S.ink, None, None, 18), radius=0.05))
            out.append(h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, cx + 0.25, by, max(0.12, (cw - 0.5) * frac), 0.1,
                               f=(S.on(f) if lead else Q(S)), radius=0.05))
    return out


# --------------------------------------------------------------------------- scenes & crossing objects (SL-28..33)
def scene(s, S, name: Optional[str] = None, x: float = 0, y: Optional[float] = None, w: Optional[float] = None,
          hgt: Optional[float] = None, on: Optional[str] = None):
    """SL-28 The topic's own world as a flat drawing in the deck's colours (native shapes, scenery.KINDS: city, coast,
    farm, hospital, kitchen, pool ...), across the foot of the slide or in the box you give. name may also be a topic in
    words. on = the theme slot it stands on. Titles and cards go above it."""
    import scenery
    kind = name if name in scenery.KINDS else scenery.for_topic(name or "")
    if not kind:
        raise ValueError(f"no scene fits {name!r}; have: {', '.join(scenery.KINDS)}. Use a photo or a cutout instead.")
    w = sd.W if w is None else w
    hgt = 3.4 if hgt is None else hgt
    y = sd.H - hgt if y is None else y
    if y + hgt > sd.H - 0.35:
        S._scene_slide = s                     # sd.footer then sets the page number on a chip
    return scenery.draw(s, S, kind, x, y, w, hgt, on=on)


@_tagged("object_split")
def object_split(s, S, src: Optional[str], head: str, emphasis: str, items, split_x: float = 6.0,
                 out_dir: str = "work/cutouts", fill: Optional[str] = None, giant: Optional[str] = None,
                 icon_fallback: str = "spark", foot: Optional[str] = None, page: Optional[int] = None):
    """SL-29 Colour split with the object standing ON the split line (half on each side), a giant word
    behind it, the title on the panel, and an arc of numbered callouts wrapping the object's right side.
    items = [(title, body), ...] (3-5). Use on a slide made with background="flat". Do not call
    sd.footer on this slide: pass foot= and page= and the footer goes on the light side, clear of the object."""
    fill = fill or ("dk1" if not S.dark else "dk2")
    W_, H_ = sd.W, sd.H
    out = [h.shape(s, MSO_SHAPE.RECTANGLE, 0, 0, split_x, H_, f=fill)]
    on = S.on(fill) if isinstance(fill, str) else "lt1"
    oh = H_ * 0.82
    ow = min(4.4, oh * 0.85)
    if giant:
        gw = split_x - ow * 0.4 - 0.4
        gpt = _pt_fit(giant.upper(), gw, 150, 48, _k(S) * 1.1)
        tf = h.textbox(s, 0.3, H_ - 0.55 - gpt / 72 * 1.15, gw + 0.4, gpt / 72 * 1.2)
        tf.word_wrap = False
        p = tf.paragraphs[0]
        sd.srun(S, p, giant.upper(), (on, None, None, 28), size=gpt, font=S.fonts["title"])
        s.shapes[-1].name = "Decor_giant_type"
    sd.title(s, S, head, emphasis, x=S.margin, y=0.9, w=split_x - S.margin - 1.6, hgt=2.2, color=on)
    ox, oy = split_x - ow / 2, H_ - oh - 0.15
    _soft_ground(s, S, split_x, H_ - 0.25, ow * 0.7)
    pic, box = _place_cutout(s, S, src, ox, oy, ow, oh, out_dir, True, head, icon_fallback, on=fill)
    out.append(pic)
    px, py, pw, ph = box
    cx, cy = px + pw / 2, py + ph * 0.55
    n = len(items)
    acc = Q(S)
    top, bot = 1.55, H_ - 1.05
    ys = [top + (bot - top) * (i + 0.5) / n for i in range(n)]
    R = max(pw * 0.62, (bot - top) * 0.62)
    xmin = split_x + 0.6
    pts = [(max(xmin, cx + math.sqrt(max(0.0, R * R - (yy - cy) ** 2))), yy) for yy in ys]
    arc = [(max(xmin, cx + math.sqrt(max(0.0, R * R - (yy - cy) ** 2))), yy)
           for yy in [ys[0] - 0.35 + k * (ys[-1] - ys[0] + 0.7) / 40 for k in range(41)]]
    h.freeform(s, arc, ln=S.faint, lw=1.0, closed=False)
    lab_x = max(p[0] for p in pts) + 0.55
    for i, ((ax, ay), it) in enumerate(zip(pts, items)):
        d = 0.42
        c = h.shape(s, MSO_SHAPE.OVAL, ax - d / 2, ay - d / 2, d, d, f=acc if i == 0 else S.bg, ln=acc, lw=1.25)
        _circle_text(s, S, ax, ay, d / 2, f"{i + 1}", fill=acc if i == 0 else S.bg,
                     color=S.on(acc) if i == 0 else S.ink, big_pt=11)
        out.append(c)
        h.path_arrow(s, [(ax + d / 2, ay), (lab_x - 0.1, ay)], c=S.faint, w=0.75, head=False)
        _block(s, S, lab_x, ay - 0.28, W_ - lab_x - S.margin, 0.95, it[0], it[1] if len(it) > 1 else "",
               head_pt=14, body_pt=11.5)
    if foot or page is not None:
        rt = f"{page:02d}" if page is not None else ""
        if foot:                       # top of the panel: the object owns the bottom edge, the footer never wraps
            sd.label(s, S, S.margin, 0.42, split_x - S.margin - 0.4, foot, size=9.5,
                     color=(on, None, None, 70))
        if rt:
            sd.label(s, S, W_ - S.margin - 0.6, H_ - 0.42, 0.6, rt, size=9.5, align=sd.PP_ALIGN.RIGHT)
    return out


@_tagged("person_hub")
def person_hub(s, S, cx, base_y, r, src: Optional[str], items, out_dir: str = "work/cutouts",
               fill: Optional[str] = None, label_w: float = 2.6):
    """SL-30 A person (or object) rising from a solid disc with thin orbit rings around it; items sit on
    the rings as dots with labels (left side then right side). items = [(title, body), ...] (2-6)."""
    fill = fill or P(S)
    cy = base_y - r
    out = []
    for k, rr in enumerate((r * 1.55, r * 1.95)):
        out.append(h.shape(s, MSO_SHAPE.OVAL, cx - rr, cy - rr, rr * 2, rr * 2, ln=S.faint, lw=1.0))
    out.append(h.shape(s, MSO_SHAPE.OVAL, cx - r, cy - r, r * 2, r * 2, f=fill))
    pic, _ = _place_cutout(s, S, src, cx - r * 0.95, cy - r * 1.55, r * 1.9, r * 2.5, out_dir, False,
                           "Person", "users", on=fill)
    out.append(pic)
    n = len(items)
    left = [i for i in range(n) if i % 2 == 0]
    right = [i for i in range(n) if i % 2 == 1]
    for side, idx in (("l", left), ("r", right)):
        for j, i in enumerate(idx):
            rr = r * (1.55 if j % 2 == 0 else 1.95)
            a = (150 - j * 38) if side == "l" else (30 + j * 38)
            px, py = _polar(cx, cy, rr, a)
            out.append(h.shape(s, MSO_SHAPE.OVAL, px - 0.09, py - 0.09, 0.18, 0.18, f=Q(S), ln=S.bg, lw=1.5))
            bx = px - label_w - 0.2 if side == "l" else px + 0.2
            _block(s, S, bx, py - 0.22, label_w, 0.9, items[i][0], items[i][1] if len(items[i]) > 1 else "",
                   align=R if side == "l" else L, head_pt=13.5, body_pt=11)
    return out


@_tagged("team_cards")
def team_cards(s, S, x, y, w, hgt, people, gap: float = 0.25, out_dir: str = "work/cutouts",
               lead: Optional[int] = 0):
    """SL-31 Portrait cards with rounded tops; each person cut out and standing in their card, name and
    role below. people = [(src, name, role), ...] (2-5); src = a real headshot path, or None for a monogram
    tile (initials) — never put a stranger's face on named real people. The first card is filled in the
    primary colour (lead=None: all cards alike)."""
    n = len(people)
    cw = (w - gap * (n - 1)) / n
    out = []
    ph = hgt - 0.95
    for i, (src, name, role) in enumerate(people):
        cx = x + i * (cw + gap)
        f = P(S) if (lead is not None and i == lead) else S.card_fill
        c = h.shape(s, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, cx, y, cw, ph, f=f)
        c.adjustments[0], c.adjustments[1] = 0.5, 0.0
        out.append(c)
        if src is None:                                  # monogram tile: honest when there is no headshot
            ini = "".join(wd[0] for wd in re.sub(r"^(Dr|Mr|Mrs|Ms|Prof)\.?\s+", "", name).split()[:2]).upper()
            ipt = _num_fit(S, ini, cw * 0.42, 60, 24)
            sd.text(s, S, cx, y + ph * 0.5 - ipt / 72 * 0.62, cw, ipt / 72 * 1.25, ini, size=ipt, role="numeral",
                    color=S.on(f) if isinstance(f, str) else S.card_ink, align=C, line=0.9)
        else:
            pic, _ = _place_cutout(s, S, src, cx + 0.05, y + 0.25, cw - 0.1, ph - 0.25, out_dir, False, name,
                                   "users", on=f)
            out.append(pic)
        _block(s, S, cx, y + ph + 0.12, cw, 0.8, name, role, head_pt=14, body_pt=11.5)
    return out


def sticker(s, S, x, y, w, hgt, value: str, label: str = "", angle: float = -6.0, fill: Optional[str] = None):
    """A tilted sticker card that breaks the grid: big value + small label. Only the first sticker of a
    deck is tilted (the rest sit straight); use at most two per deck.
    Default fill is the palette's pop colour (S.pop)."""
    f = fill or S.pop
    n = getattr(S, "_stickers", 0)
    S._stickers = n + 1
    if n:                                  # the tilt is a one-off moment: later stickers sit straight
        angle = 0.0
    c = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, hgt, f=f, radius=0.14)
    h.shadow(c, blur=18, dist=6, alpha=20 if not S.dark else 45)
    c.rotation = angle
    tf = c.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = C
    sd.srun(S, p, value, S.on(f), size=_num_fit(S, value, w * 0.85, 30, 14), font=S.fonts["numeral"])
    if label:
        q = tf.add_paragraph()
        q.alignment = C
        sd.srun(S, q, label, S.on(f), size=11, font=S.fonts["body"])
    c.name = "Sticker_card"
    return c


def hex_badge(s, S, cx, cy, d, icon_name: str = "", text: str = "", fill: Optional[str] = None):
    """Hexagon badge with an icon or a short number, e.g. on the start of a bar or a timeline stem."""
    f = fill or P(S)
    hx = h.shape(s, MSO_SHAPE.HEXAGON, cx - d / 2, cy - d * 0.45, d, d * 0.9, f=f)
    if icon_name:
        icon(s, S, icon_name, cx, cy, d * 0.48, on=f)
    elif text:
        _circle_text(s, S, cx, cy, d * 0.42, text, fill=f, big_pt=_num_fit(S, text, d * 0.6, 20, 9))
    return hx


def ghost_type(s, S, text: str, x: float, y: float, w: float, size: Optional[float] = None, alpha: int = 9):
    """Giant faint word set behind the content (a background layer, never read as text). With no size,
    the word is fitted to one line of width w."""
    if size is None:
        size = _pt_fit(text.upper(), w, 170, 40, _k(S) * 1.1)
    tf = h.textbox(s, x, y, w, size / 72 * 1.1)
    tf.word_wrap = False
    p = tf.paragraphs[0]
    sd.srun(S, p, text.upper() if S.type_spec["title_case"] == "upper" else text,
            (S.ink, None, None, alpha), size=size, font=S.fonts["title"])
    s.shapes[-1].name = "Decor_giant_type"
    return s.shapes[-1]


# --------------------------------------------------------------------------- data charts (SL-33..36)
# Agency decks show the numbers, not a device: these replace the speedometer / road / matrix whenever the
# brief gives values. Each one is drawn to scale from the data you pass.
@_tagged("dumbbell")
def dumbbell(s, S, x, y, w, hgt, rows, labels=("Today", "Target")):
    """SL-33 Today -> target per measure on its own scale: a muted dot (today), a bright dot (target) and the
    bar between them; lower-is-better measures simply run right to left. rows = [(label, today, target,
    scale_max[, today_text, target_text])] with numbers; the texts default to the numbers."""
    out = []
    n = len(rows)
    lab_w = min(3.2, w * 0.3)
    tx0, tx1 = x + lab_w + 0.35, x + w - 0.45
    rh = hgt / max(1, n)
    thick = min(0.34, rh * 0.24)
    vs = 30 if rh >= 1.3 else 24 if rh >= 1.05 else 16      # figure size: the numbers are the story
    vh = vs / 72 * 1.35
    # legend: two small dots
    lx = tx1 - 2.6
    for k, (txt, f) in enumerate(((labels[0], None), (labels[1], S.pop))):
        out.append(h.shape(s, MSO_SHAPE.OVAL, lx + k * 1.35, y - 0.34, 0.18, 0.18, f=f or S.bg,
                           ln=S.muted if f is None else None, lw=1.75))
        sd.text(s, S, lx + k * 1.35 + 0.26, y - 0.41, 1.1, 0.32, txt, size=13, color=S.ink)
    for i, r in enumerate(rows):
        lab, a, b, mx = r[0], float(r[1]), float(r[2]), float(r[3]) or 1.0
        ta = r[4] if len(r) > 4 else f"{r[1]}"
        tb = r[5] if len(r) > 5 else f"{r[2]}"
        cy = y + rh * i + rh * 0.62
        sd.text(s, S, x, cy - 0.35, lab_w, 0.7, lab, size=18 if rh >= 1.05 and len(lab) < 44 else 16, role="strong", anchor=MSO_ANCHOR.MIDDLE)
        out.append(h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, tx0, cy - thick / 2, tx1 - tx0, thick, f=S.faint, radius=thick / 2))
        xa = tx0 + (tx1 - tx0) * max(0.0, min(1.0, a / mx))
        xb = tx0 + (tx1 - tx0) * max(0.0, min(1.0, b / mx))
        lo, hi = min(xa, xb), max(xa, xb)
        out.append(h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, lo, cy - thick / 2, max(0.02, hi - lo), thick, f=P(S), radius=thick / 2))
        d = min(0.5, rh * 0.42)
        out.append(h.shape(s, MSO_SHAPE.OVAL, xa - d / 2, cy - d / 2, d, d, f=S.bg, ln=S.muted, lw=2.5))
        out.append(h.shape(s, MSO_SHAPE.OVAL, xb - d / 2, cy - d / 2, d, d, f=S.pop, ln=S.bg, lw=2))
        if a == b and ta == tb:                         # a measure to hold: one dot, one figure
            ta = ""
        for xx, t, col, left in ((xa, ta, S.muted, xa < xb), (xb, tb, S.ink, xb < xa)):
            if not t:
                continue
            bw = 1.6
            bx = xx - bw - 0.12 if left else xx + 0.12
            bx = max(tx0 - 0.3, min(bx, x + w - bw))
            sd.text(s, S, bx, cy - d / 2 - vh, bw, vh, t, size=vs, role="numeral", color=col,
                    align=R if left else L)
    return out


@_tagged("build_up")
def build_up(s, S, x, y, w, hgt, periods, series_names, values, unit: str = "", target: Optional[float] = None,
             target_label: str = "Target", forecast_from: Optional[int] = None, fills: Optional[Sequence] = None,
             decimals: Optional[int] = None, plan_label: str = "Plan"):
    """SL-34 Stacked columns that build up over time (capacity by year, revenue by segment), totals on top,
    an optional dashed target line. periods = ["2025", ...]; values[i][k] = series k in period i (numbers).
    forecast_from = index of the first planned period: those columns are drawn as a lighter tint of the
    same colours (plan quieter than actuals). decimals: label precision (default: as many as the data
    has, so 2.0 stays "2.0"). fills: your own series colours. Use it instead of a staircase or gauge
    whenever the brief gives the yearly numbers."""
    out = []
    n = len(periods)
    totals = [sum(v) for v in values]
    top = max(totals + ([target] if target else [])) or 1.0
    leg_h = 0.45
    ch = hgt - leg_h - 0.85                       # chart height (labels above + below)
    base = y + leg_h + 0.45 + ch
    slot = w / n
    bw = min(2.1, slot * 0.62)
    if fills is None:
        fills = [P(S)] + [f for f in series(S, len(series_names) + 2) if f != P(S)][:len(series_names) - 1]
    fills = list(fills)
    if decimals is None:
        decimals = max((len(str(v).split(".")[1].rstrip("0")) if "." in str(v) else 0)
                       for row in values for v in row)
        decimals = max(decimals, 1) if any(isinstance(v, float) for row in values for v in row) else 0

    def fmt(v):
        if unit[:1] in "$€£¥":                          # "€M" -> €0.7M, currency first
            return f"{unit[0]}{v:,.{decimals}f}{unit[1:]}"
        return f"{v:,.{decimals}f}{unit}"

    def plan(f):
        role = f if isinstance(f, str) else f[0]
        return (role, None, None, 45)
    for k, name in enumerate(series_names):            # legend
        out.append(h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + k * 2.3, y + 0.08, 0.22, 0.22, f=fills[k], radius=0.04))
        sd.text(s, S, x + k * 2.3 + 0.32, y, 1.9, 0.36, name, size=11.5, color=S.muted)
    out.append(h.shape(s, MSO_SHAPE.RECTANGLE, x, base, w, 0.015, f=S.faint))
    for i, per in enumerate(periods):
        bx = x + i * slot + (slot - bw) / 2
        yy = base
        fc = forecast_from is not None and i >= forecast_from
        for k, v in enumerate(values[i]):
            bh = ch * v / top
            if bh > 0.005:
                out.append(h.shape(s, MSO_SHAPE.RECTANGLE, bx, yy - bh, bw, bh,
                                   f=plan(fills[k]) if fc else fills[k], ln=fills[k] if fc else None,
                                   lw=1.0, dash="dash" if fc else None))
            if bh > 0.42 and len(series_names) > 1:   # the segment's own value, when it fits
                sd.text(s, S, bx, yy - bh, bw, bh, fmt(v), size=12.5, role="strong", align=C, anchor=MSO_ANCHOR.MIDDLE,
                        color=S.ink if fc else S.on(fills[k]))
            yy -= bh
        tot = totals[i]
        tt = fmt(tot)
        sd.text(s, S, x + i * slot, yy - 0.52, slot, 0.5, tt, size=24, role="numeral", align=C)
        sd.text(s, S, x + i * slot, base + 0.08, slot, 0.35, per, size=14, color=S.muted, align=C)
    if forecast_from is not None and forecast_from < n:
        lx = x + len(series_names) * 2.3
        out.append(h.shape(s, MSO_SHAPE.RECTANGLE, lx, y + 0.08, 0.22, 0.22, f=plan(fills[0]), ln=fills[0], dash="dash"))
        sd.text(s, S, lx + 0.32, y, 1.9, 0.36, plan_label, size=11.5, color=S.muted)
    if target and target > max(totals) * 1.02:     # a target already reached by a bar is not repeated
        ty = base - ch * target / top
        out.append(h.connector(s, x, ty, x + w, ty, c=S.pop, w=1.5, dash="dash"))
        sd.text(s, S, x, ty - 0.36, 2.8, 0.32, f"{target_label} {fmt(target)}", size=11,
                role="strong", color=S.ink)
    return out


@_tagged("branch_flow")
def branch_flow(s, S, x, y, w, hgt, stem, branches, main: Optional[int] = None):
    """SL-35 A flow that splits: a row of stem steps, then 2-3 outcome branches (normal vs follow-up,
    approve vs escalate). stem = [(title, body)], branches = [(title, body)]. main = index of a branch to
    fill, only when the data says it is the main path (e.g. 80% of cases); default: all alike."""
    out = []
    ns, nb = len(stem), len(branches)
    stem_w = w * (0.62 if nb else 1.0)
    gap = 0.35
    cw = (stem_w - gap * (ns - 1)) / ns
    ch = min(1.55, hgt * 0.42)
    cy = y + (hgt - ch) / 2
    for i, (t, b) in enumerate(stem):
        cx = x + i * (cw + gap)
        out.append(sd.card(s, S, cx, cy, cw, ch))
        sd.text(s, S, cx + 0.22, cy + 0.18, 0.6, 0.35, f"{i + 1:02d}", size=12, role="numeral", color=S.accent_text())
        _block(s, S, cx + 0.22, cy + 0.55, cw - 0.4, ch - 0.65, t, b, head_pt=14, body_pt=11.5,
               color=S.card_ink, muted=S.card_muted)
        if i < ns - 1:
            out.append(h.path_arrow(s, [(cx + cw + 0.04, cy + ch / 2), (cx + cw + gap - 0.04, cy + ch / 2)],
                                    c=S.muted, w=2.25))
    if not nb:
        return out
    bx = x + stem_w + 0.7
    bwid = x + w - bx
    bh = min(1.15, (hgt - 0.25 * (nb - 1)) / nb)
    total = bh * nb + 0.25 * (nb - 1)
    by0 = y + (hgt - total) / 2
    sx, sy = x + stem_w, cy + ch / 2
    jx = sx + 0.35
    out.append(h.connector(s, sx + 0.04, sy, jx, sy, c=S.muted, w=2.25))
    for j, (t, b) in enumerate(branches):
        by = by0 + j * (bh + 0.25)
        my = by + bh / 2
        out.append(h.path_arrow(s, [(jx, sy), (jx, my), (bx - 0.05, my)], c=S.muted, w=2.25))
        is_main = main is not None and j == main
        f = P(S) if is_main else None
        c = sd.card(s, S, bx, by, bwid, bh, fill=f, outline=None if is_main else S.faint)
        out.append(c)
        _block(s, S, bx + 0.25, by + 0.2, bwid - 0.45, bh - 0.3, t, b, head_pt=14, body_pt=11.5,
               color=S.on(f) if is_main else S.card_ink, muted=S.on(f) if is_main else S.card_muted)
    return out


@_tagged("risk_rows")
def risk_rows(s, S, x, y, w, hgt, risks, headers=("Risk", "Why it matters", "What we do")):
    """SL-36 Risks as designed rows when the brief names risks but gives no ratings: a numbered marker,
    the risk, why it matters, the mitigation; an optional level ("High" / "Medium" / "Low") shows as a
    chip and the top level gets the pop colour. risks = [(risk, why, third[, level])]. The third column is
    what the brief gives (mitigation, linked move, owner): set headers= to match, never invent it."""
    out = []
    n = len(risks)
    c1, c2 = w * 0.27, w * 0.35
    hy = y
    cols = ((x + 0.75, c1 - 0.3), (x + 0.75 + c1, c2 - 0.35), (x + 0.75 + c1 + c2, w - 0.75 - c1 - c2))
    rh = (hgt - 0.45) / max(1, n)
    from recipes import _tall                               # the largest size at which no cell touches the next rule
    cell = next((z for z in (18, 17, 16, 15.5, 15, 14.5, 14, 13.5, 13, 12.5, 12, 11.5) if all(
        max(_tall(S, r[1], c2 - 0.35, z, line=1.2), _tall(S, r[2], w - 0.75 - c1 - c2, z, line=1.2)) + 0.13 <= rh for r in risks)), 11)
    if cell < 14.5 and not any(len(r) > 3 and r[3] for r in risks):       # three narrow columns make small print: two wide ones do not
        lw, rx = w * 0.46 - 0.75, x + w * 0.5
        fits = [(u, v, z) for u, v, z in ((20, 16, 18), (19, 15, 17), (18, 14.5, 16), (17, 14, 15.5), (16, 13.5, 15), (15, 13, 14), (14, 12.5, 13))
                if all(max(_tall(S, r[0], lw, u, "strong", 1.05) + _tall(S, r[1], lw, v, line=1.2) - 0.06,
                           _tall(S, r[2], w * 0.5, z, line=1.2)) + 0.1 <= rh for r in risks)]
        if fits and fits[0][2] > cell:
            u, v, z = fits[0]
            sd.label(s, S, x + 0.75, hy, lw, headers[0])
            sd.label(s, S, rx, hy, w * 0.5, headers[2])
            for i, r in enumerate(risks):
                ry = y + 0.45 + i * rh
                out.append(h.shape(s, MSO_SHAPE.RECTANGLE, x, ry, w, 0.012, f=S.faint))
                out.append(h.shape(s, MSO_SHAPE.OVAL, x, ry + 0.15, 0.46, 0.46, f=P(S)))
                sd.text(s, S, x, ry + 0.15, 0.46, 0.46, str(i + 1), size=16, role="strong", color=_on(S, P(S)), align=C, anchor=MSO_ANCHOR.MIDDLE, line=1.0)
                th_ = _tall(S, r[0], lw, u, "strong", 1.05)
                sd.text(s, S, x + 0.75, ry + 0.1, lw, th_, r[0], size=u, role="strong", color=S.ink, line=1.05)
                sd.text(s, S, x + 0.75, ry + 0.06 + th_, lw, rh - th_ - 0.1, r[1], size=v, color=S.muted, line=1.2)
                sd.text(s, S, rx, ry + 0.1, w * 0.5, rh - 0.16, r[2], size=z, color=S.ink, line=1.2)
            return out
    for (hx, hw), txt in zip(cols, headers):
        sd.label(s, S, hx, hy, max(0.6, hw), txt)
    for i, r in enumerate(risks):
        ry = y + 0.45 + i * rh
        out.append(h.shape(s, MSO_SHAPE.RECTANGLE, x, ry, w, 0.012, f=S.faint))
        lvl = (r[3] if len(r) > 3 else "").strip()
        hot = lvl.lower() in ("high", "critical", "very high", "عالية", "مرتفعة", "عالي", "مرتفع")
        f = S.pop if hot else P(S)
        d = 0.46
        out.append(h.shape(s, MSO_SHAPE.OVAL, x, ry + 0.13, d, d, f=f))
        sd.text(s, S, x, ry + 0.13, d, d, str(i + 1), size=16, role="strong", color=_on(S, f), align=C, anchor=MSO_ANCHOR.MIDDLE, line=1.0)
        two = lvl and not sd._one_line(S, r[0], 15, c1 - 0.5)     # measured with the title font, the wider of the two
        ty, hp, th_ = ry + 0.18, 15, (0.7 if two else 0.4) if lvl else rh - 0.25
        if lvl and th_ + 0.52 > rh:                      # a short row: one line for the name, the chip right below it
            ty, th_ = ry + 0.12, 0.32
            while hp > 11 and not sd._one_line(S, r[0], hp, c1 - 0.5):
                hp -= 0.5
        _block(s, S, x + 0.75, ty, c1 - 0.3, th_, r[0], "", head_pt=hp)
        if lvl:
            sd.pill(s, S, x + 0.75, ty + th_ + 0.04, lvl.upper(), fill=f if hot else S.faint,
                    color=None if hot else S.ink, size=9)
        cy = ry + min(0.2, (rh - 0.1) * 0.15)
        sd.text(s, S, x + 0.75 + c1, cy, c2 - 0.35, rh - 0.2, r[1], size=cell, color=S.muted, line=1.2)
        sd.text(s, S, x + 0.75 + c1 + c2, cy, w - 0.75 - c1 - c2, rh - 0.2, r[2], size=cell, line=1.2)
    return out
