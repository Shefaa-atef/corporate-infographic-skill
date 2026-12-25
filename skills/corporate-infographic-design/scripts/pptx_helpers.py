"""Production OOXML helpers for building agency-grade, editable PowerPoint (.pptx) infographics.

Highlights:
- Theme-first color specs (a:schemeClr) with safe hex fallback (a:srgbClr) and strict validation.
- Guaranteed valid OOXML child ordering across <p:spPr>, <a:effectLst> (glow before outerShdw),
  <a:pPr>, and <a:rPr> so PowerPoint never prompts to repair a deck.
- Multi-layer photographic components: layered_card, notched_card (concave corner scoop),
  chamfered_card, leaf_card, frosted_panel, fluted_glass_overlay, folder_card, stadium_bars,
  layered_ring_segment, masked_picture (auto cover-crop), breakout_image, styled_table, native_chart.
- Rich multi-color SVG/vector rasterization (Freepik/Storyset/Flaticon/Icons8) via PyMuPDF/cairosvg.
- Full Arabic / RTL OOXML support (rtl, cs_font, lang, line_spacing, Arab theme font).
"""

from __future__ import annotations

import glob
import hashlib
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Tuple, Union

from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

# ---------------------------------------------------------------- constants
VALID_SCHEME_COLORS = {
    "bg1", "tx1", "bg2", "tx2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink", "phClr", "dk1", "lt1", "dk2", "lt2",
}
SCHEME_MAP_FOR_THEME = {
    "tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2",
}
EFFECT_ORDER = [
    "blur", "fillOverlay", "glow", "innerShdw",
    "outerShdw", "prstShdw", "reflection", "softEdge",
]
HEX_RE = re.compile(r"^#?[0-9A-Fa-f]{6}$")
ARABIC_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]")

THEME_HEX: dict[str, str] = {}
_FONT_CACHE: dict[tuple[str, float], object] = {}


# ---------------------------------------------------------------- colour & XML helpers
def _norm_hex(h: str) -> str:
    s = h.strip().lstrip("#").upper()
    if not re.fullmatch(r"[0-9A-F]{6}", s):
        raise ValueError(f"Invalid hex color: {h!r}")
    return s


def hexof(c: Union[str, Sequence]) -> str:
    """Resolve a theme name or hex string (or tuple) to a bare 6-digit uppercase hex string."""
    if isinstance(c, (tuple, list)):
        c = c[0]
    s = str(c).strip()
    if s in THEME_HEX:
        return THEME_HEX[s]
    if HEX_RE.match(s):
        return _norm_hex(s)
    raise ValueError(
        f"Color {c!r} is neither a 6-digit hex nor a known theme key in THEME_HEX "
        f"(call set_theme_colours() first)."
    )


def clr(parent, c):
    """Append an OOXML color element (<a:schemeClr> or <a:srgbClr>) with optional modifiers.

    c may be:
      - scheme name string: 'accent1', 'dk1', 'lt1', 'tx1', 'bg1', ...
      - hex string: '#16A366' or '16A366'
      - tuple (base, lumMod, lumOff, alpha, satMod), values in percent (None to skip).
    """
    if isinstance(c, str):
        c = (c,)
    base = str(c[0]).strip()
    if base in VALID_SCHEME_COLORS:
        e = etree.SubElement(parent, qn("a:schemeClr"), val=base)
    elif HEX_RE.match(base):
        e = etree.SubElement(parent, qn("a:srgbClr"), val=_norm_hex(base))
    else:
        raise ValueError(f"Invalid OOXML color base {base!r}: expected scheme name or 6-digit hex.")

    names = ("lumMod", "lumOff", "alpha", "satMod")
    for name, v in zip(names, c[1:]):
        if v is not None and not (name == "lumOff" and v == 0):
            etree.SubElement(e, qn("a:" + name), val=str(int(round(v * 1000))))
    return e


def _clear_fill(spPr):
    for tag in ("a:solidFill", "a:noFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"):
        for e in spPr.findall(qn(tag)):
            spPr.remove(e)


def _geom(spPr):
    g = spPr.find(qn("a:prstGeom"))
    return g if g is not None else spPr.find(qn("a:custGeom"))


def _reorder_spPr(spPr):
    """Enforce strict OOXML <p:spPr> child ordering: xfrm -> geom -> fill -> ln -> effectLst -> scene3d -> sp3d -> extLst."""
    order = {
        qn("a:xfrm"): 1,
        qn("a:custGeom"): 2, qn("a:prstGeom"): 2,
        qn("a:noFill"): 3, qn("a:solidFill"): 3, qn("a:gradFill"): 3,
        qn("a:blipFill"): 3, qn("a:pattFill"): 3, qn("a:grpFill"): 3,
        qn("a:ln"): 4,
        qn("a:effectLst"): 5, qn("a:effectDag"): 5,
        qn("a:scene3d"): 6, qn("a:sp3d"): 7, qn("a:extLst"): 8,
    }
    children = list(spPr)
    children.sort(key=lambda el: order.get(el.tag, 99))
    for ch in children:
        spPr.remove(ch)
        spPr.append(ch)


def _upsert_effect(spPr, tag_local: str, element):
    """Insert or replace an effect inside <a:effectLst> preserving strict OOXML CT_EffectList order."""
    eff = spPr.find(qn("a:effectLst"))
    if eff is None:
        eff = etree.SubElement(spPr, qn("a:effectLst"))
    for existing in eff.findall(qn("a:" + tag_local)):
        eff.remove(existing)
    eff.append(element)
    rank = {qn("a:" + name): i for i, name in enumerate(EFFECT_ORDER)}
    kids = sorted(list(eff), key=lambda el: rank.get(el.tag, 99))
    for ch in kids:
        eff.remove(ch)
        eff.append(ch)
    _reorder_spPr(spPr)


def nostyle(sp):
    """Remove python-pptx's default <p:style> reference so shapes have zero accidental shadow/outline."""
    st = sp._element.find(qn("p:style"))
    if st is not None:
        sp._element.remove(st)
    return sp


def fill(sp, c):
    spPr = sp._element.spPr
    _clear_fill(spPr)
    f = etree.Element(qn("a:solidFill"))
    clr(f, c)
    g = _geom(spPr)
    if g is not None:
        g.addnext(f)
    else:
        spPr.append(f)
    _reorder_spPr(spPr)
    return sp


def nofill(sp):
    spPr = sp._element.spPr
    _clear_fill(spPr)
    nf = etree.Element(qn("a:noFill"))
    g = _geom(spPr)
    if g is not None:
        g.addnext(nf)
    else:
        spPr.append(nf)
    _reorder_spPr(spPr)
    return sp


def gradn(sp, stops, ang=0, positions=None):
    """Linear gradient through theme or hex stops. ang in degrees (0 = L->R, 90 = T->B)."""
    spPr = sp._element.spPr
    _clear_fill(spPr)
    g = etree.Element(qn("a:gradFill"), rotWithShape="1")
    gl = etree.SubElement(g, qn("a:gsLst"))
    n = len(stops)
    for i, c in enumerate(stops):
        pos = positions[i] if positions else i * 100 / max(n - 1, 1)
        clr(etree.SubElement(gl, qn("a:gs"), pos=str(int(round(pos * 1000)))), c)
    etree.SubElement(g, qn("a:lin"), ang=str(int(round((ang % 360) * 60000))), scaled="0")
    geom = _geom(spPr)
    if geom is not None:
        geom.addnext(g)
    else:
        spPr.append(g)
    _reorder_spPr(spPr)
    return sp


def grad(sp, c1, c2, ang=0):
    return gradn(sp, [c1, c2], ang)


def radial(sp, c_in, c_out, cx=50, cy=50):
    """Radial spotlight/glow fill (center color -> edge color). cx, cy in percent (0-100)."""
    spPr = sp._element.spPr
    _clear_fill(spPr)
    g = etree.Element(qn("a:gradFill"), rotWithShape="1")
    gl = etree.SubElement(g, qn("a:gsLst"))
    clr(etree.SubElement(gl, qn("a:gs"), pos="0"), c_in)
    clr(etree.SubElement(gl, qn("a:gs"), pos="100000"), c_out)
    p = etree.SubElement(g, qn("a:path"), path="circle")
    l_v = str(int(cx * 1000))
    t_v = str(int(cy * 1000))
    r_v = str(int((100 - cx) * 1000))
    b_v = str(int((100 - cy) * 1000))
    etree.SubElement(p, qn("a:fillToRect"), l=l_v, t=t_v, r=r_v, b=b_v)
    geom = _geom(spPr)
    if geom is not None:
        geom.addnext(g)
    else:
        spPr.append(g)
    _reorder_spPr(spPr)
    return sp


def line(sp, c=None, w=0.75, dash=None):
    spPr = sp._element.spPr
    for e in spPr.findall(qn("a:ln")):
        spPr.remove(e)
    ln = etree.SubElement(spPr, qn("a:ln"), w=str(int(round(w * 12700))))
    if c is None:
        etree.SubElement(ln, qn("a:noFill"))
    else:
        clr(etree.SubElement(ln, qn("a:solidFill")), c)
        if dash:
            etree.SubElement(ln, qn("a:prstDash"), val=dash)
    _reorder_spPr(spPr)
    return sp


def shadow(sp, blur=12, dist=4, alpha=14, color="tx1", angle=90):
    """Add soft directional drop shadow while preserving any existing glow in valid OOXML order."""
    o = etree.Element(
        qn("a:outerShdw"),
        blurRad=str(int(round(blur * 12700))),
        dist=str(int(round(max(dist, 0) * 12700))),
        dir=str(int(round((angle % 360) * 60000))),
        algn="t",
        rotWithShape="0",
    )
    if isinstance(color, (tuple, list)):
        clr(o, color)
    else:
        clr(o, (color, None, None, alpha))
    _upsert_effect(sp._element.spPr, "outerShdw", o)
    return sp


def glow(sp, rad=10, color="accent2", alpha=35):
    """Add soft ambient/colored glow while preserving valid OOXML order (glow before outerShdw)."""
    g = etree.Element(qn("a:glow"), rad=str(int(round(rad * 12700))))
    if isinstance(color, (tuple, list)):
        clr(g, color)
    else:
        clr(g, (color, None, None, alpha))
    _upsert_effect(sp._element.spPr, "glow", g)
    return sp


# ---------------------------------------------------------------- basic shapes & freeforms
def shape(slide, kind, x, y, w, h, f=None, ln=None, lw=0.75, dash=None, radius=None):
    sp = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    nostyle(sp)
    if f is not None:
        fill(sp, f)
    else:
        nofill(sp)
    line(sp, ln, lw, dash)
    if radius is not None and len(sp.adjustments) > 0:
        sp.adjustments[0] = min(max(radius / max(min(w, h), 1e-4), 0.0), 0.5)
    sp.text_frame.text = ""
    return sp


def card(slide, x, y, w, h, radius=0.12, outline=("tx1", 15, 85, 45), f="bg1", depth=False):
    """Clean rounded card. For rich multi-layer photographic craft prefer layered_card()."""
    sp = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, f, outline, 0.75, radius=radius)
    if depth:
        shadow(sp, blur=14, dist=4, alpha=13)
    return sp


def freeform(slide, pts: Sequence[Tuple[float, float]], f=None, ln=None, lw=0.75, closed=True, dash=None,
             arrow=False):
    """Create one smooth native custGeom vector shape from (x, y) inch coordinates.

    dash: 'dash' | 'sysDash' | 'sysDot' ... ; arrow=True adds an arrowhead at the last point (open paths).
    """
    E = lambda v: int(round(Inches(v)))
    b = slide.shapes.build_freeform(E(pts[0][0]), E(pts[0][1]), scale=1.0)
    b.add_line_segments([(E(px), E(py)) for px, py in pts[1:]], close=closed)
    sp = nostyle(b.convert_to_shape())
    if f is not None:
        fill(sp, f)
    else:
        nofill(sp)
    line(sp, ln, lw, dash=dash)
    if arrow and ln is not None:
        etree.SubElement(sp._element.spPr.find(qn("a:ln")), qn("a:tailEnd"), type="triangle", w="med", len="med")
    return sp


def soft_outline(shp, pts: Sequence[Tuple[float, float]], r=0.2):
    """Give a shape or a picture the outline `pts` (inches on the slide) with rounded corners, the inward ones too.

    One real path with curves, so its points stay editable. r: one radius, or one per point (0 keeps a corner sharp).
    """
    x, y = shp.left / 914400, shp.top / 914400
    at = lambda q: {"x": str(int(round((q[0] - x) * 914400))), "y": str(int(round((q[1] - y) * 914400)))}
    pts = [q for i, q in enumerate(pts) if math.dist(q, pts[i - 1]) > 1e-4]
    corners = []
    for i, q in enumerate(pts):
        a, b = pts[i - 1], pts[(i + 1) % len(pts)]
        la, lb = math.dist(q, a), math.dist(q, b)
        c = min(r[i] if isinstance(r, (list, tuple)) else r, la / 2, lb / 2)
        on = lambda t, d, k: (q[0] + (t[0] - q[0]) * k / d, q[1] + (t[1] - q[1]) * k / d)
        corners.append((on(a, la, c), on(a, la, c * 0.4477), on(b, lb, c * 0.4477), on(b, lb, c)))
    geom = etree.Element(qn("a:custGeom"))
    for tag in ("avLst", "gdLst", "ahLst", "cxnLst"):
        etree.SubElement(geom, qn(f"a:{tag}"))
    etree.SubElement(geom, qn("a:rect"), l="0", t="0", r="r", b="b")
    path = etree.SubElement(etree.SubElement(geom, qn("a:pathLst")), qn("a:path"), w=str(shp.width), h=str(shp.height))
    etree.SubElement(etree.SubElement(path, qn("a:moveTo")), qn("a:pt"), **at(corners[0][3]))
    for c in corners[1:] + corners[:1]:
        etree.SubElement(etree.SubElement(path, qn("a:lnTo")), qn("a:pt"), **at(c[0]))
        if math.dist(c[0], c[3]) > 1e-3:
            bow = etree.SubElement(path, qn("a:cubicBezTo"))
            for q in c[1:]:
                etree.SubElement(bow, qn("a:pt"), **at(q))
    etree.SubElement(path, qn("a:close"))
    spPr = shp._element.spPr
    old = next((spPr.find(qn(t)) for t in ("a:prstGeom", "a:custGeom") if spPr.find(qn(t)) is not None), None)
    if old is None:
        spPr.insert(1, geom)
    else:
        spPr.replace(old, geom)
    return shp


def path_arrow(slide, pts: Sequence[Tuple[float, float]], c=("tx1", 30, 70), w=1.25, dash=None, head=True,
               curve=False, steps=28):
    """Elbow or curved arrow as one editable shape (connector() only draws straight lines).

    pts: elbow corners in inches, e.g. [(x1, y1), (x1, y2), (x2, y2)]. curve=True treats pts as Bezier
    control points (3 = quadratic, 4 = cubic) and samples a smooth curve through them.
    """
    if curve:
        from math import comb
        n = len(pts) - 1
        sm = []
        for i in range(steps + 1):
            t = i / steps
            bx = sum(comb(n, k) * (1 - t) ** (n - k) * t ** k * pts[k][0] for k in range(n + 1))
            by = sum(comb(n, k) * (1 - t) ** (n - k) * t ** k * pts[k][1] for k in range(n + 1))
            sm.append((bx, by))
        pts = sm
    return freeform(slide, pts, f=None, ln=c, lw=w, closed=False, dash=dash, arrow=head)


def connector(slide, x1, y1, x2, y2, c=("tx1", 30, 70), w=0.9, dash=None, arrow=False):
    cn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    nostyle(cn)
    ln = cn.line._get_or_add_ln()
    for ch in list(ln):
        ln.remove(ch)
    ln.set("w", str(int(round(w * 12700))))
    clr(etree.SubElement(ln, qn("a:solidFill")), c)
    if dash:
        etree.SubElement(ln, qn("a:prstDash"), val=dash)
    if arrow:
        etree.SubElement(ln, qn("a:tailEnd"), type="triangle", w="med", len="med")
    return cn


# ---------------------------------------------------------------- multi-layer photographic builders
def _arc_pts(cx: float, cy: float, r: float, a0_deg: float, a1_deg: float, steps: int = 12) -> List[Tuple[float, float]]:
    pts = []
    for i in range(steps + 1):
        a = math.radians(a0_deg + (a1_deg - a0_deg) * (i / steps))
        pts.append((cx + r * math.cos(a), cy + r * math.sin(a)))
    return pts


def layered_card(
    slide, x, y, w, h,
    f="bg1", grad_stops=None, grad_ang=135,
    radius=0.16, rim=("tx1", 15, 85, 45), rim_w=0.75,
    shadow_cfg: Union[bool, dict] = True,
    glow_cfg: Optional[dict] = None,
    backplate: Optional[Tuple[float, float, object]] = None,
):
    """Photographic multi-layer card: optional offset backplate + sculpted fill/gradient + rim + shadow/glow."""
    if backplate is not None:
        dx, dy, bf = backplate
        shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x + dx, y + dy, w, h, f=bf, ln=None, radius=radius)

    sp = shape(
        slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h,
        f=(None if grad_stops else f), ln=rim, lw=rim_w, radius=radius,
    )
    if grad_stops:
        gradn(sp, grad_stops, ang=grad_ang)
    if shadow_cfg:
        cfg = shadow_cfg if isinstance(shadow_cfg, dict) else {"blur": 14, "dist": 4, "alpha": 13}
        shadow(sp, **cfg)
    if glow_cfg:
        glow(sp, **glow_cfg)
    return sp


def notched_card(
    slide, x, y, w, h,
    notch_corner="tr", notch_r=0.44, radius=0.18,
    f="bg1", grad_stops=None, grad_ang=135,
    rim=("tx1", 15, 85, 42), rim_w=0.75,
    shadow_cfg: Union[bool, dict] = True,
    badge_fill="accent1", badge_text: Optional[str] = None,
    badge_color="lt1", badge_font=None, badge_size=13,
):
    """Signature concave inverted-corner card (custGeom) with optional nested circular badge inside the notch.

    notch_corner: 'tr' (top-right), 'br' (bottom-right), 'tl' (top-left), 'bl' (bottom-left).
    Returns (card_shape, badge_shape_or_None, (badge_cx, badge_cy, badge_d)).
    """
    r = min(radius, w * 0.22, h * 0.22)
    nr = min(notch_r, w * 0.35, h * 0.35)
    # Build canonical 'tr' concave scoop in local [0..w, 0..h] coordinates, then mirror if needed.
    # Outer smooth fillet radius at notch entrances
    fr = min(r * 0.72, nr * 0.42)
    # Scoop center sits at (w, 0) with radius nr; fillet centers blend smoothly into top edge y=0 and right edge x=w.
    # Compute exact tangent fillet points:
    # Top fillet center (tx_c, fr), tangent to y=0 at (tx_c, 0), tangent to scoop circle of radius (nr + fr) from (w, 0):
    d_sq = (nr + fr) ** 2 - fr ** 2
    dx_t = math.sqrt(max(d_sq, 1e-6))
    tx_c = w - dx_t
    ang_top = math.degrees(math.atan2(fr, w - tx_c))  # angle from (w,0) toward (tx_c, fr) in [0..90]

    # Right fillet center (w - fr, ry_c), tangent to x=w at (w, ry_c):
    ry_c = dx_t
    ang_right = math.degrees(math.atan2(ry_c, fr))  # from (w,0)

    pts: List[Tuple[float, float]] = []
    # Top-left corner (180 -> 270 deg)
    pts.extend(_arc_pts(r, r, r, 180, 270, 10))
    # Top edge to top-notch fillet entry
    pts.extend(_arc_pts(tx_c, fr, fr, 270, 360 - ang_top, 8))
    # Concave inward arc around (w, 0) from (180 - ang_top) down to (90 + (90 - ang_right)) = 180 - ang_right?
    # Wait: in screen coords (x right, y down), (tx_c, fr) is at angle (180 - ang_top) from (w, 0),
    # and (w - fr, ry_c) is at angle (180 - ang_right) from (w, 0).
    a_start = 180.0 - ang_top
    a_end = 90.0 + (90.0 - ang_right)  # = 180 - ang_right
    # Verify: at (w - dx_t, fr), dx = -dx_t, dy = +fr -> atan2(+fr, -dx_t) = 180 - ang_top
    # at (w - fr, dx_t), dx = -fr, dy = +dx_t -> atan2(+dx_t, -fr) = 90 + atan2(fr, dx_t) = 90 + ang_top!
    a_end = 90.0 + ang_top
    pts.extend(_arc_pts(w, 0.0, nr, a_start, a_end, 16))
    # Right-notch fillet to right edge (angle from right-fillet center (w-fr, ry_c) to contact = 270 + ang_top -> 360)
    pts.extend(_arc_pts(w - fr, ry_c, fr, 270.0 + ang_top, 360.0, 8))
    # Bottom-right corner (0 -> 90 deg)
    pts.extend(_arc_pts(w - r, h - r, r, 0, 90, 10))
    # Bottom-left corner (90 -> 180 deg)
    pts.extend(_arc_pts(r, h - r, r, 90, 180, 10))

    # Mirror for other corners
    def _xf(px, py):
        mx = (w - px) if notch_corner in ("tl", "bl") else px
        my = (h - py) if notch_corner in ("br", "bl") else py
        return (x + mx, y + my)

    world_pts = [_xf(px, py) for px, py in pts]
    sp = freeform(slide, world_pts, f=(None if grad_stops else f), ln=rim, lw=rim_w, closed=True)
    if grad_stops:
        gradn(sp, grad_stops, ang=grad_ang)
    if shadow_cfg:
        cfg = shadow_cfg if isinstance(shadow_cfg, dict) else {"blur": 14, "dist": 4, "alpha": 13}
        shadow(sp, **cfg)

    # Nested circular badge centered inside the concave corner with uniform breathing gutter
    gutter = 0.08
    # Keep badge diameter comfortably inside the concave scoop arc of radius nr around (w, 0)
    # Distance from corner (w, 0) to inner edge of badge of diameter bd placed at (w-bd, 0) is sqrt(2)*(bd/2) + bd/2 = bd*(sqrt(2)+1)/2 ≈ 1.207*bd
    # Wait: the corner of the square [w-bd, w]x[0, bd] nearest the scoop is at center (w - bd/2, bd/2), dist from (w,0) = bd/sqrt(2), plus radius bd/2 => 1.207*bd.
    # For a clean uniform gutter `gutter` between badge edge and concave scoop of radius nr: nr >= bd * 1.207 + gutter -> bd = (nr - gutter) / 1.207
    # Better yet: expand the scoop radius slightly if needed so badge has generous readable size!
    bd = max(min(nr * 0.96, 0.62), 0.36)
    nr_scoop = min(bd * 1.18 + gutter, w * 0.42, h * 0.42)
    if nr_scoop > nr:
        nr = nr_scoop
        fr = min(r * 0.72, nr * 0.42)
        d_sq = (nr + fr) ** 2 - fr ** 2
        dx_t = math.sqrt(max(d_sq, 1e-6))
        tx_c = w - dx_t
        ang_top = math.degrees(math.atan2(fr, w - tx_c))
        ry_c = dx_t
        pts = []
        pts.extend(_arc_pts(r, r, r, 180, 270, 10))
        pts.extend(_arc_pts(tx_c, fr, fr, 270, 360 - ang_top, 8))
        pts.extend(_arc_pts(w, 0.0, nr, 180.0 - ang_top, 90.0 + ang_top, 18))
        pts.extend(_arc_pts(w - fr, ry_c, fr, 270.0 + ang_top, 360.0, 8))
        pts.extend(_arc_pts(w - r, h - r, r, 0, 90, 10))
        pts.extend(_arc_pts(r, h - r, r, 90, 180, 10))
        world_pts = [_xf(px, py) for px, py in pts]
        # Rebuild card shape cleanly with the expanded scoop
        sp._element.getparent().remove(sp._element)
        sp = freeform(slide, world_pts, f=(None if grad_stops else f), ln=rim, lw=rim_w, closed=True)
        if grad_stops:
            gradn(sp, grad_stops, ang=grad_ang)
        if shadow_cfg:
            cfg = shadow_cfg if isinstance(shadow_cfg, dict) else {"blur": 14, "dist": 4, "alpha": 13}
            shadow(sp, **cfg)

    bx = (x + w - bd) if notch_corner in ("tr", "br") else x
    by = (y + h - bd) if notch_corner in ("br", "bl") else y
    badge = None
    if badge_fill is not None:
        badge = shape(slide, MSO_SHAPE.OVAL, bx, by, bd, bd, f=badge_fill, ln=None)
        shadow(badge, blur=8, dist=2, alpha=16)
        if badge_text:
            tf = badge.text_frame
            tf.word_wrap = False
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run(p, badge_text, badge_color, bold=True, size=badge_size, font=badge_font)

    return sp, badge, (bx + bd / 2, by + bd / 2, bd)


def chamfered_card(
    slide, x, y, w, h,
    cut=0.24, corners=("tr",),
    f="bg1", grad_stops=None, grad_ang=135,
    rim=("tx1", 15, 85, 45), rim_w=0.75,
    shadow_cfg: Union[bool, dict] = True,
):
    """Engineered 45-degree chamfered corner card (built cleanly as one native freeform)."""
    c = min(cut, w * 0.35, h * 0.35)
    pts = []
    if "tl" in corners:
        pts += [(x, y + c), (x + c, y)]
    else:
        pts += [(x, y)]
    if "tr" in corners:
        pts += [(x + w - c, y), (x + w, y + c)]
    else:
        pts += [(x + w, y)]
    if "br" in corners:
        pts += [(x + w, y + h - c), (x + w - c, y + h)]
    else:
        pts += [(x + w, y + h)]
    if "bl" in corners:
        pts += [(x + c, y + h), (x, y + h - c)]
    else:
        pts += [(x, y + h)]

    sp = freeform(slide, pts, f=(None if grad_stops else f), ln=rim, lw=rim_w, closed=True)
    if grad_stops:
        gradn(sp, grad_stops, ang=grad_ang)
    if shadow_cfg:
        cfg = shadow_cfg if isinstance(shadow_cfg, dict) else {"blur": 12, "dist": 3, "alpha": 13}
        shadow(sp, **cfg)
    return sp


def leaf_card(
    slide, x, y, w, h,
    r_big=0.48, r_small=0.06, flip=False,
    f="bg1", grad_stops=None, grad_ang=135,
    rim=("tx1", 15, 85, 42), rim_w=0.75,
    shadow_cfg: Union[bool, dict] = True,
):
    """Opposite-corner asymmetric leaf/petal card silhouette."""
    rb = min(r_big, w * 0.45, h * 0.45)
    rs = min(r_small, w * 0.2, h * 0.2)
    r_tl, r_tr, r_br, r_bl = (rs, rb, rs, rb) if flip else (rb, rs, rb, rs)
    pts: List[Tuple[float, float]] = []
    pts.extend(_arc_pts(x + r_tl, y + r_tl, r_tl, 180, 270, 12))
    pts.extend(_arc_pts(x + w - r_tr, y + r_tr, r_tr, 270, 360, 12))
    pts.extend(_arc_pts(x + w - r_br, y + h - r_br, r_br, 0, 90, 12))
    pts.extend(_arc_pts(x + r_bl, y + h - r_bl, r_bl, 90, 180, 12))
    sp = freeform(slide, pts, f=(None if grad_stops else f), ln=rim, lw=rim_w, closed=True)
    if grad_stops:
        gradn(sp, grad_stops, ang=grad_ang)
    if shadow_cfg:
        cfg = shadow_cfg if isinstance(shadow_cfg, dict) else {"blur": 14, "dist": 4, "alpha": 13}
        shadow(sp, **cfg)
    return sp


def frosted_panel(slide, x, y, w, h, dark=False, alpha=None, radius=0.16, rim_alpha=36, shadow_cfg=True):
    """Translucent frosted/smoked glass panel engineered to float cleanly over photos."""
    if dark:
        fill_c = ("dk1", None, None, alpha if alpha is not None else 58)
        rim_c = ("lt1", None, None, rim_alpha)
    else:
        fill_c = ("lt1", None, None, alpha if alpha is not None else 78)
        rim_c = ("lt1", None, None, min(rim_alpha + 25, 85))
    sp = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, f=fill_c, ln=rim_c, lw=0.9, radius=radius)
    if shadow_cfg:
        shadow(sp, blur=16, dist=4, alpha=16 if dark else 10)
    return sp


def fluted_glass_overlay(slide, x, y, w, h, slats=18, dark=True):
    """Subtle vertical reeded/fluted glass refraction bars over a hero zone."""
    sw = w / max(slats, 1)
    out = []
    for i in range(slats):
        sx = x + i * sw
        sp = shape(slide, MSO_SHAPE.RECTANGLE, sx, y, sw, h, f=None, ln=None)
        if dark:
            gradn(sp, [("lt1", None, None, 10), ("dk1", None, None, 22), ("lt1", None, None, 6)], ang=0)
        else:
            gradn(sp, [("lt1", None, None, 38), ("lt1", None, None, 10), ("lt1", None, None, 32)], ang=0)
        out.append(sp)
    return out


def folder_card(
    slide, x, y, w, h,
    tab_label="01", f="accent1", back_f=None,
    sheet_colors=("lt1", ("lt2", 95, 5)),
    tab_text_color="lt1", font=None,
):
    """4-layer tactile tabbed folder card: rear backplate+tab -> 2 tilted peeking sheets -> shadowed front flap."""
    tab_h = min(0.32, h * 0.14)
    tab_w = min(w * 0.38, 1.35)
    back_color = back_f or (f, 76, 0) if isinstance(f, str) and f in VALID_SCHEME_COLORS else (back_f or f)

    # Layer 1: Rear folder tab + body
    shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, tab_w, tab_h + 0.18, f=back_color, ln=None, radius=0.10)
    shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y + tab_h * 0.72, w, h - tab_h * 0.72, f=back_color, ln=None, radius=0.14)

    # Layer 2: Two subtly tilted paper sheets tucked cleanly inside (below tab label, peeking above front lip)
    sheet_w = w * 0.78
    sheet_h = h * 0.44
    sheet_y = y + tab_h * 1.05
    s1 = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x + w * 0.10, sheet_y, sheet_w, sheet_h,
               f=sheet_colors[1], ln=("tx1", 15, 85, 35), lw=0.5, radius=0.08)
    s1.rotation = -2.2
    shadow(s1, blur=6, dist=2, alpha=10)

    s2 = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x + w * 0.14, sheet_y + 0.06, sheet_w, sheet_h,
               f=sheet_colors[0], ln=("tx1", 15, 85, 35), lw=0.5, radius=0.08)
    s2.rotation = 1.6
    shadow(s2, blur=8, dist=2, alpha=12)

    # Layer 3: Shadowed front folder flap
    front_y = y + tab_h + h * 0.22
    front_h = h - (front_y - y)
    front = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, front_y, w, front_h, f=f,
                  ln=("lt1", None, None, 28), lw=0.75, radius=0.15)
    if isinstance(f, str) and f in VALID_SCHEME_COLORS:
        gradn(front, [f, (f, 84, 0)], ang=135)
    shadow(front, blur=14, dist=4, alpha=16)

    # Layer 4: Crisp tab label cleanly inside the upper folder tab
    if tab_label:
        tf = textbox(slide, x + 0.12, y + 0.02, tab_w - 0.18, tab_h * 0.92, anchor=MSO_ANCHOR.MIDDLE)
        run(tf.paragraphs[0], tab_label, tab_text_color, bold=True, size=10, font=font)

    return front


def layered_ring_segment(
    slide, cx, cy, r_outer, r_inner, start_deg, end_deg,
    f="accent1", grad_stops=None, grad_ang=45,
    ln=None, lw=0.5, shadow_cfg=True, steps=48,
):
    """Smooth sculpted circular arc / coxcomb wedge (0 deg = 12 o'clock, clockwise)."""
    outer = []
    inner = []
    for i in range(steps + 1):
        deg = start_deg + (end_deg - start_deg) * (i / steps)
        rad = math.radians(deg - 90.0)
        outer.append((cx + r_outer * math.cos(rad), cy + r_outer * math.sin(rad)))
        inner.append((cx + r_inner * math.cos(rad), cy + r_inner * math.sin(rad)))
    pts = outer + list(reversed(inner))
    sp = freeform(slide, pts, f=(None if grad_stops else f), ln=ln, lw=lw, closed=True)
    if grad_stops:
        gradn(sp, grad_stops, ang=grad_ang)
    if shadow_cfg:
        cfg = shadow_cfg if isinstance(shadow_cfg, dict) else {"blur": 10, "dist": 3, "alpha": 16}
        shadow(sp, **cfg)
    return sp


def stadium_bars(
    slide, x, y, w, h,
    items: Sequence[Tuple[str, float, str]],
    colors: Optional[Sequence] = None,
    dark=False, font=None, cs_font=None, rtl_mode=False,
):
    """Sculpted rising stadium-pill columns with soft tracks and bold value labels.

    items: list of (label, numeric_value, formatted_value_str).
    """
    n = len(items)
    if n == 0:
        return []
    max_v = max(v for _, v, _ in items) or 1.0
    gap = min(0.24, w * 0.05)
    col_w = (w - gap * (n - 1)) / n
    bar_w = min(col_w * 0.72, 1.05)
    top_pad = 0.42
    bot_pad = 0.52
    track_h = max(h - top_pad - bot_pad, 0.8)
    track_fill = ("lt1", None, None, 10) if dark else ("tx1", 10, 90, 55)
    default_cols = colors or ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]
    label_c = "lt1" if dark else "tx1"
    val_c = "lt1" if dark else "dk1"
    out = []

    ordered = list(reversed(items)) if rtl_mode else list(items)
    for idx, (lbl, val, val_str) in enumerate(ordered):
        cx = x + idx * (col_w + gap) + (col_w - bar_w) / 2
        # Soft recessed capsule track
        shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx, y + top_pad, bar_w, track_h,
              f=track_fill, ln=None, radius=bar_w * 0.48)
        # Filled stadium bar
        frac = max(0.14, min(1.0, val / max_v))
        bh = track_h * frac
        by = y + top_pad + (track_h - bh)
        col_c = default_cols[idx % len(default_cols)]
        bar = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx, by, bar_w, bh, f=col_c, ln=None, radius=bar_w * 0.48)
        if isinstance(col_c, str) and col_c in VALID_SCHEME_COLORS:
            gradn(bar, [col_c, (col_c, 85, 15, 72)], ang=90)
        shadow(bar, blur=10, dist=3, alpha=14)
        # Value above bar
        tf_v = textbox(slide, x + idx * (col_w + gap), by - 0.36, col_w, 0.32, anchor=MSO_ANCHOR.BOTTOM)
        p_v = tf_v.paragraphs[0]
        p_v.alignment = PP_ALIGN.CENTER
        run(p_v, val_str, val_c, bold=True, size=13, font=font, cs_font=cs_font)
        # Label below track
        tf_l = textbox(slide, x + idx * (col_w + gap) - 0.04, y + top_pad + track_h + 0.08, col_w + 0.08, bot_pad - 0.08)
        p_l = tf_l.paragraphs[0]
        if rtl_mode:
            rtl(p_l, "ctr")
        else:
            p_l.alignment = PP_ALIGN.CENTER
        run(p_l, lbl, label_c, bold=False, size=10.5, font=font, cs_font=cs_font)
        out.append(bar)
    return out


# ---------------------------------------------------------------- tables & native charts
def styled_table(
    slide, x, y, w, h,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    col_widths: Optional[Sequence[float]] = None,
    header_fill="accent1", header_text="lt1",
    stripe_fill=("tx1", 8, 92), body_fill="bg1",
    highlight_col: Optional[int] = None, highlight_fill=("accent2", 16, 84),
    border_color=("tx1", 18, 82),
    font_size=10.5, font=None, cs_font=None, rtl_mode=False, lang=None,
):
    """Clean, editable native PowerPoint table with zero ugly default Office chrome."""
    n_rows = len(rows) + 1
    n_cols = len(headers)
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = tbl_shape.table

    # Disable PowerPoint built-in table style bands so our explicit clean styling wins
    tblPr = tbl._tbl.tblPr
    for attr in ("bandRow", "bandCol", "firstRow", "lastRow", "firstCol", "lastCol"):
        tblPr.set(attr, "0")
    for st in tblPr.findall(qn("a:tableStyleId")):
        tblPr.remove(st)

    if col_widths:
        total_w = sum(col_widths)
        for j, cw in enumerate(col_widths):
            tbl.columns[j].width = Inches(w * (cw / total_w))
    else:
        for j in range(n_cols):
            tbl.columns[j].width = Inches(w / n_cols)

    def _style_cell(cell, text, bg, fg, bold=False, is_hdr=False):
        tcPr = cell._tc.get_or_add_tcPr()
        for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB", "a:solidFill", "a:noFill"):
            for e in tcPr.findall(qn(tag)):
                tcPr.remove(e)
        # Clean horizontal hairlines only (mature consulting aesthetic)
        for side in ("a:lnL", "a:lnR", "a:lnT"):
            ln_el = etree.SubElement(tcPr, qn(side), w="0")
            etree.SubElement(ln_el, qn("a:noFill"))
        ln_b = etree.SubElement(tcPr, qn("a:lnB"), w=str(int(0.75 * 12700)))
        clr(etree.SubElement(ln_b, qn("a:solidFill")), border_color)
        sf = etree.SubElement(tcPr, qn("a:solidFill"))
        clr(sf, bg)
        tcPr.set("anchor", "ctr")
        tcPr.set("marL", str(int(Inches(0.10))))
        tcPr.set("marR", str(int(Inches(0.10))))
        tcPr.set("marT", str(int(Inches(0.06))))
        tcPr.set("marB", str(int(Inches(0.06))))

        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = ""
        if rtl_mode:
            rtl(p, "r")
        else:
            p.alignment = PP_ALIGN.LEFT
        run(p, str(text), fg, bold=bold, size=(font_size + 0.5 if is_hdr else font_size),
            font=font, cs_font=cs_font, lang=lang)

    for j, hdr in enumerate(headers):
        _style_cell(tbl.cell(0, j), hdr, header_fill, header_text, bold=True, is_hdr=True)

    for i, row in enumerate(rows, 1):
        for j, val in enumerate(row):
            if highlight_col is not None and j == highlight_col:
                bg = highlight_fill
                bold = True
            else:
                bg = stripe_fill if i % 2 == 0 else body_fill
                bold = (j == 0)
            _style_cell(tbl.cell(i, j), val, bg, "tx1", bold=bold)

    return tbl_shape


def pill_badge(
    slide, x, y, w, h, text: str,
    bg="accent3", fg="dk1", size=10.0,
    font=None, cs_font=None, rtl_mode=False, lang=None,
    rim=None, rim_w=0.75, bold=True,
):
    """Clean capsule tag / status / KPI pill with centered text."""
    sp = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, f=bg, ln=rim, lw=rim_w, radius=min(w, h) * 0.49)
    tf = sp.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    if rtl_mode:
        rtl(p, "ctr")
    else:
        p.alignment = PP_ALIGN.CENTER
    run(p, text, fg, bold=bold, size=size, font=font, cs_font=cs_font, lang=lang)
    return sp


def mini_progress_bar(slide, x, y, w, h, frac: float, track_c=("tx1", 12, 88), fill_c="accent2", rtl_mode: bool = False):
    """Sleek rounded micro progress bar (fills right-to-left when rtl_mode=True)."""
    r = h * 0.49
    shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, f=track_c, ln=None, radius=r)
    fw = max(h, w * max(0.05, min(1.0, frac)))
    bx = (x + w - fw) if rtl_mode else x
    bar = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, bx, y, fw, h, f=fill_c, ln=None, radius=r)
    return bar


def designed_table(
    slide, x, y, w, h,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    col_widths: Optional[Sequence[float]] = None,
    style: str = "floating_rows",
    highlight_col: Optional[int] = None,
    status_col: Optional[int] = None,
    status_styles: Optional[Dict[str, Tuple[object, object]]] = None,
    progress_col: Optional[int] = None,
    progress_values: Optional[Sequence[float]] = None,
    dark: bool = False,
    font: Optional[str] = None,
    cs_font: Optional[str] = None,
    rtl_mode: bool = False,
    lang: Optional[str] = None,
    spotlight_badge: str = "RECOMMENDED",
    col_fonts: Optional[Sequence[Optional[str]]] = None,
    body_size: float = 12.0,
    header_caps: bool = False,
    row_dots: Optional[object] = None,
    glyph_cols: Optional[Sequence[int]] = None,
):
    """Build a designed infographic matrix instead of a plain boxy Office table.

    Styles (6 distinct agency table designs — never repeat just one across a deck):
      - 'floating_rows': Clean header bar + independent floating rounded row cards with gaps,
        soft shadows, status pill badges, highlighted KPI chips, and optional mini progress bars.
      - 'spotlight_col': Comparison matrix inside a rounded bezel where `highlight_col` physically
        lifts taller in a rich brand gradient pillar with a floating crown badge.
      - 'pill_matrix': Dark charcoal frame containing independent white/tinted capsule pills for every
        cell (high-contrast startup/business-model matrix).
      - 'verdict_dark': Sleek dark comparison matrix with semantic check/cross glyphs (✓ / × / Meets / Misses).
        Yes/No become ✓/× only in `glyph_cols` (default: every column). Leave out a column where "Yes"
        is a cost (e.g. "Needs new ovens"), or it would read as a good thing.
        and an optional highlighted winning row (`highlight_row` via `row_dots` or `highlight_col` as winner row index).
      - 'scorecard': Crisp solid accent header bar over soft alternating ice-tinted rounded cell bands
        with zero heavy vertical gridlines (ideal for evaluations, benchmarks, session scores).
      - 'split_band': Two-tone dual-color header bar (accent1 left vs. accent2 right) over crisp
        hairline-divided rows (ideal for Risk vs. Mitigation, Before vs. After, Entry vs. Exit matrices).

    Defaults follow the skill's rules: body text 12 pt (``body_size``), headers in sentence case
    (``header_caps=True`` for the old tracked caps), and no leading row dots. ``row_dots`` takes one colour
    for every row or a list with one colour (or None) per row. ``col_fonts`` sets a font per column.
    """
    n_cols = len(headers)
    n_rows = len(rows)
    if n_cols == 0 or n_rows == 0:
        return []

    weights = list(col_widths) if col_widths else [1.0] * n_cols
    tot = sum(weights)
    widths = [w * (cw / tot) for cw in weights]

    def _cf(ci):
        if col_fonts and ci < len(col_fonts) and col_fonts[ci]:
            return col_fonts[ci]
        return font

    # Mirror column order visually if RTL
    col_order = list(reversed(range(n_cols))) if rtl_mode else list(range(n_cols))
    col_x = {}
    cur_x = x
    for ci in col_order:
        col_x[ci] = cur_x
        cur_x += widths[ci]

    default_status = status_styles or {
        "on track": (("accent2", 18, 82), "accent1"),
        "accelerated": ("accent3", "dk1"),
        "pilot live": (("accent4", 18, 82), "accent4"),
        "live": ("accent2", "lt1"),
        "at risk": ("#FEE2E2", "#B91C1C"),
        "delayed": ("#FEF3C7", "#B45309"),
        "مكتمل": ("accent3", "dk1"),
        "قيد التنفيذ": (("accent2", 18, 82), "accent1"),
    }

    created = []
    def _finish():
        if created:
            try:
                created[0].name = f"DesignedTable_{style}"
            except Exception:
                pass
        return created

    if style == "spotlight_col" and highlight_col is not None:
        # Outer clean rounded bezel
        bezel_f = ("dk2", None, None, 85) if dark else "bg1"
        bezel_rim = ("lt1", None, None, 18) if dark else ("tx1", 12, 88, 50)
        created.append(layered_card(slide, x, y + 0.22, w, h - 0.22, f=bezel_f, radius=0.18,
                                    rim=bezel_rim, shadow_cfg={"blur": 14, "dist": 4, "alpha": 10}))
        # Elevated spotlight pillar rising above the bezel!
        sx, sw = col_x[highlight_col], widths[highlight_col]
        spot = layered_card(
            slide, sx, y, sw, h + 0.06,
            f="accent1", radius=0.18,             # solid: an accent1->accent2 blend goes muddy
            rim=("lt1", None, None, 28), shadow_cfg={"blur": 18, "dist": 6, "alpha": 22, "color": "accent1"},
        )
        created.append(spot)
        if spotlight_badge:
            bw = min(sw * 0.72, 1.55)
            created.append(pill_badge(
                slide, sx + (sw - bw) / 2, y - 0.14, bw, 0.28, spotlight_badge,
                bg="accent3", fg="dk1", size=8.5, font=font, cs_font=cs_font, rtl_mode=rtl_mode, lang=lang,
            ))

        hdr_h = 0.54
        body_y = y + 0.22 + hdr_h
        row_h = (h - 0.22 - hdr_h - 0.12) / n_rows

        for ci in range(n_cols):
            cx, cw = col_x[ci], widths[ci]
            is_spot = (ci == highlight_col)
            tf = textbox(slide, cx + 0.12, y + (0.24 if is_spot else 0.30), cw - 0.24, hdr_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
            p = tf.paragraphs[0]
            if rtl_mode:
                rtl(p, "ctr" if ci > 0 else "r")
            else:
                p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            run(p, str(headers[ci]), "lt1" if (is_spot or dark) else "dk1", bold=True, size=11.5,
                font=font, cs_font=cs_font, lang=lang)

        for ri, row in enumerate(rows):
            ry = body_y + ri * row_h
            # Quiet horizontal hairline divider across non-spotlight bezel
            if ri > 0:
                div_c = ("lt1", None, None, 12) if dark else ("tx1", 12, 88, 60)
                shape(slide, MSO_SHAPE.RECTANGLE, x + 0.18, ry, w - 0.36, 0.012, f=div_c, ln=None)
            for ci, val in enumerate(row):
                cx, cw = col_x[ci], widths[ci]
                is_spot = (ci == highlight_col)
                tf = textbox(slide, cx + 0.12, ry + 0.04, cw - 0.24, row_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
                p = tf.paragraphs[0]
                if rtl_mode:
                    rtl(p, "ctr" if ci > 0 else "r")
                else:
                    p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
                fg = "lt1" if (is_spot or dark) else ("dk1" if ci == 0 else "dk2")
                run(p, str(val), fg, bold=(is_spot or ci == 0), size=body_size, font=_cf(ci), cs_font=cs_font, lang=lang)
        return _finish()

    if style == "pill_matrix":
        # Dark obsidian bezel containing sleek horizontal capsule pills per cell (Board 3 style)
        bezel_fill = ("dk1", None, None, 86) if dark else "dk1"
        created.append(layered_card(
            slide, x, y, w, h, f=bezel_fill, radius=0.20,
            rim=("lt1", None, None, 18), rim_w=0.75,
            shadow_cfg={"blur": 14, "dist": 4, "alpha": 16},
        ))
        pad = 0.22
        inner_w = w - pad * 2
        inner_widths = [inner_w * (cw / tot) for cw in weights]
        ix_map = {}
        cx_i = x + pad
        for ci in col_order:
            ix_map[ci] = cx_i
            cx_i += inner_widths[ci]
        hdr_h = 0.42
        gap_y = 0.10
        slot_h = max((h - pad * 2 - hdr_h - gap_y * n_rows) / n_rows, 0.34)
        pill_h = min(slot_h, 0.56)  # Keep pills sleek & architectural, never chubby balloons
        for ci in range(n_cols):
            cx, cw = ix_map[ci], inner_widths[ci]
            created.append(pill_badge(
                slide, cx + 0.04, y + pad, cw - 0.08, hdr_h - 0.04, str(headers[ci]),
                bg=("lt1", None, None, 14), fg="lt1", size=max(body_size - 1.5, 9.5),
                font=font, cs_font=cs_font, rtl_mode=rtl_mode, lang=lang,
                rim=("lt1", None, None, 28), rim_w=0.6, bold=True,
            ))
        for ri, row in enumerate(rows):
            slot_y = y + pad + hdr_h + gap_y + ri * (slot_h + gap_y)
            ry = slot_y + (slot_h - pill_h) / 2.0
            for ci, val in enumerate(row):
                cx, cw = ix_map[ci], inner_widths[ci]
                is_hi = (highlight_col is not None and ci == highlight_col)
                bg_c = "accent1" if is_hi else ("lt2" if ci == 0 else "lt1")
                fg_c = "lt1" if is_hi else "dk1"
                created.append(pill_badge(
                    slide, cx + 0.04, ry, cw - 0.08, pill_h, str(val),
                    bg=bg_c, fg=fg_c, size=max(body_size - 1.0, 9.5),
                    font=_cf(ci), cs_font=cs_font, rtl_mode=rtl_mode, lang=lang,
                    bold=(ci == 0 or is_hi),
                ))
        return _finish()

    if style == "verdict_dark":
        # High-contrast dark comparison matrix with ✓ / × glyphs & highlighted winning row (Board 12 style)
        created.append(layered_card(
            slide, x, y, w, h, f="dk1", radius=0.18,
            rim=("lt1", None, None, 14), rim_w=0.75,
            shadow_cfg={"blur": 14, "dist": 4, "alpha": 18},
        ))
        pad = 0.22
        hdr_h = 0.44
        row_h = max((h - pad * 2 - hdr_h) / n_rows, 0.34)
        winner_row = highlight_col if (highlight_col is not None and 0 <= highlight_col < n_rows) else None
        for ci in range(n_cols):
            cx, cw = col_x[ci], widths[ci]
            tf = textbox(slide, cx + 0.14, y + pad * 0.7, cw - 0.28, hdr_h, anchor=MSO_ANCHOR.MIDDLE)
            p = tf.paragraphs[0]
            if rtl_mode:
                rtl(p, "r" if ci == 0 else "ctr")
            else:
                p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            run(p, str(headers[ci]), ("lt1", None, None, 70), bold=True, size=max(body_size - 1.5, 9.5),
                font=font, cs_font=cs_font, lang=lang)
        shape(slide, MSO_SHAPE.RECTANGLE, x + pad, y + pad + hdr_h, w - pad * 2, 0.015, f=("lt1", None, None, 22), ln=None)
        pos_tokens = {"✓", "yes", "pass", "meets", "true", "full", "ok"}
        neg_tokens = {"×", "✗", "no", "fail", "misses", "false", "none", "-"}
        for ri, row in enumerate(rows):
            ry = y + pad + hdr_h + 0.04 + ri * row_h
            is_win = (winner_row == ri)
            if is_win:
                created.append(shape(
                    slide, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.12, ry + 0.02, w - 0.24, row_h - 0.04,
                    f=("accent1", None, None, 28), ln=("accent2", None, None, 70), lw=0.8, radius=0.10,
                ))
            elif ri > 0:
                shape(slide, MSO_SHAPE.RECTANGLE, x + pad, ry, w - pad * 2, 0.010, f=("lt1", None, None, 12), ln=None)
            for ci, val in enumerate(row):
                cx, cw = col_x[ci], widths[ci]
                txt = str(val).strip()
                tl = txt.lower()
                tf = textbox(slide, cx + 0.14, ry + 0.02, cw - 0.28, row_h - 0.04, anchor=MSO_ANCHOR.MIDDLE)
                p = tf.paragraphs[0]
                if rtl_mode:
                    rtl(p, "r" if ci == 0 else "ctr")
                else:
                    p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
                glyph_ok = glyph_cols is None or ci in glyph_cols
                if not glyph_ok and ci > 0:
                    run(p, txt, "lt1" if is_win else ("lt1", None, None, 85), bold=is_win, size=body_size,
                        font=_cf(ci), cs_font=cs_font, lang=lang)
                elif tl in pos_tokens:
                    run(p, "✓" if tl in {"yes", "true", "✓"} else txt, "accent2" if is_win else "accent3",
                        bold=True, size=body_size + (1.5 if tl in {"yes", "true", "✓"} else 0),
                        font=_cf(ci), cs_font=cs_font, lang=lang)
                elif tl in neg_tokens:
                    run(p, "×" if tl in {"no", "false", "×", "✗"} else txt, ("lt1", None, None, 42),
                        bold=False, size=body_size, font=_cf(ci), cs_font=cs_font, lang=lang)
                else:
                    run(p, txt, "accent2" if (is_win and ci == 0) else ("lt1" if (is_win or ci == 0) else ("lt1", None, None, 85)),
                        bold=(ci == 0 or is_win), size=body_size, font=_cf(ci), cs_font=cs_font, lang=lang)
        return _finish()

    if style == "scorecard":
        # Solid accent header bar over clean alternating ice-tinted bands, zero vertical lines (Board 19 style)
        created.append(layered_card(
            slide, x, y, w, h, f="bg1", radius=0.16,
            rim=("tx1", 12, 88, 50), rim_w=0.75,
            shadow_cfg={"blur": 12, "dist": 3, "alpha": 10},
        ))
        hdr_h = 0.46
        created.append(shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.08, y + 0.08, w - 0.16, hdr_h,
                             f="accent2", ln=None, radius=0.10))
        row_h = max((h - hdr_h - 0.24) / n_rows, 0.30)
        for ci in range(n_cols):
            cx, cw = col_x[ci], widths[ci]
            tf = textbox(slide, cx + 0.14, y + 0.10, cw - 0.28, hdr_h - 0.04, anchor=MSO_ANCHOR.MIDDLE)
            p = tf.paragraphs[0]
            if rtl_mode:
                rtl(p, "r" if ci == 0 else "ctr")
            else:
                p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            run(p, str(headers[ci]), "lt1", bold=True, size=max(body_size - 1.0, 9.8),
                font=font, cs_font=cs_font, lang=lang)
        for ri, row in enumerate(rows):
            ry = y + hdr_h + 0.14 + ri * row_h
            if ri % 2 == 1:
                shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.10, ry + 0.02, w - 0.20, row_h - 0.04,
                      f="lt2", ln=None, radius=0.06)
            for ci, val in enumerate(row):
                cx, cw = col_x[ci], widths[ci]
                is_hi = (highlight_col is not None and ci == highlight_col)
                tf = textbox(slide, cx + 0.14, ry + 0.02, cw - 0.28, row_h - 0.04, anchor=MSO_ANCHOR.MIDDLE)
                p = tf.paragraphs[0]
                if rtl_mode:
                    rtl(p, "r" if ci == 0 else "ctr")
                else:
                    p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
                run(p, str(val), "accent2" if is_hi else ("dk1" if ci == 0 else "dk2"),
                    bold=(ci == 0 or is_hi), size=body_size, font=_cf(ci), cs_font=cs_font, lang=lang)
        return _finish()

    if style == "split_band":
        # Two-tone dual-color header bar over clean hairline-divided rows (Board 20 style)
        created.append(layered_card(
            slide, x, y, w, h, f="bg1", radius=0.16,
            rim=("tx1", 12, 88, 50), rim_w=0.75,
            shadow_cfg={"blur": 12, "dist": 3, "alpha": 9},
        ))
        hdr_h = 0.44
        split_at = max(1, n_cols // 2)
        for ci in range(n_cols):
            cx, cw = col_x[ci], widths[ci]
            band_c = "accent1" if ci < split_at else "accent2"
            created.append(shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx + 0.06, y + 0.08, cw - 0.12, hdr_h,
                                 f=band_c, ln=None, radius=0.08))
            tf = textbox(slide, cx + 0.14, y + 0.10, cw - 0.28, hdr_h - 0.04, anchor=MSO_ANCHOR.MIDDLE)
            p = tf.paragraphs[0]
            if rtl_mode:
                rtl(p, "r")
            else:
                p.alignment = PP_ALIGN.LEFT
            run(p, str(headers[ci]), "lt1", bold=True, size=max(body_size - 1.0, 9.8),
                font=font, cs_font=cs_font, lang=lang)
        row_h = max((h - hdr_h - 0.22) / n_rows, 0.32)
        for ri, row in enumerate(rows):
            ry = y + hdr_h + 0.14 + ri * row_h
            if ri > 0:
                shape(slide, MSO_SHAPE.RECTANGLE, x + 0.16, ry, w - 0.32, 0.012, f=("tx1", 12, 88), ln=None)
            for ci, val in enumerate(row):
                cx, cw = col_x[ci], widths[ci]
                tf = textbox(slide, cx + 0.14, ry + 0.03, cw - 0.28, row_h - 0.06, anchor=MSO_ANCHOR.MIDDLE)
                p = tf.paragraphs[0]
                if rtl_mode:
                    rtl(p, "r")
                else:
                    p.alignment = PP_ALIGN.LEFT
                run(p, str(val), "dk1" if ci == 0 else "dk2", bold=(ci == 0), size=body_size,
                    font=_cf(ci), cs_font=cs_font, lang=lang)
        return _finish()

    # Default: 'floating_rows' — sculpted header + independent shadowed rounded pill-row cards!
    hdr_h = 0.38
    row_gap = 0.09
    avail_h = max(h - hdr_h - 0.06, 0.8)
    row_h = (avail_h - row_gap * (n_rows - 1)) / n_rows

    # Quiet sleek header bar (no heavy dark Excel box!)
    hdr_bg = ("lt1", None, None, 8) if dark else ("tx1", 7, 93)
    created.append(shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, hdr_h, f=hdr_bg, ln=None, radius=0.10))
    for ci in range(n_cols):
        cx, cw = col_x[ci], widths[ci]
        pad_l = 0.28 if (ci == 0 and not rtl_mode) else 0.12
        pad_r = 0.28 if (ci == 0 and rtl_mode) else 0.12
        tf = textbox(slide, cx + pad_l, y + 0.02, cw - pad_l - pad_r, hdr_h - 0.04, anchor=MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        if rtl_mode:
            rtl(p, "r" if ci != status_col else "ctr")
        else:
            p.alignment = PP_ALIGN.CENTER if ci == status_col else PP_ALIGN.LEFT
        caps = header_caps and not rtl_mode
        run(p, str(headers[ci]).upper() if caps else str(headers[ci]),
            ("lt1", None, None, 65) if dark else "accent5",
            bold=True, size=(9.2 if caps else 10.5),
            spc=(45 if caps else None), font=font, cs_font=cs_font, lang=lang)

    if row_dots is None or isinstance(row_dots, (list, tuple)) and not row_dots:
        dot_list = [None] * n_rows
    elif isinstance(row_dots, list):
        dot_list = list(row_dots) + [None] * n_rows
    else:
        dot_list = [row_dots] * n_rows
    for ri, row in enumerate(rows):
        ry = y + hdr_h + 0.08 + ri * (row_h + row_gap)
        row_bg = ("dk2", None, None, 90) if dark else "bg1"
        row_rim = ("lt1", None, None, 16) if dark else ("tx1", 12, 88, 52)
        rcard = layered_card(
            slide, x, ry, w, row_h, f=row_bg, radius=min(0.14, row_h * 0.28),
            rim=row_rim, rim_w=0.75, shadow_cfg={"blur": 9, "dist": 2.5, "alpha": 8},
        )
        created.append(rcard)

        # Leading dot only where the caller gives it a meaning (one colour, or one per row)
        dot_c = dot_list[ri]
        if dot_c is not None:
            dot_x = (x + w - 0.20) if rtl_mode else (x + 0.12)
            shape(slide, MSO_SHAPE.OVAL, dot_x, ry + (row_h - 0.10) / 2, 0.10, 0.10, f=dot_c, ln=None)

        for ci, val in enumerate(row):
            cx, cw = col_x[ci], widths[ci]
            txt = str(val)
            if status_col is not None and ci == status_col:
                bg_c, fg_c = default_status.get(txt.strip().lower(), (("accent2", 16, 84), "accent1"))
                pw = min(cw - 0.20, max(1.05, len(txt) * 0.095 + 0.34))
                ph = min(row_h * 0.58, 0.32)
                pill_badge(
                    slide, cx + (cw - pw) / 2, ry + (row_h - ph) / 2, pw, ph, txt,
                    bg=bg_c, fg=fg_c, size=9.5, font=font, cs_font=cs_font, rtl_mode=rtl_mode, lang=lang,
                )
            elif highlight_col is not None and ci == highlight_col:
                pw = cw - 0.20
                ph = min(row_h * 0.64, 0.36)
                pill_badge(
                    slide, cx + 0.10, ry + (row_h - ph) / 2, pw, ph, txt,
                    bg=("accent2", None, None, 22) if dark else ("accent2", 14, 86),
                    fg="accent3" if dark else "accent1",
                    size=10.5, font=font, cs_font=cs_font, rtl_mode=rtl_mode, lang=lang,
                )
            elif progress_col is not None and ci == progress_col and progress_values and ri < len(progress_values):
                tf = textbox(slide, cx + 0.10, ry + 0.06, cw - 0.20, row_h * 0.45)
                p = tf.paragraphs[0]
                if rtl_mode:
                    rtl(p, "r")
                run(p, txt, "lt1" if dark else "dk1", bold=True, size=9.8, font=font, cs_font=cs_font, lang=lang)
                mini_progress_bar(
                    slide, cx + 0.10, ry + row_h * 0.60, cw - 0.26, 0.10,
                    progress_values[ri],
                    track_c=("lt1", None, None, 15) if dark else ("tx1", 10, 90),
                    fill_c="accent3" if dark else "accent2",
                )
            else:
                pad_l = 0.28 if (ci == 0 and not rtl_mode) else 0.12
                pad_r = 0.28 if (ci == 0 and rtl_mode) else 0.12
                tf = textbox(slide, cx + pad_l, ry + 0.04, cw - pad_l - pad_r, row_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
                p = tf.paragraphs[0]
                if rtl_mode:
                    rtl(p, "r")
                else:
                    p.alignment = PP_ALIGN.LEFT
                fg = ("lt1" if dark else "dk1") if ci == 0 else (("lt1", None, None, 78) if dark else "dk2")
                run(p, txt, fg, bold=(ci == 0), size=body_size,
                    font=_cf(ci), cs_font=cs_font, lang=lang)

    return _finish()


def native_chart(
    slide, kind: str, x, y, w, h,
    categories: Sequence[str],
    series: Sequence[Tuple[str, Sequence[float]]],
    colors: Optional[Sequence[str]] = None,
    title: Optional[str] = None,
    show_labels=True, show_legend=False,
    dark=False, font_name="Segoe UI",
):
    """Build a clean, natively editable PowerPoint chart (column, bar, line, donut)."""
    chart_map = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "donut": XL_CHART_TYPE.DOUGHNUT,
    }
    if kind not in chart_map:
        raise ValueError(f"Unsupported chart kind {kind!r}; choose from {list(chart_map)}")

    data = CategoryChartData()
    data.categories = list(categories)
    for s_name, vals in series:
        data.add_series(s_name, vals)

    graphic = slide.shapes.add_chart(chart_map[kind], Inches(x), Inches(y), Inches(w), Inches(h), data)
    chart = graphic.chart
    chart.has_legend = show_legend
    if show_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(9.5)
        chart.legend.font.name = font_name

    if title:
        chart.has_title = True
        chart.chart_title.text_frame.text = title
        for p in chart.chart_title.text_frame.paragraphs:
            p.font.size = Pt(13)
            p.font.bold = True
            p.font.name = font_name
            p.font.color.rgb = RGBColor.from_string("FFFFFF" if dark else hexof("dk1"))
    else:
        chart.has_title = False

    pal = [hexof(c) for c in (colors or ["accent1", "accent2", "accent3", "accent4", "accent5"])]
    ink_hex = "E5E7EB" if dark else hexof("tx2") if "tx2" in THEME_HEX else "4B5563"
    grid_hex = "334155" if dark else "E2E8F0"

    plot = chart.plots[0]
    plot.has_data_labels = show_labels
    if show_labels:
        dl = plot.data_labels
        dl.font.size = Pt(9.5)
        dl.font.bold = True
        dl.font.name = font_name
        dl.font.color.rgb = RGBColor.from_string("FFFFFF" if dark else hexof("dk1"))
        if kind in ("column", "bar"):
            dl.position = XL_LABEL_POSITION.OUTSIDE_END

    if kind == "donut":
        for i, pt in enumerate(plot.series[0].points):
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = RGBColor.from_string(pal[i % len(pal)])
    else:
        for i, s in enumerate(plot.series):
            col_rgb = RGBColor.from_string(pal[i % len(pal)])
            if kind == "line":
                s.format.line.color.rgb = col_rgb
                s.format.line.width = Pt(2.25)
            else:
                s.format.fill.solid()
                s.format.fill.fore_color.rgb = col_rgb
        # Quiet axes & gridlines
        try:
            va = chart.value_axis
            va.has_major_gridlines = True
            va.major_gridlines.format.line.color.rgb = RGBColor.from_string(grid_hex)
            va.major_gridlines.format.line.width = Pt(0.5)
            va.format.line.fill.background()
            va.tick_labels.font.size = Pt(9)
            va.tick_labels.font.name = font_name
            va.tick_labels.font.color.rgb = RGBColor.from_string(ink_hex)
        except Exception:
            pass
        try:
            ca = chart.category_axis
            ca.has_major_gridlines = False
            ca.format.line.color.rgb = RGBColor.from_string(grid_hex)
            ca.tick_labels.font.size = Pt(9.5)
            ca.tick_labels.font.name = font_name
            ca.tick_labels.font.color.rgb = RGBColor.from_string(ink_hex)
        except Exception:
            pass

    return graphic


# ---------------------------------------------------------------- text & Arabic RTL
def rich_text(slide, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, align=None, line=1.12, after=0, rtl_mode=False):
    """Multi-paragraph, multi-run text box in one call.

    paras: list of paragraphs; each paragraph is a list of runs, each run a dict of run() kwargs
    (text, c, size, font, bold, ...), e.g. [[{"text": "n! ", "c": "dk1", "size": 40, "font": F["display"],
    "bold": True}, {"text": "= n x (n-1)!", "c": "accent1", "size": 40, "font": F["mono"]}]].
    """
    from pptx.enum.text import PP_ALIGN as _A
    tf = textbox(slide, x, y, w, h, anchor)
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if rtl_mode:
            rtl(p)
        elif align is not None:
            p.alignment = align
        line_spacing(p, line)
        if after:
            para_spacing(p, 0, after)
        for r in para:
            r = dict(r)
            run(p, r.pop("text"), r.pop("c", "dk1"), **r)
    return tf


def footer(slide, left: str, right: str = "", font=None, dark=False, y=7.0, size=10, x=0.75, w=11.83):
    """Quiet source/section footer: left label + right page/source, 10 pt, 55% ink."""
    from pptx.enum.text import PP_ALIGN as _A
    c = ("lt1", None, None, 55) if dark else ("dk1", None, None, 55)
    rich_text(slide, x, y, w * 0.6, 0.28, [[{"text": left, "c": c, "size": size, "font": font}]])
    if right:
        rich_text(slide, x + w * 0.6, y, w * 0.4, 0.28, [[{"text": right, "c": c, "size": size, "font": font}]],
                  align=_A.RIGHT)


def describe_shape(shape, description: Optional[str] = None):
    """Set meaningful alt text, or mark the shape decorative when description is None."""
    props = shape._element.find("*/" + qn("p:cNvPr"))
    if props is None:
        raise ValueError(f"Shape {shape.name!r} has no accessibility metadata container.")
    decorative_tag = "{http://schemas.microsoft.com/office/drawing/2017/decorative}decorative"
    existing = list(props.iter(decorative_tag))
    if description is not None:
        if not description.strip():
            raise ValueError("Provide meaningful text or pass None for a decorative shape.")
        props.set("descr", description.strip())
        for marker in existing:
            marker.getparent().remove(marker)
    else:
        props.attrib.pop("descr", None)
        if not existing:
            extensions = props.find(qn("a:extLst"))
            if extensions is None:
                extensions = etree.SubElement(props, qn("a:extLst"))
            uri = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"
            extension = extensions.find(qn("a:ext") + f"[@uri='{uri}']")
            if extension is None:
                extension = etree.SubElement(extensions, qn("a:ext"), uri=uri)
            existing.append(etree.SubElement(extension, decorative_tag))
        existing[0].set("val", "1")
    return shape


def fit_picture(slide, path: str, x, y, w, h, ax=0.5, ay=0.5, shadow_cfg=False, alt_text=None):
    """Place an image inside a box without distortion (contain), aligned by ax/ay (0 = left/top).

    Returns (x, y, w, h) actually used, so callers can anchor labels/leaders to the art."""
    from PIL import Image as _Im
    iw, ih = _Im.open(path).size
    r = min(w / iw, h / ih)
    pw, ph = iw * r, ih * r
    px, py = x + (w - pw) * ax, y + (h - ph) * ay
    pic = breakout_image(slide, path, px, py, pw, ph, shadow_cfg=shadow_cfg)
    if alt_text is not None:
        describe_shape(pic, alt_text)
    return px, py, pw, ph


def textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    return tf


def slide_fill(slide, c):
    """The slide's own background colour (Format Background), so no page-sized box lies under everything."""
    root = slide._element.cSld
    for old in root.findall(qn("p:bg")):
        root.remove(old)
    bg = etree.Element(qn("p:bg"))
    pr = etree.SubElement(bg, qn("p:bgPr"))
    clr(etree.SubElement(pr, qn("a:solidFill")), c)
    etree.SubElement(pr, qn("a:effectLst"))
    root.insert(0, bg)


def as_title(slide, tf) -> bool:
    """Make a drawn text box the slide's real title, so the outline, screen readers and other programs know it. Its place, font and
    colours stay as drawn: everything the layout's title could pass on is set here. False when the slide has a title already or its
    layout knows none."""
    kinds = ("title", "ctrTitle")
    typed = lambda sp: next((q.get("type") for q in sp._element.iter(qn("p:ph"))), None)
    if any(typed(sp) in kinds for sp in slide.shapes) or not any(typed(sp) in kinds for sp in slide.slide_layout.placeholders):
        return False
    sp = tf._txBody.getparent()
    if sp.tag != qn("p:sp") or sp.getparent().tag != qn("p:spTree"):
        return False
    locks = sp.nvSpPr.find(qn("p:cNvSpPr"))
    locks.attrib.pop("txBox", None)
    if locks.find(qn("a:spLocks")) is None:
        etree.SubElement(locks, qn("a:spLocks"), noGrp="1")
    sp.nvSpPr.find(qn("p:nvPr")).insert(0, etree.Element(qn("p:ph"), type="title"))
    if sp.nvSpPr.cNvPr.get("name", "").startswith("TextBox"):
        sp.nvSpPr.cNvPr.set("name", "Title")
    for par in tf.paragraphs:
        pPr = par._p.get_or_add_pPr()
        for key, plain in (("algn", "l"), ("marL", "0"), ("indent", "0")):
            if pPr.get(key) is None:
                pPr.set(key, plain)
        if pPr.find(qn("a:spcBef")) is None:
            etree.SubElement(etree.SubElement(pPr, qn("a:spcBef")), qn("a:spcPts"), val="0")
        if pPr.find(qn("a:buNone")) is None:
            etree.SubElement(pPr, qn("a:buNone"))
        _reorder_pPr(pPr)
        for r in par.runs:
            rPr = r._r.get_or_add_rPr()
            for key, plain in (("cap", "none"), ("spc", "0")):
                if rPr.get(key) is None:
                    rPr.set(key, plain)
    return True


def _reorder_pPr(pPr):
    """Enforce OOXML <a:pPr> child order: lnSpc, spcBef, spcAft, buClr*, buSz*, buFont*, buNone/buAutoNum/buChar, tabLst, defRPr."""
    order = {
        qn("a:lnSpc"): 1, qn("a:spcBef"): 2, qn("a:spcAft"): 3,
        qn("a:buClrTx"): 4, qn("a:buClr"): 4,
        qn("a:buSzTx"): 5, qn("a:buSzPct"): 5, qn("a:buSzPts"): 5,
        qn("a:buFontTx"): 6, qn("a:buFont"): 6,
        qn("a:buNone"): 7, qn("a:buAutoNum"): 7, qn("a:buChar"): 7, qn("a:buBlip"): 7,
        qn("a:tabLst"): 8, qn("a:defRPr"): 9, qn("a:extLst"): 10,
    }
    kids = sorted(list(pPr), key=lambda el: order.get(el.tag, 99))
    for ch in kids:
        pPr.remove(ch)
        pPr.append(ch)


def line_spacing(par, mult=1.25):
    """Set proportional line height (e.g. 1.35 for Arabic, 1.15-1.25 for Latin) in valid OOXML order."""
    pPr = par._p.get_or_add_pPr()
    for e in pPr.findall(qn("a:lnSpc")):
        pPr.remove(e)
    ls = etree.SubElement(pPr, qn("a:lnSpc"))
    etree.SubElement(ls, qn("a:spcPct"), val=str(int(round(mult * 100000))))
    _reorder_pPr(pPr)
    return par


def para_spacing(par, before_pt=0, after_pt=0):
    """Set paragraph spacing before/after in points in valid OOXML order."""
    pPr = par._p.get_or_add_pPr()
    for tag, pts in (("a:spcBef", before_pt), ("a:spcAft", after_pt)):
        for e in pPr.findall(qn(tag)):
            pPr.remove(e)
        if pts > 0:
            el = etree.SubElement(pPr, qn(tag))
            etree.SubElement(el, qn("a:spcPts"), val=str(int(round(pts * 100))))
    _reorder_pPr(pPr)
    return par


def run(par, text, c, bold=False, size=11, italic=False, spc=None, font=None, cs_font=None, lang=None, highlight=None):
    """Add a styled run with strict OOXML <a:rPr> order and Arabic complex-script protection."""
    has_ar = bool(ARABIC_RE.search(text or ""))
    if has_ar:
        spc = None  # Never apply tracking to Arabic: breaks cursive joins
        italic = False  # Never apply synthetic italics to Arabic

    r = par.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    rPr = r._r.get_or_add_rPr()
    if spc:
        rPr.set("spc", str(int(spc)))
    if lang:
        rPr.set("lang", lang)
    elif has_ar:
        rPr.set("lang", "ar-SA")

    for e in list(rPr):
        rPr.remove(e)
    # Strict OOXML rPr order: solidFill -> highlight -> latin -> ea -> cs
    clr(etree.SubElement(rPr, qn("a:solidFill")), c)
    if highlight:
        clr(etree.SubElement(rPr, qn("a:highlight")), highlight)
    if font:
        etree.SubElement(rPr, qn("a:latin"), typeface=font)
    if cs_font or font:
        etree.SubElement(rPr, qn("a:cs"), typeface=cs_font or font)
    return r


def rtl(par, align="r"):
    """Configure a paragraph as Right-to-Left (Arabic) with explicit alignment."""
    align = {"c": "ctr", "center": "ctr", "right": "r", "left": "l"}.get(align, align)
    if align not in ("r", "l", "ctr", "just", "dist"):
        raise ValueError(f"Invalid alignment: {align!r}")
    pPr = par._p.get_or_add_pPr()
    pPr.set("rtl", "1")
    pPr.set("algn", align)
    return par


def bullet(par, c, indent=0.14, char="•", rtl_mode=False):
    """Add a clean native OOXML bullet (safe against duplicate calls and ordered in <a:pPr>)."""
    pPr = par._p.get_or_add_pPr()
    if rtl_mode:
        pPr.set("rtl", "1")
        pPr.set("algn", "r")
    pPr.set("marL", str(int(round(indent * 914400))))
    pPr.set("indent", str(int(round(-indent * 914400))))
    for tag in ("a:buClr", "a:buSzPct", "a:buFont", "a:buChar", "a:buNone", "a:buAutoNum"):
        for e in pPr.findall(qn(tag)):
            pPr.remove(e)
    clr(etree.SubElement(pPr, qn("a:buClr")), c)
    etree.SubElement(pPr, qn("a:buSzPct"), val="105000")
    etree.SubElement(pPr, qn("a:buFont"), typeface="Arial")
    etree.SubElement(pPr, qn("a:buChar"), char=char)
    _reorder_pPr(pPr)
    return par


def measure(text: str, font_file: Optional[str], size_pt: float) -> float:
    """Measure single-line text width in inches (adds conservative fallback if font_file is unavailable)."""
    if not text:
        return 0.0
    if font_file and os.path.exists(font_file):
        try:
            from PIL import ImageFont
            key = (font_file, size_pt)
            if key not in _FONT_CACHE:
                _FONT_CACHE[key] = ImageFont.truetype(font_file, int(round(size_pt * 1000 / 72)))
            # Pillow without libraqm slightly under-measures some fonts -> +6% safety slack
            return (_FONT_CACHE[key].getlength(text) / 1000.0) * 1.06
        except Exception:
            pass
    # Metric-safe fallback estimate
    return len(text) * (size_pt / 72.0) * 0.56


def estimate_wrapped_height(
    text: str, width_in: float, font_file: Optional[str], size_pt: float, line_mult: float = 1.25
) -> float:
    """Estimate multi-line wrapped height in inches for a block of text inside width_in."""
    usable_w = max(width_in - 0.04, 0.25)
    total_lines = 0
    for para in (text or "").split("\n"):
        words = para.split()
        if not words:
            total_lines += 1
            continue
        cur = words[0]
        lines = 1
        for w in words[1:]:
            cand = cur + " " + w
            if measure(cand, font_file, size_pt) <= usable_w:
                cur = cand
            else:
                lines += 1
                cur = w
        total_lines += lines
    return total_lines * (size_pt / 72.0) * line_mult


import facts as _facts  # noqa: E402

_facts.cli_text()                                           # every script of the skill imports this module


def _FONT_DIRS() -> List[str]:
    """Every system and per-user font folder on Windows, macOS and Linux (deduplicated)."""
    dirs = [
        os.path.join(os.environ.get("WINDIR", "C:/Windows"), "Fonts"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts"),
        "/Library/Fonts", "/System/Library/Fonts", os.path.expanduser("~/Library/Fonts"),
        "/usr/share/fonts", "/usr/local/share/fonts", os.path.expanduser("~/.fonts"),
        os.path.join(os.environ.get("XDG_DATA_HOME", os.path.expanduser("~/.local/share")), "fonts"),
    ]
    seen, out = set(), []
    for d in dirs:
        if d and os.path.isdir(d):
            r = os.path.realpath(d)
            if r not in seen:
                seen.add(r)
                out.append(d)
    return out


def font_families(pattern="*") -> dict:
    """List installed font files with PowerPoint-visible family/subfamily names."""
    try:
        from fontTools.ttLib import TTFont
    except ImportError:
        print("font_families: fontTools is not installed (pip install fonttools); font discovery is off, "
              "so pick_fonts() will fall back to defaults.", file=sys.stderr)
        return {}
    out = {}
    for d in _FONT_DIRS():
        if not d or not os.path.exists(d):
            continue
        for f in glob.glob(os.path.join(d, "**", pattern), recursive=True):
            try:
                with TTFont(f, lazy=True) as tt:
                    n = tt["name"]
                    out[f] = (n.getDebugName(1), n.getDebugName(2))
            except Exception:
                pass
    return out


def find_font(pattern: str) -> Optional[str]:
    """Find an installed font file across Windows, macOS, and Linux."""
    for d in _FONT_DIRS():
        if not d or not os.path.exists(d):
            continue
        hits = glob.glob(os.path.join(d, "**", pattern), recursive=True)
        if hits:
            # prefer the upright regular/book file over bold/italic/light siblings
            bad = ("italic", "oblique", "bold", "black", "heavy", "light", "thin", "medium", "semibold",
                   "condensed", "narrow", "extra", "demi", "hairline")
            def score(f):
                try:  # trust the font's own subfamily name ("Regular", "Bold Italic"...) when readable
                    from fontTools.ttLib import TTFont
                    nm = TTFont(f, lazy=True)["name"]
                    sub = (nm.getDebugName(2) or "").lower()
                    fam = (nm.getDebugName(1) or "").lower()
                    if sub:  # "Effra Heavy" is its own family with subfamily "Regular": also prefer the base family
                        return (sub not in ("regular", "book", "normal", "roman"),
                                sum(k in fam for k in bad), len(fam), len(f))
                except Exception:
                    pass
                b = os.path.basename(f).lower()
                return (True, sum(k in b for k in bad), len(b))
            return sorted(hits, key=score)[0]
    return None


def font_weights(family_prefix: str) -> List[str]:
    """Installed family names that PowerPoint shows for one family's weights.

    Many fonts register each weight as its own family ("Effra", "Effra Medium", "Effra Heavy"), and
    PowerPoint only knows bold on/off. To get a Heavy title, pass font="Effra Heavy", not bold=True.
    """
    fams = {fam for fam, sub in font_families("*.ttf").values() if fam and fam.startswith(family_prefix)}
    fams |= {fam for fam, sub in font_families("*.otf").values() if fam and fam.startswith(family_prefix)}
    return sorted(fams, key=len)


def pick_fonts(style: str = "modern") -> dict:
    """Auto-discover the sharpest installed agency typography stack (never settles for Tahoma/Segoe UI
    when flagship editorial/Arabic fonts are installed locally).

    Returns dict with keys: display, body, serif_accent, mono, condensed, arabic_display, arabic_body.
    style="modern" (default) or "editorial" (puts a text serif first for display).
    """
    installed = {}
    for fp, (fam, sub) in {**font_families("*.ttf"), **font_families("*.otf")}.items():
        if fam:
            installed.setdefault(fam.lower(), fam)

    def _first(candidates, fallback):
        for c in candidates:
            if c.lower() in installed:
                return installed[c.lower()]
        # Hard Rule 4 bans Calibri / Arial / Segoe UI / Tahoma / Aptos, so the last resort is a face that ships
        # with Windows 10+ and Office but is not an OS default. Say so, so the build log shows it.
        print(f"pick_fonts: none of {candidates[:3]}... installed; falling back to {fallback!r}", file=sys.stderr)
        return fallback

    # Order matters. Grotesks with real character come first; the "AI deck" defaults
    # (Montserrat, Poppins, Outfit, Plus Jakarta, Playfair italic accents) are last-resort fallbacks.
    # See references/visual-system.md and SKILL.md typography floors.
    display_list = [
        "Effra", "Söhne", "Graphik", "Aeonik", "Neue Haas Grotesk Display", "Neue Haas Unica", "Suisse Int'l",
        "Inter Tight", "Manrope", "IBM Plex Sans", "Archivo", "Instrument Sans", "Public Sans", "Hanken Grotesk",
        "Franklin Gothic Medium", "Work Sans", "Inter", "DM Sans", "Bahnschrift", "Gill Sans MT",
        "Plus Jakarta Sans", "Montserrat", "Lato",
    ]
    body_list = [
        "Effra", "Söhne", "Graphik", "Inter", "IBM Plex Sans", "Public Sans", "Manrope", "Work Sans", "DM Sans",
        "Franklin Gothic Book", "Lato", "Gill Sans MT", "Montserrat",
    ]
    if style == "editorial":
        display_list = ["Recoleta", "GT Sectra", "Tiempos Headline", "Newsreader", "Fraunces", "Bodoni MT",
                        "Georgia"] + display_list
    serif_list = ["Tiempos Text", "Newsreader", "Source Serif 4", "Georgia", "Cambria", "Playfair Display"]
    # Ligature-free monos first: Cascadia Code / JetBrains Mono / Fira Code turn "->", "<<", "!=" into single
    # glyphs in PowerPoint, which is wrong when the slide teaches those operators. Use them only by choice.
    mono_list = ["Cascadia Mono", "JetBrains Mono NL", "IBM Plex Mono", "SF Mono", "Consolas",
                 "Cascadia Code", "JetBrains Mono"]
    condensed_list = ["Bebas Neue", "Oswald", "Franklin Gothic Demi Cond", "Bahnschrift", "Archivo Narrow"]
    ar_display_list = [
        "Alexandria", "Cairo", "Expo Arabic", "IBM Plex Sans Arabic", "IBM Plex Arabic Text",
        "DIN NEXT™ ARABIC BOLD", "Almarai", "Graphik Arabic", "Tajawal", "Noto Sans Arabic",
    ]
    ar_body_list = [
        "Tajawal", "Alexandria", "IBM Plex Sans Arabic", "IBM Plex Arabic Text",
        "Almarai", "Cairo", "Graphik Arabic", "Noto Sans Arabic",
    ]

    return {
        "display": _first(display_list, "Bahnschrift"),
        "body": _first(body_list, "Bahnschrift"),
        "serif_accent": _first(serif_list, "Georgia"),  # optional; never as an italic accent word in every title
        "mono": _first(mono_list, "Consolas"),
        "condensed": _first(condensed_list, "Bahnschrift"),
        "arabic_display": _first(ar_display_list, "Sakkal Majalla"),
        "arabic_body": _first(ar_body_list, "Sakkal Majalla"),
    }


def editorial_headline(
    slide, x, y, w, h,
    segments: Sequence[Tuple],
    size: float = 34.0,
    default_color="dk1",
    display_font: Optional[str] = None,
    serif_font: Optional[str] = None,
    cs_font: Optional[str] = None,
    rtl_mode: bool = False,
    lang: Optional[str] = None,
    line_mult: float = 1.06,
    align: Optional[str] = None,
):
    """Render an art-directed headline supporting mixed weights, brand accents, and italic serif keywords.

    Each item in `segments` is (text, opts_dict) or bare text string.
    opts_dict keys: color, bold (default True), italic (default False), serif (default False), size.
    """
    tf = textbox(slide, x, y, w, h)
    p = tf.paragraphs[0]
    if rtl_mode:
        rtl(p, align or "r")
    elif align:
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "ctr": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}.get(align, PP_ALIGN.LEFT)
    line_spacing(p, line_mult)
    for seg in segments:
        if isinstance(seg, str):
            txt, opts = seg, {}
        else:
            txt, opts = seg[0], (seg[1] if len(seg) > 1 else {})
        use_serif = opts.get("serif", False) and not rtl_mode
        f_name = serif_font if use_serif else display_font
        run(
            p, txt, opts.get("color", default_color),
            bold=opts.get("bold", not use_serif),
            italic=opts.get("italic", use_serif),
            size=opts.get("size", size),
            font=f_name, cs_font=cs_font or display_font, lang=lang,
        )
    return tf


# ---------------------------------------------------------------- icons, SVGs & images
def _find_browser_exe() -> Optional[str]:
    # Chrome first: Edge's headless mode can exit silently without writing the screenshot on some Windows setups.
    candidates = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        "google-chrome", "chromium", "chromium-browser", "microsoft-edge",
    ]
    for c in candidates:
        p = shutil.which(c) or (c if os.path.exists(c) else None)
        if p:
            return p
    return None


def _svg_dimensions(svg_text: str, px: int) -> Tuple[int, int]:
    """Compute exact (out_w, out_h) preserving the SVG's viewBox or width/height aspect ratio."""
    m_vb = re.search(r'viewBox\s*=\s*["\']\s*[-+]?[\d.]+\s+[-+]?[\d.]+\s+([\d.]+)\s+([\d.]+)\s*["\']', svg_text)
    if m_vb:
        vw, vh = float(m_vb.group(1)), float(m_vb.group(2))
    else:
        m_w = re.search(r'<svg[^>]*\bwidth\s*=\s*["\']\s*([\d.]+)', svg_text)
        m_h = re.search(r'<svg[^>]*\bheight\s*=\s*["\']\s*([\d.]+)', svg_text)
        vw = float(m_w.group(1)) if m_w else float(px)
        vh = float(m_h.group(1)) if m_h else float(px)
    if vw <= 0 or vh <= 0:
        return px, px
    scale = px / max(vw, vh)
    return max(1, int(round(vw * scale))), max(1, int(round(vh * scale)))


def replace_when_done(out: str, write):
    """write(path) makes the file under a private name, then it takes its real name in one step: decks built at the
    same time share the temp cache and must never read a half-written picture."""
    root, ext = os.path.splitext(out)
    tmp = f"{root}.{os.getpid()}-{os.urandom(3).hex()}{ext}"
    try:
        write(tmp)
        try:
            os.replace(tmp, out)
        except PermissionError:                  # Windows: another deck has the finished file open
            if not os.path.exists(out):
                raise
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def _svg_to_png(svg_text: str, out_png: str, px: int = 512):
    replace_when_done(out_png, lambda tmp: _svg_to_png_file(svg_text, tmp, px))


def _svg_to_png_file(svg_text: str, out_png: str, px: int = 512):
    """Rasterize SVG -> transparent RGBA PNG preserving native viewBox aspect ratio.

    Priority:
      1. cairosvg (if installed)
      2. Headless Chrome/Edge (--default-background-color=00000000) when SVG uses gradients/filters
         so complex gradient vectors, particle funnels, and S-curve waves render at 100% fidelity!
      3. PyMuPDF (fast pure-pip renderer for flat/duotone SVGs)
    """
    out_w, out_h = _svg_dimensions(svg_text, px)
    try:
        import cairosvg
        cairosvg.svg2png(bytestring=svg_text.encode("utf-8"), write_to=out_png, output_width=out_w, output_height=out_h)
        return
    except Exception:
        pass

    needs_browser = any(k in svg_text for k in ("linearGradient", "radialGradient", "<filter", "clipPath", "mask="))
    if needs_browser:
        browser = _find_browser_exe()
        if browser:
            try:
                # Inject exact aspect-matched width/height on root <svg> so wide diagrams fill viewport cleanly
                _wh_pat = re.compile(r'\s+(?:width|height)=["\'][^"\']*["\']')
                sized_svg = re.sub(
                    r"<svg\b([^>]*)>",
                    lambda m: f'<svg{_wh_pat.sub("", m.group(1))} width="{out_w}" height="{out_h}">',
                    svg_text, count=1,
                )
                with tempfile.TemporaryDirectory(dir=Path(out_png).resolve().parent, ignore_cleanup_errors=True) as tmp:
                    html_p = os.path.join(tmp, "render.html")
                    with open(html_p, "w", encoding="utf-8") as fh:
                        fh.write(
                            '<!doctype html><html><body style="margin:0;padding:0;background:transparent;overflow:hidden;">'
                            + sized_svg + "</body></html>"
                        )
                    url = Path(html_p).as_uri()
                    subprocess.run(
                        [
                            browser, "--headless=new", "--disable-gpu", "--no-sandbox", "--hide-scrollbars", "--no-first-run",
                            f"--user-data-dir={os.path.join(tmp, 'profile')}",  # isolated profile so a running browser can't swallow the call
                            "--default-background-color=00000000",
                            f"--window-size={out_w},{out_h}",
                            f"--screenshot={Path(out_png).resolve()}",
                            url,
                        ],
                        check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=25,
                    )
                    if os.path.exists(out_png) and os.path.getsize(out_png) > 0:
                        return
            except Exception:
                pass

    import pymupdf
    doc = pymupdf.open(stream=svg_text.encode("utf-8"), filetype="svg")
    page = doc[0]
    scale = px / max(page.rect.width, page.rect.height, 1.0)
    page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=True).save(out_png)


def svg_asset(slide, svg_path: str, x, y, w=None, h=None, recolor=None, px: int = 512, cache=None):
    """Insert ANY SVG (including multi-color Freepik/Storyset/Flaticon/Icons8 vectors) at high DPI.

    recolor:
      - None: preserves full multi-color SVG artwork intact.
      - str (theme name or hex): replaces 'currentColor' with that color.
      - dict {old_hex: new_hex_or_theme}: swaps specific SVG palette colors cleanly!
    """
    from PIL import Image

    svg_text = open(svg_path, encoding="utf-8").read()
    if isinstance(recolor, str):
        hx = hexof(recolor)
        svg_text = svg_text.replace("currentColor", "#" + hx)
    elif isinstance(recolor, dict):
        for old_c, new_c in recolor.items():
            old_h = "#" + _norm_hex(old_c)
            new_h = "#" + hexof(new_c)
            svg_text = re.sub(re.escape(old_h), new_h, svg_text, flags=re.I)

    cache_dir = cache or os.path.join(os.path.dirname(os.path.abspath(svg_path)), "_svg_cache")
    os.makedirs(cache_dir, exist_ok=True)
    digest = hashlib.sha256(f"{px}:{svg_text}".encode()).hexdigest()[:16]
    out_png = os.path.join(cache_dir, f"{os.path.splitext(os.path.basename(svg_path))[0]}_{digest}.png")
    if not os.path.exists(out_png):
        _svg_to_png(svg_text, out_png, px=px)

    im_w, im_h = Image.open(out_png).size
    if w is None and h is None:
        w, h = 1.0, 1.0 * (im_h / max(im_w, 1))
    elif w is None:
        w = h * (im_w / max(im_h, 1))
    elif h is None:
        h = w * (im_h / max(im_w, 1))
    return slide.shapes.add_picture(out_png, Inches(x), Inches(y), Inches(w), Inches(h))


def icon(slide, svg_dir, name, x, y, size, style="duotone", color="lt1", cache=None, px=256):
    """Render a Phosphor SVG icon into a cached RGBA PNG and insert onto the slide."""
    hx = hexof(color)
    cache = cache or os.path.join(os.path.dirname(os.path.abspath(svg_dir)), "_icon_cache")
    os.makedirs(cache, exist_ok=True)
    fn = os.path.join(cache, f"{name}_{style}_{hx}_{px}.png")
    if not os.path.exists(fn):
        suf = "" if style == "regular" else "-" + style
        svg = open(os.path.join(svg_dir, style, f"{name}{suf}.svg"), encoding="utf-8").read()
        _svg_to_png(svg.replace("currentColor", "#" + hx), fn, px=px)
    return slide.shapes.add_picture(fn, Inches(x), Inches(y), Inches(size), Inches(size))


def icon_tile(
    slide, svg_dir, name, x, y, size,
    tile_fill="accent1", icon_color="lt1", style="duotone",
    radius=0.22, depth=True, kind=MSO_SHAPE.OVAL, rim=None,
):
    """Layered icon medallion/tile with optional rim and soft studio shadow."""
    t = shape(
        slide, kind, x, y, size, size, f=tile_fill, ln=rim, lw=1.25 if rim else 0.75,
        radius=(size * radius if kind == MSO_SHAPE.ROUNDED_RECTANGLE else None),
    )
    if depth:
        shadow(t, blur=9, dist=2.5, alpha=16)
    pad = size * 0.24
    icon(slide, svg_dir, name, x + pad, y + pad, size - 2 * pad, style=style, color=icon_color)
    return t


def breakout_image(slide, path: str, x, y, w=None, h=None, shadow_cfg: Union[bool, dict] = True):
    """Place a transparent cutout (RGBA PNG) locked to its natural aspect ratio (zero stretching)."""
    from PIL import Image
    im_w, im_h = Image.open(path).size
    if w is None and h is None:
        w = 3.0
        h = w * (im_h / max(im_w, 1))
    elif w is None:
        w = h * (im_w / max(im_h, 1))
    elif h is None:
        h = w * (im_h / max(im_w, 1))
    pic = slide.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
    if shadow_cfg:
        cfg = shadow_cfg if isinstance(shadow_cfg, dict) else {"blur": 14, "dist": 5, "alpha": 18}
        shadow(pic, **cfg)
    return pic


def masked_picture(
    slide, path: str, x, y, w, h,
    kind=MSO_SHAPE.ROUNDED_RECTANGLE, adj=None, auto_crop=True, focus=(0.5, 0.5),
):
    """Insert a picture cropped to exact w:h (never stretched) and masked into an OOXML preset shape."""
    use_path = path
    if auto_crop:
        from PIL import Image
        im = Image.open(path)
        iw, ih = im.size
        target_r = w / max(h, 1e-4)
        src_r = iw / max(ih, 1e-4)
        if abs(src_r - target_r) > 0.02:
            if src_r > target_r:
                nw = int(round(ih * target_r))
                left = int(round((iw - nw) * focus[0]))
                box = (left, 0, left + nw, ih)
            else:
                nh = int(round(iw / target_r))
                top = int(round((ih - nh) * focus[1]))
                box = (0, top, iw, top + nh)
            crop_dir = os.path.join(os.path.dirname(os.path.abspath(path)), "_crop_cache")
            os.makedirs(crop_dir, exist_ok=True)
            tag = hashlib.md5(f"{path}_{w:.3f}_{h:.3f}_{focus}".encode()).hexdigest()[:10]
            ext = ".png" if im.mode in ("RGBA", "LA", "P") else ".jpg"
            use_path = os.path.join(crop_dir, f"crop_{tag}{ext}")
            cropped = im.crop(box)
            if ext == ".jpg":
                cropped.convert("RGB").save(use_path, quality=92)
            else:
                cropped.save(use_path)

    pic = slide.shapes.add_picture(use_path, Inches(x), Inches(y), Inches(w), Inches(h))
    pic.auto_shape_type = kind
    if adj is not None:
        geom = pic._element.spPr.find(qn("a:prstGeom"))
        av = geom.find(qn("a:avLst"))
        if av is None:
            av = etree.SubElement(geom, qn("a:avLst"))
        for ch in list(av):
            av.remove(ch)
        for i, v in enumerate(adj, 1):
            etree.SubElement(
                av, qn("a:gd"),
                name=f"adj{i}" if len(adj) > 1 else "adj",
                fmla=f"val {int(round(v * 100000))}",
            )
    return pic


# ---------------------------------------------------------------- theme configuration
def set_theme_colours(prs, colours: dict[str, str]):
    """Write palette into the slide master's OOXML clrScheme so Design > Variants > Colors works natively."""
    normed = {}
    for k, v in colours.items():
        slot = SCHEME_MAP_FOR_THEME.get(k, k)
        normed[slot] = _norm_hex(v)

    for rel in prs.slide_masters[0].part.rels.values():
        if rel.reltype.endswith("/theme"):
            theme = etree.fromstring(rel.target_part.blob)
            scheme = theme.find(".//" + qn("a:clrScheme"))
            THEME_HEX.update(normed)
            THEME_HEX.update({
                "tx1": THEME_HEX.get("dk1", "111827"),
                "bg1": THEME_HEX.get("lt1", "FFFFFF"),
                "tx2": THEME_HEX.get("dk2", "334155"),
                "bg2": THEME_HEX.get("lt2", "F3F6FA"),
            })
            for k, hexv in normed.items():
                el = scheme.find(qn("a:" + k))
                if el is None:
                    continue
                for ch in list(el):
                    el.remove(ch)
                etree.SubElement(el, qn("a:srgbClr"), val=hexv)
            rel.target_part._blob = etree.tostring(theme, xml_declaration=True, encoding="UTF-8", standalone=True)
            return


def set_theme_fonts(prs, latin: str, arabic: Optional[str] = None):
    """Set theme major/minor Latin and Arabic complex-script fonts cleanly."""
    for rel in prs.slide_masters[0].part.rels.values():
        if rel.reltype.endswith("/theme"):
            theme = etree.fromstring(rel.target_part.blob)
            for tag in ("a:majorFont", "a:minorFont"):
                f = theme.find(".//" + qn(tag))
                if f is None:
                    continue
                lat = f.find(qn("a:latin"))
                if lat is not None:
                    lat.set("typeface", latin)
                cs = f.find(qn("a:cs"))
                if cs is not None:
                    cs.set("typeface", arabic or latin)
                for s in f.findall(qn("a:font")):
                    if s.get("script") == "Arab":
                        s.set("typeface", arabic or latin)
            rel.target_part._blob = etree.tostring(theme, xml_declaration=True, encoding="UTF-8", standalone=True)
            return


# ---------------------------------------------------------------- built-in duotone SVG icons
_BUILTIN_SVG_ICONS: dict[str, str] = {
    "target": '<circle cx="12" cy="12" r="9" fill="{accent}" fill-opacity="0.18" stroke="{primary}" stroke-width="1.8"/><circle cx="12" cy="12" r="5" fill="none" stroke="{primary}" stroke-width="1.8"/><circle cx="12" cy="12" r="2" fill="{accent}"/>',
    "design": '<rect x="3" y="4" width="18" height="16" rx="2.5" fill="{accent}" fill-opacity="0.16" stroke="{primary}" stroke-width="1.8"/><path d="M8 9h8M8 13h5M8 17h3" stroke="{primary}" stroke-width="1.8" stroke-linecap="round"/><circle cx="17" cy="15" r="2.2" fill="{accent}"/>',
    "validate": '<circle cx="12" cy="12" r="9" fill="{accent}" fill-opacity="0.18" stroke="{primary}" stroke-width="1.8"/><path d="M8 12.2l2.6 2.8 5.4-5.8" fill="none" stroke="{primary}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>',
    "dashboard": '<rect x="3" y="4" width="18" height="13" rx="2" fill="{accent}" fill-opacity="0.16" stroke="{primary}" stroke-width="1.8"/><path d="M7 13v-2.5M11 13V8.5M15 13v-4M9 20h6M12 17v3" stroke="{primary}" stroke-width="1.8" stroke-linecap="round"/><circle cx="17" cy="8.5" r="1.4" fill="{accent}"/>',
    "deploy": '<path d="M12 16V5M12 5l-4 4M12 5l4 4" fill="none" stroke="{primary}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/><path d="M5 14.5A4 4 0 0 0 7 20h10a3.5 3.5 0 0 0 1.5-6.6" fill="{accent}" fill-opacity="0.18" stroke="{primary}" stroke-width="1.8" stroke-linecap="round"/>',
    "operate": '<circle cx="12" cy="12" r="3.2" fill="{accent}" fill-opacity="0.30" stroke="{primary}" stroke-width="1.8"/><path d="M12 3v2.5M12 18.5V21M3 12h2.5M18.5 12H21M5.6 5.6l1.8 1.8M16.6 16.6l1.8 1.8M18.4 5.6l-1.8 1.8M7.4 16.6l-1.8 1.8" stroke="{primary}" stroke-width="1.8" stroke-linecap="round"/>',
    "shield": '<path d="M12 3l7 3v5.5c0 4.6-3 8.1-7 9.5-4-1.4-7-4.9-7-9.5V6l7-3z" fill="{accent}" fill-opacity="0.20" stroke="{primary}" stroke-width="1.8" stroke-linejoin="round"/><path d="M9.2 12.2l2 2 3.8-4.2" fill="none" stroke="{primary}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>',
    "chart": '<rect x="4" y="12" width="3.5" height="8" rx="1" fill="{accent}" fill-opacity="0.35" stroke="{primary}" stroke-width="1.6"/><rect x="10.2" y="8" width="3.5" height="12" rx="1" fill="{accent}" fill-opacity="0.55" stroke="{primary}" stroke-width="1.6"/><rect x="16.5" y="4" width="3.5" height="16" rx="1" fill="{primary}" stroke="{primary}" stroke-width="1.6"/>',
    "trending": '<path d="M3 17l6-6 4 4 7-8" fill="none" stroke="{primary}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/><path d="M15 7h5v5" fill="none" stroke="{accent}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/><circle cx="9" cy="11" r="1.8" fill="{accent}"/>',
    "filter": '<path d="M3 5h18l-7 8.2V19l-4 1.5v-7.3L3 5z" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linejoin="round"/>',
    "layers": '<polygon points="12 3 21 8 12 13 3 8 12 3" fill="{accent}" fill-opacity="0.24" stroke="{primary}" stroke-width="1.8" stroke-linejoin="round"/><polyline points="3 12.5 12 17.5 21 12.5" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><polyline points="3 16.5 12 21.5 21 16.5" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "users": '<circle cx="9" cy="8.5" r="3" fill="{accent}" fill-opacity="0.25" stroke="{primary}" stroke-width="1.8"/><path d="M3.5 19c.6-3.2 2.8-5 5.5-5s4.9 1.8 5.5 5" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round"/><circle cx="16.5" cy="9.5" r="2.2" fill="none" stroke="{primary}" stroke-width="1.7"/><path d="M16.5 14c2.1 0 3.7 1.3 4.2 3.8" fill="none" stroke="{accent}" stroke-width="1.8" stroke-linecap="round"/>',
    "clock": '<circle cx="12" cy="12" r="9" fill="{accent}" fill-opacity="0.18" stroke="{primary}" stroke-width="1.8"/><path d="M12 7v5.2l3.5 2" fill="none" stroke="{primary}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>',
    "flag": '<path d="M5 21V4m0 0h12l-2.5 4.2L17 12.5H5" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "compass": '<circle cx="12" cy="12" r="9" fill="{accent}" fill-opacity="0.16" stroke="{primary}" stroke-width="1.8"/><polygon points="15.8 8.2 13.6 13.6 8.2 15.8 10.4 10.4 15.8 8.2" fill="{accent}" stroke="{primary}" stroke-width="1.4" stroke-linejoin="round"/>',
    "rocket": '<path d="M14.5 9.5L9.5 14.5M12 3c4.2.5 7.5 3.8 8 8-2.5 3.8-6.2 6.8-10 8l-5-5c1.2-3.8 4.2-7.5 7-11z" fill="{accent}" fill-opacity="0.20" stroke="{primary}" stroke-width="1.8" stroke-linejoin="round"/><circle cx="14.5" cy="9.5" r="1.5" fill="{primary}"/>',
    "lock": '<rect x="5" y="10.5" width="14" height="10" rx="2.2" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8"/><path d="M8.5 10.5V7.5a3.5 3.5 0 0 1 7 0v3" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round"/><circle cx="12" cy="15.5" r="1.4" fill="{primary}"/>',
    "database": '<ellipse cx="12" cy="6" rx="7.5" ry="2.8" fill="{accent}" fill-opacity="0.26" stroke="{primary}" stroke-width="1.8"/><path d="M4.5 6v12c0 1.6 3.4 2.8 7.5 2.8s7.5-1.2 7.5-2.8V6" fill="none" stroke="{primary}" stroke-width="1.8"/><path d="M4.5 12c0 1.6 3.4 2.8 7.5 2.8s7.5-1.2 7.5-2.8" fill="none" stroke="{primary}" stroke-width="1.6"/>',
    "cloud": '<path d="M7.5 18.5h9.5a4 4 0 0 0 .8-7.9A5.5 5.5 0 0 0 7.2 9.5a3.8 3.8 0 0 0 .3 9z" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linejoin="round"/>',
    "cpu": '<rect x="6.5" y="6.5" width="11" height="11" rx="2" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8"/><rect x="10" y="10" width="4" height="4" rx="0.6" fill="{primary}"/><path d="M9 3v3M15 3v3M9 18v3M15 18v3M3 9h3M3 15h3M18 9h3M18 15h3" stroke="{primary}" stroke-width="1.7" stroke-linecap="round"/>',
    "gear": '<circle cx="12" cy="12" r="3" fill="{accent}" fill-opacity="0.32" stroke="{primary}" stroke-width="1.8"/><path d="M12 4v2M12 18v2M4 12h2M18 12h2M6.3 6.3l1.5 1.5M16.2 16.2l1.5 1.5M17.7 6.3l-1.5 1.5M7.8 16.2l-1.5 1.5" stroke="{primary}" stroke-width="1.8" stroke-linecap="round"/><circle cx="12" cy="12" r="6.8" fill="none" stroke="{primary}" stroke-width="1.4" stroke-dasharray="3 2.5"/>',
    "check": '<rect x="3.5" y="3.5" width="17" height="17" rx="4" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8"/><path d="M8 12.2l2.6 2.8 5.4-5.8" fill="none" stroke="{primary}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>',
    "alert": '<path d="M12 3.5L21 19.5H3L12 3.5z" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linejoin="round"/><path d="M12 9.5v4.5" stroke="{primary}" stroke-width="2" stroke-linecap="round"/><circle cx="12" cy="16.8" r="1.1" fill="{primary}"/>',
    "search": '<circle cx="10.5" cy="10.5" r="6.5" fill="{accent}" fill-opacity="0.20" stroke="{primary}" stroke-width="1.8"/><path d="M15.4 15.4L20.5 20.5" stroke="{primary}" stroke-width="2.1" stroke-linecap="round"/>',
    "lightbulb": '<path d="M9 17.5h6M9.8 20.5h4.4M12 3.5a6 6 0 0 0-3.5 10.9c.7.5 1.1 1.2 1.2 2.1h4.6c.1-.9.5-1.6 1.2-2.1A6 6 0 0 0 12 3.5z" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "briefcase": '<rect x="3.5" y="7.5" width="17" height="12.5" rx="2.2" fill="{accent}" fill-opacity="0.20" stroke="{primary}" stroke-width="1.8"/><path d="M8.5 7.5V5.5A1.5 1.5 0 0 1 10 4h4a1.5 1.5 0 0 1 1.5 1.5v2M3.5 13h17" fill="none" stroke="{primary}" stroke-width="1.8"/>',
    "scale": '<path d="M12 4v16M6 20h12M5 7h14" stroke="{primary}" stroke-width="1.8" stroke-linecap="round"/><path d="M5 7l-2.5 6h5L5 7zM19 7l-2.5 6h5L19 7z" fill="{accent}" fill-opacity="0.25" stroke="{primary}" stroke-width="1.6" stroke-linejoin="round"/>',
    "cycle": '<path d="M19 8A7.5 7.5 0 0 0 6.2 6.5M5 16a7.5 7.5 0 0 0 12.8 1.5" fill="none" stroke="{primary}" stroke-width="1.9" stroke-linecap="round"/><polyline points="19 4 19 8.5 14.5 8.5" fill="none" stroke="{accent}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/><polyline points="5 20 5 15.5 9.5 15.5" fill="none" stroke="{accent}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>',
    "link": '<path d="M10 13.5a4 4 0 0 0 5.7 0l2.8-2.8a4 4 0 0 0-5.7-5.7l-1.5 1.5" fill="none" stroke="{primary}" stroke-width="1.9" stroke-linecap="round"/><path d="M14 10.5a4 4 0 0 0-5.7 0l-2.8 2.8a4 4 0 0 0 5.7 5.7l1.5-1.5" fill="none" stroke="{accent}" stroke-width="1.9" stroke-linecap="round"/>',
    "globe": '<circle cx="12" cy="12" r="9" fill="{accent}" fill-opacity="0.18" stroke="{primary}" stroke-width="1.8"/><ellipse cx="12" cy="12" rx="4.2" ry="9" fill="none" stroke="{primary}" stroke-width="1.6"/><path d="M3.5 9.5h17M3.5 14.5h17" stroke="{primary}" stroke-width="1.5"/>',
    "bolt": '<polygon points="13 2.5 4.5 13.5 11.5 13.5 10.5 21.5 19.5 10.5 12.5 10.5 13 2.5" fill="{accent}" fill-opacity="0.28" stroke="{primary}" stroke-width="1.8" stroke-linejoin="round"/>',
    "spark": '<path d="M12 3l2.2 6.2L20.5 11.5l-6.3 2.2L12 20l-2.2-6.3L3.5 11.5l6.3-2.3L12 3z" fill="{accent}" fill-opacity="0.28" stroke="{primary}" stroke-width="1.8" stroke-linejoin="round"/>',
    "sun": '<circle cx="12" cy="12" r="4.2" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M12 2.8v2.2M12 19v2.2M2.8 12h2.2M19 12h2.2M5.5 5.5l1.6 1.6M16.9 16.9l1.6 1.6M18.5 5.5l-1.6 1.6M7.1 16.9l-1.6 1.6" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "wind": '<path d="M12 11.5V21M9.5 21h5" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><circle cx="12" cy="10" r="1.6" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M12 8.4L11 2.8c2.2-.2 3 1.6 2.4 3.3zM13.4 10.8l5.2 2.4c-.7 2-2.6 2.2-3.8 1zM10.6 10.8l-5.3 2.1c.4 2.1 2.3 2.6 3.7 1.4z" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "battery": '<rect x="2.8" y="7" width="16.5" height="10" rx="2" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M21.2 10.5v3" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M6 10v4M9 10v4M12 10v4" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "plug": '<path d="M9 3v4M15 3v4" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M6.5 7h11v3.5a5.5 5.5 0 0 1-11 0z" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M12 16v5" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "home": '<path d="M3.5 11L12 4l8.5 7" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M5.5 9.5V20h13V9.5" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M10 20v-5.5h4V20" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "droplet": '<path d="M12 3c3.5 4.4 6 7.8 6 11a6 6 0 0 1-12 0c0-3.2 2.5-6.6 6-11z" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "leaf": '<path d="M5 19c-1-8 4.5-14 15-14 .5 9.5-5 15-12 14.2" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M5 19c3-4.5 6-7 10-9" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "car": '<path d="M4 16.5V13l2-4.5h12l2 4.5v3.5z" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M4 13h16" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><circle cx="7.5" cy="17" r="1.8" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><circle cx="16.5" cy="17" r="1.8" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "factory": '<path d="M3 20V10l5 3V10l5 3V6h3l1 5h3.5V20z" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M7 16.5h2M11.5 16.5h2M16 16.5h2" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "plane": '<path d="M10.5 13.5L3 11.5l1-2 7.5.5L16 4.2c.8-.9 2.6-.6 2.6.9l-2.7 6.3.6 7.8-2 .8-2.7-6.2-4 1.6.2 2.6-1.5.6-1.2-3.2-3.2-1.2.6-1.5 2.6.2z" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "cart": '<path d="M3 4h2.5l2.2 11h10.8l2-8H6.6" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><circle cx="9" cy="19" r="1.4" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><circle cx="17" cy="19" r="1.4" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "cap": '<path d="M2.5 9.5L12 5l9.5 4.5L12 14z" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M6.5 11.5v4.5c3.5 2.6 7.5 2.6 11 0v-4.5M21.5 9.5v5" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "heart": '<path d="M12 20s-7.5-4.4-7.5-10A4.2 4.2 0 0 1 12 7.6 4.2 4.2 0 0 1 19.5 10c0 5.6-7.5 10-7.5 10z" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "money": '<rect x="2.8" y="6.5" width="18.4" height="11" rx="2" fill="{accent}" fill-opacity="0.22" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><circle cx="12" cy="12" r="2.6" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M6 9.5v5M18 9.5v5" fill="none" stroke="{primary}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
}


def svg_icon(
    slide,
    name: str,
    x: float,
    y: float,
    size: Optional[float] = None,
    primary="accent1",
    accent=None,
    tier: str = "primary",
    px: int = 256,
    cache: Optional[str] = None,
):
    """Render one of 32 built-in hierarchical SVG icons tinted to the deck's palette (zero external packages).

    tier controls visual prominence so icon-rich slides stay calm and scannable:
      - 'primary':    section/hero anchor (default 0.38", full duotone fill + accent)
      - 'secondary':  process step (default 0.25", single-hue subtle tint)
      - 'supporting': inline concept bullet (default 0.18", crisp pure outline, no fill)
    """
    key = name.strip().lower()
    body = _BUILTIN_SVG_ICONS.get(key)
    if body is None:
        raise KeyError(f"Unknown built-in icon {name!r}. Available: {sorted(_BUILTIN_SVG_ICONS)}")

    tier_l = (tier or "primary").strip().lower()
    default_sizes = {"primary": 0.38, "secondary": 0.25, "supporting": 0.18}
    if size is None:
        size = default_sizes.get(tier_l, 0.34)

    p_hex = "#" + hexof(primary)
    if accent is None:
        a_hex = "#" + hexof("accent4") if tier_l == "primary" else p_hex
    else:
        a_hex = "#" + hexof(accent)

    rendered = body.format(primary=p_hex, accent=a_hex)
    if tier_l == "secondary":
        # Calm single-color step icon: soften duotone fill opacity to 0.08
        rendered = re.sub(r'fill-opacity="[0-9.]+"', 'fill-opacity="0.08"', rendered)
    elif tier_l == "supporting":
        # Pure outline typographic bullet: remove tinted fills completely, keep crisp stroke
        rendered = re.sub(r'fill-opacity="[0-9.]+"', 'fill-opacity="0"', rendered)
        rendered = rendered.replace(f'fill="{a_hex}"', 'fill="none"')
        rendered = re.sub(r'stroke-width="[0-9.]+"', 'stroke-width="1.65"', rendered)

    svg_text = (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="{px}" height="{px}">'
        + rendered
        + "</svg>"
    )
    cache_dir = cache or os.path.join(tempfile.gettempdir(), "pptx_svg_icons_v21")
    os.makedirs(cache_dir, exist_ok=True)
    digest = hashlib.md5(f"{key}_{tier_l}_{p_hex}_{a_hex}_{px}".encode()).hexdigest()[:10]
    out_png = os.path.join(cache_dir, f"ico_{key}_{tier_l}_{digest}.png")
    if not os.path.exists(out_png):
        _svg_to_png(svg_text, out_png, px=px)
    return slide.shapes.add_picture(out_png, Inches(x), Inches(y), Inches(size), Inches(size))


# ---------------------------------------------------------------- Behance-grade graphic helpers (v4)
def aurora_glow(slide, cx: float, cy: float, r: float, color="accent1", alpha: int = 24):
    """Soft atmospheric radial studio bloom for Dark Luminous Glass & modern editorial canvases
    (3-stop radial falloff to 0% before the edge so no circular rim is ever visible)."""
    sp = shape(slide, MSO_SHAPE.OVAL, cx - r, cy - r, r * 2, r * 2, f=None, ln=None)
    spPr = sp._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
        el = spPr.find(qn(tag))
        if el is not None:
            spPr.remove(el)
    gf = etree.SubElement(spPr, qn("a:gradFill"))
    gs = etree.SubElement(gf, qn("a:gsLst"))
    for pos, a_val in ((0, alpha), (42000, max(1, int(alpha * 0.38))), (78000, 0), (100000, 0)):
        st = etree.SubElement(gs, qn("a:gs"), pos=str(pos))
        clr(st, (color, None, None, a_val))
    p = etree.SubElement(gf, qn("a:path"), path="circle")
    etree.SubElement(p, qn("a:fillToRect"), l="50000", t="50000", r="50000", b="50000")
    _reorder_spPr(spPr)
    return sp


def radial_pin(
    slide,
    x_anchor: float,
    y_anchor: float,
    x_end: float,
    y_end: float,
    color="accent2",
    dot_r: float = 0.065,
    halo_r: float = 0.14,
    lw: float = 1.0,
):
    """Crisp glowing anchor dot + clean elbow/radial hairline pin for centered hero object hubs (STRINGR style)."""
    # Soft translucent halo + crisp solid center dot
    shape(
        slide, MSO_SHAPE.OVAL,
        x_anchor - halo_r, y_anchor - halo_r, halo_r * 2, halo_r * 2,
        f=(color, None, None, 22), ln=None,
    )
    shape(
        slide, MSO_SHAPE.OVAL,
        x_anchor - dot_r, y_anchor - dot_r, dot_r * 2, dot_r * 2,
        f=color, ln=None,
    )
    # Clean 1-bend elbow connector when anchor and end differ in y; straight line if level
    if abs(y_anchor - y_end) > 0.08:
        mid_x = x_anchor + (x_end - x_anchor) * 0.42
        pts = [(x_anchor, y_anchor), (mid_x, y_end), (x_end, y_end)]
    else:
        pts = [(x_anchor, y_anchor), (x_end, y_end)]
    return freeform(slide, pts, f=None, ln=(color, None, None, 65), lw=lw, closed=False)


def _pill_ink(col) -> str:
    """Text colour that stays readable on a bar: dark ink on pale or bright hex fills, white otherwise."""
    if isinstance(col, str) and re.fullmatch(r"#?[0-9A-Fa-f]{6}", col):
        hx = col.lstrip("#")
        lin = [(v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4)
               for v in (int(hx[i:i + 2], 16) / 255 for i in (0, 2, 4))]
        if 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2] > 0.3:
            return "dk1"
    return "lt1"


def gantt_pills(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    columns: Sequence[str],
    tasks: Sequence[Tuple[str, float, float, object]],
    font: Optional[str] = None,
    mono_font: Optional[str] = None,
    dark: bool = False,
):
    """Stepped horizontal Gantt / roadmap pill bars across time columns (replacing plain schedule bullets).

    tasks: sequence of (label, start_frac 0..1, end_frac 0..1, fill_color)
    """
    n_cols = max(len(columns), 1)
    hdr_h = 0.28
    col_w = w / n_cols
    hdr_fg = ("lt1", None, None, 60) if dark else "accent5"
    grid_c = ("lt1", None, None, 12) if dark else ("accent5", 18, 82)
    for ci, cname in enumerate(columns):
        cx = x + ci * col_w
        if ci > 0:
            freeform(slide, [(cx, y + hdr_h), (cx, y + h)], f=None, ln=grid_c, lw=0.6, closed=False, dash="dot")
        tf = textbox(slide, cx + 0.02, y, col_w - 0.04, hdr_h, anchor=MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run(p, str(cname), hdr_fg, bold=True, size=8.8, font=mono_font or font)
    freeform(slide, [(x, y + hdr_h), (x + w, y + hdr_h)], f=None, ln=grid_c, lw=0.65, closed=False)

    n_tasks = max(len(tasks), 1)
    row_h = (h - hdr_h - 0.08) / n_tasks
    bar_h = min(row_h * 0.56, 0.34)
    for ri, (label, s_f, e_f, col) in enumerate(tasks):
        ry = y + hdr_h + 0.06 + ri * row_h
        bx = x + max(0.0, min(1.0, s_f)) * w
        bw = max(0.45, (max(0.0, min(1.0, e_f)) - max(0.0, min(1.0, s_f))) * w)
        bar = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, bx, ry + (row_h - bar_h) / 2, bw, bar_h, f=col, ln=None)
        bar.adjustments[0] = 0.5
        bar.name = f"Infographic_gantt_{ri + 1}"          # qa_check counts the Gantt as the slide's visual
        need = len(str(label)) * 9.2 * 0.56 / 72 + 0.12          # rough single-line width at 9.2 pt
        by_ = ry + (row_h - bar_h) / 2
        if need <= bw - 0.20:                                      # fits: label inside the pill
            tf_b = textbox(slide, bx + 0.10, by_, bw - 0.20, bar_h, anchor=MSO_ANCHOR.MIDDLE)
            p_b = tf_b.paragraphs[0]
            p_b.alignment = PP_ALIGN.LEFT
            run(p_b, str(label), _pill_ink(col), bold=True, size=9.2, font=font)
        else:                                                      # short task: label beside the pill
            outside = "lt1" if dark else "dk1"
            if bx + bw + 0.08 + need <= x + w:
                tf_b = textbox(slide, bx + bw + 0.08, by_, need + 0.1, bar_h, anchor=MSO_ANCHOR.MIDDLE)
                align = PP_ALIGN.LEFT
            else:
                tf_b = textbox(slide, bx - 0.08 - need - 0.1, by_, need + 0.1, bar_h, anchor=MSO_ANCHOR.MIDDLE)
                align = PP_ALIGN.RIGHT
            tf_b.word_wrap = False
            p_b = tf_b.paragraphs[0]
            p_b.alignment = align
            run(p_b, str(label), outside, bold=True, size=9.2, font=font)


def threshold_bars(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    items: Sequence[Tuple[str, str, float, float, object]],
    font: Optional[str] = None,
    mono_font: Optional[str] = None,
    dark: bool = False,
):
    """Visual horizontal target-vs-actual spec bars (replacing plain threshold bullet lists).

    items: sequence of (metric_label, value_text, actual_frac 0..1, target_frac 0..1, fill_color)
    """
    n = max(len(items), 1)
    row_h = h / n
    lbl_c = "lt1" if dark else "dk1"
    val_c = ("lt1", None, None, 80) if dark else "accent5"
    track_c = ("lt1", None, None, 14) if dark else "lt2"
    tick_c = "lt1" if dark else "dk1"
    for i, (mlbl, vtxt, act_f, tgt_f, col) in enumerate(items):
        ry = y + i * row_h
        tf_l = textbox(slide, x, ry, w * 0.62, 0.24)
        run(tf_l.paragraphs[0], mlbl, lbl_c, bold=True, size=9.8, font=font)
        tf_v = textbox(slide, x + w * 0.58, ry, w * 0.42, 0.24)
        pv = tf_v.paragraphs[0]
        pv.alignment = PP_ALIGN.RIGHT
        run(pv, vtxt, val_c, bold=True, size=9.5, font=mono_font or font)
        bar_y = ry + 0.28
        bar_h = 0.11
        trk = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, bar_y, w, bar_h, f=track_c, ln=None)
        trk.adjustments[0] = 0.5
        fw = max(0.18, min(1.0, max(0.0, act_f)) * w)
        fl = shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, bar_y, fw, bar_h, f=col, ln=None)
        fl.adjustments[0] = 0.5
        # Crisp target threshold tick mark across the bar
        tx = x + min(0.98, max(0.02, tgt_f)) * w
        freeform(slide, [(tx, bar_y - 0.04), (tx, bar_y + bar_h + 0.04)], f=None, ln=tick_c, lw=1.4, closed=False)


# Re-export modular creative infographic builders (backwards-compatible `h.<name>` API)
from infographic_helpers import (  # noqa: E402, F401
    CARD_STYLES,
    designed_components,
    designed_layers,
    designed_matrix,
    designed_steps,
    designed_timeline,
    glass_bubbles,
    harvey_ball,
    leaf_swot,
    particle_funnel,
    pick_card_style,
    sine_wave_journey,
    styled_container,
    tornado_bars,
)
