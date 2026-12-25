#!/usr/bin/env python3
"""Reusable Pro-Craft v4 creative infographic builders (re-exported via pptx_helpers.py).

Every helper inherits the active deck's OOXML theme colors (zero hardcoded clipart palettes),
sets accessibility descriptions cleanly, and returns anchor coordinates in inches so slide
text stays 100% native and human-editable in PowerPoint.
"""
from __future__ import annotations

import hashlib
import math
import os
import random
import tempfile
from typing import Dict, List, Optional, Sequence, Tuple

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches

import pptx_helpers as h


def _svg_cache_dir(cache: Optional[str] = None) -> str:
    d = cache or os.path.join(tempfile.gettempdir(), "corp_infographic_svg_cache")
    os.makedirs(d, exist_ok=True)
    return d


def _render_inline_svg(slide, svg_text: str, x: float, y: float, w: float, height: float,
                       tag: str, px: int = 1200, alt_text: Optional[str] = None, cache: Optional[str] = None):
    cdir = _svg_cache_dir(cache)
    digest = hashlib.sha256(f"{px}:{svg_text}".encode("utf-8")).hexdigest()[:16]
    out_png = os.path.join(cdir, f"{tag}_{digest}.png")
    if not os.path.exists(out_png):
        h._svg_to_png(svg_text, out_png, px=px)
    pic = slide.shapes.add_picture(out_png, Inches(x), Inches(y), Inches(w), Inches(height))
    if alt_text is not None:
        h.describe_shape(pic, alt_text)
    return pic


# ---------------------------------------------------------------- 1. Harvey Ball
def harvey_ball(
    slide, x: float, y: float, size: float = 0.28, fraction: float = 0.75,
    fill_c="accent1", ring_c="dk2", bg_c=None, stroke_w: float = 2.2,
    px: int = 192, cache: Optional[str] = None, alt_text: Optional[str] = None,
):
    """Render a razor-sharp fractional Harvey-ball scoring circle (fraction in 0.0..1.0)."""
    frac = max(0.0, min(1.0, float(fraction)))
    fc = "#" + h.hexof(fill_c)
    rc = "#" + h.hexof(ring_c)
    bc = ("#" + h.hexof(bg_c)) if bg_c else "none"
    cx = cy = 50.0
    r = 42.0
    wedge = ""
    if frac >= 0.999:
        wedge = f'<circle cx="{cx}" cy="{cy}" r="{r - stroke_w * 0.5:.2f}" fill="{fc}"/>'
    elif frac > 0.001:
        ang = frac * 2.0 * math.pi - math.pi / 2.0
        ex = cx + (r - stroke_w * 0.5) * math.cos(ang)
        ey = cy + (r - stroke_w * 0.5) * math.sin(ang)
        large = 1 if frac > 0.5 else 0
        rr = r - stroke_w * 0.5
        wedge = (
            f'<path d="M {cx:.2f} {cy:.2f} L {cx:.2f} {cy - rr:.2f} '
            f'A {rr:.2f} {rr:.2f} 0 {large} 1 {ex:.2f} {ey:.2f} Z" fill="{fc}"/>'
        )
    svg = (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">'
        f'<circle cx="{cx}" cy="{cy}" r="{r}" fill="{bc}" stroke="{rc}" stroke-width="{stroke_w * 2.1:.2f}"/>'
        f'{wedge}'
        '</svg>'
    )
    desc = alt_text if alt_text is not None else f"Score indicator {int(round(frac * 100))} percent."
    return _render_inline_svg(slide, svg, x, y, size, size, "harvey", px=px, alt_text=desc, cache=cache)


# ---------------------------------------------------------------- 2. Horizontal Particle Funnel
def particle_funnel(
    slide, x: float, y: float, w: float, height: float,
    counts: Sequence[int],
    colors: Optional[Sequence] = None,
    dark: bool = False,
    max_dots: int = 120,
    px: int = 1800,
    cache: Optional[str] = None,
    alt_text: Optional[str] = None,
) -> List[Tuple[float, float]]:
    """Render a Horizontal Dot-Density Particle Funnel (exact dot counts per stage inside a
    smooth tapering translucent flow envelope).

    Returns list of `(col_center_x, col_width)` in slide inches so editable headers & captions
    align cleanly above and below each stage.
    """
    n = len(counts)
    if n < 2:
        return []
    vw = 1200.0
    vh = max(180.0, round(vw * (height / max(w, 0.1)), 1))
    col_w_svg = vw / n

    if colors and len(colors) >= n:
        hex_cols = ["#" + h.hexof(c) for c in colors[:n]]
    else:
        base_c = "#" + h.hexof("accent5" if not dark else "lt2")
        mid_c = "#" + h.hexof("accent2")
        end_c = "#" + h.hexof("accent1")
        hex_cols = [base_c if i < max(1, n - 2) else (mid_c if i < n - 1 else end_c) for i in range(n)]

    # Envelope half-height per stage smoothly tapering with count ratio
    c_max = max(max(counts), 1)
    pad_y = vh * 0.08
    max_hh = (vh / 2.0) - pad_y
    min_hh = max(18.0, vh * 0.11)
    hh_list = []
    for idx, cnt in enumerate(counts):
        ratio = math.sqrt(max(cnt, 1) / c_max)
        # Ensure gentle visual taper even when ratios drop sharply
        taper = max(ratio, 0.16 + 0.65 * (1.0 - idx / max(n - 1, 1)) ** 1.6)
        hh = min_hh + (max_hh - min_hh) * min(1.0, taper)
        hh_list.append(hh)

    cy = vh / 2.0
    # Build smooth cubic-Bezier upper & lower funnel boundary
    top_pts = [(0.0, cy - hh_list[0])] + [((i + 0.5) * col_w_svg, cy - hh_list[i]) for i in range(n)] + [(vw, cy - hh_list[-1] * 0.72)]
    bot_pts = [(vw, cy + hh_list[-1] * 0.72)] + [((i + 0.5) * col_w_svg, cy + hh_list[i]) for i in range(n - 1, -1, -1)] + [(0.0, cy + hh_list[0])]

    def _smooth_path(pts):
        d = [f"M {pts[0][0]:.1f} {pts[0][1]:.1f}"]
        for i in range(len(pts) - 1):
            x0, y0 = pts[i]
            x1, y1 = pts[i + 1]
            mx = (x0 + x1) / 2.0
            d.append(f"C {mx:.1f} {y0:.1f} {mx:.1f} {y1:.1f} {x1:.1f} {y1:.1f}")
        return " ".join(d)

    top_d = _smooth_path(top_pts)
    bot_d = _smooth_path(bot_pts)
    closed_d = top_d + f" L {bot_pts[0][0]:.1f} {bot_pts[0][1]:.1f} " + bot_d[2:] + " Z"

    # Gradient stops for subtle flow envelope
    c_start = hex_cols[0]
    c_mid = hex_cols[n // 2]
    c_end = hex_cols[-1]
    env_op = "0.22" if dark else "0.14"
    stroke_op = "0.45" if dark else "0.38"
    div_hex = "#FFFFFF" if dark else "#94A3B8"
    div_op = "0.18" if dark else "0.35"

    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {vw:.0f} {vh:.0f}">',
        '<defs>',
        f'<linearGradient id="pf_env" x1="0%" y1="0%" x2="100%" y2="0%">'
        f'<stop offset="0%" stop-color="{c_start}" stop-opacity="{env_op}"/>'
        f'<stop offset="55%" stop-color="{c_mid}" stop-opacity="{env_op}"/>'
        f'<stop offset="100%" stop-color="{c_end}" stop-opacity="0.28"/>'
        '</linearGradient>',
        f'<linearGradient id="pf_ln" x1="0%" y1="0%" x2="100%" y2="0%">'
        f'<stop offset="0%" stop-color="{c_start}" stop-opacity="{stroke_op}"/>'
        f'<stop offset="60%" stop-color="{c_mid}" stop-opacity="{stroke_op}"/>'
        f'<stop offset="100%" stop-color="{c_end}" stop-opacity="0.85"/>'
        '</linearGradient>',
        f'<radialGradient id="pf_glow" cx="50%" cy="50%" r="50%">'
        f'<stop offset="0%" stop-color="{c_end}" stop-opacity="0.55"/>'
        f'<stop offset="100%" stop-color="{c_end}" stop-opacity="0"/>'
        '</radialGradient>',
        '</defs>',
        f'<path d="{closed_d}" fill="url(#pf_env)"/>',
        f'<path d="{top_d}" fill="none" stroke="url(#pf_ln)" stroke-width="2.0"/>',
        f'<path d="{bot_d}" fill="none" stroke="url(#pf_ln)" stroke-width="2.0"/>',
    ]

    # Dashed stage separators + subtle directional chevrons
    for i in range(1, n):
        sx = i * col_w_svg
        parts.append(f'<line x1="{sx:.1f}" y1="6" x2="{sx:.1f}" y2="{vh - 6:.1f}" stroke="{div_hex}" stroke-opacity="{div_op}" stroke-width="1.3" stroke-dasharray="4 5"/>')
        parts.append(f'<path d="M {sx - 5:.1f} {cy - 7:.1f} L {sx + 2:.1f} {cy:.1f} L {sx - 5:.1f} {cy + 7:.1f}" fill="none" stroke="{div_hex}" stroke-opacity="0.6" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>')

    # Deterministic centered dot grids per stage
    for i, raw_cnt in enumerate(counts):
        cnt = max(1, min(int(raw_cnt), max_dots))
        cx_col = (i + 0.5) * col_w_svg
        avail_w = col_w_svg * 0.70
        avail_h = hh_list[i] * 1.56
        col_c = hex_cols[i]

        if cnt == 1:
            rr = min(14.0, avail_h * 0.34)
            parts.append(f'<circle cx="{cx_col:.1f}" cy="{cy:.1f}" r="{rr * 2.5:.1f}" fill="url(#pf_glow)"/>')
            parts.append(f'<circle cx="{cx_col:.1f}" cy="{cy:.1f}" r="{rr * 1.55:.1f}" fill="none" stroke="{col_c}" stroke-opacity="0.45" stroke-width="1.4" stroke-dasharray="3 3"/>')
            parts.append(f'<circle cx="{cx_col:.1f}" cy="{cy:.1f}" r="{rr:.1f}" fill="{col_c}"/>')
            continue

        # Choose clean balanced rows × cols grid matching box aspect
        aspect = avail_w / max(avail_h, 1.0)
        best_cols = max(1, int(round(math.sqrt(cnt * aspect))))
        best_rows = max(1, math.ceil(cnt / best_cols))
        step_x = avail_w / max(best_cols, 1)
        step_y = avail_h / max(best_rows, 1)
        step = min(step_x, step_y)
        dot_r = max(2.8, min(step * 0.32, 11.0 if cnt <= 6 else 7.2))

        placed = 0
        total_h = (best_rows - 1) * step
        y0 = cy - total_h / 2.0
        for r_idx in range(best_rows):
            rem = cnt - placed
            row_n = min(best_cols, rem)
            if row_n <= 0:
                break
            row_w = (row_n - 1) * step
            x0 = cx_col - row_w / 2.0
            for c_idx in range(row_n):
                dx = x0 + c_idx * step
                dy = y0 + r_idx * step
                op = "0.92" if cnt <= 16 else ("0.82" if (r_idx + c_idx) % 2 == 0 else "0.62")
                if cnt <= 6:
                    parts.append(f'<circle cx="{dx:.1f}" cy="{dy:.1f}" r="{dot_r * 1.32:.1f}" fill="{col_c}" fill-opacity="0.22"/>')
                parts.append(f'<circle cx="{dx:.1f}" cy="{dy:.1f}" r="{dot_r:.1f}" fill="{col_c}" fill-opacity="{op}"/>')
                placed += 1

    parts.append("</svg>")
    svg_text = "".join(parts)
    desc = alt_text or f"Horizontal dot-density funnel showing progression across {n} stages: {' to '.join(str(c) for c in counts)}."
    _render_inline_svg(slide, svg_text, x, y, w, height, "pfunnel", px=px, alt_text=desc, cache=cache)

    col_w_in = w / n
    return [(x + (i + 0.5) * col_w_in, col_w_in) for i in range(n)]


# ---------------------------------------------------------------- 3. 4-Petal Leaf Pinwheel SWOT
def _rounded_quad_pts(x: float, y: float, w: float, height: float,
                      r_tl: float, r_tr: float, r_br: float, r_bl: float, seg: int = 10) -> List[Tuple[float, float]]:
    """Build smooth closed polygon points for a rectangle with per-corner radii."""
    pts: List[Tuple[float, float]] = []
    corners = [
        (x + w - r_tr, y + r_tr, r_tr, -math.pi / 2, 0.0),
        (x + w - r_br, y + height - r_br, r_br, 0.0, math.pi / 2),
        (x + r_bl, y + height - r_bl, r_bl, math.pi / 2, math.pi),
        (x + r_tl, y + r_tl, r_tl, math.pi, 1.5 * math.pi),
    ]
    for ccx, ccy, rr, a0, a1 in corners:
        if rr <= 0.005:
            pts.append((ccx, ccy))
        else:
            for k in range(seg + 1):
                a = a0 + (a1 - a0) * (k / seg)
                pts.append((ccx + rr * math.cos(a), ccy + rr * math.sin(a)))
    return pts


def leaf_swot(
    slide, cx: float, cy: float, size: float = 3.70,
    labels: Sequence[Tuple[str, str]] = (("S", "STRENGTHS"), ("O", "OPPORTUNITIES"), ("W", "WEAKNESSES"), ("T", "THREATS")),
    colors: Sequence = ("accent2", "accent1", "dk2", "dk1"),
    hub_title: str = "SWOT",
    hub_sub: str = "",
    dark: bool = False,
    font_heavy: Optional[str] = None,
    font_mono: Optional[str] = None,
) -> Dict[str, Tuple[float, float]]:
    """Render a 4-Petal Asymmetric Leaf Pinwheel (3 rounded corners + 1 sharp inner corner per petal)
    orbiting a floating center hub medallion.

    `labels` order: `[top-left, top-right, bottom-left, bottom-right]`, each `(big_letter, short_name)`.
    Returns outer anchor points `{'tl': (x, y), 'tr': (x, y), 'bl': (x, y), 'br': (x, y)}` for leaders.
    """
    gap = size * 0.045
    pw = (size - gap) / 2.0
    ph = pw
    r_big = pw * 0.28
    r_in = pw * 0.05

    specs = [
        ("tl", cx - gap / 2 - pw, cy - gap / 2 - ph, r_big, r_big, r_in, r_big),
        ("tr", cx + gap / 2,      cy - gap / 2 - ph, r_big, r_big, r_big, r_in),
        ("bl", cx - gap / 2 - pw, cy + gap / 2,      r_big, r_in,  r_big, r_big),
        ("br", cx + gap / 2,      cy + gap / 2,      r_in,  r_big, r_big, r_big),
    ]
    anchors: Dict[str, Tuple[float, float]] = {}

    for idx, (key, px0, py0, rtl, rtr, rbr, rbl) in enumerate(specs):
        pts = _rounded_quad_pts(px0, py0, pw, ph, rtl, rtr, rbr, rbl, seg=12)
        col = colors[idx % len(colors)]
        sp = h.freeform(slide, pts, f=col, ln=None, closed=True)
        h.shadow(sp, blur=14, dist=4, alpha=16, color="dk1")

        big_ch, sub_lbl = labels[idx] if idx < len(labels) else ("", "")
        # Nudge text slightly away from center hub so hub never overlaps it
        nx = -0.10 if "l" in key else 0.10
        ny = -0.10 if "t" in key else 0.10
        tf = h.textbox(slide, px0 + 0.10 + nx, py0 + 0.18 + ny, pw - 0.20, ph - 0.36, anchor=MSO_ANCHOR.MIDDLE)
        p0 = tf.paragraphs[0]
        p0.alignment = PP_ALIGN.CENTER
        h.run(p0, big_ch, "lt1", bold=True, size=34.0, font=font_heavy)
        if sub_lbl:
            p1 = tf.add_paragraph()
            p1.alignment = PP_ALIGN.CENTER
            h.para_spacing(p1, before_pt=2)
            h.run(p1, sub_lbl, ("lt1", None, None, 86), bold=True, size=9.5, font=font_mono)

        ax = px0 if "l" in key else (px0 + pw)
        ay = py0 + ph * 0.45 if "t" in key else (py0 + ph * 0.55)
        anchors[key] = (ax, ay)

    # Center floating hub medallion
    hr = size * 0.175
    hub_fill = "dk1" if dark else "lt1"
    hub_fg = "lt1" if dark else "dk1"
    hub = h.shape(slide, MSO_SHAPE.OVAL, cx - hr, cy - hr, hr * 2, hr * 2,
                  f=hub_fill, ln=("accent1", None, None, 35) if dark else ("tx1", 10, 90), lw=1.0)
    h.shadow(hub, blur=16, dist=4, alpha=20, color="dk1")
    tf_h = h.textbox(slide, cx - hr * 0.85, cy - hr * 0.65, hr * 1.70, hr * 1.30, anchor=MSO_ANCHOR.MIDDLE)
    ph0 = tf_h.paragraphs[0]
    ph0.alignment = PP_ALIGN.CENTER
    h.run(ph0, hub_title, hub_fg, bold=True, size=14.0, font=font_heavy)
    if hub_sub:
        ph1 = tf_h.add_paragraph()
        ph1.alignment = PP_ALIGN.CENTER
        h.para_spacing(ph1, before_pt=2)
        h.run(ph1, hub_sub, "accent1", bold=True, size=9.5, font=font_mono)

    return anchors


# ---------------------------------------------------------------- 4. Luminous S-Curve Sine-Wave Journey
def sine_wave_journey(
    slide, x: float, y: float, w: float, height: float,
    n_nodes: int = 4,
    start_c="accent2", end_c="accent1",
    dark: bool = True,
    px: int = 1800,
    cache: Optional[str] = None,
    alt_text: Optional[str] = None,
) -> List[Tuple[float, float, bool]]:
    """Render a smooth luminous S-curve sine-wave ribbon spanning `n_nodes` alternating
    crest/trough milestone nodes with dashed centerline and glowing node rings.

    Returns list of `(node_x_in, node_y_in, is_top_crest)` in slide inches.
    """
    n = max(3, min(6, int(n_nodes)))
    vw = 1200.0
    vh = max(140.0, round(vw * (height / max(w, 0.1)), 1))
    cy = vh / 2.0
    amp = vh * 0.28
    x_pad = vw * 0.04
    span_w = vw - 2 * x_pad

    c0 = "#" + h.hexof(start_c)
    c1 = "#" + h.hexof(end_c)
    bg_core = "#" + h.hexof("dk1" if dark else "lt1")
    dash_c = "#FFFFFF" if dark else "#1E293B"

    # Sample smooth cosine wave so nodes land cleanly at alternating crests/troughs
    # Phase: node i sits at t_i = (i + 0.5) / n; crest for even i (top), trough for odd i (bottom)
    def wave_y(t: float) -> float:
        # Half-periods: n half-cycles across [0, 1] -> peak at (i+0.5)/n
        return cy - amp * math.sin(t * n * math.pi)

    samples = 160
    pts = [(x_pad + span_w * (k / samples), wave_y(k / samples)) for k in range(samples + 1)]
    d_str = "M " + " L ".join(f"{px_:.1f} {py_:.1f}" for px_, py_ in pts)

    # Arrowhead at end
    ex, ey = pts[-1]
    px_prev, py_prev = pts[-3]
    ang = math.atan2(ey - py_prev, ex - px_prev)
    al = 14.0
    ax1 = ex - al * math.cos(ang - 0.52)
    ay1 = ey - al * math.sin(ang - 0.52)
    ax2 = ex - al * math.cos(ang + 0.52)
    ay2 = ey - al * math.sin(ang + 0.52)

    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {vw:.0f} {vh:.0f}">',
        '<defs>',
        f'<linearGradient id="sw_g" x1="0%" y1="0%" x2="100%" y2="0%">'
        f'<stop offset="0%" stop-color="{c0}"/>'
        f'<stop offset="100%" stop-color="{c1}"/>'
        '</linearGradient>',
        '<filter id="sw_glow" x="-10%" y="-40%" width="120%" height="180%">'
        '<feGaussianBlur stdDeviation="6" result="b"/>'
        '<feMerge><feMergeNode in="b"/><feMergeNode in="SourceGraphic"/></feMerge>'
        '</filter>',
        '</defs>',
        f'<line x1="{x_pad:.1f}" y1="{cy:.1f}" x2="{vw - x_pad:.1f}" y2="{cy:.1f}" stroke="{dash_c}" stroke-opacity="0.16" stroke-width="1.2" stroke-dasharray="4 6"/>',
        f'<path d="{d_str}" fill="none" stroke="url(#sw_g)" stroke-width="11" stroke-linecap="round" filter="url(#sw_glow)" stroke-opacity="0.92"/>',
        f'<path d="{d_str}" fill="none" stroke="{dash_c}" stroke-opacity="0.34" stroke-width="1.5" stroke-dasharray="6 7"/>',
        f'<path d="M {ax1:.1f} {ay1:.1f} L {ex:.1f} {ey:.1f} L {ax2:.1f} {ay2:.1f}" fill="none" stroke="{c1}" stroke-width="4.2" stroke-linecap="round" stroke-linejoin="round"/>',
    ]

    node_coords_in: List[Tuple[float, float, bool]] = []
    for i in range(n):
        t = (i + 0.5) / n
        nx = x_pad + span_w * t
        ny = wave_y(t)
        is_top = (i % 2 == 0)
        nc = c0 if i < (n // 2) else c1
        parts.append(f'<circle cx="{nx:.1f}" cy="{ny:.1f}" r="22" fill="{nc}" fill-opacity="0.24"/>')
        parts.append(f'<circle cx="{nx:.1f}" cy="{ny:.1f}" r="14.5" fill="{bg_core}" stroke="{nc}" stroke-width="4.2"/>')
        parts.append(f'<circle cx="{nx:.1f}" cy="{ny:.1f}" r="5.5" fill="{nc}"/>')
        node_coords_in.append((x + w * (nx / vw), y + height * (ny / vh), is_top))

    parts.append("</svg>")
    desc = alt_text or f"Luminous S-curve journey timeline spanning {n} alternating phases."
    _render_inline_svg(slide, "".join(parts), x, y, w, height, "sinewave", px=px, alt_text=desc, cache=cache)
    return node_coords_in


# ---------------------------------------------------------------- 5. Mirror Tornado Comparison Bars
def tornado_bars(
    slide, x: float, y: float, w: float, height: float,
    items: Sequence[Tuple[str, float, float, str, str]],
    left_label: str = "Option A",
    right_label: str = "Option B",
    left_c="accent2",
    right_c="accent1",
    dark: bool = False,
    font: Optional[str] = None,
    mono_font: Optional[str] = None,
):
    """Render a native Mirror Diverging Tornado Comparison Chart.

    `items`: list of `(criterion, left_val, right_val, left_text, right_text)`.
    """
    n = len(items)
    if n == 0:
        return []
    created = []
    center_w = min(2.40, w * 0.26)
    side_w = (w - center_w - 0.36) / 2.0
    val_w = 0.72
    bar_max = max(side_w - val_w - 0.12, 0.5)
    cx_left_edge = x + side_w + 0.18
    cx_right_edge = cx_left_edge + center_w

    fg_main = "lt1" if dark else "dk1"
    fg_sub = ("lt1", None, None, 70) if dark else "accent5"
    track_c = ("lt1", None, None, 10) if dark else ("tx1", 8, 92)

    # Top column headers
    hdr_h = 0.36
    tf_lh = h.textbox(slide, x, y, side_w, hdr_h, anchor=MSO_ANCHOR.MIDDLE)
    p_lh = tf_lh.paragraphs[0]
    p_lh.alignment = PP_ALIGN.RIGHT
    h.run(p_lh, left_label, left_c, bold=True, size=12.0, font=font)

    tf_rh = h.textbox(slide, cx_right_edge + 0.18, y, side_w, hdr_h, anchor=MSO_ANCHOR.MIDDLE)
    p_rh = tf_rh.paragraphs[0]
    p_rh.alignment = PP_ALIGN.LEFT
    h.run(p_rh, right_label, right_c, bold=True, size=12.0, font=font)

    max_v = max((max(abs(lv), abs(rv)) for _, lv, rv, _, _ in items), default=1.0) or 1.0
    row_h = (height - hdr_h - 0.12) / n
    bar_h = min(0.32, row_h * 0.52)

    for i, (crit, lv, rv, ltxt, rtxt) in enumerate(items):
        ry = y + hdr_h + 0.08 + i * row_h
        by = ry + (row_h - bar_h) / 2.0

        # Center criterion label
        tf_c = h.textbox(slide, cx_left_edge, ry, center_w, row_h, anchor=MSO_ANCHOR.MIDDLE)
        pc = tf_c.paragraphs[0]
        pc.alignment = PP_ALIGN.CENTER
        h.run(pc, crit, fg_main, bold=True, size=11.0, font=font)

        # Left track + bar (grows leftward from center)
        lw_bar = max(0.18, bar_max * (abs(lv) / max_v))
        created.append(h.shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx_left_edge - 0.18 - bar_max, by, bar_max, bar_h, f=track_c, ln=None, radius=0.5))
        created.append(h.shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx_left_edge - 0.18 - lw_bar, by, lw_bar, bar_h, f=left_c, ln=None, radius=0.5))
        tf_lv = h.textbox(slide, x, ry, val_w, row_h, anchor=MSO_ANCHOR.MIDDLE)
        plv = tf_lv.paragraphs[0]
        plv.alignment = PP_ALIGN.RIGHT
        h.run(plv, ltxt, fg_sub, bold=True, size=10.5, font=mono_font or font)

        # Right track + bar (grows rightward from center)
        rw_bar = max(0.18, bar_max * (abs(rv) / max_v))
        created.append(h.shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx_right_edge + 0.18, by, bar_max, bar_h, f=track_c, ln=None, radius=0.5))
        created.append(h.shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx_right_edge + 0.18, by, rw_bar, bar_h, f=right_c, ln=None, radius=0.5))
        tf_rv = h.textbox(slide, cx_right_edge + 0.18 + bar_max + 0.08, ry, val_w, row_h, anchor=MSO_ANCHOR.MIDDLE)
        prv = tf_rv.paragraphs[0]
        prv.alignment = PP_ALIGN.LEFT
        h.run(prv, rtxt, fg_main, bold=True, size=10.5, font=mono_font or font)

    return created


# ---------------------------------------------------------------- 6. Frosted Glass KPI Bubbles
def glass_bubbles(
    slide,
    bubbles: Sequence[Tuple[float, float, float, str, str, bool]],
    dark: bool = True,
    accent_c="accent1",
    font_heavy: Optional[str] = None,
    font_reg: Optional[str] = None,
):
    """Render proportional frosted/smoked glass KPI bubbles (`DV-03`).

    `bubbles`: list of `(cx, cy, radius_in, big_value, short_label, is_accent)`.
    """
    created = []
    for cx, cy, r, val, lbl, is_acc in bubbles:
        fill_spec = ("dk1", None, None, 78) if dark else ("lt1", None, None, 88)
        rim_spec = (accent_c, None, None, 68) if is_acc else (("lt1", None, None, 40) if dark else ("tx1", 15, 85, 55))
        bub = h.shape(slide, MSO_SHAPE.OVAL, cx - r, cy - r, r * 2, r * 2,
                      f=fill_spec, ln=rim_spec, lw=1.35 if is_acc else 0.95)
        h.shadow(bub, blur=16, dist=4, alpha=22 if dark else 10, color="dk1")
        created.append(bub)

        val_pt = max(18.0, min(46.0, round(r * 28.0, 1)))
        val_c = accent_c if is_acc else ("lt1" if dark else "dk1")
        lbl_c = ("lt1", None, None, 80) if dark else "dk2"
        tf = h.textbox(slide, cx - r * 0.84, cy - r * 0.64, r * 1.68, r * 1.28, anchor=MSO_ANCHOR.MIDDLE)
        p0 = tf.paragraphs[0]
        p0.alignment = PP_ALIGN.CENTER
        h.run(p0, val, val_c, bold=True, size=val_pt, font=font_heavy)
        if lbl:
            p1 = tf.add_paragraph()
            p1.alignment = PP_ALIGN.CENTER
            h.para_spacing(p1, before_pt=2)
            h.line_spacing(p1, 1.15)
            h.run(p1, lbl, lbl_c, size=9.8, font=font_reg)
    return created


# ==============================================================================
# MULTI-STYLE AGENCY INFOGRAPHIC SYSTEMS (Pinterest / Behance Grade)
# Mirroring `designed_table(style=...)` across Timelines, Layers, Steps,
# Matrices, and Component Hubs.
# ==============================================================================

def _tag_infographic(created: list, kind: str, style: str) -> list:
    if created:
        try:
            created[0].name = f"Infographic_{kind}_{style}"
        except Exception:
            pass
    return created


def _mix_hex(hex_a: str, hex_b: str, t: float) -> str:
    a = hex_a.lstrip("#")
    b = hex_b.lstrip("#")
    t = max(0.0, min(1.0, t))
    ra, ga, ba = int(a[0:2], 16), int(a[2:4], 16), int(a[4:6], 16)
    rb, gb, bb = int(b[0:2], 16), int(b[2:4], 16), int(b[4:6], 16)
    return f"#{int(ra + (rb - ra)*t):02X}{int(ga + (gb - ga)*t):02X}{int(ba + (bb - ba)*t):02X}"


# ==============================================================================
# 10-ARCHETYPE VARIED CARD & CONTAINER ENGINE (70% VARIETY / 30% SUBJECT FIT)
# ==============================================================================

CARD_STYLES: Tuple[str, ...] = (
    "open_text",        # No card — open editorial type anchored by crisp hairline accent rule
    "title_pill",       # Card/pill ONLY for the title; clean open body text below
    "clean_card",       # Elevated rounded card wrapping both title and body
    "glass_card",       # Translucent frosted glassmorphism panel with luminous rim
    "dark_card",        # Inverted deep obsidian card with high-contrast accent header
    "notched_card",     # Concave inverted top-right scoop + floating circular badge
    "chamfer_card",     # 45-degree chamfered industrial/tech polygon card
    "leaf_card",        # Asymmetric organic opposite-corner leaf/petal silhouette
    "folder_tab",       # Physical paper file / tabbed folder with peeking paper sheets
    "underline_strip",  # Swiss architectural column with bold top accent bar & quiet surface
)

_SUBJECT_AFFINITY: Dict[str, Tuple[str, ...]] = {
    "tech":       ("glass_card", "chamfer_card", "notched_card", "dark_card", "open_text"),
    "ai":         ("glass_card", "notched_card", "dark_card", "chamfer_card", "open_text"),
    "cloud":      ("glass_card", "chamfer_card", "title_pill", "dark_card"),
    "fintech":    ("glass_card", "dark_card", "underline_strip", "notched_card"),
    "bio":        ("leaf_card", "glass_card", "open_text", "title_pill"),
    "health":     ("leaf_card", "clean_card", "title_pill", "open_text"),
    "sustain":    ("leaf_card", "open_text", "title_pill", "clean_card"),
    "esg":        ("leaf_card", "underline_strip", "open_text", "folder_tab"),
    "finance":    ("underline_strip", "dark_card", "folder_tab", "clean_card"),
    "governance": ("folder_tab", "underline_strip", "title_pill", "clean_card"),
    "legal":      ("folder_tab", "underline_strip", "open_text"),
    "ops":        ("folder_tab", "chamfer_card", "title_pill", "dark_card"),
    "industrial": ("chamfer_card", "dark_card", "notched_card", "open_text"),
    "energy":     ("chamfer_card", "dark_card", "glass_card", "open_text"),
    "strategy":   ("open_text", "underline_strip", "notched_card", "dark_card"),
    "brand":      ("open_text", "leaf_card", "title_pill", "glass_card"),
}


def pick_card_style(
    subject: str = "",
    dark: bool = False,
    exclude: Sequence[str] = (),
    seed: Optional[object] = None,
) -> str:
    """Select a card/container archetype using a 70% variety / 30% subject+color-fit blend.

    - Never picks a style listed in `exclude` (so consecutive slides never repeat card shapes).
    - Base uniform weight (0.70 share) keeps decks surprising and non-templated.
    - Subject + dark/light canvas affinity (0.30 share) gently biases toward fitting materials
      (e.g., glass/chamfer for dark AI/tech; leaf for bio/ESG; folder_tab for governance/ops).
    """
    excluded = set(exclude or ())
    pool = [st for st in CARD_STYLES if st not in excluded] or list(CARD_STYLES)

    subj_l = (subject or "").lower()
    favored = set()
    for kw, styles in _SUBJECT_AFFINITY.items():
        if kw in subj_l:
            favored.update(styles)
    if dark:
        favored.update(("glass_card", "open_text", "chamfer_card", "title_pill", "notched_card"))
    else:
        favored.update(("clean_card", "dark_card", "folder_tab", "underline_strip", "leaf_card", "title_pill", "open_text"))

    # 70% base uniform randomness + 30% subject/canvas affinity bonus
    weights = []
    for st in pool:
        w = 1.0
        if st in favored:
            w += 0.45
        # Keep folder_tab light-friendly unless explicitly requested
        if dark and st == "folder_tab":
            w *= 0.35
        weights.append(w)

    rng = random.Random(str(seed)) if seed is not None else random.Random()
    return rng.choices(pool, weights=weights, k=1)[0]


def styled_container(
    slide, x: float, y: float, w: float, height: float,
    title: str,
    body: str = "",
    badge: Optional[str] = None,
    style: str = "auto",
    subject: str = "",
    dark: bool = False,
    spotlight: bool = False,
    accent_c="accent1",
    font: Optional[str] = None,
    font_heavy: Optional[str] = None,
    mono_font: Optional[str] = None,
    align=PP_ALIGN.LEFT,
    exclude: Sequence[str] = (),
    seed: Optional[object] = None,
):
    """Render a single content block in any of the 10 varied card/container archetypes
    (open text, title-only pill, full card, glassmorphism, inverted dark, notched scoop,
    chamfered polygon, organic leaf, physical paper folder tab, or Swiss underline strip).

    Returns `(chosen_style, shapes_list)`.
    """
    st = pick_card_style(subject=subject, dark=dark, exclude=exclude, seed=seed) if style == "auto" else style
    if st not in CARD_STYLES:
        st = "clean_card"
    f_h = font_heavy or font
    f_m = mono_font or font
    created = []

    fg_main = "lt1" if dark else "dk1"
    fg_sub = ("lt1", None, None, 78) if dark else "dk2"
    hi_grad = [h.hexof(accent_c), _mix_hex(h.hexof(accent_c), "#000000", 0.34)]

    if st == "open_text":
        # NO card — crisp hairline top rule + open editorial typography
        rule_w = min(0.55, w * 0.25)
        rx = x if align == PP_ALIGN.LEFT else (x + w - rule_w if align == PP_ALIGN.RIGHT else x + (w - rule_w) / 2)
        created.append(h.shape(slide, MSO_SHAPE.RECTANGLE, rx, y + 0.04, rule_w, 0.04, f=accent_c, ln=None))
        tf = h.textbox(slide, x, y + 0.16, w, max(0.5, height - 0.16))
        p0 = tf.paragraphs[0]; p0.alignment = align
        if badge:
            h.run(p0, f"{badge}   ", accent_c, bold=True, size=9.8, font=f_m)
        h.run(p0, title, fg_main, bold=True, size=13.5, font=f_h)
        if body:
            p1 = tf.add_paragraph(); p1.alignment = align
            h.para_spacing(p1, before_pt=5); h.line_spacing(p1, 1.24)
            h.run(p1, body, fg_sub, size=10.5, font=font)
        return st, created

    if st == "title_pill":
        # Card ONLY for the title (sleek pill header) + clean unboxed body text underneath
        pill_h = min(0.46, height * 0.30)
        pill_bg = accent_c if spotlight else ("dk2" if dark else "dk1")
        created.append(h.pill_badge(slide, x, y, min(w, max(1.8, w * 0.88)), pill_h,
                                    f"{badge}  {title}" if badge else title,
                                    bg=pill_bg, fg="lt1", size=11.0, font=f_h, bold=True))
        if body:
            tf = h.textbox(slide, x + 0.08, y + pill_h + 0.14, w - 0.16, max(0.4, height - pill_h - 0.16))
            p0 = tf.paragraphs[0]; p0.alignment = align
            h.line_spacing(p0, 1.24)
            h.run(p0, body, fg_sub, size=10.5, font=font)
        return st, created

    if st == "folder_tab":
        # Physical paper file / tabbed folder with peeking paper sheets!
        tab_lbl = badge or title[:10]
        f_col = accent_c if spotlight else ("accent2" if not dark else "dk2")
        created.append(h.folder_card(slide, x, y, w, height, tab_label=str(tab_lbl), f=f_col, font=f_m))
        # Place title + body squarely inside the colored front pocket (below the white peeking sheets!)
        pocket_y = y + max(height * 0.38, 0.74) + 0.14
        tf = h.textbox(slide, x + 0.24, pocket_y, w - 0.48, max(0.5, (y + height) - pocket_y - 0.14))
        p0 = tf.paragraphs[0]; p0.alignment = align
        h.run(p0, title, "lt1", bold=True, size=13.0, font=f_h)
        if body:
            p1 = tf.add_paragraph(); p1.alignment = align
            h.para_spacing(p1, before_pt=4); h.line_spacing(p1, 1.20)
            h.run(p1, body, ("lt1", None, None, 86), size=10.0, font=font)
        return st, created

    if st == "underline_strip":
        # Swiss architectural column: bold top accent bar + subtle tinted surface + crisp hairline border
        bg_c = ("dk2", None, None, 55) if dark else "lt1"
        rim_c = ("lt1", None, None, 14) if dark else ("tx1", 12, 88)
        created.append(h.shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, height, f=bg_c, ln=rim_c, lw=0.75))
        created.append(h.shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, 0.08, f=accent_c if spotlight else "accent2", ln=None))
        tf = h.textbox(slide, x + 0.22, y + 0.22, w - 0.44, max(0.5, height - 0.36))
        p0 = tf.paragraphs[0]; p0.alignment = align
        if badge:
            h.run(p0, f"{badge}   ", accent_c, bold=True, size=9.8, font=f_m)
        h.run(p0, title, fg_main, bold=True, size=13.0, font=f_h)
        if body:
            p1 = tf.add_paragraph(); p1.alignment = align
            h.para_spacing(p1, before_pt=6); h.line_spacing(p1, 1.24)
            h.run(p1, body, fg_sub, size=10.4, font=font)
        return st, created

    if st == "glass_card":
        # Frosted translucent glassmorphism panel with luminous rim
        created.append(h.frosted_panel(slide, x, y, w, height, dark=dark, alpha=76 if dark else 86, radius=0.16, rim_alpha=42))
        tf = h.textbox(slide, x + 0.24, y + 0.20, w - 0.48, max(0.5, height - 0.36))
        p0 = tf.paragraphs[0]; p0.alignment = align
        if badge:
            h.run(p0, f"{badge}   ", accent_c, bold=True, size=9.8, font=f_m)
        h.run(p0, title, fg_main, bold=True, size=13.0, font=f_h)
        if body:
            p1 = tf.add_paragraph(); p1.alignment = align
            h.para_spacing(p1, before_pt=5); h.line_spacing(p1, 1.22)
            h.run(p1, body, fg_sub, size=10.4, font=font)
        return st, created

    if st == "dark_card":
        # Inverted high-contrast obsidian card
        created.append(h.layered_card(
            slide, x, y, w, height,
            grad_stops=hi_grad if spotlight else ["#0B1018", "#16202C"], grad_ang=140, radius=0.16,
            rim=(accent_c, None, None, 42), rim_w=0.9,
            shadow_cfg={"blur": 14, "dist": 4, "alpha": 18, "color": "dk1"},
        ))
        tf = h.textbox(slide, x + 0.24, y + 0.20, w - 0.48, max(0.5, height - 0.36))
        p0 = tf.paragraphs[0]; p0.alignment = align
        if badge:
            h.run(p0, f"{badge}   ", ("lt1", None, None, 75) if spotlight else accent_c, bold=True, size=9.8, font=f_m)
        h.run(p0, title, "lt1", bold=True, size=13.0, font=f_h)
        if body:
            p1 = tf.add_paragraph(); p1.alignment = align
            h.para_spacing(p1, before_pt=5); h.line_spacing(p1, 1.22)
            h.run(p1, body, ("lt1", None, None, 82), size=10.4, font=font)
        return st, created

    if st == "notched_card":
        # Concave scooped top-right corner + floating medallion badge
        b_txt = str(badge) if badge else None
        b_sz = 9.0 if (b_txt and len(b_txt) >= 4) else 11.0
        created.append(h.notched_card(
            slide, x, y, w, height, notch_corner="tr", notch_r=min(0.38, height * 0.22), radius=0.18,
            grad_stops=hi_grad if spotlight else None,
            f=None if spotlight else ("dk2" if dark else "lt1"),
            rim=("lt1", None, None, 22) if (spotlight or dark) else ("tx1", 12, 88),
            badge_fill="lt1" if spotlight else accent_c,
            badge_text=b_txt, badge_color=accent_c if spotlight else "lt1", badge_font=f_m, badge_size=b_sz,
        ))
        fg_t = "lt1" if (spotlight or dark) else "dk1"
        fg_d = ("lt1", None, None, 84) if (spotlight or dark) else "dk2"
        tf = h.textbox(slide, x + 0.24, y + 0.22, w - 0.78, max(0.5, height - 0.38))
        p0 = tf.paragraphs[0]; p0.alignment = align
        h.run(p0, title, fg_t, bold=True, size=13.0, font=f_h)
        if body:
            p1 = tf.add_paragraph(); p1.alignment = align
            h.para_spacing(p1, before_pt=5); h.line_spacing(p1, 1.22)
            h.run(p1, body, fg_d, size=10.4, font=font)
        return st, created

    if st == "chamfer_card":
        # 45-degree chamfered aerospace/industrial polygon
        created.append(h.chamfered_card(
            slide, x, y, w, height, cut=min(0.28, height * 0.16), corners=("tr", "bl"),
            grad_stops=hi_grad if spotlight else None,
            f=None if spotlight else ("dk2" if dark else "lt1"),
            rim=("lt1", None, None, 24) if (spotlight or dark) else ("tx1", 14, 86),
        ))
        fg_t = "lt1" if (spotlight or dark) else "dk1"
        fg_d = ("lt1", None, None, 84) if (spotlight or dark) else "dk2"
        tf = h.textbox(slide, x + 0.24, y + 0.20, w - 0.56, max(0.5, height - 0.38))
        p0 = tf.paragraphs[0]; p0.alignment = align
        if badge:
            h.run(p0, f"{badge}   ", ("lt1", None, None, 75) if spotlight else accent_c, bold=True, size=9.8, font=f_m)
        h.run(p0, title, fg_t, bold=True, size=13.0, font=f_h)
        if body:
            p1 = tf.add_paragraph(); p1.alignment = align
            h.para_spacing(p1, before_pt=5); h.line_spacing(p1, 1.22)
            h.run(p1, body, fg_d, size=10.4, font=font)
        return st, created

    if st == "leaf_card":
        # Asymmetric opposite-corner leaf/petal silhouette
        created.append(h.leaf_card(
            slide, x, y, w, height, r_big=min(0.42, height * 0.24), r_small=0.06,
            grad_stops=hi_grad if spotlight else None,
            f=None if spotlight else ("dk2" if dark else "lt1"),
            rim=("lt1", None, None, 24) if (spotlight or dark) else ("tx1", 12, 88),
        ))
        fg_t = "lt1" if (spotlight or dark) else "dk1"
        fg_d = ("lt1", None, None, 84) if (spotlight or dark) else "dk2"
        tf = h.textbox(slide, x + 0.24, y + 0.22, w - 0.52, max(0.5, height - 0.40))
        p0 = tf.paragraphs[0]; p0.alignment = align
        if badge:
            h.run(p0, f"{badge}   ", ("lt1", None, None, 75) if spotlight else accent_c, bold=True, size=9.8, font=f_m)
        h.run(p0, title, fg_t, bold=True, size=13.0, font=f_h)
        if body:
            p1 = tf.add_paragraph(); p1.alignment = align
            h.para_spacing(p1, before_pt=5); h.line_spacing(p1, 1.22)
            h.run(p1, body, fg_d, size=10.4, font=font)
        return st, created

    # Default: 'clean_card' — sculpted rounded card wrapping both title & body
    created.append(h.layered_card(
        slide, x, y, w, height,
        grad_stops=hi_grad if spotlight else None,
        f=None if spotlight else ("dk2" if dark else "lt1"), radius=0.16,
        rim=("lt1", None, None, 26) if (spotlight or dark) else ("tx1", 12, 88),
        shadow_cfg={"blur": 14 if spotlight else 8, "dist": 4 if spotlight else 2, "alpha": 16 if spotlight else 8},
    ))
    fg_t = "lt1" if (spotlight or dark) else "dk1"
    fg_d = ("lt1", None, None, 84) if (spotlight or dark) else "dk2"
    tf = h.textbox(slide, x + 0.24, y + 0.20, w - 0.48, max(0.5, height - 0.36))
    p0 = tf.paragraphs[0]; p0.alignment = align
    if badge:
        h.run(p0, f"{badge}   ", ("lt1", None, None, 75) if spotlight else accent_c, bold=True, size=9.8, font=f_m)
    h.run(p0, title, fg_t, bold=True, size=13.0, font=f_h)
    if body:
        p1 = tf.add_paragraph(); p1.alignment = align
        h.para_spacing(p1, before_pt=5); h.line_spacing(p1, 1.22)
        h.run(p1, body, fg_d, size=10.4, font=font)
    return st, created


# ---------------------------------------------------------------- 7. Designed Timeline
def designed_timeline(
    slide, x: float, y: float, w: float, height: float,
    items: Sequence[Tuple],
    style: str = "editorial_spine",
    dark: bool = False,
    font: Optional[str] = None,
    font_heavy: Optional[str] = None,
    mono_font: Optional[str] = None,
    highlight_idx: Optional[int] = None,
    columns: Optional[Sequence[str]] = None,
    card_style: Optional[str] = None,
    subject: str = "",
    seed: Optional[object] = None,
):
    """Render an agency-grade timeline/roadmap in one of 4 Pinterest-proven styles:
      - 'editorial_spine': Ultra-thin horizontal hairline spine with alternating above/below callouts & crisp date stamps.
      - 'gantt_tracks': Minimalist rounded-pill duration bars over subtle vertical quarter columns + deliverable notes below.
      - 'sine_wave': Luminous gradient S-curve wave with alternating crest/trough glowing rings & auto-placed labels.
      - 'milestone_ribbon': Ascending folded/stepped architectural ribbon bands with crisp drop-columns beneath.

    `items`: sequence of `(date_or_period, title, body)` (or for `gantt_tracks`: `(title, start_0_1, end_0_1, body)`).
    """
    n = len(items)
    if n == 0:
        return []
    created = []
    fg_main = "lt1" if dark else "dk1"
    fg_sub = ("lt1", None, None, 76) if dark else "dk2"
    fg_muted = ("lt1", None, None, 48) if dark else "accent5"
    hi_i = (n - 1) if highlight_idx is None else highlight_idx
    f_h = font_heavy or font
    f_m = mono_font or font

    if style == "sine_wave":
        wave_h = min(height * 0.34, 1.55)
        wave_y = y + (height - wave_h) / 2.0
        pts = sine_wave_journey(slide, x, wave_y, w, wave_h, n_nodes=n,
                                start_c="accent2", end_c="accent1", dark=dark)
        box_w = min(w / max(n * 0.56, 1.8), 3.65)
        cs = (pick_card_style(subject=subject, dark=dark, exclude=("folder_tab",), seed=seed)
              if card_style == "auto" else (card_style or ("glass_card" if dark else "underline_strip")))
        for i, item in enumerate(items[:len(pts)]):
            period, title, body = item[0], item[1], (item[2] if len(item) > 2 else "")
            nx, ny, is_top = pts[i]
            bx = max(x, min(x + w - box_w, nx - box_w / 2.0))
            is_hi = (i == hi_i)
            accent_c = "accent1" if (is_hi or i >= n // 2) else "accent2"
            if is_top:
                bh = max(1.18, min(1.62, wave_y - y - 0.08))
                by = max(y, wave_y - bh - 0.14)
                created.append(h.freeform(slide, [(nx, by + bh), (nx, ny - 0.18)], f=None, ln=accent_c, lw=1.1, closed=False, dash="dot"))
            else:
                by = wave_y + wave_h + 0.12
                bh = max(1.18, min(1.62, (y + height) - by))
                created.append(h.freeform(slide, [(nx, ny + 0.18), (nx, by)], f=None, ln=accent_c, lw=1.1, closed=False, dash="dot"))
            _, c_sp = styled_container(
                slide, bx, by, box_w, bh, str(title), str(body),
                badge=str(period).upper(), style=cs, dark=dark, spotlight=is_hi,
                accent_c=accent_c, font=font, font_heavy=f_h, mono_font=f_m,
            )
            created.extend(c_sp)
        return _tag_infographic(created, "Timeline", style)

    if style == "gantt_tracks":
        cols = list(columns) if columns else [f"Q{k+1}" for k in range(max(4, min(n, 6)))]
        tasks = []
        notes = []
        for i, item in enumerate(items):
            if len(item) >= 4 and isinstance(item[1], (int, float)):
                lbl, sf, ef, note = str(item[0]), float(item[1]), float(item[2]), str(item[3])
            else:
                lbl = str(item[1] if len(item) > 1 else item[0])
                sf = max(0.0, (i / n) - (0.04 if i > 0 else 0.0))
                ef = min(1.0, (i + 1) / n + (0.04 if i < n - 1 else 0.0))
                note = str(item[2] if len(item) > 2 else "")
            col_c = "accent1" if i == hi_i else ("dk1" if not dark else "accent2")
            tasks.append((lbl, sf, ef, col_c))
            notes.append((str(item[0]), lbl, note))
        gantt_h = height * 0.56
        h.gantt_pills(slide, x, y, w, gantt_h, cols, tasks, font=f_h, mono_font=f_m, dark=dark)
        # Clean aligned deliverable columns underneath
        rule_y = y + gantt_h + 0.16
        created.append(h.shape(slide, MSO_SHAPE.RECTANGLE, x, rule_y, w, 0.012,
                               f=("lt1", None, None, 16) if dark else ("tx1", 12, 88), ln=None))
        col_w = w / n
        for i, (per, lbl, note) in enumerate(notes):
            cx_i = x + i * col_w
            tf = h.textbox(slide, cx_i + 0.06, rule_y + 0.12, col_w - 0.18, height - gantt_h - 0.30)
            p0 = tf.paragraphs[0]
            h.run(p0, f"{i+1:02d}  ", "accent1" if i == hi_i else fg_muted, bold=True, size=9.5, font=f_m)
            h.run(p0, lbl, fg_main, bold=True, size=11.0, font=f_h)
            if note:
                p1 = tf.add_paragraph()
                h.para_spacing(p1, before_pt=4)
                h.line_spacing(p1, 1.2)
                h.run(p1, note, fg_sub, size=9.8, font=font)
        return _tag_infographic(created, "Timeline", style)

    if style == "milestone_ribbon":
        # Ascending folded architectural ribbon bands + vertical drop-columns
        col_w = w / n
        band_h = 0.54
        step_rise = min(0.32, (height * 0.28) / max(n - 1, 1))
        base_band_y = y + (n - 1) * step_rise + 0.08
        c_start = h.hexof("dk2" if not dark else "accent2")
        c_end = h.hexof("accent1")
        for i, item in enumerate(items):
            period, title, body = item[0], item[1], (item[2] if len(item) > 2 else "")
            bx = x + i * col_w
            by = base_band_y - i * step_rise
            fill_c = "accent1" if i == hi_i else _mix_hex(c_start, c_end, i / max(n - 1, 1) * 0.72)
            # Fold crease connecting previous band to this higher band
            if i > 0:
                prev_by = base_band_y - (i - 1) * step_rise
                fold_pts = [(bx - 0.08, prev_by + band_h), (bx + 0.06, by), (bx + 0.06, by + band_h), (bx - 0.08, prev_by + band_h)]
                h.freeform(slide, fold_pts, f=("dk1", None, None, 45), ln=None, closed=True)
            band = h.shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, bx + 0.04, by, col_w - 0.08, band_h, f=fill_c, ln=None, radius=0.14)
            h.shadow(band, blur=10, dist=3, alpha=14, color="dk1")
            created.append(band)
            tf_b = h.textbox(slide, bx + 0.14, by + 0.04, col_w - 0.28, band_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
            h.run(tf_b.paragraphs[0], str(period), "lt1", bold=True, size=12.0, font=f_m)

            # Vertical drop hairline + clean content block
            drop_y = by + band_h + 0.08
            h.freeform(slide, [(bx + 0.16, drop_y), (bx + 0.16, y + height - 0.10)],
                       f=None, ln=("lt1", None, None, 16) if dark else ("tx1", 12, 88), lw=0.75, closed=False)
            tf_c = h.textbox(slide, bx + 0.28, drop_y + 0.08, col_w - 0.36, (y + height) - drop_y - 0.12)
            h.run(tf_c.paragraphs[0], str(title), fg_main, bold=True, size=12.0, font=f_h)
            if body:
                pc = tf_c.add_paragraph()
                h.para_spacing(pc, before_pt=4)
                h.line_spacing(pc, 1.2)
                h.run(pc, str(body), fg_sub, size=10.0, font=font)
        return _tag_infographic(created, "Timeline", style)

    # Default: 'editorial_spine' — monumental Swiss year anchors + sculptural milestone panels
    cy = y + height * 0.50
    spine = h.shape(slide, MSO_SHAPE.RECTANGLE, x, cy - 0.022, w, 0.044,
                    f=("lt1", None, None, 22) if dark else ("tx1", 16, 84), ln=None)
    created.append(spine)
    col_w = w / n
    call_w = min(col_w * 1.62, 3.60)
    cs = (pick_card_style(subject=subject, dark=dark, exclude=("folder_tab",), seed=seed)
          if card_style == "auto" else (card_style or ("glass_card" if dark else "clean_card")))
    for i, item in enumerate(items):
        period, title, body = item[0], item[1], (item[2] if len(item) > 2 else "")
        nx = x + (i + 0.5) * col_w
        is_top = (i % 2 == 0)
        is_hi = (i == hi_i)
        dot_c = "accent1" if is_hi else ("accent2" if dark else "dk1")

        # Highlight segment along spine + sculpted node medallion
        if i > 0 and i <= hi_i:
            h.shape(slide, MSO_SHAPE.RECTANGLE, nx - col_w, cy - 0.022, col_w, 0.044, f="accent2" if not is_hi else "accent1", ln=None)
        h.shape(slide, MSO_SHAPE.OVAL, nx - 0.20, cy - 0.20, 0.40, 0.40, f=(dot_c, None, None, 20), ln=None)
        h.shape(slide, MSO_SHAPE.OVAL, nx - 0.11, cy - 0.11, 0.22, 0.22,
                f=dot_c, ln="dk1" if dark else "lt1", lw=1.8)

        stem_h = 0.22
        bx = max(x, min(x + w - call_w, nx - call_w * 0.30))
        panel_h = min(1.75, (height / 2.0) - stem_h - 0.24)
        if is_top:
            by = cy - 0.14 - stem_h - panel_h
            h.freeform(slide, [(nx, cy - 0.12), (nx, by + panel_h)], f=None, ln=dot_c, lw=1.2, closed=False)
        else:
            by = cy + 0.14 + stem_h
            h.freeform(slide, [(nx, cy + 0.12), (nx, by)], f=None, ln=dot_c, lw=1.2, closed=False)

        # Monumental Swiss date badge + sculpted container panel
        _, c_sp = styled_container(
            slide, bx, by, call_w, panel_h, str(title), str(body),
            badge=str(period), style=cs, dark=dark, spotlight=is_hi,
            accent_c="accent1" if is_hi else "accent2", font=font, font_heavy=f_h, mono_font=f_m,
        )
        created.extend(c_sp)

    return _tag_infographic(created, "Timeline", style)


# ---------------------------------------------------------------- 8. Designed Layers / Stack
def designed_layers(
    slide, x: float, y: float, w: float, height: float,
    layers: Sequence[Tuple[str, str]],
    style: str = "porter_chain",
    dark: bool = False,
    font: Optional[str] = None,
    font_heavy: Optional[str] = None,
    mono_font: Optional[str] = None,
    highlight_idx: int = 0,
    margin_label: str = "VALUE",
):
    """Porter value chain: horizontal support layers on top, primary activities as columns below, a margin chevron
    on the right. layers: 5-8 (title, description). Platform layers and pyramids: shape_library.layer_stack (flat)."""
    if style != "porter_chain":
        raise ValueError(f"designed_layers: style {style!r} does not exist; use sl.layer_stack for a layer stack")
    n = len(layers)
    if n == 0:
        return []
    created = []
    fg_main = "lt1" if dark else "dk1"
    fg_sub = ("lt1", None, None, 76) if dark else "dk2"
    f_h = font_heavy or font
    f_m = mono_font or font

    n_sup = max(2, min(4, n // 2))
    sup = layers[:n_sup]
    pri = layers[n_sup:] or layers[-1:]
    chev_w = min(1.55, w * 0.14)
    body_w = w - chev_w - 0.14
    sup_h_tot = height * 0.44
    pri_h_tot = height - sup_h_tot - 0.16
    gap = 0.08
    sh = (sup_h_tot - gap * (len(sup) - 1)) / len(sup)

    c_base = h.hexof("dk2" if not dark else "dk2")
    c_acc2 = h.hexof("accent2")
    # Support horizontal bands
    for i, (lt, ld) in enumerate(sup):
        sy = y + i * (sh + gap)
        fc = _mix_hex(c_base, c_acc2, i / max(len(sup), 1) * 0.65)
        bar = h.shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, sy, body_w, sh, f=fc, ln=None, radius=0.10)
        created.append(bar)
        tf = h.textbox(slide, x + 0.18, sy + 0.04, body_w - 0.36, sh - 0.08, anchor=MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        h.run(p, f"{lt}   ", "lt1", bold=True, size=11.0, font=f_h)
        if ld:
            h.run(p, ld, ("lt1", None, None, 78), size=10.0, font=font)

    # Primary vertical pillars
    py0 = y + sup_h_tot + 0.16
    pw = (body_w - gap * (len(pri) - 1)) / len(pri)
    for i, (pt, pd) in enumerate(pri):
        px0 = x + i * (pw + gap)
        is_hi = (i == len(pri) - 1)
        card = h.layered_card(
            slide, px0, py0, pw, pri_h_tot,
            f="accent2" if is_hi else ("dk2" if dark else "lt1"),
            radius=0.14,
            rim=("accent1", None, None, 40) if is_hi else (("lt1", None, None, 16) if dark else ("tx1", 12, 88)),
            shadow_cfg={"blur": 8, "dist": 2, "alpha": 8},
        )
        created.append(card)
        fg_t = "lt1" if (is_hi or dark) else "dk1"
        fg_d = ("lt1", None, None, 80) if (is_hi or dark) else "dk2"
        tf = h.textbox(slide, px0 + 0.12, py0 + 0.16, pw - 0.24, pri_h_tot - 0.32)
        h.run(tf.paragraphs[0], f"0{i+1}", "accent4" if is_hi else "accent1", bold=True, size=9.5, font=f_m)
        p1 = tf.add_paragraph()
        h.para_spacing(p1, before_pt=4)
        h.run(p1, pt, fg_t, bold=True, size=11.5, font=f_h)
        if pd:
            p2 = tf.add_paragraph()
            h.para_spacing(p2, before_pt=4)
            h.line_spacing(p2, 1.18)
            h.run(p2, pd, fg_d, size=9.8, font=font)

    # Full-height right margin chevron
    chev_pts = [
        (x + body_w + 0.14, y),
        (x + w - 0.42, y),
        (x + w, y + height / 2.0),
        (x + w - 0.42, y + height),
        (x + body_w + 0.14, y + height),
        (x + body_w + 0.48, y + height / 2.0),
    ]
    ch = h.freeform(slide, chev_pts, f="accent1", ln=None, closed=True)
    h.shadow(ch, blur=14, dist=4, alpha=16, color="dk1")
    created.append(ch)
    tf_m = h.textbox(slide, x + body_w + 0.28, y + height / 2.0 - 0.26, chev_w - 0.36, 0.52, anchor=MSO_ANCHOR.MIDDLE)
    pm = tf_m.paragraphs[0]
    pm.alignment = PP_ALIGN.CENTER
    h.run(pm, margin_label, "lt1", bold=True, size=12.0, font=f_h)
    return _tag_infographic(created, "Layers", style)


# ---------------------------------------------------------------- 9. Designed Process Steps
def designed_steps(
    slide, x: float, y: float, w: float, height: float,
    steps: Sequence[Tuple],
    style: str = "chevron_track",
    dark: bool = False,
    font: Optional[str] = None,
    font_heavy: Optional[str] = None,
    mono_font: Optional[str] = None,
    highlight_idx: Optional[int] = None,
):
    """Render an agency-grade multi-step process in one of 4 Pinterest-proven styles:
      - 'chevron_track': Sleek flush interlocking directional chevrons + open editorial copy aligned below.
      - 'staircase': Ascending architectural columns rising left-to-right on a shared baseline.
      - 'u_wave': Continuous undulating ribbon curving over and under numbered circular nodes.
      - 'serpentine': Clean 2-row horizontal S-turn flow (great for 5–8 steps!) wrapping around a smooth right U-bend.

    `steps`: sequence of `(title, body)` or `(badge_or_metric, title, body)`.
    """
    n = len(steps)
    if n == 0:
        return []
    norm = []
    for i, st in enumerate(steps):
        if len(st) >= 3:
            norm.append((str(st[0]), str(st[1]), str(st[2])))
        else:
            norm.append((f"{i+1:02d}", str(st[0]), str(st[1] if len(st) > 1 else "")))

    created = []
    fg_main = "lt1" if dark else "dk1"
    fg_sub = ("lt1", None, None, 76) if dark else "dk2"
    hi_i = (n - 1) if highlight_idx is None else highlight_idx
    f_h = font_heavy or font
    f_m = mono_font or font
    c_base = h.hexof("dk2")
    c_acc2 = h.hexof("accent2")

    if style == "staircase":
        gap = 0.16
        cw = (w - gap * (n - 1)) / n
        for i, (badge, title, body) in enumerate(norm):
            frac = 0.44 + 0.56 * (i / max(n - 1, 1))
            ch = height * frac
            cx0 = x + i * (cw + gap)
            cy0 = y + height - ch
            is_hi = (i == hi_i)
            fc = "accent1" if is_hi else _mix_hex(c_base if dark else "#E2E8F0", c_acc2, (i / max(n - 1, 1)) * 0.72)
            col_sp = h.layered_card(
                slide, cx0, cy0, cw, ch, f=fc, radius=0.14,
                rim=("lt1", None, None, 22) if (is_hi or dark) else ("tx1", 10, 90),
                shadow_cfg={"blur": 10, "dist": 3, "alpha": 12},
            )
            created.append(col_sp)
            light_txt = is_hi or dark or (i >= max(1, n // 2))
            fg_t = "lt1" if light_txt else "dk1"
            fg_d = ("lt1", None, None, 82) if light_txt else "dk2"
            fg_b = ("lt1", None, None, 75) if light_txt else "accent1"
            tf = h.textbox(slide, cx0 + 0.16, cy0 + 0.18, cw - 0.32, ch - 0.32)
            h.run(tf.paragraphs[0], badge, fg_b, bold=True, size=28.0, font=f_m)
            p1 = tf.add_paragraph()
            h.para_spacing(p1, before_pt=6)
            h.run(p1, title, fg_t, bold=True, size=12.5, font=f_h)
            if body:
                p2 = tf.add_paragraph()
                h.para_spacing(p2, before_pt=4)
                h.line_spacing(p2, 1.18)
                h.run(p2, body, fg_d, size=9.8, font=font)
        return _tag_infographic(created, "Steps", style)

    if style == "u_wave":
        # Continuous alternating over/under U-wave ribbon SVG + circular nodes + alternating callouts
        rib_h = min(height * 0.42, 1.90)
        rib_y = y + (height - rib_h) / 2.0
        vw, vh = 1200.0, round(1200.0 * (rib_h / max(w, 0.1)), 1)
        cy_s = vh / 2.0
        pad_x = vw * 0.05
        step_x = (vw - 2 * pad_x) / n
        # Elliptical arc radii: rx = exact half-step chord so SVG never auto-scales ry past viewBox!
        rx_arc = step_x / 2.0
        ry_arc = min(rx_arc, (vh / 2.0) - 20.0)
        r_node = min(rx_arc, ry_arc) * 0.54

        c0 = "#" + h.hexof("accent2")
        c1 = "#" + h.hexof("accent1")
        bg_c = "#" + h.hexof("dk1" if dark else "lt1")
        path_cmds = [f"M {pad_x:.1f} {cy_s:.1f}"]
        node_centers_in = []
        for i in range(n):
            ncx = pad_x + (i + 0.5) * step_x
            ex = pad_x + (i + 1) * step_x
            sweep = 1 if (i % 2 == 0) else 0  # Alternate arching over (1) and under (0)
            path_cmds.append(f"A {rx_arc:.1f} {ry_arc:.1f} 0 0 {sweep} {ex:.1f} {cy_s:.1f}")
            node_centers_in.append((x + w * (ncx / vw), rib_y + rib_h * 0.5, i % 2 == 0))

        parts = [
            f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {vw:.0f} {vh:.0f}">',
            '<defs>'
            f'<linearGradient id="uw_g" x1="0%" y1="0%" x2="100%" y2="0%">'
            f'<stop offset="0%" stop-color="{c0}"/><stop offset="100%" stop-color="{c1}"/>'
            '</linearGradient></defs>',
            f'<path d="{" ".join(path_cmds)}" fill="none" stroke="url(#uw_g)" stroke-width="14" stroke-linecap="round"/>',
        ]
        # Bake badge numerals cleanly inside SVG node rings so zero picture-over-text warnings occur
        # while keeping all stage titles & descriptions 100% native editable PowerPoint textboxes!
        for i in range(n):
            ncx = pad_x + (i + 0.5) * step_x
            nc = c1 if i == hi_i else _mix_hex(c0, c1, i / max(n - 1, 1) * 0.7)
            txt_c = nc if i == hi_i else ("#FFFFFF" if dark else "#" + h.hexof("dk1"))
            badge_s = norm[i][0].replace("&", "&amp;").replace("<", "&lt;")
            parts.append(f'<circle cx="{ncx:.1f}" cy="{cy_s:.1f}" r="{r_node:.1f}" fill="{bg_c}" stroke="{nc}" stroke-width="4.5"/>')
            parts.append(f'<text x="{ncx:.1f}" y="{cy_s + 9:.1f}" text-anchor="middle" font-family="sans-serif" font-weight="700" font-size="28" fill="{txt_c}">{badge_s}</text>')
        parts.append("</svg>")
        pic = _render_inline_svg(slide, "".join(parts), x, rib_y, w, rib_h, "uwave", px=1800,
                                 alt_text=f"Continuous U-wave process diagram with {n} stages.")
        created.append(pic)

        col_w = w / n
        for i, (badge, title, body) in enumerate(norm):
            nx, ny, is_top = node_centers_in[i]
            bx = max(x, min(x + w - col_w * 1.15, nx - col_w * 0.56))
            bw = min(col_w * 1.12, 2.75)
            if is_top:
                tf = h.textbox(slide, bx, y, bw, max(0.55, rib_y - y - 0.06), anchor=MSO_ANCHOR.BOTTOM)
            else:
                tf = h.textbox(slide, bx, rib_y + rib_h + 0.06, bw, max(0.55, (y + height) - (rib_y + rib_h + 0.06)), anchor=MSO_ANCHOR.TOP)
            p0 = tf.paragraphs[0]
            p0.alignment = PP_ALIGN.CENTER
            h.run(p0, title, fg_main, bold=True, size=11.5, font=f_h)
            if body:
                p1 = tf.add_paragraph()
                p1.alignment = PP_ALIGN.CENTER
                h.para_spacing(p1, before_pt=2)
                h.line_spacing(p1, 1.16)
                h.run(p1, body, fg_sub, size=9.6, font=font)
        return _tag_infographic(created, "Steps", style)

    if style == "serpentine":
        # Clean 2-row horizontal S-turn track (ideal for 5–8 steps!)
        top_n = math.ceil(n / 2)
        bot_n = n - top_n
        y1 = y + height * 0.30
        y2 = y + height * 0.74
        rx_turn = x + w - 0.45
        # Smooth SVG serpentine track connecting Row 1 -> right 180-deg U-bend -> Row 2
        vw, vh = 1200.0, round(1200.0 * (height / max(w, 0.1)), 1)
        sy1, sy2 = vh * 0.30, vh * 0.74
        rad = (sy2 - sy1) / 2.0
        tx0, tx1 = vw * 0.04, vw - rad - vw * 0.04
        c0, c1 = "#" + h.hexof("accent2"), "#" + h.hexof("accent1")
        d_path = f"M {tx0:.1f} {sy1:.1f} L {tx1:.1f} {sy1:.1f} A {rad:.1f} {rad:.1f} 0 0 1 {tx1:.1f} {sy2:.1f} L {tx0:.1f} {sy2:.1f}"
        svg = (
            f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {vw:.0f} {vh:.0f}">'
            f'<defs><linearGradient id="sp_g" x1="0%" y1="0%" x2="100%" y2="100%">'
            f'<stop offset="0%" stop-color="{c0}"/><stop offset="100%" stop-color="{c1}"/></linearGradient></defs>'
            f'<path d="{d_path}" fill="none" stroke="url(#sp_g)" stroke-width="8" stroke-linecap="round"/>'
            '</svg>'
        )
        created.append(_render_inline_svg(slide, svg, x, y, w, height, "serp", px=1600,
                                          alt_text=f"Two-row serpentine flow spanning {n} process steps."))

        usable_w = w - 1.10
        cw = usable_w / max(top_n, 1)
        for i, (badge, title, body) in enumerate(norm):
            is_row1 = (i < top_n)
            if is_row1:
                nx = x + 0.35 + (i + 0.5) * cw
                ny = y1
            else:
                j = i - top_n
                nx = x + 0.35 + (top_n - 1 - j + 0.5) * cw  # Flows right-to-left on row 2!
                ny = y2
            dot_c = "accent1" if i == hi_i else "accent2"
            h.shape(slide, MSO_SHAPE.OVAL, nx - 0.22, ny - 0.22, 0.44, 0.44, f=dot_c, ln="dk1" if dark else "lt1", lw=1.6)
            tf_b = h.textbox(slide, nx - 0.20, ny - 0.14, 0.40, 0.28, anchor=MSO_ANCHOR.MIDDLE)
            pb = tf_b.paragraphs[0]
            pb.alignment = PP_ALIGN.CENTER
            h.run(pb, badge, "lt1", bold=True, size=10.5, font=f_m)

            bx = max(x, nx - cw * 0.46)
            bw = min(cw * 0.92, 2.75)
            if is_row1:
                tf = h.textbox(slide, bx, y, bw, ny - y - 0.28, anchor=MSO_ANCHOR.BOTTOM)
            else:
                tf = h.textbox(slide, bx, ny + 0.28, bw, (y + height) - (ny + 0.28), anchor=MSO_ANCHOR.TOP)
            p0 = tf.paragraphs[0]
            p0.alignment = PP_ALIGN.CENTER
            h.run(p0, title, fg_main, bold=True, size=11.5, font=f_h)
            if body:
                p1 = tf.add_paragraph()
                p1.alignment = PP_ALIGN.CENTER
                h.para_spacing(p1, before_pt=2)
                h.line_spacing(p1, 1.15)
                h.run(p1, body, fg_sub, size=9.6, font=font)
        return _tag_infographic(created, "Steps", style)

    # Default: 'chevron_track' — flush architectural interlocking chevrons + clean open editorial columns below
    chev_h = min(0.86, height * 0.30)
    seam = 0.06
    cw = (w - seam * (n - 1)) / n
    notch = min(0.24, cw * 0.14)
    for i, (badge, title, body) in enumerate(norm):
        cx0 = x + i * (cw + seam)
        is_hi = (i == hi_i)
        fc = "accent1" if is_hi else _mix_hex(c_base, c_acc2, i / max(n - 1, 1) * 0.78)
        if i == 0:
            pts = [(cx0, y), (cx0 + cw - notch, y), (cx0 + cw, y + chev_h / 2), (cx0 + cw - notch, y + chev_h), (cx0, y + chev_h)]
        else:
            pts = [(cx0, y), (cx0 + cw - notch, y), (cx0 + cw, y + chev_h / 2), (cx0 + cw - notch, y + chev_h), (cx0, y + chev_h), (cx0 + notch, y + chev_h / 2)]
        ch = h.freeform(slide, pts, f=fc, ln=None, closed=True)
        h.shadow(ch, blur=8, dist=2, alpha=12, color="dk1")
        created.append(ch)

        tx_off = notch + 0.08 if i > 0 else 0.16
        tf_h = h.textbox(slide, cx0 + tx_off, y + 0.06, cw - tx_off - notch - 0.04, chev_h - 0.12, anchor=MSO_ANCHOR.MIDDLE)
        h.run(tf_h.paragraphs[0], badge, ("lt1", None, None, 72), bold=True, size=9.5, font=f_m)
        p_t = tf_h.add_paragraph()
        h.run(p_t, title, "lt1", bold=True, size=11.5, font=f_h)

        # Crisp vertical tick + open copy below
        by0 = y + chev_h + 0.18
        h.shape(slide, MSO_SHAPE.RECTANGLE, cx0 + 0.12, by0, 0.36, 0.035, f="accent1" if is_hi else "accent2", ln=None)
        if body:
            tf_b = h.textbox(slide, cx0 + 0.12, by0 + 0.14, cw - 0.24, height - chev_h - 0.36)
            pb = tf_b.paragraphs[0]
            h.line_spacing(pb, 1.22)
            h.run(pb, body, fg_sub, size=10.5, font=font)
    return _tag_infographic(created, "Steps", style)


# ---------------------------------------------------------------- 10. Designed Matrix / 2x2 Framework
def designed_matrix(
    slide, x: float, y: float, w: float, height: float,
    quadrants: Sequence[Tuple[str, str]],
    style: str = "crosshair_quad",
    x_axis: Tuple[str, str] = ("Low Effort", "High Effort"),
    y_axis: Tuple[str, str] = ("Low Impact", "High Impact"),
    bubbles: Optional[Sequence[Tuple[float, float, float, str, bool]]] = None,
    grid_size: int = 4,
    dark: bool = False,
    font: Optional[str] = None,
    font_heavy: Optional[str] = None,
    mono_font: Optional[str] = None,
    highlight_idx: int = 1,
    card_style: Optional[str] = None,
    subject: str = "",
    seed: Optional[object] = None,
):
    """Render an agency-grade strategic matrix in one of 4 Pinterest-proven styles:
      - 'crosshair_quad': Clean directional crosshair axes framing 4 soft-tinted architectural quadrant cards (1 spotlight).
      - 'leaf_pinwheel': 4-petal asymmetric leaf pinwheel centered with open flanking callouts & dot leaders.
      - 'bubble_grid': 2x2 strategic positioning canvas with crosshair axes + proportional plotted circles + legend.
      - 'heatmap': Refined N×N risk/priority heatmap with muted semantic tonal ramp + right-side action legend.

    `quadrants`: 4 tuples `(title, body)` in `[TL, TR, BL, BR]` order (or legend items for `heatmap`).
    """
    created = []
    fg_main = "lt1" if dark else "dk1"
    fg_sub = ("lt1", None, None, 76) if dark else "dk2"
    fg_muted = ("lt1", None, None, 55) if dark else "accent5"
    f_h = font_heavy or font
    f_m = mono_font or font

    if style == "leaf_pinwheel":
        pin_sz = min(height * 0.86, w * 0.34, 3.70)
        cx_m = x + w / 2.0
        cy_m = y + height / 2.0
        q_list = list(quadrants[:4]) + [("", "")] * max(0, 4 - len(quadrants))
        lbls = []
        display_titles = []
        for i, q in enumerate(q_list):
            raw_t = (q[0] or "").strip()
            if ":" in raw_t:
                tag_part, rest_part = [p.strip() for p in raw_t.split(":", 1)]
                petal_word = tag_part
                display_titles.append(rest_part or tag_part)
            else:
                display_titles.append(raw_t)
                if len(raw_t) <= 13:
                    petal_word = raw_t
                else:
                    # Clean word-boundary fit (never chop mid-word!)
                    chosen = []
                    for w_tok in raw_t.split():
                        cand = " ".join(chosen + [w_tok])
                        if len(cand) <= 13 or not chosen:
                            chosen.append(w_tok)
                        else:
                            break
                    petal_word = " ".join(chosen)
            letter = petal_word[:1].upper() if petal_word else str(i + 1)
            lbls.append((letter, petal_word.upper()))
        default_axes = (x_axis == ("Low Effort", "High Effort") and y_axis == ("Low Impact", "High Impact"))
        initials = tuple(l[0] for l in lbls)
        if default_axes:
            hub_t = "SWOT" if initials in (("S", "O", "W", "T"), ("S", "W", "O", "T")) else "CORE"
            hub_s = "MATRIX" if hub_t == "SWOT" else "4 PILLARS"
        else:
            hub_t = x_axis[0] if len(x_axis[0]) <= 8 else "CORE"
            hub_s = y_axis[1] if len(y_axis[1]) <= 14 else ""
        anchors = leaf_swot(slide, cx_m, cy_m, size=pin_sz, labels=lbls,
                            colors=("accent2", "accent1", "dk2", "dk1"),
                            hub_title=hub_t, hub_sub=hub_s,
                            dark=dark, font_heavy=f_h, font_mono=f_m)
        flank_w = (w - pin_sz) / 2.0 - 0.42
        keys = ["tl", "tr", "bl", "br"]
        bar_cols = ["accent2", "accent1", "accent5", "dk1" if not dark else "accent3"]
        for i, k in enumerate(keys):
            qt = display_titles[i]
            qb = q_list[i][1]
            ax, ay = anchors[k]
            is_left = ("l" in k)
            if is_left:
                h.radial_pin(slide, ax, ay, x + flank_w + 0.08, ay, color=bar_cols[i], dot_r=0.045, halo_r=0.09, lw=0.85)
                tf = h.textbox(slide, x, ay - 0.65, flank_w, 1.35, anchor=MSO_ANCHOR.MIDDLE)
                al = PP_ALIGN.RIGHT
            else:
                rx0 = cx_m + pin_sz / 2.0 + 0.42
                h.radial_pin(slide, ax, ay, rx0 - 0.08, ay, color=bar_cols[i], dot_r=0.045, halo_r=0.09, lw=0.85)
                tf = h.textbox(slide, rx0, ay - 0.65, flank_w, 1.35, anchor=MSO_ANCHOR.MIDDLE)
                al = PP_ALIGN.LEFT
            p0 = tf.paragraphs[0]
            p0.alignment = al
            h.run(p0, qt, bar_cols[i] if not (dark and bar_cols[i] == "dk1") else "accent3", bold=True, size=11.5, font=f_h)
            if qb:
                p1 = tf.add_paragraph()
                p1.alignment = al
                h.para_spacing(p1, before_pt=3)
                h.line_spacing(p1, 1.18)
                h.run(p1, qb, fg_sub, size=10.0, font=font)
        # Tag one subtle anchor shape for QA
        dummy = h.shape(slide, MSO_SHAPE.OVAL, cx_m - 0.01, cy_m - 0.01, 0.02, 0.02, f=None, ln=None)
        created.append(dummy)
        return _tag_infographic(created, "Matrix", style)

    if style == "bubble_grid":
        leg_w = min(2.85, w * 0.28)
        gw = w - leg_w - 0.32
        gh = height - 0.42
        gx, gy = x + 0.48, y + 0.06
        gw_in = gw - 0.48
        # Soft quadrant background tiles
        qw, qh = (gw_in - 0.08) / 2.0, (gh - 0.08) / 2.0
        q_fills = [("dk2", None, None, 40) if dark else ("lt2", None, None, 85),
                   ("accent1", 12, 88) if not dark else ("accent1", None, None, 18),
                   ("dk2", None, None, 25) if dark else ("lt2", None, None, 55),
                   ("dk2", None, None, 32) if dark else ("lt2", None, None, 72)]
        q_pos = [(gx, gy), (gx + qw + 0.08, gy), (gx, gy + qh + 0.08), (gx + qw + 0.08, gy + qh + 0.08)]
        for qi, (qx, qy) in enumerate(q_pos):
            tile = h.shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, qx, qy, qw, qh, f=q_fills[qi], ln=None, radius=0.06)
            created.append(tile)
            if qi < len(quadrants):
                tf_q = h.textbox(slide, qx + 0.12, qy + 0.08, qw - 0.24, 0.28)
                pq = tf_q.paragraphs[0]
                pq.alignment = PP_ALIGN.RIGHT if qi % 2 == 1 else PP_ALIGN.LEFT
                h.run(pq, quadrants[qi][0].upper(), fg_muted, bold=True, size=9.5, font=f_m)
        # Crosshair axes
        axis_c = ("lt1", None, None, 32) if dark else ("tx1", 30, 70)
        h.freeform(slide, [(gx, gy + qh + 0.04), (gx + gw_in, gy + qh + 0.04)], f=None, ln=axis_c, lw=1.2, closed=False, arrow=True)
        h.freeform(slide, [(gx + qw + 0.04, gy + gh), (gx + qw + 0.04, gy)], f=None, ln=axis_c, lw=1.2, closed=False, arrow=True)
        # Axis labels
        tf_x = h.textbox(slide, gx, gy + gh + 0.08, gw_in, 0.28)
        px = tf_x.paragraphs[0]; px.alignment = PP_ALIGN.CENTER
        h.run(px, f"{x_axis[0]}   →   {x_axis[1]}", fg_muted, bold=True, size=9.5, font=f_m)
        tf_y = h.textbox(slide, x, gy + gh / 2.0 - 0.18, 0.44, 0.36, anchor=MSO_ANCHOR.MIDDLE)
        h.run(tf_y.paragraphs[0], y_axis[1][:8], fg_muted, bold=True, size=9.0, font=f_m)

        # Plotted proportional circles
        pts_b = bubbles or [(0.74, 0.78, 0.9, "Core Focus", True), (0.30, 0.72, 0.65, "Quick Win", False),
                            (0.68, 0.32, 0.55, "Monitor", False), (0.24, 0.28, 0.42, "Defer", False)]
        for bx_f, by_f, bw_f, blbl, is_acc in pts_b:
            r_in = 0.22 + 0.32 * max(0.1, min(1.0, bw_f))
            bcx = gx + max(0.08, min(0.92, bx_f)) * gw_in
            bcy = gy + (1.0 - max(0.08, min(0.92, by_f))) * gh
            bc = ("accent1", None, None, 86) if is_acc else (("accent2", None, None, 72) if dark else ("dk2", None, None, 75))
            h.shape(slide, MSO_SHAPE.OVAL, bcx - r_in, bcy - r_in, r_in * 2, r_in * 2, f=bc, ln="lt1", lw=1.2)
            tf_bl = h.textbox(slide, bcx - r_in * 0.9, bcy - 0.18, r_in * 1.8, 0.36, anchor=MSO_ANCHOR.MIDDLE)
            pbl = tf_bl.paragraphs[0]; pbl.alignment = PP_ALIGN.CENTER
            h.run(pbl, blbl, "lt1", bold=True, size=9.5, font=f_h)

        # Compact right-side legend
        lx = gx + gw_in + 0.32
        h.layered_card(slide, lx, gy, leg_w, gh, f="dk2" if dark else "lt1", radius=0.14,
                       rim=("lt1", None, None, 14) if dark else ("tx1", 12, 88), shadow_cfg={"blur": 8, "dist": 2, "alpha": 8})
        tf_lg = h.textbox(slide, lx + 0.18, gy + 0.18, leg_w - 0.36, gh - 0.36)
        h.run(tf_lg.paragraphs[0], "KEY POSITIONS", "accent1", bold=True, size=9.5, font=f_m)
        for bx_f, by_f, bw_f, blbl, is_acc in pts_b:
            pl = tf_lg.add_paragraph()
            h.para_spacing(pl, before_pt=8)
            h.run(pl, "●  ", "accent1" if is_acc else "accent2", bold=True, size=10.5)
            h.run(pl, blbl, fg_main, bold=True, size=10.5, font=f_h)
        return _tag_infographic(created, "Matrix", style)

    if style == "heatmap":
        gs = max(3, min(5, int(grid_size)))
        leg_w = min(3.75, w * 0.36) if quadrants else 0.0
        gw = w - leg_w - (0.36 if leg_w else 0.0) - 0.44
        gh = height - 0.44
        gx, gy = x + 0.44, y + 0.04
        gap = 0.06
        cw = (gw - gap * (gs - 1)) / gs
        ch = (gh - gap * (gs - 1)) / gs
        # Refined muted semantic ramp (cool low -> warm amber mid -> deep vermilion high)
        c_low = h.hexof("accent2")
        c_mid = h.hexof("accent3")
        c_hi = h.hexof("accent1")
        sev_labels = ["Low", "Med", "High", "Critical"]
        for r in range(gs):
            for c in range(gs):
                # Row 0 = top (highest Y), Col gs-1 = right (highest X)
                score = ((gs - 1 - r) + c) / max(2 * (gs - 1), 1)
                if score < 0.5:
                    fc = _mix_hex(c_low, c_mid, score * 2.0)
                else:
                    fc = _mix_hex(c_mid, c_hi, (score - 0.5) * 2.0)
                rx0, ry0 = gx + c * (cw + gap), gy + r * (ch + gap)
                cell = h.shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, rx0, ry0, cw, ch, f=fc, ln=None, radius=0.08)
                created.append(cell)
                lbl = sev_labels[min(3, int(score * 3.99))]
                tf_c = h.textbox(slide, rx0 + 0.04, ry0 + 0.04, cw - 0.08, ch - 0.08, anchor=MSO_ANCHOR.MIDDLE)
                pc = tf_c.paragraphs[0]; pc.alignment = PP_ALIGN.CENTER
                h.run(pc, lbl, "lt1", bold=True, size=9.5, font=f_m)
        tf_x = h.textbox(slide, gx, gy + gh + 0.10, gw, 0.28)
        px = tf_x.paragraphs[0]; px.alignment = PP_ALIGN.CENTER
        h.run(px, f"{x_axis[0]}   →   {x_axis[1]}", fg_muted, bold=True, size=9.5, font=f_m)
        if quadrants:
            lx = gx + gw + 0.36
            rh = gh / len(quadrants)
            for i, (qt, qb) in enumerate(quadrants):
                ry = gy + i * rh
                h.layered_card(slide, lx, ry + 0.04, leg_w, rh - 0.10, f="dk2" if dark else "lt1", radius=0.12,
                               rim=("lt1", None, None, 14) if dark else ("tx1", 12, 88), shadow_cfg={"blur": 6, "dist": 2, "alpha": 6})
                tf_q = h.textbox(slide, lx + 0.16, ry + 0.10, leg_w - 0.32, rh - 0.22, anchor=MSO_ANCHOR.MIDDLE)
                h.run(tf_q.paragraphs[0], qt, "accent1" if i == 0 else fg_main, bold=True, size=11.0, font=f_h)
                if qb:
                    pq = tf_q.add_paragraph()
                    h.para_spacing(pq, before_pt=2)
                    h.line_spacing(pq, 1.15)
                    h.run(pq, qb, fg_sub, size=9.6, font=font)
        return _tag_infographic(created, "Matrix", style)

    # Default: 'crosshair_quad' — directional crosshair axes framing 4 soft-tinted architectural quadrant cards
    pad_l, pad_b = 0.56, 0.40
    gx, gy = x + pad_l, y + 0.06
    gw, gh = w - pad_l, height - pad_b - 0.06
    gap = 0.26
    qw, qh = (gw - gap) / 2.0, (gh - gap) / 2.0

    # Crosshair axes with arrowheads
    axis_c = ("lt1", None, None, 32) if dark else ("tx1", 32, 68)
    created.append(h.freeform(slide, [(gx, gy + qh + gap / 2), (gx + gw, gy + qh + gap / 2)], f=None, ln=axis_c, lw=1.25, closed=False, arrow=True))
    h.freeform(slide, [(gx + qw + gap / 2, gy + gh), (gx + qw + gap / 2, gy)], f=None, ln=axis_c, lw=1.25, closed=False, arrow=True)

    q_list = list(quadrants[:4]) + [("", "")] * max(0, 4 - len(quadrants))
    coords = [(gx, gy), (gx + qw + gap, gy), (gx, gy + qh + gap), (gx + qw + gap, gy + qh + gap)]
    chosen_cs = (
        pick_card_style(subject=subject, dark=dark, seed=seed)
        if card_style == "auto" else card_style
    )
    for i, (qx, qy) in enumerate(coords):
        qt, qb = q_list[i]
        is_hi = (i == highlight_idx)
        if chosen_cs:
            _, c_shapes = styled_container(
                slide, qx, qy, qw, qh, qt, qb, badge=f"0{i+1}",
                style=chosen_cs, dark=dark, spotlight=is_hi,
                font=font, font_heavy=f_h, mono_font=f_m,
            )
            created.extend(c_shapes)
            continue
        hi_grad = [h.hexof("accent1"), _mix_hex(h.hexof("accent1"), "#000000", 0.34)]
        card = h.layered_card(
            slide, qx, qy, qw, qh,
            grad_stops=hi_grad if is_hi else None,
            f=None if is_hi else ("dk2" if dark else "lt1"),
            radius=0.16,
            rim=("lt1", None, None, 26) if is_hi else (("lt1", None, None, 14) if dark else ("tx1", 12, 88)),
            shadow_cfg={"blur": 14 if is_hi else 8, "dist": 4 if is_hi else 2, "alpha": 16 if is_hi else 7},
        )
        created.append(card)
        fg_t = "lt1" if (is_hi or dark) else "dk1"
        fg_d = ("lt1", None, None, 84) if (is_hi or dark) else "dk2"
        tf = h.textbox(slide, qx + 0.24, qy + 0.20, qw - 0.48, qh - 0.40)
        h.run(tf.paragraphs[0], f"0{i+1}   ", ("lt1", None, None, 72) if is_hi else "accent1", bold=True, size=9.8, font=f_m)
        h.run(tf.paragraphs[0], qt, fg_t, bold=True, size=13.5, font=f_h)
        if qb:
            p1 = tf.add_paragraph()
            h.para_spacing(p1, before_pt=6)
            h.line_spacing(p1, 1.24)
            h.run(p1, qb, fg_d, size=10.5, font=font)

    # External axis labels
    tf_x = h.textbox(slide, gx, gy + gh + 0.08, gw, 0.28)
    px = tf_x.paragraphs[0]; px.alignment = PP_ALIGN.CENTER
    h.run(px, f"{x_axis[0]}    →    {x_axis[1]}", fg_muted, bold=True, size=9.5, font=f_m)
    tf_yt = h.textbox(slide, x, gy + 0.10, pad_l - 0.08, 0.50)
    h.run(tf_yt.paragraphs[0], y_axis[1], fg_muted, bold=True, size=9.0, font=f_m)
    tf_yb = h.textbox(slide, x, gy + gh - 0.55, pad_l - 0.08, 0.50, anchor=MSO_ANCHOR.BOTTOM)
    h.run(tf_yb.paragraphs[0], y_axis[0], fg_muted, bold=True, size=9.0, font=f_m)
    return _tag_infographic(created, "Matrix", style)


# ---------------------------------------------------------------- 11. Designed Component Hub / Ecosystem
def designed_components(
    slide, x: float, y: float, w: float, height: float,
    center: Tuple[str, str],
    components: Sequence[Tuple[str, str]],
    style: str = "hex_cluster",
    dark: bool = False,
    font: Optional[str] = None,
    font_heavy: Optional[str] = None,
    mono_font: Optional[str] = None,
    card_style: Optional[str] = None,
    subject: str = "",
    seed: Optional[object] = None,
):
    """Render an agency-grade component/ecosystem diagram in one of 3 Pinterest-proven styles:
      - 'hex_cluster': Minimalist honeycomb (1 bold accent focal hexagon surrounded by 4–6 clean peripheral hexagons + descriptions).
      - 'radial_hub': Central circular anchor hub connected via dot-terminated hairline spokes to 4–6 outer component callouts.
      - 'ecosystem_rings': Multi-ring concentric core flanked by curved translucent left Input & right Output bands.

    `center`: `(title, subtitle)`; `components`: sequence of `(title, body)` (`4–6` items).
    """
    n = len(components)
    if n == 0:
        return []
    created = []
    fg_main = "lt1" if dark else "dk1"
    fg_sub = ("lt1", None, None, 76) if dark else "dk2"
    f_h = font_heavy or font
    f_m = mono_font or font

    cx_m = x + w / 2.0
    cy_m = y + height / 2.0

    if style == "ecosystem_rings":
        core_r = min(height * 0.36, w * 0.16, 1.55)
        band_w = min(w * 0.28, 3.10)
        # Concentric SVG core + left/right curved flow bands
        vw, vh = 1200.0, round(1200.0 * (height / max(w, 0.1)), 1)
        scx, scy = vw / 2.0, vh / 2.0
        sr = vh * 0.34
        c1, c2 = "#" + h.hexof("accent1"), "#" + h.hexof("accent2")
        svg = (
            f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {vw:.0f} {vh:.0f}">'
            f'<circle cx="{scx:.1f}" cy="{scy:.1f}" r="{sr*1.28:.1f}" fill="{c2}" fill-opacity="0.12" stroke="{c2}" stroke-opacity="0.35" stroke-width="2" stroke-dasharray="5 5"/>'
            f'<circle cx="{scx:.1f}" cy="{scy:.1f}" r="{sr:.1f}" fill="{c1}" fill-opacity="0.18" stroke="{c1}" stroke-opacity="0.55" stroke-width="2.5"/>'
            f'<circle cx="{scx:.1f}" cy="{scy:.1f}" r="{sr*0.64:.1f}" fill="{c1}" fill-opacity="0.92"/>'
            f'<path d="M {scx - sr*1.85:.1f} {scy - sr*1.05:.1f} Q {scx - sr*1.35:.1f} {scy:.1f} {scx - sr*1.85:.1f} {scy + sr*1.05:.1f}" fill="none" stroke="{c2}" stroke-opacity="0.65" stroke-width="8" stroke-linecap="round"/>'
            f'<path d="M {scx + sr*1.85:.1f} {scy - sr*1.05:.1f} Q {scx + sr*1.35:.1f} {scy:.1f} {scx + sr*1.85:.1f} {scy + sr*1.05:.1f}" fill="none" stroke="{c1}" stroke-opacity="0.75" stroke-width="8" stroke-linecap="round"/>'
            '</svg>'
        )
        created.append(_render_inline_svg(slide, svg, x, y, w, height, "ecorings", px=1600,
                                          alt_text=f"Concentric ecosystem hub centered on {center[0]} with {n} components."))
        tf_c = h.textbox(slide, cx_m - core_r * 0.72, cy_m - 0.48, core_r * 1.44, 0.96, anchor=MSO_ANCHOR.MIDDLE)
        pc0 = tf_c.paragraphs[0]; pc0.alignment = PP_ALIGN.CENTER
        h.run(pc0, center[0], "lt1", bold=True, size=13.5, font=f_h)
        if center[1]:
            pc1 = tf_c.add_paragraph(); pc1.alignment = PP_ALIGN.CENTER
            h.run(pc1, center[1], ("lt1", None, None, 82), size=9.5, font=f_m)

        left_items = components[:(n + 1) // 2]
        right_items = components[(n + 1) // 2:]
        for side_idx, group in enumerate((left_items, right_items)):
            is_left = (side_idx == 0)
            gx = x if is_left else (x + w - band_w)
            slot_h = height / max(len(group), 1)
            for i, (ct, cb) in enumerate(group):
                gy = y + i * slot_h
                tf = h.textbox(slide, gx, gy + 0.06, band_w, slot_h - 0.12, anchor=MSO_ANCHOR.MIDDLE)
                p0 = tf.paragraphs[0]; p0.alignment = PP_ALIGN.RIGHT if is_left else PP_ALIGN.LEFT
                h.run(p0, ct, "accent2" if is_left else "accent1", bold=True, size=12.0, font=f_h)
                if cb:
                    p1 = tf.add_paragraph(); p1.alignment = p0.alignment
                    h.para_spacing(p1, before_pt=2); h.line_spacing(p1, 1.18)
                    h.run(p1, cb, fg_sub, size=9.8, font=font)
        return _tag_infographic(created, "Components", style)

    if style == "radial_hub":
        # Sculpted 3-layer orbital glass hub + tactile component cards flanking left & right (NOT skinny SmartArt!)
        hub_r = min(height * 0.25, 1.18)
        orbit_r = hub_r + 0.34
        # Outer dashed orbital ring + glowing mid-halo + deep sculptural core
        h.shape(slide, MSO_SHAPE.OVAL, cx_m - orbit_r, cy_m - orbit_r, orbit_r * 2, orbit_r * 2,
                f=None, ln=("accent2", None, None, 38), lw=1.1, dash="dot")
        h.shape(slide, MSO_SHAPE.OVAL, cx_m - (hub_r + 0.14), cy_m - (hub_r + 0.14), (hub_r + 0.14) * 2, (hub_r + 0.14) * 2,
                f=("accent1", None, None, 14), ln=("accent1", None, None, 34), lw=0.9)
        hub = h.shape(slide, MSO_SHAPE.OVAL, cx_m - hub_r, cy_m - hub_r, hub_r * 2, hub_r * 2,
                      ln=("lt1", None, None, 35), lw=1.4)
        hi_g = [h.hexof("accent1"), _mix_hex(h.hexof("accent1"), "#000000", 0.36)]
        h.gradn(hub, hi_g, ang=135)
        h.shadow(hub, blur=20, dist=5, alpha=24, color="dk1")
        created.append(hub)
        tf_c = h.textbox(slide, cx_m - hub_r * 0.86, cy_m - hub_r * 0.65, hub_r * 1.72, hub_r * 1.30, anchor=MSO_ANCHOR.MIDDLE)
        pc0 = tf_c.paragraphs[0]; pc0.alignment = PP_ALIGN.CENTER
        h.run(pc0, center[0], "lt1", bold=True, size=15.0, font=f_h)
        if center[1]:
            pc1 = tf_c.add_paragraph(); pc1.alignment = PP_ALIGN.CENTER
            h.para_spacing(pc1, before_pt=2)
            h.run(pc1, center[1], ("lt1", None, None, 82), bold=True, size=10.0, font=f_m)

        # Tactile component cards flanking left & right with crisp glowing radial pins
        left_n = (n + 1) // 2
        right_n = n - left_n
        card_w = min((w / 2.0) - orbit_r - 0.56, 3.85)
        cs = (pick_card_style(subject=subject, dark=dark, exclude=("folder_tab", "open_text"), seed=seed)
              if card_style == "auto" else (card_style or ("glass_card" if dark else "clean_card")))
        for side_idx, (count, offset) in enumerate(((left_n, 0), (right_n, left_n))):
            is_left = (side_idx == 0)
            gap_y = 0.18
            slot_h = (height - gap_y * max(count - 1, 0)) / max(count, 1)
            card_h = min(slot_h, 1.48)
            y_start = y + (height - (count * card_h + max(count - 1, 0) * gap_y)) / 2.0
            for k in range(count):
                idx = offset + k
                ct, cb = components[idx]
                cy_k = y_start + k * (card_h + gap_y) + card_h / 2.0
                cx_card = x if is_left else (x + w - card_w)
                ang = math.atan2(cy_k - cy_m, (-orbit_r if is_left else orbit_r))
                ax = cx_m + orbit_r * math.cos(ang)
                ay = cy_m + orbit_r * math.sin(ang)
                end_x = (cx_card + card_w) if is_left else cx_card
                pin_c = "accent1" if idx == 0 else "accent2"
                h.radial_pin(slide, ax, ay, end_x, cy_k, color=pin_c, dot_r=0.055, halo_r=0.11, lw=1.05)

                _, c_sp = styled_container(
                    slide, cx_card, cy_k - card_h / 2.0, card_w, card_h,
                    ct, cb, badge=f"{idx+1:02d}", style=cs, dark=dark, spotlight=(idx == 0),
                    accent_c=pin_c, font=font, font_heavy=f_h, mono_font=f_m,
                    align=PP_ALIGN.LEFT,
                )
                created.extend(c_sp)
        return _tag_infographic(created, "Components", style)

    # Default: 'hex_cluster' — minimalist honeycomb (1 accent central hex surrounded by 4–6 clean peripheral hexagons)
    hex_w = min(height * 0.34, w * 0.16, 1.62)
    hex_h = hex_w * 0.88
    dist = hex_h * 1.08

    # Central focal hexagon
    c_hex = h.shape(slide, MSO_SHAPE.HEXAGON, cx_m - hex_w / 2, cy_m - hex_h / 2, hex_w, hex_h,
                    f="accent1", ln=("lt1", None, None, 32), lw=1.2)
    h.shadow(c_hex, blur=16, dist=4, alpha=20, color="dk1")
    created.append(c_hex)
    tf_c = h.textbox(slide, cx_m - hex_w * 0.42, cy_m - hex_h * 0.38, hex_w * 0.84, hex_h * 0.76, anchor=MSO_ANCHOR.MIDDLE)
    pc0 = tf_c.paragraphs[0]; pc0.alignment = PP_ALIGN.CENTER
    h.run(pc0, center[0], "lt1", bold=True, size=12.5, font=f_h)
    if center[1]:
        pc1 = tf_c.add_paragraph(); pc1.alignment = PP_ALIGN.CENTER
        h.run(pc1, center[1], ("lt1", None, None, 80), size=9.0, font=f_m)

    # Place peripheral hexagons at clean honeycomb positions; group flanking descriptions cleanly by side (0% overlap!)
    angles_deg = [-90, -30, 30, 90, 150, 210][:n] if n == 6 else [(-90 + k * (360.0 / n)) for k in range(n)]
    flank_w = max(1.80, (w / 2.0) - (dist + hex_w * 0.55) - 0.36)
    left_flanks = []
    right_flanks = []
    for i, (ct, cb) in enumerate(components[:6]):
        ang = math.radians(angles_deg[i])
        hx = cx_m + dist * 1.12 * math.cos(ang)
        hy = cy_m + dist * 1.05 * math.sin(ang)
        p_hex = h.shape(slide, MSO_SHAPE.HEXAGON, hx - hex_w / 2, hy - hex_h / 2, hex_w, hex_h,
                        f="dk2" if dark else "lt1",
                        ln=("lt1", None, None, 22) if dark else ("tx1", 16, 84), lw=1.1)
        h.shadow(p_hex, blur=10, dist=3, alpha=10, color="dk1")
        created.append(p_hex)
        tf_h = h.textbox(slide, hx - hex_w * 0.40, hy - hex_h * 0.38, hex_w * 0.80, hex_h * 0.76, anchor=MSO_ANCHOR.MIDDLE)
        ph0 = tf_h.paragraphs[0]; ph0.alignment = PP_ALIGN.CENTER
        h.run(ph0, f"0{i+1}", "accent1", bold=True, size=9.5, font=f_m)
        ph1 = tf_h.add_paragraph(); ph1.alignment = PP_ALIGN.CENTER
        h.para_spacing(ph1, before_pt=2)
        h.run(ph1, ct, fg_main, bold=True, size=10.5, font=f_h)

        if cb and flank_w >= 1.80:
            is_left = (math.cos(ang) < -0.05) or (abs(math.cos(ang)) <= 0.05 and math.sin(ang) < 0)
            (left_flanks if is_left else right_flanks).append((hy, i, ct, cb, hx))

    for is_left, grp in ((True, sorted(left_flanks)), (False, sorted(right_flanks))):
        if not grp:
            continue
        slot_h = height / len(grp)
        tx = x if is_left else (x + w - flank_w)
        al = PP_ALIGN.RIGHT if is_left else PP_ALIGN.LEFT
        for k, (hy, idx, ct, cb, hx) in enumerate(grp):
            ty_mid = y + (k + 0.5) * slot_h
            lead_x0 = (hx - hex_w * 0.48) if is_left else (hx + hex_w * 0.48)
            lead_x1 = (tx + flank_w + 0.08) if is_left else (tx - 0.08)
            h.radial_pin(slide, lead_x0, hy, lead_x1, ty_mid, color="accent2", dot_r=0.04, halo_r=0.08, lw=0.8)
            tf_d = h.textbox(slide, tx, ty_mid - slot_h * 0.40, flank_w, slot_h * 0.80, anchor=MSO_ANCHOR.MIDDLE)
            pd0 = tf_d.paragraphs[0]; pd0.alignment = al
            h.run(pd0, f"0{idx+1}  {ct}" if not is_left else f"{ct}  0{idx+1}", fg_main, bold=True, size=10.5, font=f_h)
            pd1 = tf_d.add_paragraph(); pd1.alignment = al
            h.para_spacing(pd1, before_pt=2); h.line_spacing(pd1, 1.15)
            h.run(pd1, cb, fg_sub, size=9.6, font=font)
    return _tag_infographic(created, "Components", style)

