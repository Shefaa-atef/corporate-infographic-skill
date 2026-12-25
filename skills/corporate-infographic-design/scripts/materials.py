"""Topic materials: tactile full-slide backgrounds in the deck's own palette, drawn in code (no downloads).

A material gives a deck a world that fits its topic instead of a flat colour: torn paper for history and
social causes, gold-mended cracks for repair and resilience, woven fabric for heritage and craft, plaster
for construction and cities, brushed metal for industry and technology. Use it on the cover, one section
slide and the closing slide; keep the slides with charts calm.

    import materials
    materials.background(s, S, "torn", field="accent1", out_dir="assets")   # paints the slide
    materials.for_topic("rebuilding trust after a merger")                   # -> "kintsugi"
"""
from __future__ import annotations

import hashlib
import os
import re
import sys
from typing import Optional

import numpy as np
from PIL import Image, ImageChops, ImageDraw, ImageFilter

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import pptx_helpers as h  # noqa: E402
from style_dna import H, W  # noqa: E402

MATERIALS = ("paper", "torn", "kintsugi", "fabric", "plaster", "metal")
GOLD = (201, 162, 74)

_TOPICS = [
    ("kintsugi", r"repair|recover|resilien|trust|heal|mental|merger|turnaround|restor|mend|crisis"),
    ("torn", r"histor|archive|refugee|justice|rights|campaign|news|journal|educat|school|teacher|book|librar|story|charit|donat"),
    ("fabric", r"herit|craft|fashion|textile|culture|community|tradition|hospitality|hotel|wedding|family"),
    ("paper", r"build|construct|city|cities|urban|housing|real estate|infrastruct|property|architect"),
    ("paper", r"industr|manufactur|energy|automotive|engineer|machine|tech|software|data|insur|bank|financ|logistic|transport"),
    ("paper", r"food|bakery|coffee|restaurant|farm|green|sustainab|organic|health|clinic|hospital|wellness"),
]


def for_topic(topic: str) -> str:
    """The material that suits a topic (first match wins; 'paper' when nothing matches)."""
    for name, rx in _TOPICS:
        if re.search(rx, topic.lower()):
            return name
    return "paper"


def _rgb(S, role: str) -> tuple:
    hx = S.palette.get(role, role).lstrip("#")
    return tuple(int(hx[i:i + 2], 16) for i in (0, 2, 4))


def _noise(rng, w, hgt, cell: int) -> np.ndarray:
    """Smooth value noise in -1..1 with features about `cell` pixels wide."""
    small = rng.integers(0, 256, (max(2, hgt // cell + 2), max(2, w // cell + 2)), dtype=np.uint8)
    im = Image.fromarray(small).resize((w, hgt), Image.BICUBIC)
    return np.asarray(im, dtype=np.float32) / 127.5 - 1


def _shade(base: tuple, field: np.ndarray, amount: float) -> Image.Image:
    a = np.asarray(base, dtype=np.float32)[None, None, :] + field[:, :, None] * amount
    return Image.fromarray(np.clip(a, 0, 255).astype(np.uint8))


def _grain(rng, w, hgt) -> np.ndarray:
    return _noise(rng, w, hgt, 1) * 0.55 + _noise(rng, w, hgt, 5) * 0.3 + _noise(rng, w, hgt, 160) * 0.35


def _edge(rng, n: int, rough: float) -> np.ndarray:
    """1-D ragged line: broad waves plus fine fibres."""
    out = np.zeros(n, dtype=np.float32)
    for cell, amp in ((260, 1.0), (70, 0.45), (18, 0.2), (5, 0.1)):
        k = rng.uniform(-1, 1, n // cell + 3)
        out += amp * np.interp(np.arange(n) / cell, np.arange(len(k)), k)
    return out * rough


def _cracks(rng, w, hgt, side: str) -> list:
    """Branching crack lines that start at one side and stay in the outer 45% of the slide."""
    lines = []
    ox = w * (0.93 if side == "right" else 0.07)
    oy = hgt * rng.uniform(0.35, 0.6)
    sgn = -1 if side == "right" else 1
    for ang in np.linspace(-1.45, 1.45, 6) + rng.uniform(-0.15, 0.15, 6):
        x, y, a, width = ox, oy, ang, rng.uniform(5, 9)
        pts = [(x, y)]
        reach = w * rng.uniform(0.2, 0.36)
        gone = 0.0
        while gone < reach and -60 < y < hgt + 60:
            step = rng.uniform(28, 70)
            a += rng.uniform(-0.42, 0.42)
            a = float(np.clip(a, ang - 0.5, ang + 0.5))
            x += sgn * np.cos(a) * step
            y += np.sin(a) * step
            gone += step
            pts.append((x, y))
            if rng.random() < 0.16 and len(pts) > 3:
                b = a + rng.choice([-1, 1]) * rng.uniform(0.5, 0.9)
                bx, by, bp = x, y, [(x, y)]
                for _ in range(rng.integers(2, 6)):
                    st = rng.uniform(22, 50)
                    b += rng.uniform(-0.3, 0.3)
                    bx += sgn * np.cos(b) * st
                    by += np.sin(b) * st
                    bp.append((bx, by))
                lines.append((bp, width * 0.5))
        lines.append((pts, width))
    return lines


def render(kind: str, S, field: str = "accent1", side: str = "right", out: Optional[str] = None,
           seed: Optional[int] = None, px: int = 1920) -> str:
    """Draw a material as a JPEG and return its path. field: palette slot of the main colour. side: where
    the feature (torn edge, cracks) sits, so the title goes on the other side."""
    if kind not in MATERIALS:
        raise ValueError(f"unknown material '{kind}'; use one of {MATERIALS}")
    w, hgt = px, round(px * H / W)
    seed = S.seed if seed is None else seed
    rng = np.random.default_rng(int(hashlib.sha1(f"{kind}{seed}{field}{side}".encode()).hexdigest()[:8], 16))
    base = _rgb(S, field)
    lum = sum(base) / 3
    amt = 7 if lum > 128 else 9
    if kind == "paper":
        im = _shade(base, _grain(rng, w, hgt), amt)
    elif kind == "torn":
        im = _shade(base, _grain(rng, w, hgt), amt)
        under = _rgb(S, "lt1") if lum < 200 else _rgb(S, "accent2")
        paper = _shade(under, _grain(rng, w, hgt), 6)
        core = _shade((250, 248, 242), _grain(rng, w, hgt), 5)          # the white fibre of a torn sheet
        x0 = w * (0.60 if side == "right" else 0.40)
        e1 = x0 + _edge(rng, hgt, 34)
        lip = 15 + np.abs(_edge(rng, hgt, 15))
        xs = np.arange(w)[None, :]
        if side == "right":
            m_paper, m_core = xs > (e1 + lip)[:, None], xs > e1[:, None]
        else:
            m_paper, m_core = xs < (e1 - lip)[:, None], xs < e1[:, None]
        core_mask = Image.fromarray((m_core * 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(0.8))
        shadow = core_mask.resize((w // 4, hgt // 4)).filter(ImageFilter.GaussianBlur(6)).resize((w, hgt))
        shadow = ImageChops.offset(shadow, -7 if side == "right" else 7, 7).point(lambda v: int(v * 0.45))
        im.paste(Image.new("RGB", (w, hgt), (0, 0, 0)), (0, 0), shadow)
        im.paste(core, (0, 0), core_mask)
        im.paste(paper, (0, 0), Image.fromarray((m_paper * 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(0.8)))
    elif kind == "kintsugi":
        im = _shade(base, _grain(rng, w, hgt), amt)
        lines = _cracks(rng, w, hgt, side)
        mask = Image.new("L", (w, hgt), 0)
        d = ImageDraw.Draw(mask)
        for pts, width in lines:
            for i in range(len(pts) - 1):
                ww = max(2, round(width * (1 - 0.65 * i / len(pts))))
                d.line([pts[i], pts[i + 1]], fill=255, width=ww)
                r = ww / 2
                d.ellipse([pts[i][0] - r, pts[i][1] - r, pts[i][0] + r, pts[i][1] + r], fill=255)
        mask = mask.filter(ImageFilter.GaussianBlur(0.9))
        dark = ImageChops.offset(mask, 3, 4).filter(ImageFilter.GaussianBlur(3)).point(lambda v: int(v * 0.5))
        im.paste(Image.new("RGB", (w, hgt), (0, 0, 0)), (0, 0), dark)
        gold = _shade(GOLD, _noise(rng, w, hgt, 40) + 0.5 * _noise(rng, w, hgt, 3), 34)
        im.paste(gold, (0, 0), mask)
    elif kind == "fabric":
        yy, xx = np.mgrid[0:hgt, 0:w].astype(np.float32)
        weave = np.where(((xx // 4 + yy // 4) % 2) > 0, np.sin(xx * np.pi / 4), np.sin(yy * np.pi / 4))
        thread = _noise(rng, w, 1, 3)[:1].repeat(hgt, 0) + _noise(rng, hgt, 1, 3)[0][:, None]
        im = _shade(base, weave * 0.8 + thread * 0.55 + _noise(rng, w, hgt, 220) * 0.9, amt)
    elif kind == "plaster":
        f = _noise(rng, w, hgt, 320) + 0.6 * _noise(rng, w, hgt, 90) + 0.35 * _noise(rng, w, hgt, 22)
        gy, gx = np.gradient(f)
        im = _shade(base, f * 0.7 + (gx + gy) * 13 + _noise(rng, w, hgt, 1) * 0.3, amt)
    else:  # metal
        streak = np.asarray(Image.fromarray(rng.integers(0, 256, (hgt, w // 60 + 2), dtype=np.uint8))
                            .resize((w, hgt), Image.BICUBIC), dtype=np.float32) / 127.5 - 1
        sheen = np.sin(np.linspace(0, np.pi * 2.2, w))[None, :].repeat(hgt, 0)
        im = _shade(base, streak * 0.7 + sheen * 1.8, amt)
    out = out or os.path.join("assets", f"material_{kind}_{field}_{side}_{seed}.jpg")
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    im.save(out, quality=88)
    return out


def background(s, S, kind: str, field: str = "accent1", side: str = "right", out_dir: str = "assets",
               seed: Optional[int] = None):
    """Paint a material over the slide's background. Call it right after sd.blank(), before any content
    (decorative picture, marked as texture)."""
    path = render(kind, S, field, side, os.path.join(out_dir, f"material_{kind}_{field}_{side}_{S.seed}.jpg"), seed)
    pic = s.shapes.add_picture(path, 0, 0, h.Inches(W), h.Inches(H))
    pic.name = "Background_texture"
    h.slide_fill(s, field)                                  # what the words stand on, for programs and checks that read the colour
    try:
        h.mark_decorative(pic)
    except AttributeError:
        pic._element.nvPicPr.cNvPr.set("descr", "")
    return pic
