"""Light art: flat abstract images drawn in code, in the deck's palette, for a cover or panel that has no photo.

    import hero_art
    path = hero_art.render("light_streaks", S, 6.0, 7.5, "work/art.png")
    sl.photo_or_art(s, S, x, y, w, hgt, art="light_streaks")          # the same, placed in one call

kinds: light_streaks (a curtain of soft vertical light), aurora (a slow colour gradient), rings (thin concentric
lines). Made for each deck while it is built: no internet, no image tool, nothing stored. Images hold no text. When the
topic has an object, a place or a figure, show that instead: light art is a surface, not a message.
"""
from __future__ import annotations

import math
import os
from typing import Optional, Tuple

import numpy as np
from PIL import Image

KINDS = ("light_streaks", "aurora", "rings")


def _rgb(hexv: str) -> np.ndarray:
    hexv = hexv.lstrip("#")
    return np.array([int(hexv[i:i + 2], 16) for i in (0, 2, 4)], dtype=np.float32)


def _mix(a, b, t):
    return a * (1 - t) + b * t


def _colours(S, dark: Optional[bool]):
    p = S.palette
    dark = S.dark if dark is None else dark
    bg = _rgb(p["dk1"] if dark else p["lt1"])
    return dict(bg=bg, ink=_rgb(p["lt1"] if dark else p["dk1"]), primary=_rgb(p["accent1"]),
                pop=_rgb(p["accent2"]), tint=_rgb(p["accent3"]), support=_rgb(p["accent4"]),
                deep=_rgb(p["dk2"]), soft=_rgb(p["lt2"]), dark=dark)


def _vivid(C):
    """The most saturated non-background accent (some palettes use ink as accent1)."""
    best, score = C["primary"], -1
    for k in ("primary", "pop", "support", "tint"):
        c = C[k]
        sat = float(c.max() - c.min())
        if sat > score and np.abs(c - C["bg"]).sum() > 120:
            best, score = c, sat
    return best


def _grain(img: np.ndarray, rng: np.random.Generator, amt=4.0):
    n = rng.normal(0, amt, img.shape[:2]).astype(np.float32)[..., None]
    return img + n


def _save(arr: np.ndarray, out: str) -> str:
    os.makedirs(os.path.dirname(os.path.abspath(out)) or ".", exist_ok=True)
    Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8)).save(out)
    return out


def _canvas(w_in, h_in, ppi=150, cap=1800) -> Tuple[int, int]:
    w, h = int(w_in * ppi), int(h_in * ppi)
    k = min(1.0, cap / max(w, h))
    return max(64, int(w * k)), max(64, int(h * k))


def aurora(C, W, H, rng):
    sw, sh = max(32, W // 8), max(32, H // 8)
    yy, xx = np.mgrid[0:sh, 0:sw].astype(np.float32)
    img = np.broadcast_to(C["bg"], (sh, sw, 3)).copy()
    cols = [C["primary"], _vivid(C), C["pop"], C["tint"], C["support"]]
    for i in range(5):
        cx, cy = rng.uniform(0.1, 0.95) * sw, rng.uniform(0.1, 0.95) * sh
        r = rng.uniform(0.16, 0.38) * max(sw, sh)
        a = np.exp(-(((xx - cx) ** 2 + ((yy - cy) * 1.3) ** 2) / (2 * r * r)))[..., None]
        strength = 0.75 if C["dark"] else 0.5
        img = _mix(img, cols[i % len(cols)], a * strength)
    big = np.array(Image.fromarray(np.clip(img, 0, 255).astype(np.uint8)).resize((W, H), Image.BICUBIC),
                   dtype=np.float32)
    return _grain(big, rng, 3.0)


def light_streaks(C, W, H, rng):
    img = np.broadcast_to(C["bg"], (H, W, 3)).astype(np.float32).copy()
    xs = np.arange(W, dtype=np.float32)
    col_profile = np.zeros(W, np.float32)
    for _ in range(int(W / 14)):
        cx = rng.uniform(0, W)
        wdt = rng.uniform(2, 18)
        col_profile += rng.uniform(0.2, 1.0) * np.exp(-((xs - cx) ** 2) / (2 * wdt * wdt))
    col_profile /= col_profile.max() + 1e-6
    yy = np.linspace(0, 1, H, dtype=np.float32)[:, None]
    curve = 0.5 + 0.35 * np.sin(xs / W * math.pi * rng.uniform(1.0, 2.0) + rng.uniform(0, 6))
    v = np.exp(-((yy - curve[None, :]) ** 2) / 0.05) * 0.65 + (1 - yy) * 0.25
    inten = (col_profile[None, :] * v)[..., None]
    c1, c2 = _vivid(C), C["pop"]
    tint = _mix(c1, c2, (xs / W)[None, :, None])
    target = tint if C["dark"] else C["bg"] * 0.2 + tint * 0.8
    img = _mix(img, target, np.clip(inten * 1.3, 0, 1))
    img += (inten ** 3) * 140 * (1 if C["dark"] else 0.5)
    return _grain(img, rng, 3.0)


def rings(C, W, H, rng):
    img = aurora(C, W, H, rng) * 0.5 + C["bg"] * 0.5
    yy, xx = np.mgrid[0:H, 0:W].astype(np.float32)
    cx, cy = rng.uniform(0.55, 0.85) * W, rng.uniform(0.35, 0.65) * H
    dist = np.sqrt((xx - cx) ** 2 + (yy - cy) ** 2)
    col = _vivid(C)
    for i in range(9):
        r = min(W, H) * (0.08 + i * 0.075)
        band = np.exp(-((dist - r) ** 2) / (2 * (1.2 + i * 0.25) ** 2))[..., None]
        img = _mix(img, col if i % 3 else C["pop"], band * (0.85 - i * 0.07))
    core = np.exp(-(dist / (min(W, H) * 0.07)) ** 2)[..., None]
    img = _mix(img, C["pop"], core * 0.8)
    return _grain(img, rng, 2.5)


_FUNCS = dict(light_streaks=light_streaks, aurora=aurora, rings=rings)


def render(kind: str, S, w_in: float, h_in: float, out: str, seed: Optional[int] = None,
           dark: Optional[bool] = None, ppi: int = 150) -> str:
    """Draw one hero image (PNG) sized for a w_in x h_in inch frame and return its path."""
    if kind not in _FUNCS:
        raise ValueError(f"unknown hero art {kind!r}; choose from {KINDS}")
    rng = np.random.default_rng(S.seed * 1000 + (seed or 0))
    W, H = _canvas(w_in, h_in, ppi)
    C = _colours(S, dark)
    return _save(_FUNCS[kind](C, W, H, rng), out)
