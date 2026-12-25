"""Photographic image crafting pipeline for corporate infographic PPTX decks.

Provides:
- remove_bg(): Clean transparent cutout extraction (uses rembg when installed, otherwise
  border-seeded flood-fill + feathered alpha + edge color defringing — zero white/green halos).
- cover_crop(): Aspect-ratio-locked focal crop (zero stretching).
- mask_image(): 4x supersampled anti-aliased RGBA sculptural photo masks:
  concave_notch, pill, arch, leaf, chamfer, hexagon, diamond, circle, rounded, louver_strips.
- bw_contrast(), duotone(): Cohesive photographic color grading.
- frosted_crop(), fluted_glass(), directional_fade(): Optical glass & text-legibility scrims.
- add_ground_shadow(): Studio elliptical contact shadow beneath transparent cutouts.
"""

from __future__ import annotations

import argparse
import collections
import math
import os
from typing import Tuple

import numpy as np
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter


def _hex_rgb(h: str) -> np.ndarray:
    s = h.strip().lstrip("#")
    if len(s) != 6:
        raise ValueError(f"Expected 6-digit hex color, got {h!r}")
    return np.array([int(s[i : i + 2], 16) for i in (0, 2, 4)], dtype=np.float64)


def _ensure_parent(dst: str):
    parent = os.path.dirname(os.path.abspath(dst))
    if parent:
        os.makedirs(parent, exist_ok=True)


# ---------------------------------------------------------------- cropping
def cover_crop(src: str, dst: str, aspect_w: float, aspect_h: float, focus: Tuple[float, float] = (0.5, 0.5)) -> str:
    """Crop src cleanly to exact aspect_w:aspect_h ratio without distortion."""
    im = Image.open(src)
    iw, ih = im.size
    target_r = aspect_w / max(aspect_h, 1e-4)
    src_r = iw / max(ih, 1e-4)
    if src_r > target_r:
        nw = int(round(ih * target_r))
        left = int(round((iw - nw) * focus[0]))
        box = (left, 0, left + nw, ih)
    else:
        nh = int(round(iw / target_r))
        top = int(round((ih - nh) * focus[1]))
        box = (0, top, iw, top + nh)
    _ensure_parent(dst)
    out = im.crop(box)
    if dst.lower().endswith((".jpg", ".jpeg")):
        out.convert("RGB").save(dst, quality=92)
    else:
        out.save(dst)
    return dst


# ---------------------------------------------------------------- transparent cutout / BG removal
def remove_bg(
    src: str, dst: str,
    mode: str = "auto",
    tol: float = 30.0,
    feather: float = 1.2,
    trim: bool = True,
) -> str:
    """Remove solid/studio/chroma background cleanly into an RGBA transparent cutout PNG.

    mode:
      - 'auto': uses neural `rembg` if installed, otherwise border flood-fill + alpha defringing.
      - 'rembg': force rembg neural removal.
      - 'flood': pure-Python border flood-fill (ideal for studio-isolated white/dark/chroma AI renders).
    """
    _ensure_parent(dst)
    if mode in ("auto", "rembg"):
        try:
            from rembg import remove as rembg_remove
            im = Image.open(src).convert("RGBA")
            res = rembg_remove(im)
            if trim:
                bbox = res.getbbox()
                if bbox:
                    res = res.crop(bbox)
            res.save(dst)
            return dst
        except ImportError:
            if mode == "rembg":
                raise

    im = Image.open(src).convert("RGBA")
    arr = np.array(im, dtype=np.float64)
    h, w, _ = arr.shape
    rgb = arr[..., :3]

    # Sample 4 corners & perimeter to estimate background color robustly
    border = np.concatenate([
        rgb[0, :, :], rgb[-1, :, :], rgb[:, 0, :], rgb[:, -1, :]
    ], axis=0)
    bg_rgb = np.median(border, axis=0)

    dist = np.linalg.norm(rgb - bg_rgb[None, None, :], axis=-1)
    bg_candidate = dist <= tol

    # Connected-component BFS starting strictly from image edges (preserves interior white details!)
    visited = np.zeros((h, w), dtype=bool)
    q = collections.deque()
    for x in range(w):
        if bg_candidate[0, x]:
            visited[0, x] = True
            q.append((0, x))
        if bg_candidate[h - 1, x] and not visited[h - 1, x]:
            visited[h - 1, x] = True
            q.append((h - 1, x))
    for y in range(h):
        if bg_candidate[y, 0] and not visited[y, 0]:
            visited[y, 0] = True
            q.append((y, 0))
        if bg_candidate[y, w - 1] and not visited[y, w - 1]:
            visited[y, w - 1] = True
            q.append((y, w - 1))

    while q:
        cy, cx = q.popleft()
        for ny, nx in ((cy - 1, cx), (cy + 1, cx), (cy, cx - 1), (cy, cx + 1)):
            if 0 <= ny < h and 0 <= nx < w and not visited[ny, nx] and bg_candidate[ny, nx]:
                visited[ny, nx] = True
                q.append((ny, nx))

    alpha = np.where(visited, 0.0, arr[..., 3])

    # Soft edge transition + color decontamination (kills ugly white/green halos!)
    if feather > 0:
        a_img = Image.fromarray(alpha.astype(np.uint8))
        # Slightly contract then softly feather the silhouette boundary
        eroded = a_img.filter(ImageFilter.MinFilter(3))
        soft = eroded.filter(ImageFilter.GaussianBlur(feather))
        soft_arr = np.array(soft, dtype=np.float64)
        # Keep solid interior untouched; smooth only boundary band
        alpha = np.minimum(alpha, soft_arr)

        # Defringe partial-alpha boundary pixels by un-mixing background tint
        edge = (alpha > 5) & (alpha < 245)
        if np.any(edge):
            af = np.clip(alpha[edge] / 255.0, 0.15, 1.0)[:, None]
            rgb[edge] = np.clip((rgb[edge] - (1.0 - af) * bg_rgb[None, :]) / af, 0, 255)

    out_arr = np.dstack([rgb, alpha]).clip(0, 255).astype(np.uint8)
    out = Image.fromarray(out_arr, "RGBA")
    if trim:
        bbox = out.getbbox()
        if bbox:
            out = out.crop(bbox)
    out.save(dst)
    return dst


def add_ground_shadow(src: str, dst: str, blur: int = 24, opacity: float = 0.28, pad_bottom: float = 0.12) -> str:
    """Add a realistic grounded elliptical studio contact shadow directly under a transparent cutout PNG."""
    im = Image.open(src).convert("RGBA")
    w, h = im.size
    extra_h = int(round(h * pad_bottom)) + blur
    canvas = Image.new("RGBA", (w + blur * 2, h + extra_h), (0, 0, 0, 0))

    sh = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(sh)
    ew = int(w * 0.72)
    eh = max(14, int(h * 0.07))
    ex0 = (canvas.width - ew) // 2
    ey0 = h - eh // 2
    d.ellipse((ex0, ey0, ex0 + ew, ey0 + eh), fill=(15, 23, 42, int(255 * opacity)))
    sh = sh.filter(ImageFilter.GaussianBlur(blur))

    canvas = Image.alpha_composite(canvas, sh)
    canvas.paste(im, (blur, 0), im)
    _ensure_parent(dst)
    canvas.save(dst)
    return dst


# ---------------------------------------------------------------- sculptural alpha masks (4x SSAA)
def _arc(cx, cy, r, a0, a1, steps=24):
    return [
        (cx + r * math.cos(math.radians(a0 + (a1 - a0) * i / steps)),
         cy + r * math.sin(math.radians(a0 + (a1 - a0) * i / steps)))
        for i in range(steps + 1)
    ]


def mask_image(
    src: str, dst: str,
    shape: str = "concave_notch",
    aspect: Tuple[float, float] = (4.0, 3.0),
    px: int = 1200,
    radius: float = 0.07,
    notch_corner: str = "tr",
    notch_r: float = 0.18,
    strips: int = 5,
    flip: bool = False,
    focus: Tuple[float, float] = (0.5, 0.5),
) -> str:
    """Crop photo cleanly to aspect and apply a 4x anti-aliased sculptural RGBA alpha mask.

    Shapes: concave_notch, pill, arch, leaf, chamfer, hexagon, diamond, circle, rounded, louver_strips.
    """
    im = Image.open(src).convert("RGBA")
    iw, ih = im.size
    aw, ah = aspect
    target_r = aw / max(ah, 1e-4)
    src_r = iw / max(ih, 1e-4)
    if src_r > target_r:
        nw = int(round(ih * target_r))
        l = int(round((iw - nw) * focus[0]))
        im = im.crop((l, 0, l + nw, ih))
    else:
        nh = int(round(iw / target_r))
        t = int(round((ih - nh) * focus[1]))
        im = im.crop((0, t, iw, t + nh))

    if target_r >= 1.0:
        out_w, out_h = px, max(1, int(round(px / target_r)))
    else:
        out_h, out_w = px, max(1, int(round(px * target_r)))
    im = im.resize((out_w, out_h), Image.LANCZOS)

    ss = 4
    W, H = out_w * ss, out_h * ss
    mask = Image.new("L", (W, H), 0)
    d = ImageDraw.Draw(mask)
    mn = min(W, H)

    if shape == "circle":
        d.ellipse((0, 0, W - 1, H - 1), fill=255)
    elif shape == "pill":
        d.rounded_rectangle((0, 0, W - 1, H - 1), radius=mn // 2, fill=255)
    elif shape == "rounded":
        d.rounded_rectangle((0, 0, W - 1, H - 1), radius=int(mn * radius), fill=255)
    elif shape == "arch":
        r = W // 2
        d.ellipse((0, 0, W - 1, min(W - 1, H - 1)), fill=255)
        d.rectangle((0, min(r, H // 2), W - 1, H - 1), fill=255)
    elif shape == "chamfer":
        c = int(mn * 0.16)
        poly = [(0, 0), (W - c, 0), (W, c), (W, H), (c, H), (0, H - c)]
        d.polygon(poly, fill=255)
    elif shape == "diamond":
        d.polygon([(W / 2, 0), (W, H / 2), (W / 2, H), (0, H / 2)], fill=255)
    elif shape == "hexagon":
        cx, cy = W / 2, H / 2
        rx, ry = W / 2, H / 2
        pts = [(cx + rx * math.cos(math.radians(60 * i - 30)), cy + ry * math.sin(math.radians(60 * i - 30))) for i in range(6)]
        d.polygon(pts, fill=255)
    elif shape == "leaf":
        rb = int(mn * 0.36)
        rs = int(mn * 0.05)
        r_tl, r_tr, r_br, r_bl = (rs, rb, rs, rb) if flip else (rb, rs, rb, rs)
        pts = (
            _arc(r_tl, r_tl, r_tl, 180, 270)
            + _arc(W - r_tr, r_tr, r_tr, 270, 360)
            + _arc(W - r_br, H - r_br, r_br, 0, 90)
            + _arc(r_bl, H - r_bl, r_bl, 90, 180)
        )
        d.polygon(pts, fill=255)
    elif shape == "concave_notch":
        r = mn * max(radius, 0.06)
        nr = mn * notch_r
        fr = min(r * 0.72, nr * 0.45)
        dx_t = math.sqrt(max((nr + fr) ** 2 - fr ** 2, 1.0))
        tx_c = W - dx_t
        ang_top = math.degrees(math.atan2(fr, W - tx_c))
        pts_local = (
            _arc(r, r, r, 180, 270)
            + _arc(tx_c, fr, fr, 270, 360 - ang_top)
            + _arc(W, 0, nr, 180 - ang_top, 90 + ang_top, 36)
            + _arc(W - fr, dx_t, fr, 270 + ang_top, 360)
            + _arc(W - r, H - r, r, 0, 90)
            + _arc(r, H - r, r, 90, 180)
        )
        pts = [
            ((W - px_) if notch_corner in ("tl", "bl") else px_,
             (H - py_) if notch_corner in ("br", "bl") else py_)
            for px_, py_ in pts_local
        ]
        d.polygon(pts, fill=255)
    elif shape == "louver_strips":
        gap = int(W * 0.025)
        sw = (W - gap * (strips - 1)) // strips
        for i in range(strips):
            sx = i * (sw + gap)
            stagger = int(H * (0.09 if i % 2 == 1 else 0.0))
            bot_cut = int(H * (0.0 if i % 2 == 1 else 0.09))
            d.rounded_rectangle((sx, stagger, sx + sw, H - bot_cut), radius=sw // 2, fill=255)
    else:
        raise ValueError(f"Unknown mask shape {shape!r}")

    mask_aa = mask.resize((out_w, out_h), Image.LANCZOS)
    orig_a = im.split()[3]
    combined_a = Image.fromarray(
        ((np.array(orig_a, dtype=np.float32) * np.array(mask_aa, dtype=np.float32)) / 255.0).astype(np.uint8)
    )
    im.putalpha(combined_a)
    _ensure_parent(dst)
    im.save(dst)
    return dst


# ---------------------------------------------------------------- color grading & optical glass
def bw_contrast(src: str, dst: str, contrast: float = 1.24, brightness: float = 1.02) -> str:
    """Crisp editorial monochrome B&W grading preserving alpha."""
    im = Image.open(src).convert("RGBA")
    alpha = im.split()[3]
    gray = im.convert("L")
    gray = ImageEnhance.Contrast(gray).enhance(contrast)
    gray = ImageEnhance.Brightness(gray).enhance(brightness)
    out = Image.merge("RGBA", (gray, gray, gray, alpha))
    _ensure_parent(dst)
    out.save(dst)
    return dst


def duotone(src: str, dst: str, dark_hex: str, light_hex: str) -> str:
    """Map image luminance cleanly from dark_hex (shadows) to light_hex (highlights) preserving alpha."""
    im = np.array(Image.open(src).convert("RGBA"), dtype=np.float64)
    rgb, a = im[..., :3], im[..., 3:]
    lum = (0.299 * rgb[..., 0] + 0.587 * rgb[..., 1] + 0.114 * rgb[..., 2]) / 255.0
    d_c, l_c = _hex_rgb(dark_hex), _hex_rgb(light_hex)
    t = lum[..., None]
    out_rgb = d_c * (1.0 - t) + l_c * t
    out = Image.fromarray(np.concatenate([out_rgb, a], axis=-1).clip(0, 255).astype(np.uint8), "RGBA")
    _ensure_parent(dst)
    out.save(dst)
    return dst


def frosted_crop(src: str, dst: str, blur: float = 18.0, tint_hex: str = "FFFFFF", tint_alpha: float = 0.22) -> str:
    """Create a realistic optical frosted-glass version of an image/crop."""
    im = Image.open(src).convert("RGBA").filter(ImageFilter.GaussianBlur(blur))
    arr = np.array(im, dtype=np.float64)
    tint = _hex_rgb(tint_hex)
    arr[..., :3] = arr[..., :3] * (1.0 - tint_alpha) + tint * tint_alpha
    _ensure_parent(dst)
    Image.fromarray(arr.clip(0, 255).astype(np.uint8), "RGBA").save(dst)
    return dst


def fluted_glass(src: str, dst: str, slats: int = 22, blur: float = 3.5, shift: int = 10) -> str:
    """Apply vertical reeded/fluted glass optical refraction slats over a photo."""
    im = Image.open(src).convert("RGBA").filter(ImageFilter.GaussianBlur(blur))
    arr = np.array(im, dtype=np.float64)
    h, w, _ = arr.shape
    out = arr.copy()
    sw = max(w // max(slats, 1), 4)
    for i in range(0, w, sw):
        x2 = min(w, i + sw)
        band_w = x2 - i
        u = np.linspace(-1.0, 1.0, band_w)
        # Optical lens horizontal refraction + subtle highlight sheen across each vertical flute
        idx = np.clip(i + np.arange(band_w) + np.round(u * shift).astype(int), 0, w - 1)
        sheen = 1.0 + 0.14 * np.exp(-((u + 0.35) / 0.35) ** 2) - 0.10 * np.exp(-((u - 0.7) / 0.3) ** 2)
        out[:, i:x2, :3] = np.clip(arr[:, idx, :3] * sheen[None, :, None], 0, 255)
    _ensure_parent(dst)
    Image.fromarray(out.astype(np.uint8), "RGBA").save(dst)
    return dst


def directional_fade(
    src: str, dst: str,
    direction: str = "left",
    color_hex: str = "0E121B",
    strength: float = 0.85,
    span: float = 0.65,
) -> str:
    """Bake a smooth directional gradient scrim into an image for crisp text contrast (Google Slides safe)."""
    im = np.array(Image.open(src).convert("RGBA"), dtype=np.float64)
    h, w, _ = im.shape
    if direction == "left":
        g = np.clip(1.0 - np.linspace(0, 1, w) / max(span, 0.05), 0, 1)[None, :, None]
    elif direction == "right":
        g = np.clip((np.linspace(0, 1, w) - (1.0 - span)) / max(span, 0.05), 0, 1)[None, :, None]
    elif direction == "bottom":
        g = np.clip((np.linspace(0, 1, h) - (1.0 - span)) / max(span, 0.05), 0, 1)[:, None, None]
    else:  # top
        g = np.clip(1.0 - np.linspace(0, 1, h) / max(span, 0.05), 0, 1)[:, None, None]
    # Smoothstep curve for photographic transition
    wgt = (g * g * (3.0 - 2.0 * g)) * strength
    col = _hex_rgb(color_hex)[None, None, :]
    im[..., :3] = im[..., :3] * (1.0 - wgt) + col * wgt
    _ensure_parent(dst)
    Image.fromarray(im.clip(0, 255).astype(np.uint8), "RGBA").save(dst)
    return dst


# ---------------------------------------------------------------- CLI
def main():
    p = argparse.ArgumentParser(description="Photographic image crafting pipeline for PPTX slides.")
    sub = p.add_subparsers(dest="cmd", required=True)

    c_rm = sub.add_parser("remove-bg", help="Extract transparent RGBA cutout PNG")
    c_rm.add_argument("src")
    c_rm.add_argument("dst")
    c_rm.add_argument("--mode", default="auto", choices=["auto", "rembg", "flood"])
    c_rm.add_argument("--tol", type=float, default=30.0)
    c_rm.add_argument("--feather", type=float, default=1.2)

    c_mk = sub.add_parser("mask", help="Apply 4x anti-aliased sculptural RGBA mask")
    c_mk.add_argument("src")
    c_mk.add_argument("dst")
    c_mk.add_argument("--shape", default="concave_notch")
    c_mk.add_argument("--aspect", default="4:3")
    c_mk.add_argument("--px", type=int, default=1200)
    c_mk.add_argument("--corner", default="tr")

    c_du = sub.add_parser("duotone", help="Brand duotone color grading")
    c_du.add_argument("src")
    c_du.add_argument("dst")
    c_du.add_argument("dark_hex")
    c_du.add_argument("light_hex")

    c_bw = sub.add_parser("bw", help="High-contrast editorial B&W")
    c_bw.add_argument("src")
    c_bw.add_argument("dst")

    c_fl = sub.add_parser("fluted", help="Vertical fluted/reeded glass refraction")
    c_fl.add_argument("src")
    c_fl.add_argument("dst")
    c_fl.add_argument("--slats", type=int, default=22)

    c_fd = sub.add_parser("fade", help="Directional contrast scrim")
    c_fd.add_argument("src")
    c_fd.add_argument("dst")
    c_fd.add_argument("--dir", default="left", choices=["left", "right", "top", "bottom"])
    c_fd.add_argument("--color", default="0E121B")
    c_fd.add_argument("--strength", type=float, default=0.85)

    c_sh = sub.add_parser("ground-shadow", help="Studio contact shadow under transparent cutout")
    c_sh.add_argument("src")
    c_sh.add_argument("dst")

    args = p.parse_args()
    if args.cmd == "remove-bg":
        remove_bg(args.src, args.dst, mode=args.mode, tol=args.tol, feather=args.feather)
    elif args.cmd == "mask":
        aw, ah = map(float, args.aspect.split(":"))
        mask_image(args.src, args.dst, shape=args.shape, aspect=(aw, ah), px=args.px, notch_corner=args.corner)
    elif args.cmd == "duotone":
        duotone(args.src, args.dst, args.dark_hex, args.light_hex)
    elif args.cmd == "bw":
        bw_contrast(args.src, args.dst)
    elif args.cmd == "fluted":
        fluted_glass(args.src, args.dst, slats=args.slats)
    elif args.cmd == "fade":
        directional_fade(args.src, args.dst, direction=args.dir, color_hex=args.color, strength=args.strength)
    elif args.cmd == "ground-shadow":
        add_ground_shadow(args.src, args.dst)
    print("OK:", args.dst)


if __name__ == "__main__":
    import facts
    facts.cli_text()
    main()
