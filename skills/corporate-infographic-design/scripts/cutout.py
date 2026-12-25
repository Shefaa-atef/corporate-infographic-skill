#!/usr/bin/env python3
"""Cutout objects: turn a real photo into a transparent, frame-breaking PNG for slides.

The topic's own object (a coffee cup, a phone, a car, a nurse ...) placed as a clean cutout that breaks out of a
theme-coloured backdrop is the strongest "designed, not templated" move there is. No picture ships with the skill: each
deck fetches the ones it needs into its own work folder.

    import cutout
    png = cutout.find("ceramic teapot")["path"]        # free stock photos online, background removed, best one kept
    png = cutout.prepare("photos/cup.jpg")             # the user's photo, or one you created: transparent, trimmed

find() also writes a numbered sheet of the candidates. LOOK at it; cutout.find("ceramic teapot", pick=3) takes number 3.

Background removal, best first:
  1. rembg (neural, local, free; `pip install rembg`, model downloads once ~4-180 MB)
  2. built-in border flood-fill (image_craft.remove_bg): perfect for studio shots on plain white/grey
Images that already have a transparent background are only trimmed.

CLI:
    python scripts/cutout.py find "ceramic teapot" work/cutouts [--pick 3]
    python scripts/cutout.py cut photo.jpg out.png [--model isnet-general-use]
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import sys
from typing import Optional

from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
DEFAULT_MODEL = os.environ.get("CUTOUT_MODEL", "isnet-general-use")
_SESSIONS: dict = {}


# ------------------------------------------------------------------------------------------- helpers
def has_alpha_bg(im: Image.Image, min_clear: float = 0.08) -> bool:
    """True if the image already carries a real transparent background (corners/border mostly clear)."""
    if im.mode != "RGBA":
        return False
    a = im.getchannel("A")
    w, h = a.size
    border = [a.getpixel((x, 0)) for x in range(0, w, max(1, w // 64))]
    border += [a.getpixel((x, h - 1)) for x in range(0, w, max(1, w // 64))]
    border += [a.getpixel((0, y)) for y in range(0, h, max(1, h // 64))]
    border += [a.getpixel((w - 1, y)) for y in range(0, h, max(1, h // 64))]
    clear = sum(1 for v in border if v < 16) / max(1, len(border))
    return clear >= min_clear


def rembg_available() -> bool:
    try:
        import rembg  # noqa: F401
        return True
    except Exception:
        return False


def _rembg(im: Image.Image, model: str) -> Image.Image:
    from rembg import new_session, remove
    if model not in _SESSIONS:
        try:
            _SESSIONS[model] = new_session(model)
        except Exception:                       # unknown / undownloadable model -> small default
            _SESSIONS[model] = new_session("u2netp")
    return remove(im, session=_SESSIONS[model], post_process_mask=True)


def _clean_alpha(im: Image.Image, floor: int = 10) -> Image.Image:
    """Drop near-invisible haze pixels so trimming and shadows hug the real silhouette."""
    r, g, b, a = im.split()
    a = a.point(lambda v: 0 if v < floor else v)
    return Image.merge("RGBA", (r, g, b, a))


def _bg_color(im: Image.Image):
    """Median RGB of the image border (the studio background colour)."""
    import numpy as np
    a = np.asarray(im.convert("RGB"))
    b = np.concatenate([a[0], a[-1], a[:, 0], a[:, -1]])
    return tuple(int(v) for v in np.median(b, axis=0))


def _chroma_holes(im: Image.Image, bg, near: float = 55.0, far: float = 85.0) -> Image.Image:
    """On a chroma-green shot, also clear enclosed background (the hole of a ring, a handle loop) that a
    silhouette model keeps: pixels very close to the screen colour become transparent."""
    import numpy as np
    r, g, b = bg
    if not (g > 120 and g > r + 50 and g > b + 50):
        return im
    a = np.asarray(im).astype(np.float32).copy()
    d = np.linalg.norm(a[..., :3] - np.array(bg, np.float32), axis=-1)
    keep = np.clip((d - near) / (far - near), 0, 1)
    a[..., 3] = a[..., 3] * keep
    return Image.fromarray(a.clip(0, 255).astype("uint8"), "RGBA")


def _despill(im: Image.Image, bg) -> Image.Image:
    """Remove chroma-green fringe on edge pixels (and any green cast) after cutting a green-screen shot."""
    import numpy as np
    r, g, b = bg
    if not (g > 120 and g > r + 50 and g > b + 50):
        return im
    a = np.asarray(im).astype(np.int16).copy()
    cap = np.maximum(a[..., 0], a[..., 2])
    spill = a[..., 1] > cap + 8
    a[..., 1] = np.where(spill, cap + 8, a[..., 1])
    return Image.fromarray(a.clip(0, 255).astype("uint8"), "RGBA")


def _trim(im: Image.Image, pad_frac: float = 0.02) -> Image.Image:
    box = im.getchannel("A").getbbox()
    if not box:
        return im
    x0, y0, x1, y1 = box
    p = int(round(max(x1 - x0, y1 - y0) * pad_frac))
    return im.crop((max(0, x0 - p), max(0, y0 - p), min(im.width, x1 + p), min(im.height, y1 + p)))


# ------------------------------------------------------------------------------------------- public
def prepare(src: str, out_dir: str = "work/cutouts", model: Optional[str] = None, method: str = "auto",
            max_px: int = 1600, force: bool = False) -> str:
    """Return the path of a transparent, trimmed PNG cutout of `src` (cached by content + settings).

    method: auto (chroma key on green screens, else rembg if installed, else flood) | chroma | rembg |
    flood | none (already transparent)."""
    if not os.path.isfile(src):
        raise FileNotFoundError(
            f"cutout source not found: {src}\n"
            f"Fetch one: python scripts/cutout.py find \"<object>\"")
    model = model or DEFAULT_MODEL
    with open(src, "rb") as f:
        key = hashlib.sha1(f.read() + f"|{model}|{method}|{max_px}".encode()).hexdigest()[:12]
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(src))[0]
    dst = os.path.join(out_dir, f"{stem}.cut-{key}.png")
    if os.path.isfile(dst) and not force:
        return dst

    im = Image.open(src)
    try:
        from PIL import ImageOps
        im = ImageOps.exif_transpose(im)
    except Exception:
        pass
    im = im.convert("RGBA")
    if max(im.size) > max_px:
        im.thumbnail((max_px, max_px), Image.LANCZOS)

    bg = _bg_color(im)
    green = bg[1] > 120 and bg[1] > bg[0] + 50 and bg[1] > bg[2] + 50
    if method == "none" or (method == "auto" and has_alpha_bg(im)):
        out = im
    elif method == "chroma" or (method == "auto" and green):
        out = _chroma_holes(im, bg, near=45.0, far=95.0)   # green screen: a colour key is exact
    elif method in ("auto", "rembg") and rembg_available():
        out = _rembg(im, model)
    elif method == "rembg":
        raise RuntimeError("rembg is not installed: pip install rembg")
    else:
        import image_craft
        tmp = dst + ".src.png"
        im.save(tmp)
        image_craft.remove_bg(tmp, dst, mode="flood", trim=False)
        os.remove(tmp)
        out = Image.open(dst).convert("RGBA")

    out = _trim(_clean_alpha(_despill(_chroma_holes(out.convert("RGBA"), bg), bg)))
    out.save(dst)
    return dst


def skyline(src: str, out_dir: str = "work/cutouts") -> Optional[str]:
    """A landscape, a street or a row of things under a plain sky, with that sky made transparent (cached). None when the sky is not
    plain: ask for "fills only the lower 45 percent, plain white sky above"."""
    import numpy as np
    with Image.open(src) as im:
        im = im.convert("RGBA")
        if im.width > 2200:
            im = im.resize((2200, round(im.height * 2200 / im.width)), Image.LANCZOS)
        a = np.asarray(im).copy()
    if (a[: max(2, a.shape[0] // 12), :, 3] < 30).mean() > 0.9:
        return src                                              # the sky is transparent already
    top = a[: max(4, a.shape[0] // 14), :, :3].reshape(-1, 3)
    sky = np.median(top, axis=0)
    if (np.abs(top - sky).max(axis=1) > 22).mean() > 0.04:
        return None
    os.makedirs(out_dir, exist_ok=True)
    key = hashlib.sha1(f"{os.path.abspath(src)}{os.path.getmtime(src)}sky2".encode()).hexdigest()[:10]
    out = os.path.join(out_dir, f"skyline_{key}.png")
    if os.path.isfile(out):
        return out
    rgb = a[..., :3].astype(np.int16)
    far = np.abs(rgb - sky).max(axis=2)
    like = far < 26
    clear = np.logical_and.accumulate(like, axis=0)             # from the top down to the first thing in each column ...
    grown = lambda m: m | np.roll(m, 1, 0) | np.roll(m, -1, 0) | np.roll(m, 1, 1) | np.roll(m, -1, 1)
    for _ in range(80):                                         # ... then sideways, under branches and wires
        more = grown(clear) & like
        if (more == clear).all():
            break
        clear = more
    band = clear.copy()
    for _ in range(5):
        band = grown(band)
    # the soft edge: a pixel that is half sky becomes half transparent, and loses the sky's colour
    room = np.maximum(sky, 255 - sky)
    part = np.clip(np.abs(rgb - sky).max(axis=2) / (room.max() * 0.62), 0, 1)
    alpha = np.where(clear, 0.0, np.where(band, part, 1.0))
    mixed = alpha[..., None]
    pure = np.where(mixed > 0.04, (rgb - sky * (1 - mixed)) / np.maximum(mixed, 0.04), rgb)
    a[..., :3] = np.clip(np.where((band & ~clear)[..., None], pure, rgb), 0, 255).astype(np.uint8)
    a[..., 3] = (alpha * 255).astype(np.uint8)
    Image.fromarray(a, "RGBA").save(out)
    return out


def aspect(path: str) -> float:
    """width / height of an image file."""
    with Image.open(path) as im:
        return im.width / max(1, im.height)


def credit(path: str) -> str:
    """Photographer and licence of a cutout that find() made ("" for the user's own picture)."""
    import web_photo
    return web_photo.credit_of(path)


def find(subject: str, out_dir: str = "work/cutouts", n: int = 6, any_licence: bool = False, pick: int = 0) -> dict:
    """Fetch one object, animal or person for this deck: search free stock photos online, remove the background where
    there is one, and return the cleanest: {path, photo, credit, licence, page, sheet}. sheet: the candidates, numbered;
    LOOK at it (the whole object, the right kind, no hands, no logo) and call again with pick=<number> for another one.
    Kept in out_dir, so a rebuild uses the same picture."""
    import web_photo
    stem = web_photo._slug(subject).replace("-", "_")
    index = os.path.join(out_dir, "credits.json")
    try:
        with open(index, encoding="utf-8") as f:
            saved = json.load(f)
    except (OSError, ValueError):
        saved = []
    old = next((q for q in saved if q.get("query") == subject and os.path.isfile(os.path.join(out_dir, os.path.basename(q["path"])))), None)
    if old and not pick:
        return {**old, "path": os.path.join(out_dir, os.path.basename(old["path"]))}
    hits, errors = [], []
    plain = f"{subject} isolated white background"
    for q in ((subject, plain) if rembg_available() else (plain, subject)):        # few searches: the free sites count them
        try:
            new = web_photo.find(q, os.path.join(out_dir, "photos"), n=n + 4, orientation="any", min_width=800, any_licence=any_licence)
            hits += [h for h in new if h["page"] not in {k["page"] for k in hits} and shows(subject, h["title"]) > 0]
        except RuntimeError as e:
            errors.append(str(e))
        if len(hits) >= n:
            break
    hits.sort(key=lambda h: -shows(subject, h["title"]))
    done = []
    for hit in hits[:n]:
        try:
            cut = prepare(hit["path"], os.path.join(out_dir, "cuts"))
        except Exception as e:                              # an unreadable file is no reason to stop
            print(f"cutout.find: {hit['path']}: {e}", file=sys.stderr)
            continue
        sure = 1.0 if rembg_available() or plain_edges(hit["path"]) else 0.2      # a flood fill cannot cut a street scene
        done.append((cut_quality(cut) * shows(subject, hit["title"]) * sure, cut, hit))
    if not done:
        raise RuntimeError(f"cutout.find: no free photo of {subject!r} found. " + (errors[-1] if errors else web_photo._OTHER_WAYS))
    if not pick and max(q for q, *_ in done) < 0.3:
        sheet = _choices(done, os.path.join(out_dir, f"{stem}_choices.jpg"), -1)
        raise RuntimeError(f"cutout.find: {len(done)} photos of {subject!r}, but none is a clean cut-out (see {sheet}; pick=<number> takes one anyway)."
                           + ("" if rembg_available() else ' Install the background remover: pip install "rembg[cpu]"'))
    if pick and not 1 <= pick <= len(done):
        raise ValueError(f"cutout.find: pick={pick}, but there are {len(done)} candidates")
    i = pick - 1 if pick else max(range(len(done)), key=lambda k: done[k][0])
    sheet = _choices(done, os.path.join(out_dir, f"{stem}_choices.jpg"), i)
    path = os.path.join(out_dir, f"{stem}.png")
    shutil.copyfile(done[i][1], path)
    hit = done[i][2]
    best = dict(path=path, photo=hit["path"], query=subject, sheet=sheet, **{k: hit[k] for k in ("credit", "licence", "page", "title")})
    with open(index, "w", encoding="utf-8") as f:
        json.dump([q for q in saved if q.get("query") != subject] + [best], f, indent=2, ensure_ascii=False)
    print(f"cutout.find: took {i + 1} of {len(done)} for '{subject}' ({best['credit']}). Look at {sheet}; pick=<number> takes another one.")
    return best


_NOT_IT = re.compile(r"\b(logo|icon|sign|symbol|diagram|drawing|map|poster|painting|stamp|flag|coat of arms|screenshot|chart|clip ?art|svg)\b", re.I)
_LINK = {"in", "on", "at", "with", "by", "and", "of", "from", "near", "for", "isolated", "against", "parked", "is", "to", "or", "the", "a", "png", "jpg", "jpeg", "photo", "de"}


def shows(subject: str, title: str) -> float:
    """0..1: how likely a photo with this title shows the subject itself. "Bicycle chain pliers" is a tool, "Bicycle logo" a
    logo; an unknown title counts as half. Looking at the sheet still decides."""
    if _NOT_IT.search(title) and not _NOT_IT.search(subject):
        return 0.0
    words = re.findall(r"[a-z]+", re.sub(r"^file:", "", title.lower()))
    noun = re.findall(r"[a-z]+", subject.lower())[-1:] or [""]
    same = lambda w: w.rstrip("s") == noun[0].rstrip("s")
    at = [i for i, w in enumerate(words) if same(w)]
    if not at:
        return 0.5
    return 1.0 if any(i + 1 == len(words) or words[i + 1] in _LINK for i in at) else 0.35


def _choices(done, out: str, chosen: int) -> str:
    from PIL import ImageDraw, ImageFont
    size, cols = 300, min(3, len(done))
    im = Image.new("RGB", (cols * size, -(-len(done) // cols) * size), (226, 226, 230))
    d, font = ImageDraw.Draw(im), ImageFont.load_default(26)
    for i, (_, path, _hit) in enumerate(done):
        x, y = i % cols * size, i // cols * size
        q = Image.open(path).convert("RGBA")
        q.thumbnail((size - 40, size - 60))
        im.paste(q, (x + (size - q.width) // 2, y + 44 + (size - 60 - q.height) // 2), q)
        d.text((x + 12, y + 8), f"{i + 1}" + ("  taken" if i == chosen else ""), fill=(20, 20, 30), font=font)
    im.save(out, quality=88)
    return out


def plain_edges(path: str) -> bool:
    """True when the photo has one plain colour (or nothing) all around, which is what a flood fill needs."""
    import numpy as np
    with Image.open(path) as im:
        if has_alpha_bg(im.convert("RGBA")):
            return True
        a = np.asarray(im.convert("RGB").resize((200, 200), Image.NEAREST), dtype=float)
    rim = np.concatenate([a[:4].reshape(-1, 3), a[-4:].reshape(-1, 3), a[:, :4].reshape(-1, 3), a[:, -4:].reshape(-1, 3)])
    return bool((np.abs(rim - np.median(rim, axis=0)).max(axis=1) < 26).mean() > 0.85)


def cut_quality(path: str) -> float:
    """0..1: how much a cutout looks like one whole object. Ghostly edges, many loose pieces and an object that touches
    the photo's border all lower it."""
    import numpy as np
    im = Image.open(path).convert("RGBA")
    im.thumbnail((400, 400))
    a = np.asarray(im)[..., 3].astype(float) / 255
    if a.max() < 0.5:
        return 0.0
    solid = (a > 0.9).sum() / max(1, (a > 0.05).sum())          # soft pixels are only the rim of a clean cut
    fill = (a > 0.5).mean()
    rim = max((a[0] > 0.5).mean(), (a[-1] > 0.5).mean(), (a[:, 0] > 0.5).mean(), (a[:, -1] > 0.5).mean())
    return float(solid * min(1.0, fill / 0.25) * (1 - 0.6 * max(0.0, rim - 0.4)))


# ------------------------------------------------------------------------------------------- CLI
def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    f = sub.add_parser("find", help="search free stock photos for an object and cut out the best one")
    f.add_argument("subject")
    f.add_argument("out", nargs="?", default="work/cutouts")
    f.add_argument("--n", type=int, default=6)
    f.add_argument("--pick", type=int, default=0, help="take this number from the candidates sheet")
    c = sub.add_parser("cut")
    c.add_argument("src")
    c.add_argument("dst")
    c.add_argument("--model")
    c.add_argument("--method", default="auto")
    a = ap.parse_args(argv)
    if a.cmd == "find":
        print(find(a.subject, a.out, a.n, pick=a.pick)["path"])
    else:
        out = prepare(a.src, os.path.dirname(os.path.abspath(a.dst)), a.model, a.method, force=True)
        os.replace(out, a.dst)
        print(a.dst)


if __name__ == "__main__":
    import facts
    facts.cli_text()
    main()
