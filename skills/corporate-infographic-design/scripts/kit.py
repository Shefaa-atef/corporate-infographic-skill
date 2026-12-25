#!/usr/bin/env python3
"""The deck's own set of objects: one picture with 3-9 things of the topic in one style, cut into transparent PNGs.

A deck looks designed when one family of objects (the bus, its charger, the driver, the tool case) runs through the steps,
the figures and the key slide. One picture makes them all, so light, camera and finish match, and it is one request.

  1. python scripts/kit.py "bus = an electric city bus from the front corner; charger = a charging post with its cable;
     battery = a battery pack; driver = a bus driver in a dark uniform, waist up; stop = a bus stop pole; tools = an open tool case" --seed 12
     prints the prompt, and makes the picture when this computer can. The short name in front of "=" is how the slides call it.
  2. Made it with your own image tool? The same command with --image work/kit/sheet.png cuts it: work/kit/bus.png, charger.png ...
     and work/kit/kit.png shows them all with their names. LOOK at it: every object whole, no halo, the right thing.
  3. d = rc.Deck(S, footer=..., kit="work/kit"): steps, phases and figures take the object their words name (write concrete words),
     objects=["bus", "charger", ...] or picture="bus" names one yourself.

Topics without things (governance, strategy, data): --look glass with plain symbols (a shield; a lens; a key; two linked rings; three
stacked slabs; a sphere in a ring); such a set is handed out in order, whatever the words say.
"""
from __future__ import annotations

import argparse
import colorsys
import json
import os
import re
import sys
from typing import Dict, List, Optional, Sequence, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

GRID = {1: (1, 1), 2: (2, 1), 3: (3, 1), 4: (2, 2), 5: (3, 2), 6: (3, 2), 7: (4, 2), 8: (4, 2), 9: (3, 3)}      # columns, rows
LOOKS = {
    "photo": "Photo-real studio product photos, soft daylight from the upper left, true materials; where an object could have any colour it is {main}",
    "glass": "Glossy 3D renders in smoked glass and polished chrome, {main} and silver",
    "3d": "Refined 3D renders, satin materials, soft studio light, {main} and {second} with neutral greys, no isometric toy scene",
    "paper": "Layered cut-paper objects with visible fibre, {main}, {second} and cream",
    "illustration": "Flat editorial illustrations, confident simple shapes, {main}, {second} and white, no outlines",
}
_COUNT = {1: "One object", 2: "Two separate objects", 3: "Three separate objects", 4: "Four separate objects", 5: "Five separate objects",
          6: "Six separate objects", 7: "Seven separate objects", 8: "Eight separate objects", 9: "Nine separate objects"}
_SKIP = {"a", "an", "the", "of", "in", "on", "at", "with", "and", "for", "to", "its", "from", "by", "or", "one", "two", "open", "plain", "dark", "light",
         "small", "large", "front", "side", "corner", "seen", "facing", "camera", "waist", "up", "new", "blank", "single", "whole"}
_PEOPLE = re.compile(r"\b(waist up|half.length|portrait|man|woman|person|worker|driver|farmer|nurse|doctor|engineer|teacher|student|manager|clerk|"
                     r"operator|technician|customer|patient|chef|cook|pilot|analyst|child|boy|girl)\b", re.I)


# ------------------------------------------------------------------------------------------- the prompt
def things(words) -> List[Tuple[str, str]]:
    """[(name, description)] from "bus = an electric bus; a charging post" or a list of such texts."""
    parts = [p.strip() for p in (re.split(r"[;\n]", words) if isinstance(words, str) else words) if str(p).strip()]
    out: List[Tuple[str, str]] = []
    for p in parts:
        name, eq, what = p.partition("=")
        if not eq:
            what = p
            name = re.split(r",| with | seen | from | in | on | of ", re.sub(r"^(an?|the)\s+", "", p.strip(), flags=re.I))[0]
        name = name.strip().lower()
        if name in [n for n, _ in out]:
            raise ValueError(f"kit: two objects are called '{name}'; give each its own name (\"name = description\")")
        out.append((name, what.strip().rstrip(".")))
    if not 1 <= len(out) <= 9:
        raise ValueError(f"kit: {len(out)} objects; one picture holds 1 to 9 (six is best), separated by ';'")
    return out


def colour_name(hexv: str) -> str:
    """"deep blue (#1F3FBF)": image models follow a word better than a number."""
    r, g, b = (int(hexv[i:i + 2], 16) / 255 for i in (0, 2, 4))
    hue, light, sat = colorsys.rgb_to_hls(r, g, b)
    if sat < 0.12 or light > 0.95 or light < 0.06:
        word = "white" if light > 0.88 else "black" if light < 0.16 else "grey"
    else:
        names = [(12, "red"), (38, "orange"), (52, "amber"), (70, "yellow"), (95, "lime green"), (160, "green"), (190, "teal"), (212, "sky blue"),
                 (250, "blue"), (290, "violet"), (330, "magenta"), (347, "crimson"), (361, "red")]
        word = next(n for top, n in names if hue * 360 < top)
        word = ("deep " if light < 0.32 else "pale " if light > 0.78 else "") + word
    return f"{word} (#{hexv})"


def prompt(words, S=None, look: str = "photo", clear: bool = True) -> str:
    """The prompt for the whole set. clear=False asks for a flat green background, for image tools without transparency."""
    if look not in LOOKS:
        raise ValueError(f"kit: look is one of {', '.join(LOOKS)}")
    todo = things(words)
    n = len(todo)
    cols, rows = GRID[n]
    pal = S.palette if S is not None else dict(accent1="1F3FBF", accent2="FFB000", dk1="101418")
    ink = lambda c: colour_name(pal[c])
    main, second = ink("accent1"), ink("accent2")
    ground = ("transparent background, PNG with a real alpha channel" if clear else
              "one perfectly flat, even background in pure green #00B140, no green anywhere on the objects")
    grid = f"arranged in a clean {cols} x {rows} grid, all with the same light, the same camera height and the same style, " if n > 1 else ""
    return (f"{LOOKS[look].format(main=main, second=second)}. Landscape 3:2 image. {_COUNT[n]} {grid}"
            f"every object shown whole and at a similar size, wide empty gaps between them, nothing touching or overlapping, a person waist up and cut "
            f"straight at the bottom, no ground shadow, no text, letters, numbers, logos or decals anywhere, {ground}. "
            + (f"In reading order: " if n > 1 else "The object: ") + "; ".join(w for _, w in todo) + ".")


# ------------------------------------------------------------------------------------------- cutting the sheet
def _gaps(mass, parts: int, still: float) -> Tuple[List[int], bool]:
    """Where to cut a row of `parts` things: the middle of the widest empty stretches. False when some of them touch."""
    full = [i for i, v in enumerate(mass) if v > still]
    if not full or parts < 2:
        return [], bool(full)
    runs, start = [], None
    for i in range(full[0], full[-1] + 1):
        if mass[i] <= still and start is None:
            start = i
        elif mass[i] > still and start is not None:
            runs.append((i - start, (i + start) // 2))
            start = None
    best = sorted(sorted(runs, reverse=True)[:parts - 1], key=lambda r: r[1])
    if len(best) == parts - 1:
        return [m for _, m in best], True
    wide = (full[-1] - full[0]) / parts                    # they touch: cut at the thinnest place near each border
    out = []
    for k in range(1, parts):
        lo, hi = int(full[0] + wide * (k - 0.3)), int(full[0] + wide * (k + 0.3))
        out.append(min(range(lo, max(lo + 1, hi)), key=lambda i: mass[i]))
    return out, False


def defringe(im, rounds: int = 3):
    """No white or green rim: the edge takes the colour of the object just inside it, and the outline moves in by a pixel."""
    import numpy as np
    from PIL import Image, ImageFilter
    a = im.getchannel("A")
    a = a.filter(ImageFilter.MinFilter(3)).filter(ImageFilter.GaussianBlur(0.6))
    rgb = np.asarray(im.convert("RGB")).astype(np.int16)
    have = np.asarray(im.getchannel("A")) > 250
    for _ in range(rounds):                                  # carry the inner colours outwards over the rim
        grow = np.zeros_like(have)
        acc = np.zeros(rgb.shape, np.int32)
        cnt = np.zeros(have.shape, np.int32)
        for dy, dx in ((0, 1), (0, -1), (1, 0), (-1, 0)):
            src = np.roll(have, (dy, dx), (0, 1))
            col = np.roll(rgb, (dy, dx), (0, 1))
            m = src & ~have
            acc[m] += col[m]
            cnt[m] += 1
            grow |= m
        rgb[grow] = (acc[grow] / cnt[grow][:, None]).astype(np.int16)
        have = have | grow
    out = Image.fromarray(rgb.clip(0, 255).astype(np.uint8), "RGB").convert("RGBA")
    out.putalpha(a)
    return out


def cut(image: str, words, out_dir: str = "work/kit", look: str = "photo", made: str = "") -> "Kit":
    """Cut one picture of several separate objects (in reading order) into one transparent PNG each and write kit.json."""
    import numpy as np
    from PIL import Image

    import cutout
    todo = things(words)
    n = len(todo)
    cols, rows = GRID[n]
    os.makedirs(out_dir, exist_ok=True)
    with Image.open(image) as im:
        im = im.convert("RGBA")
        if not cutout.has_alpha_bg(im):                     # white or green behind the objects: clear it first
            im = Image.open(cutout.prepare(image, os.path.join(out_dir, "cuts"), max_px=2400)).convert("RGBA")
        im = cutout._clean_alpha(im, 12)
    solid = np.asarray(im.getchannel("A")) > 48
    hgt, wid = solid.shape
    per_row = [cols] * (rows - 1) + [n - cols * (rows - 1)]
    lines, apart = _gaps(solid.sum(axis=1), rows, wid * 0.002)
    edges_y = [0, *lines, hgt]
    items, notes = [], [] if apart else ["the rows touch each other"]
    k = 0
    for r, m in enumerate(per_row):
        band = solid[edges_y[r]:edges_y[r + 1]]
        cuts, apart = _gaps(band.sum(axis=0), m, max(1, band.shape[0] * 0.002))
        if not apart:
            notes.append(f"objects touch each other in row {r + 1}")
        edges_x = [0, *cuts, wid]
        for c in range(m):
            name, what = todo[k]
            k += 1
            if len(edges_x) < m + 1 or not solid[edges_y[r]:edges_y[r + 1], edges_x[c]:edges_x[c + 1]].any():
                notes.append(f"nothing found for '{name}'")
                continue
            piece = im.crop((edges_x[c], edges_y[r], edges_x[c + 1], edges_y[r + 1]))
            box = piece.getchannel("A").point(lambda v: 255 if v > 30 else 0).getbbox()
            piece = piece.crop(box)
            a = np.asarray(piece.getchannel("A")) > 128
            if a.sum() < 0.002 * wid * hgt:
                notes.append(f"'{name}' is only a speck")
            foot = a[int(len(a) * 0.985):].any(axis=0).mean()          # a person cut off at the waist has a wide, flat foot
            file = re.sub(r"[^\w-]+", "_", name).strip("_") or f"object_{k}"
            piece = defringe(piece)
            piece.save(os.path.join(out_dir, file + ".png"))
            items.append(dict(name=name, what=what, file=file + ".png", cut=bool(_PEOPLE.search(f"{name} {what}") and foot > 0.55)))
    if not items:
        raise RuntimeError(f"kit: no separate objects found in {image}")
    data = dict(look=look, free=look == "glass", prompt=made or prompt(words, None, look), items=items)
    with open(os.path.join(out_dir, "kit.json"), "w", encoding="utf-8") as fh:
        json.dump(data, fh, indent=2, ensure_ascii=False)
    import visuals
    with open(os.path.join(out_dir, "credits.json"), "w", encoding="utf-8") as fh:
        json.dump([dict(path=os.path.join(out_dir, i["file"]), credit=visuals.AI_CREDIT, query=i["name"], title=i["what"], page="") for i in items], fh,
                  indent=2, ensure_ascii=False)
    kit = Kit(out_dir)
    kit.sheet(os.path.join(out_dir, "kit.png"))
    for q in notes:
        print(f"kit: {q}. Make the picture again with wider gaps, or leave that object out.")
    print(f"kit: {len(items)} objects in {out_dir}: " + ", ".join(i["name"] for i in items) + f". Look at {os.path.join(out_dir, 'kit.png')} before you use them.")
    return kit


def make(words, S=None, look: str = "photo", out_dir: str = "work/kit", image: Optional[str] = None) -> "Kit":
    """The whole step: make the picture with this computer's image generator (or take image=, the one you made) and cut it. An
    existing kit with the same objects is reused."""
    import visuals
    names = [n for n, _ in things(words)]
    if not image and os.path.isfile(os.path.join(out_dir, "kit.json")):
        old = Kit(out_dir)
        if old.names == names:
            return old
    text = prompt(words, S, look)
    if image:
        return cut(image, words, out_dir, look, text)
    tool = visuals.ai_tool()
    if not tool:
        raise RuntimeError("kit: no image generator on this computer. Make this picture with your own image tool, then run the same command with "
                           f"--image <file>:\n  {text}\n(No transparent background possible? {prompt(words, S, look, clear=False)})")
    print(f"kit: making {len(names)} objects with {tool} (about a minute)")
    path = visuals.make_sheet(text if tool != "gemini" else prompt(words, S, look, clear=False), tool, os.path.join(out_dir, "sheet.png"))
    return cut(path, words, out_dir, look, text)


# ------------------------------------------------------------------------------------------- using it
def _stem(word: str) -> str:
    """bus/buses, charging/charger, battery/batteries read as one word; "training" is not a train."""
    w = word.lower()
    if w in ("training", "trainer", "trained"):
        return "training"
    for a, b in (("ies", "y"), ("sses", "ss"), ("uses", "us"), ("ing", ""), ("ers", ""), ("er", ""), ("ed", ""), ("es", "e"), ("s", "")):
        if w.endswith(a) and len(w) - len(a) >= (1 if a == "uses" else 3) and not w.endswith(("ss", "us")):
            w = w[:-len(a)] + b
            break
    return w.rstrip("e") if len(w) > 4 else w


def _words(text: str) -> List[str]:
    return [_stem(w) for w in re.findall(r"[^\W\d_]+", text or "") if w.lower() not in _SKIP and len(w) > 1]


_TURNED: Dict[str, str] = {}                                 # mirrored copy -> the picture it was made from


def facing(S, path: str) -> str:
    """A right-to-left slide is laid out from the left and mirrored at the end. Its pictures are not: signs, clocks and places have to
    stay true. So the layout is worked out on a mirrored copy, which the final mirror turns back."""
    if not getattr(S, "mirror", False):
        return path
    import hashlib
    import tempfile

    from PIL import Image, ImageOps
    folder = os.path.join(tempfile.gettempdir(), "infographic_turned")
    os.makedirs(folder, exist_ok=True)
    out = os.path.join(folder, hashlib.sha1(f"{os.path.abspath(path)}{os.path.getmtime(path)}".encode()).hexdigest()[:14] + (".jpg" if path.lower().endswith((".jpg", ".jpeg")) else ".png"))
    if not os.path.isfile(out):
        import pptx_helpers as h
        with Image.open(path) as im:
            pic = ImageOps.mirror(im)
            h.replace_when_done(out, lambda tmp: pic.save(tmp, "JPEG" if out.endswith(".jpg") else "PNG"))
    _TURNED[out] = path
    return out


def turned(S, pic, path: str):
    """Remember a picture made from a mirrored copy, so the mirror at the end turns it back."""
    if path in _TURNED or path in S.__dict__.get("_turned_files", ()):
        S.__dict__.setdefault("_turned", []).append(pic._element)
    return pic


def stand(s, S, path: str, x: float, y: float, w: float, hgt: float, on: Optional[str] = None, shadow: str = "ground", alt: str = "",
          anchor: str = "bottom"):
    """A transparent picture as large as it fits in the box, on its lower edge (anchor="middle": in its centre). Returns the
    picture; its box is on it as .left / .top / .width / .height."""
    from PIL import Image

    import pptx_helpers as h
    import visuals
    with Image.open(path) as im:
        ar = im.width / im.height
    pw, ph = (w, w / ar) if w / ar <= hgt else (hgt * ar, hgt)
    px, py = x + (w - pw) / 2, y + (hgt - ph) / (2 if anchor == "middle" else 1)
    if shadow == "ground":
        dark = S.dark if on is None else S._lum(S.palette.get(on, "FFFFFF")) < 0.12
        depth = max(0.1, min(0.34, pw * 0.1))
        g = h.shape(s, h.MSO_SHAPE.OVAL, px + pw * 0.04, py + ph - depth * 0.62, pw * 0.92, depth, f=("dk1", None, None, 60 if dark else 34))
        h._upsert_effect(g._element.spPr, "softEdge", h.etree.Element(h.qn("a:softEdge"), rad=str(int(depth * 0.42 * 914400))))
        h.describe_shape(g, None)
        g.name = "Decor_ground_shadow"
    pic = turned(S, s.shapes.add_picture(path, h.Inches(px), h.Inches(py), h.Inches(pw), h.Inches(ph)), path)
    own = getattr(S, "kit", None)
    if own:
        own.note(_TURNED.get(path, path))
    if shadow == "drop":
        h.shadow(pic, blur=16, dist=8, alpha=26, color="tx1", angle=70)
    note = visuals.credit(_TURNED.get(path, path))
    h.describe_shape(pic, (alt or "Cut-out object") + (f". {note}" if note else ""))
    pic.name = "Infographic_kit_object"
    return pic


class Kit:
    """The cut-out objects of one deck. Kit("work/kit"), or Kit({"bus": "img/bus.png", ...}) with transparent pictures of your own."""

    def __init__(self, source):
        self.free = False
        if isinstance(source, dict):
            self.items = [dict(name=k.lower(), what=k, path=v, cut=bool(_PEOPLE.search(k))) for k, v in source.items()]
        else:
            path = source if str(source).endswith(".json") else os.path.join(source, "kit.json")
            if not os.path.isfile(path):
                raise FileNotFoundError(f"kit: {path} not found. Make it first: python scripts/kit.py \"bus = an electric bus; ...\"")
            with open(path, encoding="utf-8") as fh:
                data = json.load(fh)
            self.free = bool(data.get("free"))
            self.items = [{**i, "path": os.path.join(os.path.dirname(path), i["file"])} for i in data["items"]]
        for i in self.items:
            if not os.path.isfile(i["path"]):
                raise FileNotFoundError(f"kit: the picture of '{i['name']}' is missing: {i['path']}")
            thing = re.split(r",| with | seen | from | in | on | inside ", i["what"])[0]       # "a bus stop pole with a blank sign" is no sign
            i["words"] = _words(i["name"]) + [w for w in _words(thing) if w not in _words(i["name"])]
        self.told: set = set()
        self.used: Dict[str, float] = {}

    def note(self, path: str, hgt: float = 9.0):
        """Count how often each object has appeared, so one picture does not carry the whole deck (a small one counts half)."""
        for i in self.items:
            if i["path"] == path:
                self.used[i["name"]] = self.used.get(i["name"], 0) + (1 if hgt >= 1.6 else 0.5)

    def lead(self, *texts) -> str:
        """The one object for a slide that has room for one: the thing its words name, unless it has been seen twice already; else the
        object seen least, in the kit's order (put the deck's main thing first), people last."""
        for t in texts:
            name = self.find(t)
            if name and self.used.get(name, 0) < 2:
                return name
        return min(self.items, key=lambda i: (self.used.get(i["name"], 0) // 2, bool(i.get("cut")), self.used.get(i["name"], 0), self.items.index(i)))["name"]

    def main(self, *texts) -> str:
        """The object for the deck's last slide: the thing its words name, else the first of the kit, as the cover's counterpart."""
        return next((n for n in map(self.find, texts) if n), self.items[0]["name"])

    @property
    def names(self) -> List[str]:
        return [i["name"] for i in self.items]

    def item(self, name: str) -> Optional[dict]:
        """The object with this name ("bus"), or the one these words describe best ("the charging posts")."""
        key = (name or "").strip().lower()
        return next((i for i in self.items if i["name"] == key), None)

    def find(self, text: str, taken: Sequence[str] = ()) -> Optional[str]:
        """The object a text names, or None."""
        have = _words(text)
        best, top = None, 0.0
        for i in self.items:
            if i["name"] in taken:
                continue
            own = _words(i["name"])
            score = sum(3.0 if k < len(own) else 1.0 for k, w in enumerate(i["words"]) if w in have)
            if not score and re.search(r"[\u0600-\u06ff]", i["name"]) and i["name"] in (text or ""):
                score = 3.0
            if score > top:
                best, top = i["name"], score
        return best

    def first(self, text: str) -> tuple:
        """(place in the text, name) of the object a text mentions first, or (-1, None): "eight in ten buses" counts buses."""
        hits = []
        for i in self.items:
            for w in i["words"][:1] if len(_words(i["name"])) < 2 else i["words"][:2]:
                m = re.search(rf"(?i)(?<!\w){re.escape(w)}\w{{0,3}}(?!\w)", text or "")
                if m:
                    hits.append((m.start(), i["name"]))
        return min(hits) if hits else (-1, None)

    def pick(self, texts: Sequence) -> Optional[List[str]]:
        """One different object per text ((title, body) pairs: the title counts first), or None when one has none."""
        pairs = [(t[0], t[1] if isinstance(t[1], str) else " ".join(map(str, t[1]))) if isinstance(t, (tuple, list)) else (t, "") for t in texts]
        out: List[Optional[str]] = [None] * len(pairs)
        for part in (0, 1):                                 # titles first, so a word in one body never takes another title's object
            for k, p in enumerate(pairs):
                if out[k] is None:
                    out[k] = self.find(p[part], [o for o in out if o])
        if self.free and len(pairs) <= len(self.items):
            for k, o in enumerate(out):
                if o is None:
                    out[k] = next(n for n in self.names if n not in out)
        if None in out:
            miss = [p[0] for p, o in zip(pairs, out) if o is None]
            if len(miss) < len(pairs) and miss[0] not in self.told:
                self.told.add(miss[0])
                print(f"kit: no object for '{miss[0]}' ({', '.join(self.names)}), so these stay without pictures. objects=[...] names one for each, "
                      "or add the missing thing to the kit.")
            return None
        return [str(o) for o in out]

    def place(self, s, S, name: str, x: float, y: float, w: float, hgt: float, on: Optional[str] = None, shadow: str = "ground", alt: str = ""):
        """An object in the box, as large as it fits, standing on the box's lower edge. A person cut at the waist gets no ground
        shadow: put its box on the edge of a panel. shadow: "ground" (soft, under the feet) | "drop" (floating) | ""."""
        i = self.item(name)
        if i is None:
            raise ValueError(f"kit: no object '{name}'. This kit has: " + ", ".join(self.names))
        return stand(s, S, i["path"], x, y, w, hgt, on=on, shadow="" if i.get("cut") else shadow, alt=alt or i["what"])

    def sheet(self, out: str) -> str:
        """All objects with their names, each half on light and half on dark, so halos and holes show."""
        from PIL import Image, ImageDraw, ImageFont
        size, cols = 340, min(3, len(self.items))
        im = Image.new("RGB", (cols * size, -(-len(self.items) // cols) * size), (244, 244, 246))
        d, font = ImageDraw.Draw(im), ImageFont.load_default(24)
        for k, i in enumerate(self.items):
            x, y = k % cols * size, k // cols * size
            d.rectangle((x + size // 2, y, x + size - 1, y + size - 1), fill=(38, 42, 54))
            with Image.open(i["path"]) as q:
                q = q.convert("RGBA")
                q.thumbnail((size - 40, size - 70), Image.LANCZOS)
            im.paste(q, (x + (size - q.width) // 2, y + 50 + (size - 70 - q.height) // 2), q)
            d.text((x + 12, y + 10), f"{k + 1} {i['name']}", fill=(20, 20, 30), font=font)
            d.rectangle((x, y, x + size - 1, y + size - 1), outline=(200, 200, 205))
        im.save(out)
        return out


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("objects", nargs="?", help='"name = description; name = description; ..." (3-9, six is best)')
    ap.add_argument("--image", help="the picture you made with this prompt: cut it")
    ap.add_argument("--look", choices=sorted(LOOKS), default="photo")
    ap.add_argument("--seed", type=int, help="the deck's style seed: its colours go into the prompt")
    ap.add_argument("--out", default="work/kit")
    a = ap.parse_args(argv)
    if not a.objects:
        ap.print_help()
        return 0
    S = None
    if a.seed is not None:
        import style_dna
        S = style_dna.roll_style(seed=a.seed)
    if not a.image:
        print("prompt: " + prompt(a.objects, S, a.look))
    try:
        make(a.objects, S, a.look, a.out, a.image)
    except RuntimeError as e:
        sys.exit(str(e) if a.image else str(e).split("\n")[0] + "\n" + str(e).split("\n")[-1])


if __name__ == "__main__":
    import facts
    facts.cli_text()
    main()
