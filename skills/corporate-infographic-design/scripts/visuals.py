#!/usr/bin/env python3
"""One place to get the picture a slide needs, in the kind that suits it. Nothing is stored in the skill: every picture is
made or fetched for the deck, kept in work/ with its credit, and reused on a rebuild.

  kind      what it is                                              best for
  ai        an image generated for this slide                       covers, key visuals, anything specific or impossible to find
  object    a stock photo with its background removed               a product, vehicle, tool, animal or person on the layout
  photo     a full stock photo (web_photo.py)                       real places, work and people; evidence
  vector    a flat colour illustration of one thing (SVG)           friendly topics, process steps, small scenes
  icon      a two-tone line icon in the deck's colours (SVG)        lists, steps, labels, table rows
  3d        a small rendered 3D object                              playful product, app and training decks, up to 1.6 in
  (drawn)   scenery.py, props.py, drawings.py                       flat scenes and diagrams of the topic, editable, offline

  python scripts/visuals.py "delivery van" --kind vector
  python scripts/visuals.py "nurses changing shift at night" --kind ai --seed 12 --as scene     # prints the prompt, makes it if it can

In Python:
    import visuals
    pic = visuals.get("delivery van", S, kind="vector")["path"]
    visuals.place(s, S, pic, 1, 2, 3, 2)             # an SVG stays a real vector in PowerPoint (Convert to Shape)
    rc.cover(d, ..., picture="ai: a night bus at an empty stop")      # recipes take "ai: ", "vector: ", "3d: ", "object: " too

Making images: use your own image tool when you have one (ai_prompt() writes the prompt in the deck's colours; save the file
and pass its path). Without one this script can call the Codex CLI signed in with a ChatGPT plan, or an API that costs money
and is therefore only used when the user sets SKILL_IMAGE_AI=openai (OPENAI_API_KEY) or gemini (GEMINI_API_KEY).
"""
from __future__ import annotations

import argparse
import base64
import glob
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tarfile
import tempfile
import time
import urllib.parse
import urllib.request
from typing import Dict, List, Optional, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import web_photo  # noqa: E402

KINDS = ("auto", "ai", "object", "photo", "vector", "icon", "3d")
AI_CREDIT = "Image: AI-generated"
OUT = "work/visuals"

# kind -> (icon set on npm, credit), best first. All licences allow commercial use and changes.
_SETS = {
    "vector": [("fluent-emoji-flat", "Fluent Emoji / Microsoft, MIT"), ("noto", "Noto Emoji / Google, Apache 2.0")],
    "icon": [("ph", "Phosphor Icons, MIT"), ("tabler", "Tabler Icons, MIT"), ("healthicons", "Health Icons, MIT")],
}
# plain words for things the sets call something else
_ALSO = {"van": "truck", "lorry": "truck", "contract": "signature/memo", "doctor": "stethoscope", "clinic": "hospital", "staff": "users/busts in silhouette", "worker": "hammer",
         "budget": "money/money bag", "cost": "money/money bag", "salary": "money/money bag", "meeting": "presentation/busts in silhouette", "idea": "lightbulb/light bulb", "shop": "storefront/convenience store", "school": "graduation cap",
         "phone": "mobile phone/device mobile", "computer": "laptop", "deadline": "calendar", "growth": "chart increasing/trend up", "goal": "target/bullseye", "award": "trophy",
         "coffee": "hot beverage", "home": "house"}
_SKIP = {"a", "an", "the", "of", "in", "on", "at", "with", "and", "for", "to", "icon"}


# ------------------------------------------------------------------------------------------- vectors, icons, 3D
def _offline(what: str):
    if os.environ.get("SKILL_OFFLINE"):
        raise RuntimeError(f"visuals: {what} not fetched (SKILL_OFFLINE is set)")


def _icon_set(name: str) -> dict:
    """An open icon set from the npm registry, downloaded once per computer."""
    folder = os.path.join(os.environ.get("SKILL_CACHE") or os.path.join(tempfile.gettempdir(), "infographic_icon_sets"))
    path = os.path.join(folder, f"{name}.json")
    if not os.path.isfile(path):
        _offline(f"icon set {name}")
        os.makedirs(folder, exist_ok=True)
        meta = web_photo._json(f"https://registry.npmjs.org/@iconify-json/{name}/latest")
        with tarfile.open(fileobj=io.BytesIO(web_photo._get(meta["dist"]["tarball"], timeout=120))) as tar:
            data = tar.extractfile("package/icons.json").read()
        import pptx_helpers as h
        h.replace_when_done(path, lambda tmp: open(tmp, "wb").write(data))
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def _words(text: str) -> List[str]:
    return [w[:-1] if len(w) > 3 and w.endswith("s") and not w.endswith("ss") else w
            for w in re.findall(r"[a-z0-9]+", text.lower()) if w not in _SKIP]


def _match(subject: str, names, other_words: bool = True) -> List[str]:
    """Icon names that show the subject, closest first. The thing itself (the last word: "delivery VAN") has to be in the
    name; a name that shares only a describing word is another thing."""
    want = _words(subject)
    if not want:
        return []
    hits = []
    for n in names:
        have = _words(n.replace("-", " "))
        if want[-1] in have:
            hits.append((-len(set(want) & set(have)), len(set(have) - set(want)), have[-1] != want[-1], len(n), n))
    if not hits and other_words and want[-1] in _ALSO:
        return next((m for alt in _ALSO[want[-1]].split("/") for m in [_match(alt, names, False)] if m), [])
    return [h[-1] for h in sorted(hits)]


def _svg(data: dict, name: str, colour: str = "") -> str:
    ic = data["icons"][name]
    w, hgt = ic.get("width", data.get("width", 16)), ic.get("height", data.get("height", 16))
    body = ic["body"].replace("currentColor", "#" + (colour or "222222"))
    big = 512 / max(w, hgt)                                 # a size people can see when they open the file by itself
    return (f'<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="{w * big:g}" height="{hgt * big:g}" '
            f'viewBox="{ic.get("left", 0)} {ic.get("top", 0)} {w} {hgt}">{body}</svg>')


def _from_sets(subject: str, S, kind: str, out_dir: str, pick: int, colour: str) -> dict:
    slot = colour or "accent1"
    rgb = (S.palette.get(slot, slot) if S is not None else "") if kind == "icon" else ""
    seen: List[Tuple[str, str]] = []
    for set_name, credit in _SETS[kind]:
        data = _icon_set(set_name)
        names = list(data["icons"])
        if set_name == "ph":                                 # two tones: the outline and a tint of the same colour
            names = [n[:-8] for n in names if n.endswith("-duotone")]
        elif set_name == "tabler":
            names = [n for n in names if not n.endswith(("-filled", "-off")) and not n.startswith("brand-")]
        elif set_name == "healthicons":
            names = [n for n in names if not re.search(r"-(24px|negative|outline)$", n)]
        for n in _match(subject, names):
            seen.append((set_name, n))
            if len(seen) < max(1, pick):
                continue
            path = os.path.join(out_dir, f"{kind}_{web_photo._slug(subject)}{'_' + rgb if rgb else ''}.svg")
            os.makedirs(out_dir, exist_ok=True)
            with open(path, "w", encoding="utf-8") as fh:
                fh.write(_svg(data, n + ("-duotone" if set_name == "ph" else ""), rgb))
            return dict(path=path, credit=credit, title=n, page=f"https://icon-sets.iconify.design/{set_name}/")
    raise RuntimeError(f"visuals: no {kind} of '{subject}' in the open sets" + (f" (pick={pick}, found {len(seen)})" if seen else "")
                       + ". Use a plainer word for the thing, or another kind.")


def _three_d(subject: str, out_dir: str, pick: int) -> dict:
    """Fluent 3D emoji: 256 px renders on a transparent background, so small spots only."""
    found = _match(subject, _icon_set("fluent-emoji-flat")["icons"])
    if len(found) < max(1, pick):
        raise RuntimeError(f"visuals: no 3D object for '{subject}'. Generate one (kind='ai', look='3d') or use another kind.")
    _offline("3D object")
    n = found[max(1, pick) - 1]
    title = n.replace("-", " ").capitalize()
    data = web_photo._get("https://raw.githubusercontent.com/microsoft/fluentui-emoji/main/assets/"
                          f"{urllib.parse.quote(title)}/3D/{n.replace('-', '_')}_3d.png")
    path = os.path.join(out_dir, f"3d_{web_photo._slug(subject)}.png")
    os.makedirs(out_dir, exist_ok=True)
    with open(path, "wb") as fh:
        fh.write(data)
    return dict(path=path, credit="Fluent Emoji / Microsoft, MIT", title=n, page="https://github.com/microsoft/fluentui-emoji")


# ------------------------------------------------------------------------------------------- generated images
_LOOKS = {
    "photo": "natural documentary photograph, real materials, available light, 35 mm lens, true colours, small imperfections; not a posed "
             "stock model, no plastic skin",
    "illustration": "flat editorial vector illustration, confident simple shapes, few colours, subtle grain, no outlines, no gradients",
    "3d": "refined 3D render, matte materials, soft studio light, simple rounded forms, restrained colours, no chrome, no glass blobs, no "
          "isometric toy city",
    "paper": "layered cut-paper collage, visible paper fibre and soft real shadows, few colours",
    "glass": "glossy 3D render in smoked glass and polished chrome, soft studio light, one calm accent colour",
}
_ROLES = {
    "object": "one single object, whole, centred, generous margin on every side, three-quarter view, isolated on a plain pure white "
              "background, no shadow on the ground, square format",
    "scene": "wide 16:9 composition, the subject fills the right half, the left half is calm and uncluttered so a headline can sit on it",
    "cover": "wide 16:9 key visual with one strong idea and one clear focal point in the right half, dramatic but simple, calm empty left half "
             "for the title",
    "horizon": "wide 16:9 image of a landscape, a street or a row of things, filling only the lower 45 percent of the frame from edge to edge, "
               "with a crisp top outline; everything above it is plain, flat, pure white with no clouds and no gradient",
}


def ai_prompt(subject: str, S=None, role: str = "object", look: str = "photo", detail: str = "") -> str:
    """The prompt for any image tool. subject = the concrete thing or moment the slide is about, with place and period ("a nurse
    hands over a tablet at the end of a night shift, small Jordanian hospital"). role: object | scene | cover | horizon (stands along
    the foot of a timeline). look: photo | illustration | 3d | paper | glass; one look for the whole deck. detail = anything the slide has to show."""
    if look not in _LOOKS or role not in _ROLES:
        raise ValueError(f"visuals: look is one of {', '.join(_LOOKS)}; role is one of {', '.join(_ROLES)}")
    parts = [subject.strip().rstrip("."), detail.strip().rstrip("."), _ROLES[role], _LOOKS[look]]
    if S is not None:
        cols = [S.palette[k] for k in ("accent1", "accent2")] + ([S.palette["lt1"]] if role in ("scene", "cover") else [])
        parts.append("colours lean towards " + ", ".join("#" + c for c in cols) + (" in clothing, walls and light, never as a filter" if look == "photo" else ""))
    parts.append("no text, no letters, no numbers, no logos, no user interface, no watermark, no frame")
    return ". ".join(p for p in parts if p) + "."


def find_codex() -> Optional[str]:
    """The Codex CLI: $CODEX_BIN, `codex` on PATH, or the one inside the Windows Codex app."""
    env = os.environ.get("CODEX_BIN")
    if env and os.path.isfile(env):
        return env
    exe = shutil.which("codex") or shutil.which("codex.exe")
    if exe or os.name != "nt":
        return exe
    try:
        loc = subprocess.run(["powershell", "-NoProfile", "-Command", "(Get-AppxPackage OpenAI.Codex).InstallLocation"],
                             capture_output=True, text=True, timeout=30).stdout.strip()
    except (OSError, subprocess.SubprocessError):
        return None
    exe = os.path.join(loc, "app", "resources", "codex.exe") if loc else ""
    return exe if os.path.isfile(exe) else None


def ai_tool() -> Optional[str]:
    """What this computer can make images with: openai | gemini | codex | None. SKILL_IMAGE_AI chooses one, or "off"."""
    want = os.environ.get("SKILL_IMAGE_AI", "").strip().lower()
    if want == "off" or os.environ.get("SKILL_OFFLINE"):
        return None
    key = {"openai": "OPENAI_API_KEY", "gemini": "GEMINI_API_KEY"}.get(want)
    if key:
        return want if os.environ.get(key) else None
    if want and want != "codex":
        raise ValueError("SKILL_IMAGE_AI is openai, gemini, codex or off")
    return "codex" if find_codex() else None


def _post(url: str, headers: dict, body: dict, timeout: int) -> dict:
    req = urllib.request.Request(url, data=json.dumps(body).encode(), headers={"Content-Type": "application/json", **headers})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.loads(r.read().decode("utf-8"))


def _openai(prompt: str, role: str, timeout: int) -> bytes:
    body = dict(model=os.environ.get("OPENAI_IMAGE_MODEL", "gpt-image-2.6-sunburst"), prompt=prompt, output_format="png",
                size={"object": "1024x1024", "sheet": "1536x1024"}.get(role, "1536x864"), background="transparent" if role in ("object", "sheet") else "opaque")
    got = _post("https://api.openai.com/v1/images/generations", {"Authorization": "Bearer " + os.environ["OPENAI_API_KEY"]}, body, timeout)
    return base64.b64decode(got["data"][0]["b64_json"])


def _gemini(prompt: str, role: str, timeout: int) -> bytes:
    model = os.environ.get("GEMINI_IMAGE_MODEL", "gemini-3-pro-image")
    body = dict(contents=[dict(parts=[dict(text=prompt)])], generationConfig=dict(
        responseModalities=["IMAGE"], responseFormat=dict(image=dict(aspectRatio={"object": "1:1", "sheet": "3:2"}.get(role, "16:9"), imageSize="2K"))))
    got = _post(f"https://generativelanguage.googleapis.com/v1/models/{model}:generateContent", {"x-goog-api-key": os.environ["GEMINI_API_KEY"]},
                body, timeout)
    for part in got["candidates"][0]["content"]["parts"]:
        if part.get("inlineData") and not part.get("thought"):
            return base64.b64decode(part["inlineData"]["data"])
    raise RuntimeError("Gemini answered without an image")


def _codex(prompt: str, role: str, timeout: int) -> bytes:
    ask = ("Use your image generation tool exactly once (do not write code, do not run commands). Generate this image: " + prompt
           + " When done, reply with only the full file path of the generated image.")
    start = time.time()
    with tempfile.TemporaryDirectory(prefix="visuals_") as td:
        msg = os.path.join(td, "last.txt")
        subprocess.run([find_codex(), "exec", "--skip-git-repo-check", "--ephemeral", "-s", "read-only", "-C", td, "-o", msg, ask],
                       check=True, timeout=timeout, capture_output=True, stdin=subprocess.DEVNULL)
        path = ""
        if os.path.isfile(msg):
            with open(msg, encoding="utf-8", errors="ignore") as fh:
                path = fh.read().strip().strip("`\"'")
        if not os.path.isfile(path):                         # the reply names no file: the newest picture of this run
            made = glob.glob(os.path.join(os.path.expanduser("~"), ".codex", "generated_images", "**", "*.png"), recursive=True)
            made = [p for p in made if os.path.getmtime(p) >= start - 1]
            if not made:
                raise RuntimeError("Codex finished without an image")
            path = max(made, key=os.path.getmtime)
        with open(path, "rb") as fh:
            return fh.read()


def make_sheet(prompt: str, tool: str, out_path: str, timeout: int = 420) -> str:
    """One picture with several separate objects (kit.py writes the prompt and cuts it)."""
    from PIL import Image
    try:
        data = {"openai": _openai, "gemini": _gemini, "codex": _codex}[tool](prompt, "sheet", timeout)
    except (OSError, subprocess.SubprocessError, KeyError, IndexError) as e:
        raise RuntimeError(f"visuals: {tool} could not make the set of objects: {e}") from e
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    with Image.open(io.BytesIO(data)) as im:
        im.save(out_path)
    return out_path


def _generate(subject: str, S, role: str, look: str, detail: str, out_dir: str, timeout: int = 420) -> dict:
    from PIL import Image
    prompt, tool = ai_prompt(subject, S, role, look, detail), ai_tool()
    if not tool:
        raise RuntimeError("visuals: no image generator on this computer. Make it with your own image tool and pass the file:\n  " + prompt)
    print(f"visuals: making '{subject}' with {tool} (up to a minute or two)")
    try:
        data = {"openai": _openai, "gemini": _gemini, "codex": _codex}[tool](prompt, role, timeout)
    except (OSError, subprocess.SubprocessError, KeyError, IndexError) as e:
        raise RuntimeError(f"visuals: {tool} could not make '{subject}': {e}") from e
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, f"ai_{role}_{web_photo._slug(subject)}.png")
    with Image.open(io.BytesIO(data)) as im:
        im.save(path)
    if role == "object":
        import cutout
        path = cutout.prepare(path, os.path.join(out_dir, "cuts"))
    if role == "horizon":
        import cutout
        path = cutout.skyline(path, os.path.join(out_dir, "cuts")) or path
    return dict(path=path, credit=AI_CREDIT, title=subject, page="", prompt=prompt)


# ------------------------------------------------------------------------------------------- the one door
def split(words: str) -> Tuple[str, str]:
    """("vector", "delivery van") from "vector: delivery van"; ("auto", words) without a kind."""
    m = re.match(r"\s*([a-z0-9]+)\s*:\s*(.+)", words, re.I)
    return (m.group(1).lower(), m.group(2).strip()) if m and m.group(1).lower() in KINDS else ("auto", words.strip())


def get(subject: str, S=None, kind: str = "auto", role: str = "object", look: str = "photo", detail: str = "", pick: int = 0,
        colour: str = "", out_dir: str = OUT) -> Dict:
    """Make or fetch one picture: {path, kind, credit, title, page}. kind "auto" takes the first that works: a generated image,
    a stock photo (cut out for role="object"). role: object | scene | cover | horizon. look: see ai_prompt. pick=2 takes the
    second match (also after a rebuild). colour: palette slot or hex of an icon. Look at the picture before you keep it."""
    if kind not in KINDS:
        raise ValueError(f"visuals: kind is one of {', '.join(KINDS)}")
    try:
        with open(os.path.join(out_dir, "credits.json"), encoding="utf-8") as fh:
            saved = json.load(fh)
    except (OSError, ValueError):
        saved = []
    ink = (S.palette.get(colour or "accent1", colour) if S is not None else "") if kind == "icon" else ""
    key = "|".join((subject, kind, role, look if kind in ("ai", "auto") else "", detail, ink))
    old = next((q for q in saved if q.get("query") == key and os.path.isfile(q["path"])), None)
    if old and not pick:
        return old
    todo = [kind] if kind != "auto" else ["ai"] * bool(ai_tool()) + ["object" if role == "object" else "photo"]
    missed = []
    for k in todo:
        try:
            if k == "ai":
                got = _generate(subject, S, role, look, detail, out_dir)
            elif k == "object":
                import cutout
                got = cutout.find(subject, pick=pick)
            elif k == "photo":
                hits = web_photo.find(subject, n=max(3, pick))
                if pick > len(hits):
                    raise RuntimeError(f"visuals: pick={pick}, but only {len(hits)} photos of '{subject}' were found")
                got = hits[max(1, pick) - 1]
            elif k == "3d":
                got = _three_d(subject, out_dir, pick)
            else:
                got = _from_sets(subject, S, k, out_dir, pick, colour)
        except (RuntimeError, OSError) as e:
            missed.append(f"{k}: {e}")
            continue
        got = {**{q: got.get(q, "") for q in ("path", "credit", "title", "page")}, "kind": k, "query": key,
               **{q: got[q] for q in ("sheet", "prompt") if q in got}}
        os.makedirs(out_dir, exist_ok=True)
        with open(os.path.join(out_dir, "credits.json"), "w", encoding="utf-8") as fh:
            json.dump([q for q in saved if q.get("query") != key] + [got], fh, indent=2, ensure_ascii=False)
        print(f"visuals: '{subject}' -> {k}, {got['path']} ({got['credit']}). Look at it before you keep it.")
        return got
    raise RuntimeError(f"visuals: no picture of '{subject}'. " + " | ".join(missed) + (' Or try kind="vector", or a drawing.' if kind == "auto" else ""))


def credit(path: str) -> str:
    """Where a picture came from, whichever script fetched it ("" for the user's own)."""
    return web_photo.credit_of(path)


def as_png(path: str, px: int = 1200) -> str:
    """An SVG as a transparent PNG next to it (other files unchanged), for the shapes that want pixels."""
    if not path.lower().endswith(".svg"):
        return path
    out = path[:-4] + f"_{px}.png"
    if not os.path.isfile(out) or os.path.getmtime(out) < os.path.getmtime(path):
        import pptx_helpers as h
        with open(path, encoding="utf-8") as fh:
            h._svg_to_png(fh.read(), out, px)
    return out


def place(slide, S, path: str, x: float, y: float, w: float, hgt: float, alt: str = ""):
    """Fit a picture inside the box, centred. An SVG goes in as a real vector (sharp at any size; Convert to Shape in
    PowerPoint makes it editable) with a PNG for programs that cannot read SVG."""
    from PIL import Image
    import pptx_helpers as h
    png = as_png(path)
    with Image.open(png) as im:
        ar = im.width / im.height
    pw, ph = (w, w / ar) if w / ar <= hgt else (hgt * ar, hgt)
    pic = slide.shapes.add_picture(png, h.Inches(x + (w - pw) / 2), h.Inches(y + (hgt - ph) / 2), h.Inches(pw), h.Inches(ph))
    note = credit(path)
    h.describe_shape(pic, (alt or "Picture") + (f". {note}" if note else ""))
    if path.lower().endswith(".svg"):
        from lxml import etree
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        from pptx.opc.package import Part
        from pptx.opc.packuri import PackURI
        with open(path, "rb") as fh:
            blob = fh.read()
        package = slide.part.package
        used = {str(p.partname) for p in package.iter_parts()}
        name = next(n for i in range(1, 10000) for n in [f"/ppt/media/vector{i}.svg"] if n not in used)
        rid = slide.part.relate_to(Part(PackURI(name), "image/svg+xml", package, blob), RT.IMAGE)
        blip = pic._element.blipFill.find(h.qn("a:blip"))
        blip.append(etree.fromstring(
            '<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
            '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" '
            f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="{rid}"/></a:ext></a:extLst>'))
    return pic


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("subject")
    ap.add_argument("--kind", choices=KINDS, default="auto")
    ap.add_argument("--as", dest="role", choices=sorted(_ROLES), default="object")
    ap.add_argument("--look", choices=sorted(_LOOKS), default="photo")
    ap.add_argument("--pick", type=int, default=0)
    ap.add_argument("--seed", type=int, help="the deck's style seed: its colours go into the prompt and the icons")
    a = ap.parse_args(argv)
    S = None
    if a.seed is not None:
        import style_dna
        S = style_dna.roll_style(seed=a.seed)
    if a.kind in ("ai", "auto"):
        print("prompt: " + ai_prompt(a.subject, S, a.role, a.look))
    try:
        print(json.dumps(get(a.subject, S, a.kind, a.role, a.look, pick=a.pick), indent=2, ensure_ascii=False))
    except RuntimeError as e:
        sys.exit(str(e))


if __name__ == "__main__":
    import facts
    facts.cli_text()
    main()
