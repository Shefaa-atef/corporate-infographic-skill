#!/usr/bin/env python3
"""Real photos from the web, with the licence and credit kept (an image source next to cutouts and scenes).

Sources, free-licence only:
  openverse  (default, no key)  CC-licensed images from Flickr, Wikimedia and others (api.openverse.org)
  wikimedia  (no key)           Wikimedia Commons (commons.wikimedia.org)
  pexels     (PEXELS_API_KEY)   Pexels licence: free to use, credit appreciated
  unsplash   (UNSPLASH_ACCESS_KEY) Unsplash licence: free to use, credit the photographer

  python scripts/web_photo.py "bakery counter with bread" --out work/photos --n 3
  python scripts/web_photo.py "teacher in classroom" --source pexels --orientation landscape

Each run writes the images plus work/photos/credits.json; every photo you place needs its credit on
the slide (sl.photo_credit) or on a credits slide. Openverse/Wikimedia results are limited to licences
that allow commercial use and changes (CC0, PDM, CC BY, CC BY-SA) unless --any-licence is passed.

In Python:
    import web_photo
    hits = web_photo.find("solar farm at sunset", out_dir="work/photos", n=2)
    sl.photo_or_art(s, S, x, y, w, h, photo=hits[0]["path"])
    sl.photo_credit(s, S, hits[0]["credit"], x, y + h + 0.05, w)

Search with concrete, photographable nouns ("nurse checking a patient's blood pressure"), not
abstractions ("healthcare innovation"). Prefer documentary photos of real places and work over posed
stock models; never use a photo of a person as if they were a named executive.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from typing import Dict, List, Optional

UA = "corporate-infographic-design/5 (python urllib; photo search for slide decks)"
OK_LICENCES = {"cc0", "pdm", "by", "by-sa"}


def _get(url: str, headers: Optional[dict] = None, timeout: int = 25) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": UA, **(headers or {})})
    for last in (False, True):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return r.read()
        except urllib.error.HTTPError as e:
            wait = (e.headers.get("Retry-After") or "3") if e.headers else "3"
            if last or e.code not in (429, 503) or not wait.isdigit() or int(wait) > 8:
                if e.code == 429:
                    raise RuntimeError("the site limits how often it can be asked (HTTP 429); try again later, or set a free PEXELS_API_KEY") from e
                raise
            time.sleep(int(wait))


def _json(url: str, headers: Optional[dict] = None) -> dict:
    return json.loads(_get(url, headers).decode("utf-8"))


def credit_of(path: str) -> str:
    """The credit saved for a downloaded, generated or cut-out picture ("" for the user's own picture)."""
    folder, name = os.path.split(os.path.abspath(path or ""))
    names = {name, re.sub(r"_\d+\.png$", ".svg", name)}               # the PNG made from an SVG
    for place in (folder, os.path.dirname(folder)):                     # a cut lies one folder below its photo
        try:
            with open(os.path.join(place, "credits.json"), encoding="utf-8") as fh:
                items = json.load(fh)
        except (OSError, ValueError):
            continue
        hit = next((i for i in items if os.path.basename(i["path"]) in names), None)
        if hit:
            return hit["credit"]
    return ""


def _cached(query: str, out_dir: str) -> List[Dict]:
    """What an earlier run already fetched for the same words, so a rebuild neither waits nor changes its pictures."""
    try:
        with open(os.path.join(out_dir, "credits.json"), encoding="utf-8") as fh:
            items = json.load(fh)
    except (OSError, ValueError):
        return []
    return [{**i, "path": p} for i in items if i.get("query") == query
            for p in [os.path.join(out_dir, os.path.basename(i["path"]))] if os.path.isfile(p)]


def calm_side(path: str) -> str:
    """The side of a photo with room for words: left, right or top, or "none" when it is busy everywhere."""
    from PIL import Image, ImageFilter
    with Image.open(path) as im:
        g = im.convert("L").resize((160, 90)).filter(ImageFilter.FIND_EDGES)
    def busy(box):
        q = g.crop(box).tobytes()
        return sum(q) / len(q)
    sides = {"left": busy((2, 2, 80, 88)), "right": busy((80, 2, 158, 88)), "top": busy((2, 2, 158, 40))}
    side = min(sides, key=sides.get)
    return side if sides[side] < 14 else "none"


def _slug(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-")[:40] or "photo"


# ------------------------------------------------------------------------------------------ sources
def _openverse(q: str, n: int, orientation: str, any_licence: bool) -> List[Dict]:
    params = {"q": q, "page_size": min(20, max(n * 3, 10)), "mature": "false"}
    if not any_licence:
        params["license"] = ",".join(sorted(OK_LICENCES))
    if orientation in ("landscape", "portrait", "square"):
        params["aspect_ratio"] = {"landscape": "wide", "portrait": "tall", "square": "square"}[orientation]
    data = _json("https://api.openverse.org/v1/images/?" + urllib.parse.urlencode(params))
    out = []
    for r in data.get("results", []):
        lic = (r.get("license") or "").lower()
        ver = r.get("license_version") or ""
        who = r.get("creator") or "unknown"
        out.append(dict(url=r.get("url"), page=r.get("foreign_landing_url") or r.get("url"),
                        width=r.get("width") or 0, height=r.get("height") or 0,
                        licence=f"CC {lic.upper()} {ver}".strip() if lic not in ("cc0", "pdm") else lic.upper(),
                        credit=f"Photo: {who} / {r.get('provider', 'Openverse')}, "
                               f"{'CC ' + lic.upper() + ' ' + ver if lic not in ('cc0', 'pdm') else lic.upper()}".strip(),
                        title=r.get("title") or q, source="openverse"))
    return out


def _wikimedia(q: str, n: int, orientation: str, any_licence: bool) -> List[Dict]:
    params = {"action": "query", "format": "json", "generator": "search", "gsrnamespace": 6,
              "gsrsearch": f"{q} filetype:bitmap", "gsrlimit": max(n * 4, 12), "prop": "imageinfo",
              "iiprop": "url|size|extmetadata", "iiurlwidth": 2400}
    data = _json("https://commons.wikimedia.org/w/api.php?" + urllib.parse.urlencode(params))
    if "error" in data:                                    # Commons answers "too busy" with status 200
        raise RuntimeError(f"Commons refused the search: {data['error'].get('info', data['error'].get('code'))}")
    out = []
    for p in (data.get("query", {}).get("pages", {}) or {}).values():
        ii = (p.get("imageinfo") or [{}])[0]
        md = ii.get("extmetadata", {})
        lic = (md.get("LicenseShortName", {}).get("value") or "").strip()
        low = lic.lower()
        if not any_licence and not (low.startswith("cc0") or "public domain" in low or low.startswith("cc by")):
            continue
        if "nc" in low.split() or "-nc" in low or "nd" in low.replace("-", " ").split():
            continue
        who = re.sub("<[^>]+>", "", md.get("Artist", {}).get("value") or "unknown").strip()
        out.append(dict(url=ii.get("thumburl") or ii.get("url"), page=ii.get("descriptionurl"),
                        width=ii.get("thumbwidth") or ii.get("width") or 0,
                        height=ii.get("thumbheight") or ii.get("height") or 0,
                        licence=lic, credit=f"Photo: {who} / Wikimedia Commons, {lic}",
                        title=p.get("title", q), source="wikimedia"))
    return out


def _pexels(q: str, n: int, orientation: str, any_licence: bool) -> List[Dict]:
    key = os.environ.get("PEXELS_API_KEY")
    if not key:
        raise RuntimeError("set PEXELS_API_KEY (free key at pexels.com/api) or use --source openverse")
    params = {"query": q, "per_page": max(n * 2, 8)}
    if orientation in ("landscape", "portrait", "square"):
        params["orientation"] = orientation
    data = _json("https://api.pexels.com/v1/search?" + urllib.parse.urlencode(params), {"Authorization": key})
    return [dict(url=p["src"]["large2x"], page=p["url"], width=p["width"], height=p["height"],
                 licence="Pexels licence", credit=f"Photo: {p['photographer']} / Pexels",
                 title=p.get("alt") or q, source="pexels") for p in data.get("photos", [])]


def _unsplash(q: str, n: int, orientation: str, any_licence: bool) -> List[Dict]:
    key = os.environ.get("UNSPLASH_ACCESS_KEY")
    if not key:
        raise RuntimeError("set UNSPLASH_ACCESS_KEY (free key at unsplash.com/developers) or use --source openverse")
    params = {"query": q, "per_page": max(n * 2, 8)}
    if orientation in ("landscape", "portrait", "squarish", "square"):
        params["orientation"] = "squarish" if orientation == "square" else orientation
    data = _json("https://api.unsplash.com/search/photos?" + urllib.parse.urlencode(params),
                 {"Authorization": f"Client-ID {key}"})
    return [dict(url=p["urls"]["regular"], page=p["links"]["html"], width=p["width"], height=p["height"],
                 licence="Unsplash licence", credit=f"Photo: {p['user']['name']} / Unsplash",
                 title=p.get("alt_description") or q, source="unsplash") for p in data.get("results", [])]


SOURCES = {"openverse": _openverse, "wikimedia": _wikimedia, "pexels": _pexels, "unsplash": _unsplash}


_OTHER_WAYS = ("Try 2-3 plain nouns; look with your own web search and download a free stock photo; or create the picture with "
               "your image tool if you have one. Pass the file's path. Otherwise fall back to a drawn scene (picture=None).")


def find(query: str, out_dir: str = "work/photos", n: int = 3, source: str = "auto",
         orientation: str = "landscape", min_width: int = 1200, any_licence: bool = False) -> List[Dict]:
    """Search, download the n best (largest, right orientation) results and record their credits.
    source="auto" tries pexels/unsplash when their key is set, then openverse, then wikimedia.
    Returns [{path, credit, licence, page, source, title}]."""
    order = [source] if source != "auto" else (
        [s for s, k in (("pexels", "PEXELS_API_KEY"), ("unsplash", "UNSPLASH_ACCESS_KEY")) if os.environ.get(k)]
        + ["openverse", "wikimedia"])
    got = _cached(query, out_dir)
    if len(got) >= n:
        return got[:n]
    if os.environ.get("SKILL_OFFLINE"):
        raise RuntimeError(f"web_photo: no photo found for '{query}' (SKILL_OFFLINE is set). " + _OTHER_WAYS)
    os.makedirs(out_dir, exist_ok=True)
    errors = []
    for src in order:
        try:
            hits = SOURCES[src](query, n, orientation, any_licence)
        except Exception as e:                       # network blocked, no key, API change: try the next one
            errors.append(f"{src}: {e}")
            continue
        hits = [h for h in hits if h.get("url") and (h.get("width") or min_width) >= min_width]
        if orientation == "landscape":
            hits.sort(key=lambda h: (not (h["width"] or 1) >= (h["height"] or 1) * 1.2, -(h["width"] or 0)))
        out = []
        for i, h in enumerate(hits):
            if len(out) >= n:
                break
            ext = os.path.splitext(urllib.parse.urlparse(h["url"]).path)[1].lower()
            ext = ext if ext in (".jpg", ".jpeg", ".png", ".webp") else ".jpg"
            path = os.path.join(out_dir, f"{_slug(query)}_{src}_{len(out) + 1}{ext}")
            try:
                with open(path, "wb") as f:
                    f.write(_get(h["url"], timeout=40))
                if ext == ".webp":
                    from PIL import Image
                    jp = path[:-5] + ".jpg"
                    Image.open(path).convert("RGB").save(jp, quality=90)
                    os.remove(path)
                    path = jp
            except Exception as e:
                errors.append(f"download {h['url']}: {e}")
                continue
            out.append(dict(path=path, credit=h["credit"], licence=h["licence"], page=h["page"],
                            source=src, title=h["title"], query=query))
        if out:
            _save_credits(out_dir, out)
            return out
        errors.append(f"{src}: no usable results for '{query}'")
    raise RuntimeError(f"web_photo: no photo found for '{query}'. " + " | ".join(errors) + ". " + _OTHER_WAYS)


def _save_credits(out_dir: str, items: List[Dict]) -> None:
    p = os.path.join(out_dir, "credits.json")
    old = []
    if os.path.isfile(p):
        try:
            old = json.load(open(p, encoding="utf-8"))
        except Exception:
            old = []
    keep = {o["path"]: o for o in old}
    keep.update({i["path"]: i for i in items})
    json.dump(list(keep.values()), open(p, "w", encoding="utf-8"), indent=2, ensure_ascii=False)


def _main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("query")
    ap.add_argument("--out", default="work/photos")
    ap.add_argument("--n", type=int, default=3)
    ap.add_argument("--source", default="auto", choices=["auto", *SOURCES])
    ap.add_argument("--orientation", default="landscape", choices=["landscape", "portrait", "square", "any"])
    ap.add_argument("--min-width", type=int, default=1200)
    ap.add_argument("--any-licence", action="store_true", help="also allow licences that forbid changes/commercial use")
    a = ap.parse_args(argv)
    try:
        hits = find(a.query, a.out, a.n, a.source, a.orientation, a.min_width, a.any_licence)
    except RuntimeError as e:
        sys.exit(str(e))
    for h in hits:
        print(f"{h['path']}\n  {h['credit']}  ({h['page']})")


if __name__ == "__main__":
    import facts
    facts.cli_text()
    _main()
