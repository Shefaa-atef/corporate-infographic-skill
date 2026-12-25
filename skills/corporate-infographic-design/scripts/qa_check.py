"""Machine-readable PPTX QA & OOXML Validation Gate.

Enforces:
  1. OOXML integrity & schema ordering (<p:spPr>, <a:effectLst> glow before outerShdw, <a:rPr>, valid schemeClr)
  2. Geometry & typography bounds (clipping, text-on-text overlap, multi-line text overflow, size floors)
  3. Emptiness & hollow-card detection (dead_whitespace + hollow_card bottom-void check!)
  4. Typography craft (warns on lazy OS default fonts like Tahoma/Segoe UI/Aptos/Times New Roman)
  5. Table craft (flags raw unstyled Office tables with default tableStyleId)
  6. Arabic / RTL integrity (rtl='1', <a:cs>, zero spc letter-spacing)
  7. Optional design-plan.md Anti-Repetition Mechanic ID check (--plan design-plan.md)
  8. Craft hygiene: flags emoji-as-icon and overused AI-default display fonts, detects foreground pictures
     overlapping body text (`picture_overlaps_text`), and catches words wider than their box (`broken_word`)
     using real installed font metrics when available.

Usage:
    python scripts/qa_check.py deck.pptx --out qa_report.json [--plan design-plan.md]

Exit code 0 when `"passed": true` (zero ERROR issues); exit code 1 otherwise.
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import List, Optional, Tuple

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

VALID_SCHEME_COLORS = {
    "bg1", "tx1", "bg2", "tx2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink", "phClr", "dk1", "lt1", "dk2", "lt2",
}
SPPR_ORDER = {
    qn("a:xfrm"): 1,
    qn("a:custGeom"): 2, qn("a:prstGeom"): 2,
    qn("a:noFill"): 3, qn("a:solidFill"): 3, qn("a:gradFill"): 3,
    qn("a:blipFill"): 3, qn("a:pattFill"): 3, qn("a:grpFill"): 3,
    qn("a:ln"): 4,
    qn("a:effectLst"): 5, qn("a:effectDag"): 5,
    qn("a:scene3d"): 6, qn("a:sp3d"): 7, qn("a:extLst"): 8,
}
EFFECT_ORDER = {
    qn("a:blur"): 1, qn("a:fillOverlay"): 2, qn("a:glow"): 3,
    qn("a:innerShdw"): 4, qn("a:outerShdw"): 5, qn("a:prstShdw"): 6,
    qn("a:reflection"): 7, qn("a:softEdge"): 8,
}
RPR_ORDER = {
    qn("a:ln"): 1,
    qn("a:noFill"): 2, qn("a:solidFill"): 2, qn("a:gradFill"): 2,
    qn("a:blipFill"): 2, qn("a:pattFill"): 2, qn("a:grpFill"): 2,
    qn("a:effectLst"): 3, qn("a:effectDag"): 3,
    qn("a:highlight"): 4,
    qn("a:uLnTx"): 5, qn("a:uLn"): 5, qn("a:uFillTx"): 6, qn("a:uFill"): 6,
    qn("a:latin"): 7, qn("a:ea"): 8, qn("a:cs"): 9, qn("a:sym"): 10,
    qn("a:hlinkClick"): 11, qn("a:hlinkMouseOver"): 12, qn("a:rtl"): 13, qn("a:extLst"): 14,
}
ARABIC_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]")
PLACEHOLDER_RE = re.compile(r"\blorem\s+ipsum\b|\bTODO\b|\bTBD\b|\bx{3,}\b|\[insert\b", re.I)
GENERIC_FONTS = {"tahoma", "segoe ui", "aptos", "times new roman", "comic sans ms"}

# ---- Craft hygiene heuristics (see references/visual-system.md) ----
AI_DEFAULT_DISPLAY = {"montserrat", "poppins", "outfit", "plus jakarta sans", "playfair display"}
EMOJI_RE = re.compile("[\U0001F300-\U0001FAFF\u2600-\u26FF]")

OVERFLOW_TOL = int(0.03 * 914400)
OVERLAP_TOL = int(0.03 * 914400)


@dataclass
class Issue:
    slide: int
    severity: str  # ERROR | WARNING | INFO
    category: str
    message: str
    shape: str = ""
    details: dict = field(default_factory=dict)


def _bbox(sp) -> Optional[Tuple[int, int, int, int]]:
    if not hasattr(sp, "left") or sp.left is None or sp.top is None or sp.width is None or sp.height is None:
        return None
    return (int(sp.left), int(sp.top), int(sp.left + sp.width), int(sp.top + sp.height))


def _overlap_area(a, b) -> int:
    dx = max(0, min(a[2], b[2]) - max(a[0], b[0]) - OVERLAP_TOL)
    dy = max(0, min(a[3], b[3]) - max(a[1], b[1]) - OVERLAP_TOL)
    return dx * dy



# ---------------------------------------------------------------- real-font text measurement
_FONT_INDEX = None
_FONT_CACHE = {}


def _font_index():
    """{family_lower: {"regular": path, "bold": path}} from installed fonts (needs fontTools)."""
    global _FONT_INDEX
    if _FONT_INDEX is not None:
        return _FONT_INDEX
    _FONT_INDEX = {}
    try:
        from fontTools.ttLib import TTFont
        import glob
    except ImportError:
        return _FONT_INDEX
    dirs = [os.path.join(os.environ.get("WINDIR", "C:/Windows"), "Fonts"),
            os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts"),
            "/Library/Fonts", os.path.expanduser("~/Library/Fonts"), "/usr/share/fonts", "/usr/local/share/fonts",
            os.path.expanduser("~/.fonts"), os.path.expanduser("~/.local/share/fonts")]
    for d in dirs:
        if not d or not os.path.exists(d):
            continue
        for f in glob.glob(os.path.join(d, "**", "*.[tToO][tT][fF]"), recursive=True):
            try:
                with TTFont(f, lazy=True) as tt:
                    nm = tt["name"]
                    fam, sub = (nm.getDebugName(1) or "").lower(), (nm.getDebugName(2) or "").lower()
            except Exception:
                continue
            if "italic" in sub or "oblique" in sub:
                continue
            slot = "bold" if "bold" in sub else ("regular" if sub in ("regular", "book", "normal", "roman") else None)
            if slot:
                _FONT_INDEX.setdefault(fam, {}).setdefault(slot, f)
    return _FONT_INDEX


def _run_font(r, par):
    name = r.font.name or (par.runs[0].font.name if par.runs else None)
    bold = bool(r.font.bold)
    size = r.font.size.pt if r.font.size else (par.font.size.pt if par.font.size else 18.0)
    return name, bold, size


_NO_NEXT = set("ءآأؤإاةدذرزوىٱ")            # letters that never join the letter after them


class _JoinedFont:
    """A Pillow font that measures Arabic as joined letters. Pillow without the raqm library (the usual case on
    Windows) adds up the wide stand-alone letters, about 25% too much, so boxes and titles came out the wrong size."""

    def __init__(self, base, path, px):
        from fontTools.ttLib import TTFont
        self._base, self.path, self._px = base, path, px
        self._tt = TTFont(path, fontNumber=0, lazy=True)
        self._cmap, self._adv = self._tt.getBestCmap(), self._tt["hmtx"]
        self._upem = self._tt["head"].unitsPerEm
        self._forms = {k: {} for k in ("init", "medi", "fina")}
        self._ligs = {}
        gsub = self._tt["GSUB"].table if "GSUB" in self._tt else None
        for rec in (gsub.FeatureList.FeatureRecord if gsub else ()):
            if rec.FeatureTag not in ("init", "medi", "fina", "rlig"):
                continue
            for li in rec.Feature.LookupListIndex:
                for sub in gsub.LookupList.Lookup[li].SubTable:
                    sub = getattr(sub, "ExtSubTable", sub)
                    if hasattr(sub, "mapping") and rec.FeatureTag != "rlig":
                        for k, v in sub.mapping.items():
                            self._forms[rec.FeatureTag].setdefault(k, v[0] if isinstance(v, (list, tuple)) else v)
                    elif hasattr(sub, "ligatures") and rec.FeatureTag == "rlig":
                        for k, group in sub.ligatures.items():
                            for lig in group:
                                self._ligs.setdefault((k,) + tuple(lig.Component), lig.LigGlyph)

    def __getattr__(self, name):
        return getattr(self.__dict__["_base"], name)

    def getlength(self, text, *a, **k):
        if not re.search("[\u0620-\u06ff]", text):
            return self._base.getlength(text, *a, **k)
        text = re.sub("[\u200b-\u200f\u2066-\u2069\u064b-\u0652\u0670]", "", text)      # marks take no width
        joins = lambda c: "\u0620" <= c <= "\u064a" or "\u0671" <= c <= "\u06d3"
        total, prev = 0, ""
        glyphs = []
        for i, c in enumerate(text):
            before = i > 0 and joins(text[i - 1]) and text[i - 1] not in _NO_NEXT and joins(c) and c != "ء"
            after = i + 1 < len(text) and joins(c) and c not in _NO_NEXT and joins(text[i + 1]) and text[i + 1] != "ء"
            form = "medi" if before and after else "fina" if before else "init" if after else None
            g = self._cmap.get(ord(c))
            if g is None:                                    # a sign the Arabic face lacks comes from another font
                total += 0.55 * self._upem
                prev = ""
                continue
            g = self._forms[form].get(g, g) if form else g
            if (prev, g) in self._ligs:                      # lam-alef is one glyph
                glyphs[-1] = g = self._ligs[(prev, g)]
            else:
                glyphs.append(g)
            prev = g
        total += sum(self._adv[g][0] for g in glyphs)
        return total * self._px / self._upem


def _shaped(font, path, px):
    """The font itself where Pillow joins Arabic letters (raqm), else a wrapper that does."""
    from PIL import features
    if features.check("raqm"):
        return font
    try:
        return _JoinedFont(font, path, px)
    except Exception:
        return font


def _pil_font(name, bold, size):
    if not name:
        return None
    key = (name.lower(), bold, round(size * 4))
    if key in _FONT_CACHE:
        return _FONT_CACHE[key]
    ent = _font_index().get(name.lower())
    f = None
    if ent:
        path = ent.get("bold" if bold else "regular") or ent.get("regular") or ent.get("bold")
        try:
            from PIL import ImageFont
            px = max(1, int(round(size * 4)))                   # 4 px per pt, scaled back below
            f = _shaped(ImageFont.truetype(path, px), path, px)
        except Exception:
            f = None
    _FONT_CACHE[key] = f
    return f


def _word_widths_in(par):
    """[(word, width_in_inches, measured)] for the paragraph, using each run's real font when installed."""
    out = []
    for r in par.runs:
        name, bold, size = _run_font(r, par)
        cs = r._r.find(qn("a:rPr") + "/" + qn("a:cs"))
        if cs is not None and cs.get("typeface") and re.search("[\u0590-\u06ff]", r.text or ""):
            name = cs.get("typeface")                # Arabic and Hebrew are drawn with the complex-script face
        f = _pil_font(name, bold, size)
        for wd in re.split(r"(\s+)", r.text or ""):
            if not wd:
                continue
            if f is not None:
                try:
                    w = f.getlength(wd) / 4 / 72
                    out.append((wd, w, True))
                    continue
                except Exception:
                    pass
            wd_ = re.sub("[\u200e\u200f\u2066-\u2069\u064b-\u0652]", "", wd)      # marks that take no width
            em = 0.4 if re.search("[\u0590-\u06ff]", wd_) else 0.55              # joined letters are narrower
            out.append((wd, len(wd_) * em * size / 72, False))
    return out


def _check_broken_words(s_idx, sp, bw_emu, issues):
    """A single word wider than its text box is split mid-word by PowerPoint ('Recursio / n')."""
    tf = sp.text_frame
    if not tf.word_wrap and tf.word_wrap is not None:
        return
    bp = tf._txBody.find(qn("a:bodyPr"))
    ins = 0
    for a in ("lIns", "rIns"):
        v = bp.get(a) if bp is not None else None
        ins += int(v) if v is not None else 91440
    usable = (bw_emu - ins) / 914400
    for par in tf.paragraphs:
        for wd, w, measured in _word_widths_in(par):
            if measured and wd.strip() and w > usable * 1.005:
                issues.append(Issue(
                    s_idx, "ERROR", "broken_word",
                    f"'{wd.strip()[:30]}' is {w:.2f}\" wide but its box only fits {usable:.2f}\": PowerPoint will "
                    f"split the word across lines. Widen the box or reduce the size.",
                    shape=sp.name))
                return

def _estimate_text_height_emu(tf, box_w_emu: int) -> int:
    total = 0
    usable_w = max(box_w_emu - int(0.04 * 914400), int(0.25 * 914400))
    for par in tf.paragraphs:
        size_pt = 12.0
        for r in par.runs:
            if r.font.size:
                size_pt = r.font.size.pt
                break
        else:
            if par.font.size:
                size_pt = par.font.size.pt

        line_mult = 1.25
        pPr = par._p.find(qn("a:pPr"))
        if pPr is not None:
            lnSpc = pPr.find(qn("a:lnSpc"))
            if lnSpc is not None:
                pct = lnSpc.find(qn("a:spcPct"))
                if pct is not None and pct.get("val"):
                    try:
                        line_mult = max(1.0, int(pct.get("val")) / 100000.0)
                    except ValueError:
                        pass

        if pPr is not None:  # paragraph space before/after (spcPts is in 1/100 pt)
            for tag in ("a:spcBef", "a:spcAft"):
                sp_el = pPr.find(qn(tag))
                pts = sp_el.find(qn("a:spcPts")) if sp_el is not None else None
                if pts is not None and pts.get("val"):
                    try:
                        total += int(int(pts.get("val")) / 100 * 12700)
                    except ValueError:
                        pass

        txt = par.text or ""
        line_h = int(size_pt * line_mult * 12700)
        if not txt.strip():
            total += int(line_h * 0.5)
            continue

        ww = _word_widths_in(par)
        if ww and all(m for _, _, m in ww):
            usable_in = usable_w / 914400
            lines, cur = 1, 0.0
            for wd, w, _ in ww:
                if wd.isspace():
                    cur += w
                    continue
                if cur > 0 and cur + w > usable_in * 1.01:
                    lines += 1
                    cur = w
                else:
                    cur += w
            total += lines * line_h
            continue
        w_units = 0.0
        for ch in txt:
            if "\u4e00" <= ch <= "\u9fff":
                w_units += 1.0
            elif ch in "\u200e\u200f" or "\u2066" <= ch <= "\u2069" or "\u064b" <= ch <= "\u0652":
                continue                                     # direction marks and vowel signs take no width
            elif "\u0600" <= ch <= "\u06ff":
                w_units += 0.4
            else:
                w_units += 0.55
        est_w = int(w_units * size_pt * 12700)
        lines = max(1, math.ceil(est_w / usable_w))
        total += lines * line_h
    return total


def _ink_box(sp, bb):
    """Estimated box of the visible text (not the frame): honours insets, anchor and the longest line."""
    tf = sp.text_frame
    l, t, r, b = bb
    bodyPr = tf._txBody.find(qn("a:bodyPr"))
    def ins(attr, default):
        v = bodyPr.get(attr) if bodyPr is not None else None
        return int(v) if v is not None else default
    li, ri, ti, bi = ins("lIns", 91440), ins("rIns", 91440), ins("tIns", 45720), ins("bIns", 45720)
    inner_w = max(r - l - li - ri, 1)
    est_h = _estimate_text_height_emu(tf, inner_w + int(0.04 * 914400))
    anchor = bodyPr.get("anchor") if bodyPr is not None else None
    if anchor == "ctr":
        cy = (t + ti + b - bi) // 2
        it, ib = cy - est_h // 2, cy + est_h // 2
    elif anchor == "b":
        it, ib = b - bi - est_h, b - bi
    else:
        it, ib = t + ti, t + ti + est_h
    widest = 0.0
    for par in tf.paragraphs:
        ww = _word_widths_in(par)
        widest = max(widest, sum(w for _, w, _ in ww))
    ink_w = min(int(widest * 914400), inner_w)
    algn = None
    if tf.paragraphs:
        pPr = tf.paragraphs[0]._p.find(qn("a:pPr"))
        algn = pPr.get("algn") if pPr is not None else None
    if algn == "ctr":
        il = l + li + (inner_w - ink_w) // 2
    elif algn == "r":
        il = r - ri - ink_w
    else:
        il = l + li
    return il, it, il + ink_w, ib


def _display_ink(sp, bb):
    """The box of the letters themselves for one line of very large type (60 pt or more): its frame holds much air below the line,
    but a comma or the foot of a "$" may still run into the words under it. None for any other text."""
    pars = [p for p in sp.text_frame.paragraphs if p.text.strip()]
    if bb is None or len(pars) != 1 or not pars[0].runs or abs(getattr(sp, "rotation", 0.0) or 0.0) > 1:
        return None
    text = "".join(r.text for r in pars[0].runs)
    name, bold, size = _run_font(pars[0].runs[0], pars[0])
    if size < 60 or len({r.font.size for r in pars[0].runs}) > 1 or ARABIC_RE.search(text):
        return None
    f = _pil_font(name, bold, 100)
    bodyPr = sp.text_frame._txBody.find(qn("a:bodyPr"))
    ins = lambda a, v: int(bodyPr.get(a)) if bodyPr is not None and bodyPr.get(a) is not None else v
    l, t, r, b = bb
    room = r - l - ins("lIns", 91440) - ins("rIns", 91440)
    em = size / 72 * 914400
    if f is None or f.getlength(text) / 400 * em > room * 1.02:
        return None
    x0, y0, x1, y1 = f.getbbox(text, anchor="ls")
    il, _, ir, _ = _ink_box(sp, bb)
    p = pars[0].line_spacing if isinstance(pars[0].line_spacing, float) else 1.0
    base = (0.96 * p if p < 1 else 1.0 + 1.2 * (p - 1)) * em      # one line is 1.2 times the type size, its letters stand at 1.0
    high = 1.2 * p * em
    anchor = bodyPr.get("anchor") if bodyPr is not None else None
    top = {"ctr": (t + ins("tIns", 45720) + b - ins("bIns", 45720) - high) / 2, "b": b - ins("bIns", 45720) - high}.get(anchor, t + ins("tIns", 45720))
    return il, int(top + base + y0 / 400 * em), ir, int(top + base + y1 / 400 * em)


def _check_picture_text_overlap(s_idx: int, shapes, text_shapes, sw: int, sh: int, issues: List[Issue]):
    """Flag foreground pictures/cutouts/diagrams that overlap and obscure text boxes.
    Allows full-bleed backdrop photos sitting behind text in z-order (pic_z < txt_z and large area)
    and ignores tiny inline icons (< 0.55 in)."""
    slide_area = max(sw * sh, 1)
    min_pic_emu = int(0.55 * 914400)
    z_index = {id(sp): i for i, sp in enumerate(shapes)}
    pics = []
    for sp in shapes:
        if sp.shape_type == 13:
            bb = _bbox(sp)
            if bb is None:
                continue
            pw, ph = bb[2] - bb[0], bb[3] - bb[1]
            if pw < min_pic_emu and ph < min_pic_emu:
                continue
            pics.append((sp, bb, pw * ph, z_index.get(id(sp), 0)))
    for sp_p, bp, p_area, pz in pics:
        is_backdrop = (p_area / slide_area) >= 0.30
        for sp_t, bt in text_shapes:
            if bt is None:
                continue
            tz = z_index.get(id(sp_t), 0)
            # Intentional photo-as-canvas backdrop sitting behind text is valid
            if is_backdrop and pz < tz:
                continue
            # Floating stat badges sit on their own opaque card above the picture by design
            if sp_t.name.startswith(("Badge_", "Screen_")) and pz < tz:
                continue
            ov = _overlap_area(bp, bt)
            if ov <= 0:
                continue
            t_area = max((bt[2] - bt[0]) * (bt[3] - bt[1]), 1)
            ratio = ov / t_area
            # Giant display headlines (>48pt) intentionally occluded by foreground cutout on covers are allowed
            max_pt = 0.0
            for par in sp_t.text_frame.paragraphs:
                for r in par.runs:
                    if r.font.size:
                        max_pt = max(max_pt, r.font.size.pt)
            if max_pt >= 48.0 and len(sp_t.text_frame.text.strip()) <= 24:
                continue
            if pz > tz and ratio > 0.15:
                issues.append(Issue(
                    s_idx, "ERROR", "picture_overlaps_text",
                    f"Foreground picture covers {ratio*100:.0f}% of text box.",
                    shape=f"{sp_p.name} -> {sp_t.name}",
                    details={"text": sp_t.text_frame.text.strip()[:45]},
                ))
            elif (not is_backdrop) and ratio > 0.25:
                issues.append(Issue(
                    s_idx, "WARNING", "picture_overlaps_text",
                    f"Picture overlaps {ratio*100:.0f}% of text box — verify text legibility in rendered PNG.",
                    shape=f"{sp_p.name} <-> {sp_t.name}",
                    details={"text": sp_t.text_frame.text.strip()[:45]},
                ))


def _check_text_crosses_rules(s_idx: int, text_shapes, shapes, issues: List[Issue]):
    """Warn when a hairline rule or straight connector runs through the visible text of a text box.

    Text-on-text checks miss this: a wrapped code line that grows into a divider below it looks broken in the
    render but is two separate shapes, one of them not text.
    """
    thin = int(0.04 * 914400)
    z_index = {id(sp): i for i, sp in enumerate(shapes)}
    rules = []
    filled_covers = []
    for sp in shapes:
        bb = _bbox(sp)
        if bb is None:
            continue
        w, h = bb[2] - bb[0], bb[3] - bb[1]
        if not (sp.has_text_frame and sp.text_frame.text.strip()):
            is_line = sp.shape_type == 9 or sp._element.tag.endswith("}cxnSp")
            if (h <= thin and w > int(0.25 * 914400)) or (w <= thin and h > int(0.25 * 914400)) or \
                    (is_line and (h <= thin or w <= thin)):
                rules.append((sp, bb, z_index.get(id(sp), 0)))
                continue
        # Track filled pills/bars/cards that can intentionally cover a background chart gridline
        if sp.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and w > thin and h > thin:
            spPr = sp._element.find(qn("p:spPr"))
            if spPr is not None and (spPr.find(qn("a:solidFill")) is not None or spPr.find(qn("a:gradFill")) is not None):
                filled_covers.append((bb, z_index.get(id(sp), 0)))
    if not rules:
        return
    for sp, bb in text_shapes:
        if bb is None or abs(getattr(sp, "rotation", 0.0) or 0.0) >= 1.0:
            continue
        if sp.shape_type not in (14, 17):   # filled badges/pills sit on lines on purpose and cover them
            continue
        tz = z_index.get(id(sp), 0)
        il, it, ir, ib = _ink_box(sp, bb)
        size_pt = 12.0
        for par in sp.text_frame.paragraphs:
            if par.runs and par.runs[0].font.size:
                size_pt = par.runs[0].font.size.pt
                break
        pad = int(size_pt * 12700 * 0.20)   # leading and descender room above and below the glyphs
        it2, ib2 = it + pad, ib - pad
        if ib2 <= it2:
            continue
        for rsp, rb, rz in rules:
            # Skip dotted chart gridlines that sit behind the text or behind an opaque pill/bar covering the rule
            if rz < tz:
                dash_el = rsp._element.find(".//" + qn("a:prstDash"))
                if dash_el is not None and dash_el.get("val") in ("dot", "sysDot"):
                    continue
                covered_by_pill = any(
                    rz < fz < tz and fb[0] <= il and fb[1] <= it and fb[2] >= ir and fb[3] >= ib
                    for fb, fz in filled_covers
                )
                if covered_by_pill:
                    continue
            horiz = (rb[3] - rb[1]) <= thin
            if horiz:
                cy = (rb[1] + rb[3]) // 2
                xo = min(ir, rb[2]) - max(il, rb[0])
                hit = it2 < cy < ib2 and xo > int(0.1 * 914400)
            else:
                cx = (rb[0] + rb[2]) // 2
                yo = min(ib2, rb[3]) - max(it2, rb[1])
                hit = il + pad < cx < ir - pad and yo > int(0.05 * 914400)
            if hit:
                issues.append(Issue(
                    s_idx, "WARNING", "text_crosses_rule",
                    "A rule/connector runs through this text (wrapped or grown text reaching a divider?).",
                    shape=f"{sp.name} <-> {rsp.name}",
                    details={"text": sp.text_frame.text.strip()[:50]}))
                break


def _check_ooxml_package(pptx_path: str, issues: List[Issue]):
    try:
        zf = zipfile.ZipFile(pptx_path, "r")
    except Exception as e:
        issues.append(Issue(0, "ERROR", "zip_corrupt", f"Cannot open PPTX archive: {e}"))
        return

    with zf:
        bad = zf.testzip()
        if bad is not None:
            issues.append(Issue(0, "ERROR", "zip_corrupt", f"Corrupted ZIP entry: {bad}"))
            return

        slide_entries = sorted(
            [n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)],
            key=lambda s: int(re.search(r"(\d+)", s).group(1)),
        )
        for name in slide_entries:
            s_num = int(re.search(r"(\d+)", name).group(1))
            try:
                root = etree.fromstring(zf.read(name))
            except Exception as e:
                issues.append(Issue(s_num, "ERROR", "xml_malformed", f"Malformed XML in {name}: {e}"))
                continue

            for sc in root.findall(".//" + qn("a:schemeClr")):
                val = sc.get("val", "")
                if val not in VALID_SCHEME_COLORS:
                    issues.append(Issue(
                        s_num, "ERROR", "ooxml_scheme_color",
                        f"Invalid a:schemeClr val='{val}' (use a:srgbClr for hex colors).",
                    ))

            for spPr in root.findall(".//" + qn("p:spPr")):
                ranks = [SPPR_ORDER[ch.tag] for ch in spPr if ch.tag in SPPR_ORDER]
                if ranks != sorted(ranks):
                    issues.append(Issue(
                        s_num, "ERROR", "ooxml_sppr_order",
                        "Invalid <p:spPr> child ordering (must be xfrm -> geom -> fill -> ln -> effectLst).",
                    ))

            for eff in root.findall(".//" + qn("a:effectLst")):
                ranks = [EFFECT_ORDER[ch.tag] for ch in eff if ch.tag in EFFECT_ORDER]
                if ranks != sorted(ranks):
                    tags = [etree.QName(ch.tag).localname for ch in eff]
                    issues.append(Issue(
                        s_num, "ERROR", "ooxml_effect_order",
                        f"Invalid <a:effectLst> order {tags} (glow must come before outerShdw).",
                    ))

            for rPr in root.findall(".//" + qn("a:rPr")):
                ranks = [RPR_ORDER[ch.tag] for ch in rPr if ch.tag in RPR_ORDER]
                if ranks != sorted(ranks):
                    issues.append(Issue(
                        s_num, "ERROR", "ooxml_rpr_order",
                        "Invalid <a:rPr> child ordering (solidFill -> highlight -> latin -> ea -> cs).",
                    ))


@dataclass
class PlanRow:
    slide: int
    mechanic: str
    text_led_reason: str = ""
    reuse_reason: str = ""


# storyline tables (references/deck-recipes.md) name a job, a recipe or a shape instead of a mechanic ID
SHAPE_IDS = {n: f"SL-{i:02d}" for i, n in enumerate(
    "winding_road staircase spine_list numeral_rows fan_steps orbit_hub honeycomb ring_cycle layer_stack "
    "half_dome venn_chain petal_quad bubble_cluster stat_columns tube_bars gauge harvey_row balance heat_matrix "
    "target_rings photo_or_art kpi_strip donut cutout_hero cutout_callouts cutout_row cutout_cards scene "
    "object_split person_hub team_cards risk_map dumbbell build_up branch_flow risk_rows".split(), 1)}
RECIPE_IDS = {"cover": "CV-01", "numbers": "RC-02", "share": "RC-03", "process": "RC-04",
              "today_vs_target": "RC-05", "growth": "RC-06", "timeline": "RC-07", "risks": "RC-08",
              "product": "RC-09", "ask": "RC-10", "object": "RC-09", "compare": "RC-05", "structure": "RC-11",
              "people": "RC-12", "around": "RC-13", "payback": "RC-14", "route": "RC-15",
              "bridge": "RC-16", "pictogram": "RC-17", "photo": "RC-18", "equation": "RC-19", "scale": "RC-20", "table": "RC-21",
              "anatomy": "LE-01", "system": "LE-02", "pipeline": "LE-03", "narrowing": "LE-04", "flows": "LE-05",
              "states": "LE-06", "tree": "LE-07", "code": "LE-08"}


def _job_to_id(cell: str) -> Optional[str]:
    words = re.findall(r"[a-z_]+", cell.lower())
    for w in words:                      # a named shape is the most specific
        if w in SHAPE_IDS:
            return SHAPE_IDS[w]
    for w in words:
        if w in RECIPE_IDS:
            return RECIPE_IDS[w]
    return "own:" + words[0] if words else None               # a hand-built form, in the author's own words


def _plan_rows(txt: str):
    """Yield slide plans from the table with a Mechanic column.

    Only the table whose header has a 'Mechanic' column is read, and only that column, so a content map or a
    note that mentions an ID twice cannot raise a false duplicate. Plans without such a table fall back to the
    first ID on each table row that starts with a slide number.
    """
    mech_re = re.compile(r"\b([A-Z]{2,3}-\d{2})\b")
    lines = txt.splitlines()

    def cells(line):
        return [c.strip() for c in line.strip().strip("|").split("|")]

    found_table = False
    i = 0
    while i < len(lines):
        line = lines[i]
        if line.strip().startswith("|") and i + 1 < len(lines) and re.match(r"^\s*\|?\s*:?-{2,}", lines[i + 1]):
            hdr = [c.lower() for c in cells(line)]
            mcol = next((k for k, c in enumerate(hdr) if "mechanic" in c), None)
            jcol = None if mcol is not None else next((k for k, c in enumerate(hdr)
                                                         if any(t in c for t in ("job", "recipe", "shape"))), None)
            scol = next((k for k, c in enumerate(hdr) if c in ("slide", "#", "no", "no.", "n")), 0)
            text_col = hdr.index("text-led reason") if "text-led reason" in hdr else None
            reuse_col = hdr.index("reuse reason") if "reuse reason" in hdr else None
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|"):
                if mcol is None and jcol is not None:
                    row = cells(lines[i])
                    m_slide = re.search(r"\d{1,2}", row[scol]) if scol < len(row) else None
                    mid = _job_to_id(row[jcol]) if jcol < len(row) else None
                    if m_slide and mid:
                        yield PlanRow(int(m_slide.group(0)), mid, "", "")
                elif mcol is not None:
                    row = cells(lines[i])
                    m_slide = re.search(r"\d{1,2}", row[scol]) if scol < len(row) else None
                    ids = mech_re.findall(row[mcol]) if mcol < len(row) else []
                    if not ids and mcol < len(row) and _job_to_id(row[mcol]):      # a recipe or shape name instead of an ID
                        ids = [_job_to_id(row[mcol])]
                    if m_slide and ids:
                        text_reason = row[text_col] if text_col is not None and text_col < len(row) else ""
                        reuse_reason = row[reuse_col] if reuse_col is not None and reuse_col < len(row) else ""
                        yield PlanRow(int(m_slide.group(0)), ids[0], text_reason, reuse_reason)
                i += 1
            if mcol is not None or jcol is not None:
                found_table = True
            continue
        i += 1
    if not found_table:
        for line in lines:
            m_slide = re.match(r"^\s*\|\s*0?(\d{1,2})\s*\|", line)
            ids = mech_re.findall(line)
            if m_slide and ids:
                yield PlanRow(int(m_slide.group(1)), ids[0])


def _has_reason(value: str) -> bool:
    return len(re.findall(r"\w+", value)) >= 2 and value.lower() not in {"not applicable", "n/a"}


def _check_plan_repetition(rows: dict[int, PlanRow], issues: List[Issue]):
    refs_dir = Path(__file__).resolve().parent.parent / "references"
    catalog = next(
        (refs_dir / name for name in ("exhibits-and-tables.md", "layout-matrix.md", "infographic-catalog.md")
         if (refs_dir / name).exists()),
        refs_dir / "exhibits-and-tables.md",
    )
    known = set(re.findall(r"`([A-Z]{2,3}-\d{2})`", catalog.read_text(encoding="utf-8")))
    prev_slide, prev_mid = None, None
    for slide, row in sorted(rows.items()):
        mid = row.mechanic
        if mid not in known and not mid.startswith(("RC-", "LE-", "SL-", "CV-", "own:")):
            issues.append(Issue(slide, "INFO", "unknown_mechanic_id",
                                f"Mechanic '{mid}' is absent from {catalog.name}. Describe any custom mechanic in the plan."))
        # Flag consecutive slides repeating the exact same mechanic unless justified; allow non-adjacent cohesive rhythm
        if prev_mid == mid and prev_slide == slide - 1 and not _has_reason(row.reuse_reason):
            issues.append(Issue(slide, "ERROR", "duplicate_mechanic_id",
                                f"Consecutive slides {prev_slide} and {slide} repeat mechanic '{mid}'. Vary rhythm or explain reuse."))
        prev_slide, prev_mid = slide, mid


def _check_hollow_cards(s_idx: int, shapes, sw: int, sh: int, issues: List[Issue]):
    """Detect tall/medium container cards whose bottom >= 46% is completely hollow empty void."""
    # Identify candidate card containers (not full-slide background, not tiny badges, not pictures/tables)
    containers = []
    content_items = []
    for sp in shapes:
        bb = _bbox(sp)
        if bb is None:
            continue
        w_in = (bb[2] - bb[0]) / 914400.0
        h_in = (bb[3] - bb[1]) / 914400.0
        is_full_bg = (w_in >= (sw / 914400.0) * 0.90 and h_in >= (sh / 914400.0) * 0.85)
        if is_full_bg or sp.name.startswith(("Background_", "Decor_")):
            continue
        is_text = sp.has_text_frame and bool(sp.text_frame.text.strip())
        if is_text:
            est_h = _estimate_text_height_emu(sp.text_frame, bb[2] - bb[0])
            # Effective bottom of rendered text inside its textbox
            eff_bottom = min(bb[3], bb[1] + max(est_h, int(0.22 * 914400)))
            content_items.append((sp, (bb[0], bb[1], bb[2], eff_bottom), "text"))
        elif sp.shape_type == 13 or sp.has_table or sp.has_chart:
            content_items.append((sp, bb, "visual"))
        else:
            # Non-text vector shape: could be a card container OR an inner graphic element (bar, badge, ring, folder layer)
            if w_in >= 2.0 and h_in >= 2.4 and w_in <= 7.0:
                containers.append((sp, bb, w_in, h_in))
            else:
                content_items.append((sp, bb, "graphic"))

    for c_sp, cbb, w_in, h_in in containers:
        cl, ct, cr, cb = cbb
        # Find all content items whose center sits inside this container
        inside_bottoms = []
        has_text_inside = False
        for item_sp, ibb, kind in content_items:
            if item_sp is c_sp:
                continue
            icx = (ibb[0] + ibb[2]) / 2.0
            icy = (ibb[1] + ibb[3]) / 2.0
            # Also count breakout visuals touching the bottom half of the card!
            if cl - int(0.35 * 914400) <= icx <= cr + int(0.35 * 914400) and ct <= icy <= cb + int(0.35 * 914400):
                # Require meaningful horizontal overlap with this card
                if min(cr, ibb[2]) - max(cl, ibb[0]) > int(0.30 * 914400):
                    inside_bottoms.append(min(cb, ibb[3]))
                    if kind == "text":
                        has_text_inside = True
        if not has_text_inside or not inside_bottoms:
            continue
        max_bot = max(inside_bottoms)
        empty_bottom_ratio = (cb - max_bot) / max(cb - ct, 1)
        # Allow intentional luxury negative space in editorial cards with bold display KPIs (>= 26pt)
        has_display_kpi = any(
            any((r.font.size and r.font.size.pt >= 26.0) for par in item_sp.text_frame.paragraphs for r in par.runs)
            for item_sp, ibb, kind in content_items
            if kind == "text" and cl <= (ibb[0] + ibb[2]) / 2.0 <= cr and ct <= (ibb[1] + ibb[3]) / 2.0 <= cb
        )
        if empty_bottom_ratio >= 0.72 and not has_display_kpi:
            issues.append(Issue(
                s_idx, "WARNING", "hollow_card",
                f"Card ({w_in:.1f}\"x{h_in:.1f}\") is {empty_bottom_ratio*100:.0f}% empty at the bottom — tighten card height or add a visual anchor.",
                shape=getattr(c_sp, "name", "Card"),
            ))


def _check_dead_whitespace(s_idx: int, shapes, sw: int, sh: int, issues: List[Issue], cover: bool = True):
    """Check slide content area coverage (20x20 grid); skip the cover (slide 1 when it is one)."""
    if s_idx == 1 and cover:
        return
    margin_x = int(0.60 * 914400)
    top_y = int(1.30 * 914400)
    bot_y = int(7.05 * 914400)
    grid = 20
    cw = max((sw - 2 * margin_x) // grid, 1)
    ch = max((bot_y - top_y) // grid, 1)
    covered = [[False] * grid for _ in range(grid)]

    for sp in shapes:
        bb = _bbox(sp)
        if bb is None:
            continue
        w_in = (bb[2] - bb[0]) / 914400.0
        h_in = (bb[3] - bb[1]) / 914400.0
        # Skip full-slide background fills
        if w_in >= (sw / 914400.0) * 0.90 and h_in >= (sh / 914400.0) * 0.85:
            continue
        l, t, r, b = max(bb[0], margin_x), max(bb[1], top_y), min(bb[2], sw - margin_x), min(bb[3], bot_y)
        if l >= r or t >= b:
            continue
        c0 = max(0, (l - margin_x) // cw)
        c1 = min(grid, math.ceil((r - margin_x) / cw))
        r0 = max(0, (t - top_y) // ch)
        r1 = min(grid, math.ceil((b - top_y) / ch))
        for rr in range(r0, r1):
            for cc in range(c0, c1):
                covered[rr][cc] = True

    filled = sum(sum(row) for row in covered) / (grid * grid)
    empty = 1.0 - filled
    # Allow clean editorial/Swiss breathing room (up to 74% open canvas); flag only severely bare slides
    if empty > 0.75:
        issues.append(Issue(
            s_idx, "WARNING", "dead_whitespace",
            f"Content zone is {empty*100:.0f}% empty — strengthen hero visual scale or display typography.",
        ))


def _check_ai_slop(prs, issues: List[Issue], cover: bool = True):
    """Objective craft hygiene only (emoji-as-icon, default AI display fonts).
    Taste-policing bans (glows, directional corner notches, editorial italic accents, clean split covers)
    were removed in v4 so QA protects engineering without fighting Behance/editorial craft."""
    ai_font_hits = {}
    for s_idx, slide in enumerate(prs.slides, 1):
        for sp in slide.shapes:
            name = getattr(sp, "name", "Shape")
            if not sp.has_text_frame:
                continue
            txt = sp.text_frame.text.strip()
            if not txt:
                continue
            if EMOJI_RE.search(txt):
                issues.append(Issue(s_idx, "WARNING", "emoji_icon", f"Emoji used as an icon: {txt[:30]!r}",
                                    shape=name))
            for par in sp.text_frame.paragraphs:
                runs = [r for r in par.runs if (r.text or "").strip()]
                if not runs:
                    continue
                sizes = [r.font.size.pt for r in runs if r.font.size]
                big = bool(sizes) and max(sizes) >= 22
                if big:
                    for r in runs:
                        rPr = r._r.find(qn("a:rPr"))
                        lat = rPr.find(qn("a:latin")) if rPr is not None else None
                        face = ((lat.get("typeface") if lat is not None else "") or "").lower()
                        if face in AI_DEFAULT_DISPLAY:
                            ai_font_hits.setdefault(face, s_idx)
    for f, s_idx in ai_font_hits.items():
        issues.append(Issue(s_idx, "WARNING", "generic_display_font",
                            f"Display font '{f}' is overused; prefer pick_fonts() (Effra, Söhne, Graphik, "
                            f"Inter Tight, Manrope, IBM Plex Sans...) unless the client brand mandates it."))


def _has_pictorial_anchor(shapes) -> bool:
    """Return True if the slide contains at least one recognizable pictorial or structured data visual:
    picture/icon/SVG/cutout, native chart/table, rich custom vector diagram, or multi-bar/table
    native exhibits built by designed_table(), gantt_pills(), threshold_bars(), or stadium_bars().
    Plain card rectangles (1-4 cards), chamfers, and straight divider lines do NOT count."""
    data_bars = 0
    structured_bands = 0
    for sp in shapes:
        if sp.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.LINKED_PICTURE) or sp.has_chart or sp.has_table:
            return True
        if getattr(sp, "name", "").startswith(("DesignedTable_", "Infographic_")):
            return True
        if sp.shape_type == MSO_SHAPE_TYPE.GROUP and _has_pictorial_anchor(sp.shapes):
            return True
        try:
            spPr = sp._element.find(qn("p:spPr"))
            cust = spPr.find(qn("a:custGeom")) if spPr is not None else None
            if cust is not None:
                pts = cust.findall(".//" + qn("a:pt"))
                # Plain cards/chamfers have 4-8 points; notched_card has ~28-36 pts on a single corner.
                # Rich custom diagrams (rings, arcs, curves, waves) or layered multi-point non-card paths:
                if len(pts) >= 40:
                    return True
            if sp.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and spPr is not None:
                has_fill = (spPr.find(qn("a:solidFill")) is not None or spPr.find(qn("a:gradFill")) is not None)
                bb = _bbox(sp)
                if has_fill and bb is not None:
                    w_in = (bb[2] - bb[0]) / 914400.0
                    h_in = (bb[3] - bb[1]) / 914400.0
                    # Ignore full-slide background fills and tiny hairlines
                    if w_in >= 11.5 and h_in >= 6.2:
                        continue
                    if w_in < 0.08 or h_in < 0.08:
                        continue
                    # Data bars, Gantt pills, progress tracks, stadium columns
                    if (h_in <= 0.65 and w_in / max(h_in, 0.01) >= 2.8) or (w_in <= 0.90 and h_in / max(w_in, 0.01) >= 2.2):
                        data_bars += 1
                    # Multi-row designed_table() bands / pills / matrix tiles
                    if h_in <= 0.95 and w_in >= 0.70:
                        structured_bands += 1
        except Exception:
            pass
    return data_bars >= 3 or structured_bands >= 6


def _check_visual_descriptions(slide: int, shapes, issues: List[Issue]):
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            _check_visual_descriptions(slide, shape.shapes, issues)
        if shape.shape_type not in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.LINKED_PICTURE) and not shape.has_chart:
            continue
        props = shape._element.find("*/" + qn("p:cNvPr"))
        if props is not None:
            description = props.get("descr", "").strip()
            # python-pptx inserts the source filename as the default picture description.
            if description and not re.fullmatch(r"[^\r\n]+\.(?:png|jpe?g|gif|bmp|svg|webp|tiff?|wmf|emf)", description, re.I):
                continue
            if any(node.tag == "{http://schemas.microsoft.com/office/drawing/2017/decorative}decorative"
                   and node.get("val") in {"1", "true"} for node in props.iter()):
                continue
        issues.append(Issue(slide, "ERROR", "missing_visual_description",
                            "Add a purpose-specific description or mark the graphic decorative.", shape=shape.name))



def _iter_shapes(shapes):
    for sp in shapes:
        if sp.shape_type == 6:                     # group
            yield from _iter_shapes(sp.shapes)
        else:
            yield sp


def _check_reused_images(prs, issues: List[Issue], min_sq_in: float = 1.5):
    """The same picture (same image bytes) on two slides reads as a template filling space. Background
    textures (Background_grid, _glow, _dots ...; a Background_scene counts) and small pictures (icons, logos) are exempt."""
    import hashlib
    seen = {}
    for s_idx, slide in enumerate(prs.slides, 1):
        for sp in _iter_shapes(slide.shapes):
            if sp.shape_type != 13 or re.match(r"Background_(grid|glow|dots|texture|noise|tint|band|spot|corner)", sp.name or ""):
                continue
            try:
                if (sp.width / 914400) * (sp.height / 914400) < min_sq_in:
                    continue
                key = hashlib.sha1(sp.image.blob).hexdigest()
            except Exception:
                continue
            first = seen.setdefault(key, s_idx)
            if first != s_idx:
                issues.append(Issue(
                    s_idx, "ERROR", "reused_image",
                    f"This picture is already used on slide {first}. Use a different photo, cutout or scene "
                    f"(web_photo.py, cutout.py find, or a chart instead), or drop it.", shape=sp.name))


_NUM_RE = re.compile(r"(?<![A-Za-z])(?:[$€£¥]|SAR|AED|USD|EUR|GBP|JOD)?\s?\d[\d,.]*\s?(?:%|x|k|K|m|M|bn|B|pt|pp|min|h|hrs|days|weeks|months|yrs|years|/\d+)?")


def _has_real_number(txt: str) -> bool:
    for m in _NUM_RE.finditer(txt):
        tok = m.group(0).strip()
        digits = re.sub(r"\D", "", tok)
        if not digits:
            continue
        bare = tok == digits
        if re.match(r"\s*:\d\d\b", txt[m.end():]):
            return True                             # a time of day: 00:40
        if bare and (len(digits) <= 2 or re.fullmatch(r"(19|20)\d\d", digits)):
            continue                                # step numbers "01", page numbers, a bare year
        return True
    return False


def _is_lesson(prs) -> bool:
    """Decks made with recipes.Deck(kind="lesson") teach; they sell nothing."""
    return (prs.core_properties.category or "").lower() == "lesson"


_FRAMEWORK_RE = re.compile(r"\b(governance|polic(y|ies)|framework|operating model|org(ani[sz]ation(al)?)? (chart|structure|design)|roles and responsibilities"
                           r"|decision rights|terms of reference|code of conduct|principles|charter)\b|حوكمة|سياسة|سياسات|الهيكل التنظيمي|الأدوار|مبادئ|إطار عمل", re.I)


def _is_framework(prs) -> bool:
    """Decks about how something is organised or decided: recipes.Deck(kind="framework"), or a cover that says so."""
    if (prs.core_properties.category or "").lower() == "framework":
        return True
    first = " ".join(sp.text_frame.text for sp in _iter_shapes(prs.slides[0].shapes) if sp.has_text_frame) if len(prs.slides) else ""
    return bool(_FRAMEWORK_RE.search(first))


def _check_only_rectangles(s_idx: int, slide, sw: int, sh: int, issues: List[Issue]):
    """The rectangles test: four or more boxes of one size in a row or column, holding nothing but words, and nothing else on
    the slide that shows how the parts relate. Take the words away and every such slide looks the same."""
    tops = [sp for sp in slide.shapes if _bbox(sp) and not sp.name.startswith(("Background_", "Decor_"))]
    if any(sp.has_chart or sp.has_table or sp.shape_type == 6 and sp.width * sp.height > sw * sh * 0.006
           or sp.shape_type == 13 and sp.width * sp.height > sw * sh * 0.01 for sp in tops):
        return
    boxes, others = [], 0
    for sp in tops:
        geom = sp._element.spPr.find(qn("a:prstGeom")) if hasattr(sp._element, "spPr") else None
        filled = sp.shape_type != 17 and hasattr(sp, "fill") and sp.fill.type is not None and int(sp.fill.type) != 5
        w, hgt = sp.width / 914400, sp.height / 914400
        if geom is not None and geom.get("prst") in ("rect", "roundRect") and filled and w >= 0.9 and hgt >= 0.45 and w * hgt < 40:
            boxes.append(sp)
        elif sp.shape_type != 17 and not (sp.has_text_frame and sp.text_frame.text.strip()) and w * hgt > 0.3 and w > 0.1 and hgt > 0.1:
            others += 1                                     # a curve, an arrow, a scaled bar: something that is not a box
    big = [sp for sp in tops if sp.has_text_frame and any(r.font.size and r.font.size.pt >= 24 and len(re.findall(r"\d", r.text)) >= 2
                                                          for p in sp.text_frame.paragraphs for r in p.runs)]
    if len(big) >= 3:                                       # figures set large are content, not decoration
        return
    least = 0.25 if others else 0.08                        # beside another drawing, only a wall of boxes counts
    for size, line in (("width", "left"), ("height", "top")):
        for a in boxes:
            same = [b for b in boxes if abs(b.width - a.width) <= a.width * 0.03 and abs(b.height - a.height) <= a.height * 0.03
                    and abs(getattr(b, line) - getattr(a, line)) <= 0.04 * 914400]
            if len(same) >= 4 and sum(b.width * b.height for b in same) >= sw * sh * least:
                issues.append(Issue(s_idx, "WARNING", "only_rectangles",
                                    f"{len(same)} boxes of the same size in a {'column' if line == 'left' else 'row'} are the whole picture. Without the words nothing "
                                    "shows how the parts relate: make the important one clearly larger and draw the relation (rc.operating_model, "
                                    "rc.handovers, le.tree, an arrow, a scale)."))
                return


def _check_table_cells(s_idx: int, shapes, issues: List[Issue]):
    """Short cells that wrap, and rows that need more height than they were given: PowerPoint stretches the table then."""
    for sp in shapes:
        if not getattr(sp, "has_table", False) or not sp.has_table:
            continue
        tb = sp.table
        for i, row in enumerate(tb.rows):
            need = 0.0
            for j, tc in enumerate(row.cells):
                if tc.is_merge_origin or tc.is_spanned or not tc.text_frame.text.strip():
                    continue
                room = (tb.columns[j].width - tc.margin_left - tc.margin_right) / 914400
                tall = 0.0
                for par in tc.text_frame.paragraphs:
                    ws = _word_widths_in(par)
                    pt = max([r.font.size.pt for r in par.runs if r.font.size] or [18])
                    lines, cur = 1, 0.0
                    for wd, w, _m in ws:
                        if cur and wd.strip() and cur + w > room * 1.01:
                            lines, cur = lines + 1, 0.0
                        cur += w
                    tall += lines * pt / 72 * 1.17
                    txt = par.text.strip() if hasattr(par, "text") else ""
                    if lines > 1 and ws and all(m for *_, m in ws) and len(txt) <= 14 and re.search(r"\d", txt):
                        issues.append(Issue(s_idx, "WARNING", "table_cell_wrap",
                                            f"'{txt}' breaks onto {lines} lines in row {i + 1}, column {j + 1}. Widen the column or use a smaller size.", shape=sp.name))
                need = max(need, tall + (tc.margin_top + tc.margin_bottom) / 914400)
            if need > row.height / 914400 * 1.12 + 0.03:
                issues.append(Issue(s_idx, "WARNING", "table_row_stretch",
                                    f"Row {i + 1} needs {need:.2f}\" but is {row.height / 914400:.2f}\" high: the table grows and pushes past what is below it.", shape=sp.name))


def _check_number_density(prs, issues: List[Issue], cover: bool = True):
    """Business cases argue with numbers; rules, roles and structures do not have to. Content slides (not the cover or the last slide) without a single
    figure are flagged; a deck where fewer than half the content slides carry one is an ERROR: get the
    figures from the user, or research public benchmarks and cite them (SKILL.md Step 0b)."""
    n = len(prs.slides)
    if n < 4:
        return
    content = range(2 if cover else 1, n)          # skip the cover and the closing slide
    bare = []
    for s_idx in content:
        slide = prs.slides[s_idx - 1]
        txt = " ".join(sp.text_frame.text for sp in _iter_shapes(slide.shapes)
                       if sp.has_text_frame and sp.top is not None and sp.top < prs.slide_height * 0.92)
        tables = " ".join(c.text for sp in _iter_shapes(slide.shapes) if getattr(sp, "has_table", False)
                          for r in sp.table.rows for c in r.cells)
        if not _has_real_number(txt + " " + tables):
            bare.append(s_idx)
    total = len(list(content))
    if _is_lesson(prs) or _is_framework(prs):       # a mechanism, a rule or a structure is its own evidence
        return
    if total and len(bare) * 2 > total:
        issues.append(Issue(bare[0], "ERROR", "no_numbers",
                            f"{len(bare)} of {total} content slides carry no figure ({bare}). Ask the user for the "
                            f"numbers, or research public benchmarks and cite them; never invent client figures."))
    else:
        for b in bare:
            issues.append(Issue(b, "WARNING", "no_numbers", "No figure on this slide. If its claim can be measured, add the number that proves it; if it is about roles, rules or order, leave it as it is and never invent one."))


def _slide_title(slide, sh):
    best, best_pt = None, 0
    for sp in _iter_shapes(slide.shapes):
        if not sp.has_text_frame or sp.top is None or sp.top > sh * 0.3 or not sp.text_frame.text.strip():
            continue
        if sum(c.isalpha() for c in sp.text_frame.text) < 6:      # a display figure, not the title
            continue
        pts = [r.font.size.pt for p in sp.text_frame.paragraphs for r in p.runs if r.font.size]
        if pts and max(pts) > best_pt:
            best, best_pt = sp.text_frame.text.strip(), max(pts)
    if best and best_pt >= 20:                                     # the marked second line lives in its own box
        best = " ".join([best] + [sp.text_frame.text.strip() for sp in slide.shapes if sp.name == "Title_marker"])
    return best if best_pt >= 20 else None


_MONEY_RE = re.compile(r"([$€£¥]\s?\d|\d\s?(k|m|bn)?\s?(USD|EUR|GBP|SAR|AED|JOD|dollars|euros|pounds|dinars)\b|\b(USD|EUR|GBP|SAR|AED|JOD)\s?\d|budget|cost"
                       r"|دولار|دينار|ريال|درهم|يورو|جنيه|ميزانية)", re.I)
_DATE_RE = re.compile(r"\b(Q[1-4]|H[12]|20[2-4]\d|January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec|week \d+|month \d+)\b", re.I)


def _check_storyline(prs, issues: List[Issue], cover: bool = True):
    """Takeaway titles (not questions) and a business case: a deck of 6+ slides should name money and dates."""
    sh = prs.slide_height
    for s_idx, slide in enumerate(prs.slides, 1):
        if cover and s_idx == 1:
            continue
        t = _slide_title(slide, sh)
        if t and t.rstrip().endswith("?"):
            issues.append(Issue(s_idx, "WARNING", "question_title",
                                f"Title is a question ('{t[:50]}'). State the answer as a takeaway sentence."))
    if len(prs.slides) >= 6 and not _is_lesson(prs) and not _is_framework(prs):
        allt = " ".join(sp.text_frame.text for sl_ in prs.slides for sp in _iter_shapes(sl_.shapes) if sp.has_text_frame)
        allt += " " + " ".join(c.text for sl_ in prs.slides for sp in _iter_shapes(sl_.shapes)
                               if getattr(sp, "has_table", False) for r in sp.table.rows for c in r.cells)
        missing = [k for k, rx in (("money", _MONEY_RE), ("dates", _DATE_RE)) if not rx.search(allt)]
        if missing:
            issues.append(Issue(len(prs.slides), "WARNING", "no_business_case",
                                f"The deck names no {' and no '.join(missing)}. A proposal or plan needs the ask: "
                                f"budget with currency, dates, success targets (references/deck-recipes.md)."))


_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _theme_hex(prs) -> dict:
    for rel in prs.slide_masters[0].part.rels.values():
        if rel.reltype.endswith("/theme"):
            from lxml import etree
            root = etree.fromstring(rel.target_part.blob)
            out = {}
            for el in root.iter(_A + "clrScheme"):
                for slot in el:
                    c = slot[0]
                    out[slot.tag.replace(_A, "")] = c.get("val") if c.tag.endswith("srgbClr") else c.get("lastClr")
            out.update(tx1=out.get("dk1"), bg1=out.get("lt1"), tx2=out.get("dk2"), bg2=out.get("lt2"))
            return out
    return {}


def _check_repeated_banner(prs, issues: List[Issue]):
    """The same filled bar with a sentence in it at the same place on most slides: readers stop seeing it."""
    seen: dict = {}
    n = len(prs.slides)
    for i, slide in enumerate(prs.slides, 1):
        shapes = list(_iter_shapes(slide.shapes))
        words = [sp for sp in shapes if sp.has_text_frame and len(sp.text_frame.text.strip()) > 30]
        for sp in shapes:
            if sp.shape_type != 1 or None in (sp.left, sp.top, sp.width, sp.height):
                continue
            x, y, w, hgt = (v / 914400 for v in (sp.left, sp.top, sp.width, sp.height))
            if w < 7 or not 0.4 <= hgt <= 1.4 or getattr(sp.fill, "type", None) != 1:
                continue
            if any(t.left < sp.left + sp.width and t.left + t.width > sp.left
                   and sp.top <= t.top + t.height / 2 <= sp.top + sp.height for t in words):
                seen.setdefault((round(x, 1), round(y, 1), round(w, 1)), set()).add(i)
    for slides in seen.values():
        if len(slides) >= 4 and len(slides) > 0.4 * n:
            issues.append(Issue(
                min(slides), "WARNING", "repeated_banner",
                f"The same message bar sits at the same place on {len(slides)} slides, so every slide looks alike. Keep it on "
                "one or two; put the message in the title elsewhere, or build the slides with the recipes."))


def _solid_rgb(fill, theme):
    """(r, g, b, alpha) of an a:solidFill element, with lumMod / lumOff applied; None when unknown."""
    import colorsys
    if fill is None or len(fill) == 0:
        return None
    c = fill[0]
    hx = c.get("val") if c.tag.endswith("srgbClr") else theme.get(c.get("val"))
    if not hx or len(hx) != 6:
        return None
    r, g, b = (int(hx[i:i + 2], 16) / 255 for i in (0, 2, 4))
    mod = {m.tag.replace(_A, ""): int(m.get("val", 100000)) / 100000 for m in c}
    if "lumMod" in mod or "lumOff" in mod:
        hh, l, sat = colorsys.rgb_to_hls(r, g, b)
        l = min(1, max(0, l * mod.get("lumMod", 1) + mod.get("lumOff", 0)))
        r, g, b = colorsys.hls_to_rgb(hh, l, sat)
    return r, g, b, mod.get("alpha", 1)


def _wcag(a, b) -> float:
    def lum(c):
        v = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in c[:3]]
        return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]
    hi, lo = sorted((lum(a), lum(b)), reverse=True)
    return (hi + 0.05) / (lo + 0.05)


def _check_filler_source(prs, issues: List[Issue]):
    """A source line that cites the deck itself ("Source: 4 proposed features") looks like evidence and is none."""
    rx = re.compile(r"^source:\s*(the\s+)?(\d+\s+)?(proposed|our|illustrative|preliminary|project team|internal estimate|this deck|[\w ]{0,24}\b(pilot|project) (proposal|plan|assumptions|targets)\b)", re.I)
    for i, slide in enumerate(prs.slides, 1):
        for sp in slide.shapes:
            if sp.has_text_frame and rx.match(sp.text_frame.text.strip()):
                issues.append(Issue(i, "WARNING", "filler_source",
                                    f"'{sp.text_frame.text.strip()[:50]}' cites no source. Name the study, dataset or "
                                    "document, or leave source= out and put the assumption in the notes.", shape=sp.name))


def _check_padding_number(prs, issues: List[Issue]):
    """"1 map", "2 walks", "1 tap" set as a headline figure: a count of the deck's own actions proves nothing."""
    rx = re.compile(r"^(one|two|three|four|[1-9])\s+(tap|click|map|walk|view|screen|option|step|phase|visit|workshop|meeting|"
                    r"report|plan|team|page|form|feature|stage|check|pilot|route|bus|ward|site|unit|branch|department|location|store|clinic|line)e?s?$", re.I)
    for i, slide in enumerate(prs.slides, 1):
        hits = [sp.text_frame.text.strip() for sp in slide.shapes if sp.has_text_frame and rx.match(sp.text_frame.text.strip())]
        if hits:
            huge = any(r.font.size and r.font.size.pt >= 60 for sp in slide.shapes if sp.has_text_frame and rx.match(sp.text_frame.text.strip())
                       for q in sp.text_frame.paragraphs for r in q.runs)
            issues.append(Issue(i, "ERROR" if huge else "WARNING", "padding_number",
                                f"{', '.join(hits[:4])}: a count of your own steps is not evidence. Use a result, a cost, a "
                                "duration or a share, or leave the figure out."))


def _check_scorecard(prs, issues: List[Issue]):
    """The table can be edited, the bars beside it are shapes: a figure changed later leaves its bar and its status behind."""
    import facts
    for i, slide in enumerate(prs.slides, 1):
        table = next((sp.table for sp in slide.shapes if getattr(sp, "has_table", False) and sp.has_table and "table_scorecard" in sp.name), None)
        if table is None:
            continue
        rows = [[c.text_frame.text.strip() for c in r.cells] for r in table.rows][1:]
        bars = {int(sp.name.rsplit("_", 1)[1]): sp._element.nvSpPr.cNvPr.get("descr") or "" for sp in slide.shapes if sp.name.startswith("Infographic_scorecard_bar_")}
        for k, cells in enumerate(rows, 1):
            if k in bars and any(facts.plain(p) not in [facts.plain(c) for c in cells]
                                 for p in re.split(r": (?=[^:]*$)", bars[k])[-1].split(" against ")):
                issues.append(Issue(i, "ERROR", "stale_bar", f"Row {k} of the scorecard now reads {' | '.join(c for c in cells if c)}, but its bar was drawn "
                                    f"for '{bars[k]}'. Build the slide again with the new figures."))
            if cells and cells[0] and table.rows[0].cells[0].text_frame.text and not facts.missing(cells[0]):
                line = cells if cells[-1][:1] in "✓✕–" else cells[::-1]                # Arabic tables run from the right
                real = facts.judge(line[1], line[2])
                if real in ("met", "missed") and line[-1][:1] == {"met": "✕", "missed": "✓"}[real]:
                    issues.append(Issue(i, "ERROR", "status_conflict", f"'{line[0]}': {line[2]} against {line[1]} is {real}, the slide says '{line[-1]}'."))


def _check_facts(prs, path: str, issues: List[Issue]):
    """The brief's own facts, one per line ("12 | 86%" for a slide, or just "86%"): each has to be in the deck, and a figure of the
    deck that no line holds is reported."""
    import facts
    seen = [facts.on_slide(s) for s in prs.slides]
    raw = [" ".join(sp.text_frame.text for sp in _iter_shapes(s.shapes) if sp.has_text_frame) + " "
           + " ".join(c.text_frame.text for sp in s.shapes if getattr(sp, "has_table", False) and sp.has_table for r in sp.table.rows for c in r.cells)
           for s in prs.slides]
    lines = [ln.strip() for ln in Path(path).read_text(encoding="utf-8").splitlines() if ln.strip() and not ln.startswith("#")]
    known = set()
    for ln in lines:
        m = re.match(r"(\d+)\s*\|\s*(.+)", ln)
        at, fact = (int(m.group(1)), m.group(2)) if m else (0, ln)
        known |= {facts.plain(q) for q in re.findall(r"\d[\d.,]*", fact)}
        where = seen[at - 1:at] if at else seen
        for part in [p for p in re.split(r"\s*\|\s*", fact) if facts.plain(p)]:
            if not any(facts.plain(part) in s for s in where):
                issues.append(Issue(at, "ERROR", "fact_missing", f"'{part[:70]}' from {os.path.basename(path)} is not on " + (f"slide {at}." if at else "any slide.")))
    for i, text in enumerate(raw, 1):
        odd = [q for q in dict.fromkeys(re.findall(r"(?<!\w)[$€£]?\d[\d.,]*\d%?|\d%", text)) if q != f"{i:02d}" and facts.plain(re.sub(r"[^\d.,]", "", q)) not in known]
        if odd and known:
            issues.append(Issue(i, "WARNING", "fact_unknown", f"{', '.join(odd[:6])}: not in {os.path.basename(path)}. Cite it, mark it as an assumption, or correct it."))


def _outside(pic, cx, cy) -> bool:
    """True when a picture has an outline of its own (a frame with a step cut out for the title) and the point lies outside it."""
    path = pic._element.spPr.find(_A + "custGeom/" + _A + "pathLst/" + _A + "path")
    if path is None or not int(path.get("w", 0)) or not int(path.get("h", 0)):
        return False
    x, y = (cx - pic.left) * int(path.get("w")) / pic.width, (cy - pic.top) * int(path.get("h")) / pic.height
    pts = [(int(p.get("x")), int(p.get("y"))) for step in path for p in list(step)[-1:]]
    inside = False
    for (x0, y0), (x1, y1) in zip(pts, pts[-1:] + pts[:-1]):
        if (y0 > y) != (y1 > y) and x < (x1 - x0) * (y - y0) / (y1 - y0) + x0:
            inside = not inside
    return not inside


def _group_fill(group, cx, cy, theme):
    """What a drawn group shows at a point: the colour of its topmost plain shape there, False when an irregular shape
    makes that uncertain, None when the group is empty at that point."""
    xf = group._element.grpSpPr.find(_A + "xfrm")
    if xf is None:
        return False
    off, ext, co, ce = (xf.find(_A + k) for k in ("off", "ext", "chOff", "chExt"))
    if co is None or ce is None or not int(ce.get("cx")) or not int(ce.get("cy")):
        return False
    x = int(co.get("x")) + (cx - int(off.get("x"))) * int(ce.get("cx")) / max(1, int(ext.get("cx")))
    y = int(co.get("y")) + (cy - int(off.get("y"))) * int(ce.get("cy")) / max(1, int(ext.get("cy")))
    for sp in reversed(list(group.shapes)):
        if sp.width is None or not (sp.left <= x <= sp.left + sp.width and sp.top <= y <= sp.top + sp.height):
            continue
        if sp.shape_type == 6:
            hit = _group_fill(sp, x, y, theme)
            if hit is None:
                continue
            return hit
        pr = getattr(sp._element, "spPr", None)
        fill = _solid_rgb(pr.find(_A + "solidFill"), theme) if pr is not None else None
        if fill is None and pr is not None and pr.find(_A + "noFill") is not None:
            continue
        geo = pr.find(_A + "prstGeom") if pr is not None else None
        if fill is None or fill[3] < 0.95 or geo is None or geo.get("prst") not in ("rect", "roundRect"):
            return False
        return fill
    return None


def _check_low_contrast(prs, issues: List[Issue]):
    """Text that nearly vanishes into what is really behind it (the topmost solid shape or picture under the
    text): under 2:1 is an ERROR. Large pale page numerals are decoration and are skipped."""
    import io
    from PIL import Image
    theme = _theme_hex(prs)
    if not theme:
        return
    sh = prs.slide_height
    cache = {}
    for s_idx, slide in enumerate(prs.slides, 1):
        shapes = list(slide.shapes)
        page = slide._element.cSld.find("{*}bg/{*}bgPr/" + _A + "solidFill")
        page = _solid_rgb(page, theme) if page is not None else None
        for k, sp in enumerate(shapes):
            if not getattr(sp, "has_text_frame", False) or not sp.text_frame.text.strip() or sp.width is None:
                continue
            if re.fullmatch(r"\d{1,2}", sp.text_frame.text.strip()) and sp.top > sh * 0.85:
                continue
            own = _solid_rgb(sp._element.spPr.find(_A + "solidFill"), theme) if hasattr(sp._element, "spPr") else None
            run = next((r for p in sp.text_frame.paragraphs for r in p.runs if r.text.strip()), None)
            rPr = run._r.rPr if run is not None else None
            col = _solid_rgb(rPr.find(_A + "solidFill"), theme) if rPr is not None else None
            if col is None or rPr.find(_A + "highlight") is not None:
                continue
            par = next(p for p in sp.text_frame.paragraphs if p.text.strip())
            algn = par._p.pPr.get("algn") if par._p.pPr is not None else None
            est = min(sp.width, int(len(par.text) * (run.font.size.pt if run.font.size else 12) * 0.5 * 12700))
            cx = sp.left + (sp.width // 2 if algn == "ctr" else sp.width - est // 2 if algn == "r" else est // 2)
            cy = sp.top + min(sp.height // 2, 200000)
            bgc = own if own and own[3] > 0.8 else None
            veils = []                                 # see-through panels between the text and its backdrop
            for below in reversed(shapes[:k]) if bgc is None else ():
                if below.width is None or not (below.left <= cx <= below.left + below.width
                                               and below.top <= cy <= below.top + below.height):
                    continue
                if below.shape_type == 13:
                    if _outside(below, cx, cy):
                        continue                       # the words stand where its frame steps back
                    try:
                        key = below.image.sha1
                        if key not in cache:
                            cache[key] = Image.open(io.BytesIO(below.image.blob)).convert("RGBA").resize((64, 36))
                        fx = (cx - below.left) / below.width
                        xf = below._element.spPr.find(_A + "xfrm")
                        if xf is not None and xf.get("flipH") == "1":      # shown mirrored
                            fx = 1 - fx
                        px = cache[key].getpixel((min(63, int(64 * fx)),
                                                  min(35, int(36 * (cy - below.top) / below.height))))
                    except Exception:
                        break
                    if px[3] < 200:
                        continue
                    bgc = tuple(v / 255 for v in px)
                    break
                if below.shape_type == 6:              # a drawn object: its own parts are the backdrop
                    hit = _group_fill(below, cx, cy, theme)
                    if hit is None:
                        continue
                    if hit is not False:
                        bgc = hit
                    break
                xy = getattr(below._element, "spPr", None)
                f = _solid_rgb(xy.find(_A + "solidFill"), theme) if xy is not None else None
                if f is None:
                    if xy is not None and xy.find(_A + "gradFill") is not None:
                        break
                    continue
                if xy.find(_A + "custGeom") is not None:
                    break                              # a wedge or a road: the box says little about the fill
                if f[3] > 0.95:
                    bgc = f
                    break
                veils.append(f)
            else:
                bgc = bgc or page                      # nothing drawn below: the slide's own background
            if bgc is not None:
                for v in reversed(veils):
                    bgc = tuple(v[n] * v[3] + bgc[n] * (1 - v[3]) for n in range(3))
            if bgc is not None and _wcag(col, bgc) < 2.0:
                issues.append(Issue(s_idx, "ERROR", "low_contrast",
                                    f"Text '{sp.text_frame.text.strip()[:30]}' nearly vanishes into what is behind it "
                                    f"({_wcag(col, bgc):.1f}:1). Use S.on(slot) or S.ink.", shape=sp.name))

def run_qa(pptx_path: str, min_body_pt: float = 9.5, plan_path: Optional[str] = None,
           cover: Optional[bool] = None, accessibility: bool = False, numbers: bool = True, facts_path: Optional[str] = None) -> dict:
    issues: List[Issue] = []
    _check_ooxml_package(pptx_path, issues)
    plan_rows = {}
    if plan_path:
        plan = Path(plan_path)
        if plan.is_file():
            for row in _plan_rows(plan.read_text(encoding="utf-8")):
                if row.slide in plan_rows:
                    issues.append(Issue(row.slide, "ERROR", "plan_duplicate_row", "Use one plan row per slide."))
                plan_rows[row.slide] = row
            _check_plan_repetition(plan_rows, issues)
        else:
            issues.append(Issue(0, "ERROR", "plan_file_missing", f"Plan file not found: {plan}"))

    prs = Presentation(pptx_path)
    _check_scorecard(prs, issues)
    if facts_path:
        _check_facts(prs, facts_path, issues)
    if cover is None:
        first = plan_rows.get(1)
        cover = first.mechanic.startswith("CV-") if first else len(prs.slides) > 1
    if plan_path and plan.is_file():
        missing = [i for i in range(1, len(prs.slides) + 1) if i not in plan_rows]
        if missing:
            issues.append(Issue(missing[0], "ERROR", "plan_missing_row",
                                f"design-plan.md has no mechanic row for slide(s) {missing}: every slide needs one "
                                f"(| NN | title | MECH-ID ... |)."))
    sw = int(prs.slide_width)
    sh = int(prs.slide_height)
    words = prs.core_properties.keywords or ""             # the client's own faces are never "generic"
    brand_fonts = set(words.lower().split("brand-fonts:")[1].split("|")) if "brand-fonts:" in words else set()
    warned_generic_fonts = set()

    for s_idx, slide in enumerate(prs.slides, 1):
        shapes = list(slide.shapes)
        text_shapes = []
        _check_only_rectangles(s_idx, slide, sw, sh, issues)
        _check_table_cells(s_idx, shapes, issues)
        if accessibility:
            _check_visual_descriptions(s_idx, shapes, issues)

        notes_txt = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes_txt = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            pass
        if not notes_txt and (s_idx > 1 or not cover):
            issues.append(Issue(s_idx, "INFO", "missing_notes", "Slide has no speaker notes."))

        for sp in shapes:
            name = getattr(sp, "name", "Shape")
            bb = _bbox(sp)
            is_text = sp.has_text_frame and bool(sp.text_frame.text.strip())
            if name.startswith("Decor_"):
                continue                      # decorative layer (giant background type): not read as text

            # Flag raw unstyled default Office tables
            if sp.has_table:
                tblPr = sp.table._tbl.tblPr
                if tblPr is not None and tblPr.find(qn("a:tableStyleId")) is not None:
                    issues.append(Issue(
                        s_idx, "WARNING", "unstyled_table",
                        "Raw default PowerPoint table detected — use designed_table() (floating pill rows / spotlight column) or strip tableStyleId.",
                        shape=name,
                    ))

            if bb is not None and is_text:
                l, t, r, b = bb
                max_pt = 0.0
                for par in sp.text_frame.paragraphs:
                    for run in par.runs:
                        if run.font.size:
                            max_pt = max(max_pt, run.font.size.pt)
                is_cropped_display = (max_pt >= 60.0 and len(sp.text_frame.text.strip()) <= 8)
                if not is_cropped_display:
                    if l < -OVERFLOW_TOL or t < -OVERFLOW_TOL or r > sw + OVERFLOW_TOL or b > sh + OVERFLOW_TOL:
                        issues.append(Issue(
                            s_idx, "ERROR", "text_out_of_bounds",
                            f"Text shape extends outside slide canvas ({l/914400:.2f},{t/914400:.2f} -> {r/914400:.2f},{b/914400:.2f}).",
                            shape=name, details={"text": sp.text_frame.text.strip()[:60]},
                        ))

            if is_text:
                text_shapes.append((sp, bb))
                full_txt = sp.text_frame.text

                if PLACEHOLDER_RE.search(full_txt):
                    issues.append(Issue(
                        s_idx, "ERROR", "placeholder_text",
                        f"Leftover placeholder text detected: {full_txt.strip()[:60]!r}",
                        shape=name,
                    ))

                if bb is not None and abs(getattr(sp, "rotation", 0.0) or 0.0) < 1.0:
                    bw = bb[2] - bb[0]
                    bh = bb[3] - bb[1]
                    if bw > 0:
                        _check_broken_words(s_idx, sp, bw, issues)
                    if len(full_txt.strip()) > 6 and bw > 0 and bh > 0:
                        est_h = _estimate_text_height_emu(sp.text_frame, bw)
                        if est_h > bh * 1.28:
                            pct = round((est_h - bh) / max(bh, 1) * 100, 1)
                            sev = "ERROR" if pct > 45 else "WARNING"
                            issues.append(Issue(
                                s_idx, sev, "text_overflow",
                                f"Text likely overflows frame vertically by ~{pct}%.",
                                shape=name,
                                details={"box_h_in": round(bh / 914400, 2), "est_h_in": round(est_h / 914400, 2),
                                         "text": full_txt.strip()[:60]},
                            ))

                for par in sp.text_frame.paragraphs:
                    p_txt = par.text or ""
                    pPr = par._p.find(qn("a:pPr"))
                    if ARABIC_RE.search(p_txt):
                        if pPr is None or pPr.get("rtl") != "1":
                            issues.append(Issue(
                                s_idx, "ERROR", "arabic_missing_rtl",
                                f"Arabic paragraph missing rtl='1': {p_txt.strip()[:50]!r}",
                                shape=name,
                            ))
                    for r in par.runs:
                        r_txt = (r.text or "").strip()
                        if not r_txt:
                            continue
                        rPr = r._r.find(qn("a:rPr"))
                        if rPr is not None:
                            for ftag in ("a:latin", "a:cs"):
                                fel = rPr.find(qn(ftag))
                                if fel is not None:
                                    fname = (fel.get("typeface") or "").strip()
                                    if fname.lower() in GENERIC_FONTS - brand_fonts and (s_idx, fname.lower()) not in warned_generic_fonts:
                                        warned_generic_fonts.add((s_idx, fname.lower()))
                                        issues.append(Issue(
                                            s_idx, "WARNING", "generic_system_font",
                                            f"Generic system font '{fname}' used — call pick_fonts() to select flagship editorial/Arabic typography.",
                                            shape=name,
                                        ))
                        if r.font.size:
                            pt = r.font.size.pt
                            if pt < 8.0:
                                issues.append(Issue(
                                    s_idx, "ERROR", "font_too_small",
                                    f"Font size {pt:.1f}pt is below absolute floor (8.0pt).",
                                    shape=name, details={"text": r_txt[:40]},
                                ))
                            elif pt < min_body_pt and len(r_txt) > 25:
                                issues.append(Issue(
                                    s_idx, "WARNING", "font_small_body",
                                    f"Body run {pt:.1f}pt is below target floor ({min_body_pt}pt).",
                                    shape=name, details={"text": r_txt[:40]},
                                ))
                        if ARABIC_RE.search(r_txt):
                            if rPr is None or rPr.find(qn("a:cs")) is None:
                                issues.append(Issue(
                                    s_idx, "ERROR", "arabic_missing_cs_font",
                                    f"Arabic run missing <a:cs> font: {r_txt[:40]!r}",
                                    shape=name,
                                ))
                            if rPr is not None and rPr.get("spc") not in (None, "0"):
                                issues.append(Issue(
                                    s_idx, "ERROR", "arabic_letter_spacing",
                                    f"Arabic run has letter-spacing spc={rPr.get('spc')} (breaks cursive joins!).",
                                    shape=name,
                                ))

        # Text-on-text overlap check
        text_shapes = [(sp, _display_ink(sp, bb) or bb) for sp, bb in text_shapes]
        for i in range(len(text_shapes)):
            sp_a, ba = text_shapes[i]
            if ba is None:
                continue
            area_a = max((ba[2] - ba[0]) * (ba[3] - ba[1]), 1)
            for j in range(i + 1, len(text_shapes)):
                sp_b, bb = text_shapes[j]
                if bb is None:
                    continue
                ov = _overlap_area(ba, bb)
                if ov <= 0:
                    continue
                area_b = max((bb[2] - bb[0]) * (bb[3] - bb[1]), 1)
                ratio = ov / min(area_a, area_b)
                if ratio > 0.22:
                    issues.append(Issue(
                        s_idx, "ERROR", "text_overlap",
                        f"Text shapes overlap by {ratio*100:.0f}%.",
                        shape=f"{sp_a.name} <-> {sp_b.name}",
                        details={"a": sp_a.text_frame.text.strip()[:35], "b": sp_b.text_frame.text.strip()[:35]},
                    ))
                elif ratio > 0.08:
                    issues.append(Issue(
                        s_idx, "WARNING", "text_overlap",
                        f"Minor text box overlap ({ratio*100:.0f}%).",
                        shape=f"{sp_a.name} <-> {sp_b.name}",
                    ))

        _check_picture_text_overlap(s_idx, shapes, text_shapes, sw, sh, issues)
        _check_text_crosses_rules(s_idx, text_shapes, shapes, issues)
        _check_hollow_cards(s_idx, shapes, sw, sh, issues)
        _check_dead_whitespace(s_idx, shapes, sw, sh, issues, cover=cover)

        row = plan_rows.get(s_idx)
        if not _has_pictorial_anchor(shapes) and not (row and text_shapes and _has_reason(row.text_led_reason)):
            issues.append(Issue(
                s_idx, "ERROR", "no_visual_asset",
                "Use a meaningful chart, table, diagram, or picture, or explain why typography or an editable exhibit "
                "carries this slide in the plan's Text-led reason column. Styled cards alone do not qualify.",
            ))

    _check_ai_slop(prs, issues, cover=cover)
    _check_reused_images(prs, issues)
    _check_low_contrast(prs, issues)
    _check_filler_source(prs, issues)
    _check_padding_number(prs, issues)
    _check_repeated_banner(prs, issues)
    _check_storyline(prs, issues, cover=cover)
    if numbers:                     # off only for shape galleries and test fixtures, never for a client deck
        _check_number_density(prs, issues, cover=cover)

    errors = [i for i in issues if i.severity == "ERROR"]
    warnings = [i for i in issues if i.severity == "WARNING"]
    infos = [i for i in issues if i.severity == "INFO"]
    return {
        "filepath": os.path.abspath(pptx_path),
        "slides": len(prs.slides),
        "passed": len(errors) == 0,
        "summary": {"errors": len(errors), "warnings": len(warnings), "info": len(infos)},
        "issues": [asdict(i) for i in issues],
    }


def main():
    import facts
    facts.cli_text()
    p = argparse.ArgumentParser(description="Automated PPTX OOXML, geometry, emptiness, typography, and Arabic RTL QA gate.")
    p.add_argument("pptx", help="Path to .pptx file to validate")
    p.add_argument("--out", default=None, help="Optional JSON report output path (e.g. qa_report.json)")
    p.add_argument("--plan", default=None, help="Design plan for checking mechanics, purposeful reuse, and text-led slides")
    p.add_argument("--facts", default=None, help="Text file with the facts of the brief, one per line (\"86%%\", or \"3 | Model uptime | 99%%\" for slide 3): "
                                                  "each must be in the deck, and figures the file does not know are listed")
    p.add_argument("--min-body-pt", type=float, help="Override the body text warning floor in points")
    p.add_argument("--projected", action="store_true", help="Use an 18 pt body text warning floor unless overridden")
    p.add_argument("--accessibility", action="store_true", help="Require descriptions or decorative markings on pictures and charts")
    p.add_argument("--no-cover", action="store_true",
                   help="Slide 1 is a content slide: skip cover-only checks. By default the plan decides (slide 1 "
                        "with a CV-xx mechanic is a cover; any other mechanic is not) and a one-slide file without "
                        "a plan is treated as content.")
    p.add_argument("--no-numbers-check", action="store_true",
                   help="Skip the figures-per-slide check (shape galleries and test fixtures only, never a client deck)")
    args = p.parse_args()

    min_body_pt = args.min_body_pt if args.min_body_pt is not None else (18 if args.projected else 9.5)
    report = run_qa(args.pptx, min_body_pt=min_body_pt, plan_path=args.plan,
                    cover=False if args.no_cover else None, accessibility=args.accessibility,
                    numbers=not args.no_numbers_check, facts_path=args.facts)
    if args.out:
        os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
        with open(args.out, "w", encoding="utf-8") as f:
            json.dump(report, f, indent=2, ensure_ascii=False)

    s = report["summary"]
    status = "PASSED" if report["passed"] else "FAILED"
    print(f"QA {status}: {os.path.basename(args.pptx)} ({report['slides']} slides) | "
          f"errors={s['errors']} warnings={s['warnings']} info={s['info']}")
    for iss in report["issues"]:
        if iss["severity"] in ("ERROR", "WARNING"):
            print(f"  [{iss['severity']}] Slide {iss['slide']} ({iss['category']}): {iss['message']} {iss['shape']}")

    sys.exit(0 if report["passed"] else 1)


if __name__ == "__main__":
    main()
