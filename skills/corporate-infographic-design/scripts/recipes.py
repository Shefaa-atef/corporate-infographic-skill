"""Slide recipes: complete, ready-made slides that a cold agent fills with content.

Each recipe draws the header, the deck's own shape for the job (from the rolled Style DNA, never the same
shape twice in a deck), the takeaway text, a source line and the footer, so the layout cannot be built
badly. The look still varies per deck through the Style DNA (palette, type, frame, header, shape order).

    import style_dna as sd, recipes as rc
    S = sd.roll_style()
    d = rc.Deck(S, footer="Northfield Library maker space")
    rc.cover(d, "Turn the old reading room", "into a maker space", "Proposal to the library board, March 2027",
             figure=("$180k", "one-off cost"), picture="laptop")
    rc.numbers(d, "The need", "Teen visits fell 22%", "since 2019", [("22%", "fewer teen visits"), ...],
               insight="...", source="Library visitor counts 2019-2026")
    ...
    rc.ask(d, "Approve $180k", "to open in September", decision="...", figures=[...], steps=[...])
    d.save("deck.pptx")

Recipes: cover, numbers, share, process, today_vs_target, growth, timeline, risks, payback, bridge,
around, route, product, ask, operating_model, handovers, scorecard. Most have 2-4 layouts; the deck's seed decides which one appears.
Every content recipe takes `source=` (where the figure comes from) and `notes=` (speaker notes).
Titles must be takeaways (a statement, never a question); see references/deck-recipes.md.
"""
from __future__ import annotations

import atexit
import contextlib
import copy
import functools
import math
import os
import random
import re
import shutil
import sys
import tempfile
from typing import List, Optional, Sequence

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402
from pptx.util import Pt  # noqa: E402

import drawings  # noqa: E402
import facts as fx  # noqa: E402
import kit as _kit  # noqa: E402
import materials  # noqa: E402
import pptx_helpers as h  # noqa: E402
import props  # noqa: E402
import scenery  # noqa: E402
import shape_library as sl  # noqa: E402
import stage  # noqa: E402
import style_dna as sd  # noqa: E402
from style_dna import H, W  # noqa: E402


LABELS = {
    "en": {"source": "Source", "note": "Assumption", "ask_to": "We ask the board to", "today": "Today", "target": "Target",
           "decision": "The decision", "plan": "Plan", "step": "Step", "exit": "exit",
           "risk_headers": ("Risk", "Why it matters", "What we do"), "levels": {},
           "lane": ("Owner", "Hands over"), "kpi": ("KPI", "Target", "Actual", "Against target", "Status"),
           "verdict": ("Met", "Missed", "Not measured"), "in_out": ("Input", "Output"), "kept": ("Still in play", "Ruled out")},
    "ar": {"source": "المصدر", "note": "افتراض", "ask_to": "نطلب من المجلس", "today": "اليوم", "target": "المستهدف",
           "decision": "القرار", "plan": "مخطط", "step": "خطوة", "exit": "خروج",
           "risk_headers": ("الخطر", "لماذا يهم", "ماذا سنفعل"),
           "levels": {"high": "مرتفع", "medium": "متوسط", "low": "منخفض"},
           "lane": ("المسؤول", "ما يسلّمه"), "kpi": ("المؤشر", "المستهدف", "الفعلي", "مقابل المستهدف", "الحالة"),
           "verdict": ("تحقق", "لم يتحقق", "لم يُقَس"), "in_out": ("المدخلات", "المخرجات"), "kept": ("باقٍ", "مستبعد")},
}


def _mirror_alignment(sp, auto):
    """Mirror explicit left/right alignment. Arabic paragraphs that sd.srun right-aligned by default (listed
    in auto) already read correctly and are left alone."""
    for par in sp.text_frame.paragraphs:
        el = par._p
        if any(el is a for a in auto):
            continue
        pPr = el.get_or_add_pPr()
        algn = pPr.get("algn")
        if algn in ("ctr", "just", "dist"):
            continue
        pPr.set("algn", "l" if algn == "r" else "r")


def _mirror_slide(s, S):
    """Right-to-left deck: mirror every shape's position across the slide. Shapes without text (bars,
    arrows, roads, wedges) are also flipped so their direction reads right to left; text keeps reading normally
    and Arabic paragraphs are already right-aligned by sd.srun."""
    from pptx.util import Emu
    sw = int(W * 914400)
    device = None                                           # a phone keeps its screen where it was on the picture
    for sp in s.shapes:
        if sp.left is None or sp.width is None:
            continue
        if sp.shape_type == 13:
            device = sw - 2 * sp.left - sp.width
        if sp.name.startswith("Screen_") and device is not None:
            sp.left = Emu(sp.left + device)
            continue
        sp.left = Emu(sw - sp.left - sp.width)
        if any(sp._element is e for e in S.__dict__.get("_turned", ())):       # laid out on a mirrored copy: this shows the picture as it was
            sp._element.spPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm").set("flipH", "1")
        if sp.name == "Background_texture":                      # the field and its torn edge change sides too
            sp._element.spPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm").set("flipH", "1")
        has_text = getattr(sp, "has_text_frame", False) and sp.text_frame.text.strip()
        if has_text and sp.name != "Code_line":                   # code reads left to right in every language
            _mirror_alignment(sp, getattr(S, "_auto_rtl", ()))
        if sp.name == "Object_charger":                          # its cable has to reach the vehicle on the other side
            sp._element.grpSpPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm").set("flipH", "1")
        if sp.shape_type in (1, 5, 9) and not has_text:          # autoshape, freeform, line
            xfrm = sp._element.spPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm")
            if xfrm is not None:
                xfrm.set("flipH", "0" if xfrm.get("flipH") == "1" else "1")


class Deck:
    """A presentation plus the bookkeeping the recipes share: page numbers, shapes already used."""

    def __init__(self, S, footer: str = "", template: Optional[str] = None, out_dir: Optional[str] = None,
                 topic: str = "", material: Optional[str] = None, moments: bool = True, kind: str = "business", kit=None):
        """kit: the deck's own cut-out objects, made in one picture (kit.py): its folder ("work/kit") or {"bus": "bus.png", ...}. Steps,
        phases and figures then carry them, and picture="bus" uses one. topic: a few words on the subject; it picks the deck's material (materials.for_topic), the texture
        of the cover and the ask. material: name one instead (paper | torn | kintsugi | fabric | plaster |
        metal), or "none" for flat colour. out_dir: where cropped pictures and textures are written before they
        go into the deck; a temporary folder by default. moments: every third chart slide stands on the deck's
        strong colour instead of the page colour, so a run of slides does not go flat; False turns it off.
        kind: "lesson" for teaching and technical decks (lessons.py): qa_check then asks for no figures, budget or
        dates; "framework" for governance, policy, organisation and operating-model decks: figures are welcome, never
        required. template: the client's .pptx or .potx; without brand= in the roll its masters stay, not its look."""
        self.S = S
        footer = footer or topic[:1].upper() + topic[1:]         # no footer given: the subject names the deck
        S._nav, S._turned, S._turned_files = [], [], set()
        S.kit = _kit.Kit(kit) if kit and not isinstance(kit, _kit.Kit) else kit      # on the style, so every shape finds it
        self.material = material or materials.for_topic(topic or footer)
        self.prs = sd.new_deck(S, template)
        self.kind = kind
        if kind not in ("business", "lesson", "framework"):
            raise ValueError(f"kind={kind!r}: use business, lesson or framework")
        if kind != "business":
            self.prs.core_properties.category = kind
        self.footer = footer
        self.topic = topic or footer
        self.used: list = []
        self._order: dict = {}
        self._turn: dict = {}
        self._uses: dict = {}                    # (recipe, look) -> how often this deck has shown it
        self._shown: set = set()                 # looks that several recipes share: one deck shows each once
        self.layouts: dict = {}                  # layouts chosen by looking (concepts.py), e.g. {"timeline": "band"}; they beat the seed
        self.offered: dict = {}                  # what each recipe could have drawn instead
        self.scene = None                        # the flat scene on the cover, reused once on a figure panel
        self.scene_panel = False
        self.moments = moments
        self._charts = 0
        self.lead_date: Optional[int] = None     # the phase a timeline's title is about
        self._strong = 0                         # the last page that was a photo or a full colour slide
        self.photos: list = []                   # photos already used: never the same one twice
        self.page = 0
        self._said: dict = {}                    # slide id -> its title
        if out_dir is None:                      # working files, embedded in the deck when it is saved: gone when Python ends
            out_dir = tempfile.mkdtemp(prefix="deck_assets_")
            atexit.register(shutil.rmtree, out_dir, True)
        self.out_dir = out_dir
        self.rtl: Optional[bool] = None          # set from the first title: Arabic -> right-to-left deck

    @property
    def kit(self):
        """The deck's own objects (kit.Kit), or None."""
        return self.S.kit

    def lang(self, *texts) -> str:
        if self.rtl is None:
            self.rtl = sd.is_arabic(*[t for t in texts if t])
            if self.rtl and self.S.fonts.get("arabic"):      # one face for words and figures: no serif digits between Arabic
                self.S.fonts = {**self.S.fonts, "numeral": self.S.fonts["arabic"]}
            self.S.mirror = self.rtl             # shapes draw left to right; the finished slide is mirrored
        return "ar" if self.rtl else "en"

    def variant(self, job: str, options: Sequence[str], prefer: Sequence[str] = ()) -> str:
        """One of a recipe's layouts: the order is shuffled once per deck (from the seed), and calling the same
        recipe again moves on to the next layout, so decks and slides do not share one skeleton. prefer: the layouts to
        use up first (those that carry the deck's own objects). A layout chosen by comparing them (self.layouts) wins."""
        self.offered[job] = list(options)
        if self.layouts.get(job) in options:
            return self.layouts[job]
        if job not in self._order:
            rng = random.Random(f"{self.S.seed}-{job}")
            first, rest = [o for o in options if o in prefer], [o for o in options if o not in prefer]
            self._order[job] = rng.sample(first, len(first)) + rng.sample(rest, len(rest))
            self._turn[job] = 0
        new, turn = [o for o in options if o not in self._order[job]], self._turn[job]
        if new:                                              # layouts that this call allows and the first did not: mixed in, not last
            left = self._order[job][turn:] + new
            self._order[job][turn:] = random.Random(f"{self.S.seed}-{job}-{len(left)}").sample(left, len(left))
        order = [o for o in self._order[job] if o in options]
        if prefer:                                           # the least used first, and never a look another recipe has shown already
            seen = self._uses
            name = min(order, key=lambda o: (seen.get((job, o), 0), o in self._shown, o not in prefer, order.index(o)))
            seen[(job, name)] = seen.get((job, name), 0) + 1
            self._shown.add(name)
            return name
        name = order[self._turn[job] % len(order)]
        self._turn[job] += 1
        return name

    def L(self, key: str) -> str:
        return LABELS["ar" if self.rtl else "en"][key]

    def slide(self, background=None, title: str = ""):
        self.lang(title)
        self.page += 1
        if self.S.__dict__.get("_ground"):
            background = "flat"
        s = sd.blank(self.prs, self.S, background=background)
        self._said[s.slide_id] = title
        return s

    def _real_titles(self):
        """Slides whose recipe set its title in a box of its own (over a photo, inside a picture frame): that box becomes the slide's title."""
        plain = lambda t: re.sub(r"[^\w]+", " ", t.lower()).strip()
        for s in self.prs.slides:
            want = plain(self._said.get(s.slide_id, ""))
            boxes = [sp for sp in s.shapes if sp.has_text_frame and want and (plain(sp.text_frame.text).startswith(want) or sp.name == "Title_text")]
            big = lambda sp: max([run.font.size or 0 for par in sp.text_frame.paragraphs for run in par.runs] or [0])
            if boxes:
                h.as_title(s, max(boxes, key=big).text_frame)

    def pick(self, role: str, allowed: Sequence[str]) -> str:
        """The deck's preferred shape for this job that the recipe can draw and the deck has not used."""
        self.offered[f"{role}_shape"] = list(allowed)
        if self.layouts.get(f"{role}_shape") in allowed:
            return self.layouts[f"{role}_shape"]
        order = [n for n in self.S.shapes_for(role, self.used) if n in allowed]
        name = (order or [n for n in allowed if n not in self.used] or list(allowed))[0]
        self.used.append(name)
        return name

    def cite(self, s, T, source: str, x: float, w: float, color=None):
        """The source line above the footer: 12 pt when it fits on one line, else two lines that grow upwards. A line
        that only names the deck's own assumptions is a note, not a source."""
        if not source:
            return
        source = re.sub(r"^\s*((sources?|note|assumption|المصدر|المصادر)\s*:\s*)+", "", source, flags=re.I)      # the label is added below
        own = _OWN.search(re.split(r"[•;|]", source)[0]) and not _CITED.search(source)
        if own:                                              # never "Assumption: Planning assumptions ..."
            source = re.sub(r"^\s*((our|the|planning|model|illustrative)\s+)*assumptions?\b[\s:.,]*(?=\S)", "", source, flags=re.I)
            source = source[:1].upper() + source[1:]
        if self.rtl:                                         # Latin names and numbers keep their order and spaces inside Arabic
            source = re.sub(r"[A-Za-z0-9][A-Za-z0-9 .,:;/()\-]*[A-Za-z0-9)]|[A-Za-z0-9]", lambda m: f"\u200e{m.group(0)}\u200e", source)
        line = f"{self.L('note' if own else 'source')}: {source}"
        size = next((z for z in (12, 11.5, 11, 10.5) if _tall(T, line, w, z) < z / 72 * 1.22 * 1.2 * 1.5 + 0.1), 10.5)
        sh = min(0.52, max(0.3, _tall(T, line, w, size) - 0.02))
        sd.text(s, T, x, H - 0.52 - sh, w, sh, line, size=size, color=color or T.muted)

    def cover_name(self, s, T, x: Optional[float] = None, y: float = 0.42, w: float = 6.0, color=None):
        """The deck's name on its cover: plain and strong at the top left, well clear of the title."""
        sd.text(s, T, self.S.margin if x is None else x, y, w, 0.34, self.footer.split("·")[0].strip(), size=14, role="strong", color=color or T.ink)
        s.shapes[-1].name = "Deck_name"

    def name_line(self, s, T, x: float, w: float, color=None):
        """Deck name and page inside a text column: at the top right in decks that carry them there, else at the column's foot."""
        top = getattr(self.S, "frame", "") == "topline"
        sd.deck_line(s, T, x, 0.2 if top else H - 0.42, w, self.footer, self.page, right=top, color=color)

    def finish(self, s, notes: str = "", source: str = "", x: Optional[float] = None, w: Optional[float] = None,
               side_panel: bool = False):
        """Source line, footer, notes and the right-to-left mirror. side_panel: a colour panel fills one
        side, so the source and the deck name stay in the text column (x, w)."""
        S = self.S
        if side_panel:
            self.cite(s, S, source, x, w)
            self.name_line(s, S, x, w)
            if notes:
                s.notes_slide.notes_text_frame.text = notes
            if self.rtl:
                _mirror_slide(s, S)
            return s
        self.cite(s, S, source, S.margin, W - 2 * S.margin - 1.5)
        sd.footer(s, S, self.footer, page=self.page)
        if self.rtl:
            _mirror_slide(s, S)
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    def save(self, path: str) -> str:
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        idea = getattr(self, "cover_idea", "")
        if idea and not getattr(self, "_told", False):          # said once, with everything needed to act on it
            import visuals
            self._told = True
            print("recipes.Deck: the cover is drawn from stock parts. A picture made for this deck is stronger. If you have an image tool, "
                  "make this one now (put the real people, thing and place in the first words), copy the file into the project, pass "
                  "picture=\"<file>\" to rc.cover and build again:\n  " + visuals.ai_prompt(f"the moment this deck is about: {idea}", self.S, role="cover")
                  + "\n  No image tool: keep the drawing if it shows the subject itself, else name the thing (picture=\"object: ...\" or \"vector: ...\").")
        for s in self.prs.slides:                               # CC BY cutouts: name the photographer in the notes too
            alts = [sp._element.nvPicPr.cNvPr.get("descr") or "" for sp in s.shapes if sp.shape_type == 13]
            names = list(dict.fromkeys(a[a.index("Photo: "):] for a in alts if "Photo: " in a and "CC BY" in a))
            tf = s.notes_slide.notes_text_frame if names else None
            for n in names:
                if n not in tf.text:
                    tf.text = f"{tf.text}\n\n{n}".strip()
        sd.sections(self.S, bool(self.rtl))
        self._real_titles()
        logo = (getattr(self.S, "brand", None) or {}).get("logo")
        if logo and not getattr(self, "_logo", False):
            sd.place_logo(self.prs, self.S, logo)
            self._logo = True
        self.prs.save(path)
        return path


_OWN = re.compile(r"assum|illustrat|proposed|planning (value|estimate)|our (model|estimate)|model\b|pilot (plan|budget|measure)|rollout plan|"
                  r"trial plan|to be confirmed|scenario|افتراض|مثال|مقترح|تقدير|نموذج|سيناريو", re.I)
_CITED = re.compile(r"(19|20)\d\d[a-z]?\)|universit|ministry|agency|institute|bureau|survey|census|journal|report|newsroom|\bet al\b|وزارة|جامعة|تقرير|مسح|هيئة", re.I)


def _moment(recipe):
    """Let every third of these slides stand on the deck's colour field. The recipe draws as usual: it only sees a
    style whose page colour is the field and whose data colour is one that stands out on it."""
    @functools.wraps(recipe)
    def run(d, *a, **kw):
        d._charts += 1
        S = d.S
        if not d.moments or d._charts % 3 != 2 or d._strong >= d.page or S.__dict__.get("_ground"):
            return recipe(d, *a, **kw)
        d.lang(a[1] if len(a) > 1 else kw.get("title", ""))
        slot = _field(d)
        G = _on_field(S, slot)
        G._ground = slot
        G.background = "flat"
        d.S = G
        try:
            return recipe(d, *a, **kw)
        finally:
            S.title_count = G.title_count
            d.S, d._strong = S, d.page
    return run


_DEVICES = {"smartphone": "smartphone", "phone": "smartphone", "mobile": "smartphone", "app": "smartphone", "laptop": "laptop", "computer": "laptop"}


def _picture_path(name: Optional[str], needed: bool = False, out_dir: str = "", S=None) -> Optional[str]:
    """A file path as it is; "phone" or "laptop" as a drawn device with a live screen; any other words get a picture made or
    fetched for this deck (visuals.py): "delivery van" takes the best this computer can do, "ai: ", "object: ", "vector: ",
    "photo: " or "3d: " in front chooses the kind. When nothing is found, None and a note, so the recipe draws the topic
    instead (needed=True raises)."""
    if not name:
        return None
    if getattr(S, "kit", None) and S.kit.item(name):
        return S.kit.item(name)["path"]
    if os.path.isfile(name):
        return name
    if os.path.splitext(name)[1].lower() in (".png", ".jpg", ".jpeg", ".webp"):
        raise ValueError(f"picture file not found: {name}")
    if name.lower() in _DEVICES:
        return scenery.device(_DEVICES[name.lower()], out_dir or tempfile.gettempdir())
    import visuals
    kind, words = visuals.split(name)
    try:
        return visuals.as_png(visuals.get(words, S, kind)["path"])
    except RuntimeError as e:
        if needed:
            raise
        print(f"recipes: no picture for '{name}', so the topic is drawn instead. {e}")
        return None


def _is_cutout(path: Optional[str]) -> bool:
    """A picture with a transparent background (an object that can stand on the layout)."""
    if not path or not path.lower().endswith((".png", ".webp")):
        return False
    from PIL import Image
    with Image.open(path) as im:
        return im.mode in ("RGBA", "LA") and im.getchannel("A").getextrema()[0] < 20


def _field(d: Deck) -> str:
    """The palette slot used as the deck's strong colour field: the primary, or accent2 when the primary is
    just the ink again (a black field would swallow dark objects)."""
    S = d.S
    pal = S.palette
    ground = S.__dict__.get("_ground")
    if ground:                                              # already on the field: the data takes the colour that stands out
        far = [c for c in ("accent2", "accent6", "accent3", "accent5") if S._dist(pal[c], pal[ground]) >= 130 and S.contrast(c, ground) >= 1.8]
        return far[0] if far else S.ink
    if S._dist(pal["accent1"], pal["dk1"]) < 60 and S._dist(pal["accent2"], pal["lt1"]) > 90:
        return "accent2"
    return "accent1"


def _on_field(S, slot: str):
    """A copy of the style for text and shapes that sit on a strong colour field (slot): ink, captions and
    rules switch to whichever of light / dark reads best there."""
    F = copy.copy(S)
    ink = "lt1" if S.contrast("lt1", slot) >= min(3.7, S.contrast("dk1", slot)) else "dk1"
    F.palette = {**S.palette, "mode": "dark" if ink == "lt1" else "light"}
    F.muted = ink                                       # captions keep full contrast on colour
    if F.title_move in ("color_word", "muted_tail", "accent"):    # an accent or a tint would sink into the field
        F.title_move = "plain"
    if F.title_move == "highlight_word" and S._dist(S.palette["accent2"], S.palette[slot]) < 90:
        F.title_move = "plain"
    F.__dict__.setdefault("_auto_rtl", S.__dict__.setdefault("_auto_rtl", []))
    return F


def _paint_field(d: Deck, s, slot: str, side: str = "right", quiet: bool = False):
    """quiet: text fills the whole slide. Gold cracks need a calm, deep field; elsewhere paper stands in."""
    kind = d.material
    if kind == "kintsugi" and (quiet or d.S.contrast("lt1", slot) < 4):
        kind = "paper"
    if d.material == "none":
        sd.paint_background(s, d.S, "flat", fill_role=slot)
    else:
        materials.background(s, d.S, kind, slot, side,
                             out_dir=d.out_dir)


def _fit(S, lines: Sequence[str], w: float, lo: float, hi: float, role: str = "title") -> float:
    """Largest size (pt) at which every line stays on one line in w inches, measured with the real font."""
    from qa_check import _pil_font
    upper = role == "title" and S.type_spec.get("title_case") == "upper"
    lines = [(t or "").upper() if upper else (t or "") for t in lines] or [""]
    arabic = sd.is_arabic(*lines)
    name = S.fonts.get("arabic") if arabic else S.fonts[role]
    f = _pil_font(name, (S.type_name == "brand" and role != "body") or (arabic and role == "title") or (role == "numeral" and name == S.fonts.get("arabic")), 100)
    # em widths (_pil_font draws 4 px per pt); a font that is not installed is replaced by a wider one
    widest = max(f.getlength(t) for t in lines) / 400 if f else max(len(t) for t in lines) * 0.58
    widest = max(widest, max(len(t) for t in lines) * (0.40 if arabic else 0.46)) or 1
    return max(lo, min(hi, (w - 0.2) * 72 / (widest * 1.05)))


def _one_unit(values: Sequence[float], unit: str) -> tuple:
    """(factor, unit) so one chart says all its amounts the same way: $800k next to $2,300k becomes $0.8M next to $2.3M."""
    if unit.strip().lower().endswith("k") and max([abs(float(v)) for v in values if v is not None] + [0]) >= 1000:
        return 1000.0, unit.strip()[:-1] + "M"
    return 1.0, unit


def _money(v: float, unit: str, arabic: bool = False, sign: bool = True) -> str:
    """-978 with "$k": "-$978k", or in an Arabic deck "-978 ألف دولار"."""
    a = f"{abs(v):,.1f}".rstrip("0").rstrip(".") if abs(v) < 100 and float(v) != int(v) else f"{abs(v):,.0f}"
    if unit.strip().lower().endswith("k") and abs(v) >= 1000 and round(v) % 10 == 0:      # $5,000k is $5M
        a, unit = f"{abs(v) / 1000:,.2f}".rstrip("0").rstrip("."), unit.strip()[:-1] + "M"
    pre = "-" if v < 0 else "+" if sign and v > 0 else ""
    sym = re.match(r"([A-Z]{0,3}[$€£¥])(.*)", unit)
    if v == 0 and sym and not arabic:
        return sym.group(1) + "0"
    if arabic:
        word = {"$": "دولار", "€": "يورو", "£": "جنيه"}.get(unit[:1], "")
        scale = {"k": "ألف", "m": "مليون", "bn": "مليار", "b": "مليار"}.get(unit[1:].strip().lower() if word else unit.lower(), None)
        if v == 0:
            return "0"
        tail = " ".join(q for q in (scale if scale else ("" if word else unit), word) if q)
        return f"\u200e{pre}{a}\u200f {tail}".strip()
    return pre + (f"{sym.group(1)}{a}{sym.group(2)}" if sym else f"{a} {unit}".strip())


def _tall(S, text: str, w: float, size: float, role: str = "body", line: float = 1.2) -> float:
    """Height in inches that `text` needs when it wraps in w inches, measured with the real font."""
    from qa_check import _pil_font
    arabic = sd.is_arabic(text)
    f = _pil_font(S.fonts.get("arabic") if arabic else S.fonts.get(role) or S.fonts["body"], role == "strong" or (S.type_name == "brand" and role in ("title", "numeral")), 100)
    wide = lambda t: (f.getlength(t) / 400 if f else len(t) * 0.55) * size / 72 * 1.04
    n, cur = 1, ""
    for word in (text or "").split():
        nxt = f"{cur} {word}".strip()
        if cur and wide(nxt) > w - 0.2:
            n, cur = n + 1, word
        else:
            cur = nxt
    return n * size / 72 * 1.22 * line + 0.1


def _glyphs(S, text: str, size: float, role: str = "numeral") -> tuple:
    """(foot, tall) in inches of one line of large type at line spacing 1.0: how far below the text box's top the letters stand, and
    how tall they are. Large figures are placed by their letters, not by the air around them. A single line is 1.2 times the type size
    whatever the font, and the letters stand one type size below its top."""
    from qa_check import _pil_font
    f = _pil_font(S.fonts["arabic"] if h.ARABIC_RE.search(text) and S.fonts.get("arabic") else S.fonts[role], False, 100)
    if f is None:
        return size / 72, size / 72 * 0.73
    arabic = bool(h.ARABIC_RE.search(text))                     # Latin tails hang below the line and do not count; Arabic words live there
    box = f.getbbox(text if arabic else re.sub(r"[gjpqy,;Q]", "o", text) or "0", anchor="ls")
    low = max(0.0, box[3] / 400) if arabic else 0.0
    return size / 72 * (1 + low), max(0.4, low - box[1] / 400) * size / 72


def _tail(S, text: str, size: float, role: str = "numeral") -> float:
    """How far a comma, a "g" or the foot of a "$" hangs below the line, in inches."""
    from qa_check import _pil_font
    f = _pil_font(S.fonts["arabic"] if h.ARABIC_RE.search(text) and S.fonts.get("arabic") else S.fonts[role], False, 100)
    return (max(0.0, f.getbbox(text, anchor="ls")[3] / 400) if f else 0.2 if re.search(r"[$,;gjpqyQ]", text) else 0.02) * size / 72


def _fills(d: Deck, n: int) -> list:
    """n palette slots for neighbouring blocks: the deck's field first, then colours that differ from the page and
    from each other (repeating only when the palette runs out)."""
    S = d.S
    pal = S.palette
    bg = S.bg if isinstance(S.bg, str) else "lt1"
    out = [_field(d)]
    for c in ("accent2", "accent1", "accent3", "accent6", "accent4", "accent5", "dk2", "dk1"):
        if S._dist(pal[c], pal[bg]) > 70 and all(S._dist(pal[c], pal[o]) > 70 for o in out):
            out.append(c)
    return [out[i % len(out)] for i in range(n)]


def _insight(d: Deck, s, x, y, w, hgt, insight: str, points: Sequence = ()):
    """Left column: the one-sentence takeaway, then up to 3 short supporting points."""
    S = d.S
    if insight:
        sd.text(s, S, x, y, w, 1.9, insight, size=17, color=S.ink, line=1.3)
        y += 2.0
    for i, p in enumerate(points[:3]):
        head, body = (p if isinstance(p, (tuple, list)) else (p, ""))
        sd.text(s, S, x, y, w, 0.35, head, size=12.5, role="strong", color=S.ink)
        if body:
            sd.text(s, S, x, y + 0.36, w, 0.6, body, size=11, color=S.muted, line=1.25)
        y += 1.0
    return y


def _free_head(s, S) -> tuple:
    """(x, width, top) of the header's free right part, in inches; width 0 when the title needs it all."""
    head = next((sp for sp in s.shapes if sp.is_placeholder and sp.has_text_frame and sp.text_frame.text.strip()), None)
    if head is None:
        return 0.0, 0.0, 0.0
    e, right = 914400, 0.0
    for sp in s.shapes:
        if sp is head or sp.shape_id == head.shape_id or sp.name == "Title_marker":
            for p in sp.text_frame.paragraphs:
                if p.runs and p.runs[0].font.size:
                    right = max(right, sp.left / e + _wide(S, p.text.strip(), p.runs[0].font.size.pt, "title") * 1.05 + 0.1)
    x = max(right + 0.7, 7.4)
    if right and head.left / e + head.width / e > x - 0.2:      # the title's box ends where its words end, so nothing sits on it
        head.width = int((max(right, x - 0.6) - head.left / e) * e)
    return x, max(0.0, W - S.margin - x), head.top / e + 0.04


def _standfirst(d: Deck, s, y0: float, words: str) -> bool:
    """The takeaway in the free right half of the header, level with the title's first line, so the chart below keeps the whole width.
    False when the title leaves no room for it."""
    S = d.S
    x, w, top = _free_head(s, S)
    if not words:
        return False
    z = next((z for z in (18, 17, 16, 15, 14) if _tall(S, words, w, z, line=1.25) <= y0 - top + 0.05), 0) if w >= 3.2 else 0
    if z:
        sd.text(s, S, x, top, w, _tall(S, words, w, z, line=1.25), words, size=z, color=S.ink, line=1.25)
    return bool(z)


def _answer(d: Deck, s, y0: float, value: str, label: str = "") -> bool:
    """The slide's answer, large, in the free right half of the header (see _standfirst), its label underneath. False when it has no room."""
    S = d.S
    x, w, top = _free_head(s, S)
    lh = _tall(S, label, w, 17, "strong", 1.1) if label else 0.0
    z = min(_fit(S, [value], w, 24, 88, "numeral"), (y0 - top + 0.25 - lh) * 72 / 1.16)
    if w < 2.6 or z < 34 or lh > 0.7:
        return False
    sd.text(s, S, x, top - 0.06, w + 0.1, z / 72 * 1.18, value, size=z, role="numeral", color=S.accent_text(), line=0.95)
    if label:
        sd.text(s, S, x, top - 0.02 + z / 72 * 1.14, w, lh, label, size=17, role="strong", color=S.ink, line=1.1)
    return True


# ----------------------------------------------------------------------------------------------- recipes
def _device_screen(d: Deck, s, path, lines):
    """Give a blank phone or laptop a screen, right above the picture that was placed last."""
    dev = scenery.device_of(path)
    if not dev:
        return
    pic = [sp for sp in s.shapes if sp.shape_type == 13][-1]
    e = 914400
    before = len(s.shapes._spTree)
    scenery.screen(s, d.S, dev, (pic.left / e, pic.top / e, pic.width / e, pic.height / e), lines)
    tree = s.shapes._spTree
    new = list(tree)[before:]
    at = list(tree).index(pic._element) + 1                 # under any badge that overlaps the device
    for k, el in enumerate(new):
        tree.remove(el)
        tree.insert(at + k, el)


def _hero(d: Deck, s, x, y, w, hgt, path, screen, **kw):
    if not scenery.device_of(path):
        sl.cutout_hero(s, d.S, x, y, w, hgt, path, **kw)
        return
    badges = kw.pop("badges", None)
    sl.cutout_hero(s, d.S, x, y, w, hgt, path, **kw)
    pic = [sp for sp in s.shapes if sp.shape_type == 13][-1]
    _device_screen(d, s, path, screen)
    if badges:                                               # beside the device: a card must not hide its screen
        e = 914400
        sl.float_badges(s, d.S, (pic.left / e - 0.7, pic.top / e, pic.width / e + 1.0, pic.height / e), badges,
                        bounds=(x, y, w, hgt))


def _cover_move(S) -> str:
    """The cover's second line never fades to grey: it is part of the promise."""
    return "plain" if S.title_move == "muted_tail" else S.title_move


def _two_lines(title: str, emphasis: str):
    """A cover title given as one string becomes two even lines, so it can be set large."""
    words = title.split()
    if emphasis and emphasis in title and len(title) > 26:    # a marked word in a long title: large type matters more
        emphasis = ""
    if emphasis or len(title) < 16 or len(words) < 3:
        return title, emphasis
    cut = min(range(1, len(words)), key=lambda i: max(len(" ".join(words[:i])), len(" ".join(words[i:]))))
    return " ".join(words[:cut]), " ".join(words[cut:])


_NIGHT = re.compile(r"\bnight|evening|midnight|after dark|\blate\b|\b(8|9|10|11)(:\d\d)? ?p\.?m|ليل|مساء")


def _scene_cover(d: Deck, title, emphasis, subtitle, figure, facts, kind, notes):
    """The topic drawn as a flat scene in one of five compositions: "sky" (words on the colour sky above it),
    "window" (a tall scene fills one side), "strip" (the scene runs across the top, the words stand below), "inset" (a
    framed picture on the page, the figures beside it) or "poster" (a very large title over a low, wide scene)."""
    S = d.S
    slot = _field(d)
    night = kind == "nightbus" or bool(_NIGHT.search(f"{title} {emphasis}".lower()))
    if night:                                              # a night scene needs a night sky
        slot = min(("dk1", "dk2", "accent1", slot), key=lambda c: S._lum(S.palette[c]) + (0.02 if c == "dk1" else 0))
        if S.dark:
            slot = "accent1" if S._lum(S.palette["accent1"]) < 0.12 else "dk2"
    d.scene, S._reads_rtl = kind, d.rtl
    title, emphasis = _two_lines(title, emphasis)
    look = d.variant("scene_cover", ["sky", "window", "strip", "inset", "poster"])
    T = _on_field(S, slot)
    s = d.slide(background="flat", title=title)
    figs = (([figure] if figure else []) + list(facts))[:3]
    full = W - 2 * S.margin
    two = bool(emphasis) and emphasis not in title
    lead = (1.5 if d.rtl else 1.2) * (2 if two else 1)
    if two and d.rtl and S.title_move == "highlight_word":  # the marker box behind the second line needs more room
        lead = 3.3

    def stack(U, fx, y, fw):
        for k, (v, l) in enumerate(figs):
            fs = _fit(S, [v], fw, 20, (76 if len(figs) == 1 and look == "inset" else 42) if k == 0 else 25, "numeral")
            fh = fs / 72 * 1.15
            sd.card(s, U, fx, y, fw, 0.02, fill=U.ink, radius=0, shadow=False)
            sd.text(s, U, fx, y + 0.06, fw, fh, v, size=fs, role="numeral", color=U.ink, line=0.95)
            sd.text(s, U, fx, y + 0.08 + fh, fw, 0.32, l, size=12.5, role="strong", color=U.ink)
            y += fh + 0.42

    if look == "window":
        pw = 5.7
        left = S.rng.random() < 0.4
        px = 0 if left else W - pw
        sd.card(s, S, px, 0, pw, H, fill=slot, radius=0, shadow=False)
        sy = 3.1 if figs else 1.6                          # no figures above it: the scene takes the height
        scenery.draw(s, S, kind, px, sy, pw, H - sy, on=slot, night=night)
        stack(T, px + 0.5, 0.6, 2.6)
        tx = pw + 0.6 if left else S.margin
        tw = W - pw - 0.6 - S.margin
        size, th, bw = _big_title(S, title, emphasis, tw, 66, 4.0, bool(d.rtl))
        d.cover_name(s, S, tx, w=tw)
        sd.title(s, S, title, emphasis, move=_cover_move(S), x=tx, y=1.3, w=bw, hgt=th, size=size, fitted=True)
        if subtitle:
            sd.text(s, S, tx, H - 1.45, tw, 0.8, subtitle, size=17, color=S.ink, line=1.3)
    elif look == "inset":
        ph, fx = 3.55, S.margin
        fw = 2.7 if figs else 0
        px = S.margin + (fw + 0.4 if figs else 0)
        pw = W - S.margin - px
        sd.card(s, S, px, 0.6, pw, ph, fill=slot, radius=0, shadow=False).name = f"Infographic_cover_inset_{S.type_name}"
        scenery.draw(s, S, kind, px, 0.85, pw, ph - 0.25, on=slot, night=night)
        stack(S, fx, 0.6, fw)
        y = 0.6 + ph + 0.22
        size, th, bw = _big_title(S, title, emphasis, full, 72, H - 0.75 - y - (0.45 if subtitle else 0), bool(d.rtl))
        sd.title(s, S, title, emphasis, move="plain" if d.rtl else _cover_move(S), x=S.margin, y=y, w=bw, hgt=th, size=size, fitted=True)
        if subtitle:
            sd.text(s, S, S.margin, min(H - 0.95, y + th + 0.02), full * 0.8, 0.4, subtitle, size=17, color=S.ink, line=1.2)
        d.cover_name(s, S, y=H - 0.48)
    elif look == "poster":
        sh = 2.75
        sd.card(s, S, 0, H - sh, W, sh, fill=slot, radius=0, shadow=False).name = f"Infographic_cover_poster_{S.type_name}"
        scenery.draw(s, S, kind, 0, H - sh + 0.12, W, sh - 0.12, on=slot, night=night)
        d.cover_name(s, S)
        room = H - sh - 0.95 - (1.05 if figs else 0.6 if subtitle else 0.2)
        size, th, bw = _big_title(S, title, emphasis, full, 88, room, bool(d.rtl))
        sd.title(s, S, title, emphasis, move="plain" if d.rtl else _cover_move(S), x=S.margin, y=0.95, w=bw, hgt=th, size=size, fitted=True)
        y = H - sh - (0.98 if figs else 0.6)
        sw_ = full * (0.42 if figs else 0.8)
        if subtitle:
            sd.text(s, S, S.margin, y, sw_, 0.8 if figs else 0.45, subtitle, size=16, color=S.ink, line=1.25)
        cw = (full - sw_ - 0.3) / max(1, len(figs))
        for q, (v, l) in enumerate(figs):
            fx = S.margin + sw_ + 0.3 + q * cw
            fs = _fit(S, [z[0] for z in figs], cw - 0.2, 18, 30, "numeral")
            sd.text(s, S, fx, y - 0.04, cw - 0.2, 0.5, v, size=fs, role="numeral", color=S.accent_text() if q == 0 else S.ink, line=0.95)
            sd.text(s, S, fx, y + 0.48, cw - 0.2, 0.34, l, size=min(13, _fit(S, [z[1] for z in figs], cw - 0.2, 10.5, 13, "strong")), role="strong", color=S.ink)
    elif look == "strip":
        sh = 4.0
        sd.card(s, S, 0, 0, W, sh, fill=slot, radius=0, shadow=False)
        scenery.draw(s, S, kind, 0, 0.45, W, sh - 0.45, on=slot, night=night)
        tw = full - (3.1 if figs else 0)
        size = min(_fit(S, [title, emphasis], tw, 28, 60), 2.05 * 72 / lead)
        th = size / 72 * lead + 0.25
        d.cover_name(s, T, y=0.06)                         # in the band's top edge, above the scene
        sd.title(s, S, title, emphasis, move=_cover_move(S), x=S.margin, y=sh + 0.42, w=tw, hgt=th, size=size)
        if subtitle:
            sd.text(s, S, S.margin, min(H - 0.6, sh + 0.52 + th), tw, 0.4, subtitle, size=17, color=S.ink, line=1.2)
        stack(S, W - S.margin - 2.6, sh + 0.42, 2.6)
    else:
        sd.paint_background(s, S, "flat", fill_role=slot)
        top = 3.4                                          # the words and figures end above the scene
        scenery.draw(s, S, kind, 0, top, W, H - top, on=slot, night=night)
        tw = full - (3.1 if figs else 0)
        size = min(_fit(S, [title, emphasis], tw, 30, 64), 2.05 * 72 / lead)
        th = size / 72 * lead + 0.2
        d.cover_name(s, T)
        sd.title(s, T, title, emphasis, x=S.margin, y=0.98, w=tw, hgt=th, size=size)
        if subtitle:
            sd.text(s, T, S.margin, 1.0 + th, tw, 0.45, subtitle, size=16, color=T.muted, line=1.2)
        stack(T, W - S.margin - 2.6, 0.55, 2.6)
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    if d.rtl:
        _mirror_slide(s, S)
    return s


def _word_cover(d: Deck, title, emphasis, subtitle, figs, notes):
    """A cover carried by its words and its key figure. "panel": the topic's object stands large on a colour panel with
    the figure under it; "streaks": a panel of soft light streaks; "ground": the figure and what it counts fill the foot of the page, under one rule."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    own = props.for_text(f"{title} {emphasis} {d.topic}", S=S)
    look = d.variant("word_cover", ["panel", "ground", "streaks"] if own else ["ground", "streaks"])
    s = d.slide(background="flat", title=title)
    val, lab = figs[0]
    if look in ("panel", "streaks"):
        pw = 5.2
        if look == "panel":
            sd.card(s, S, W - pw, 0, pw, H, fill=slot, radius=0, shadow=False).name = f"Infographic_cover_panel_{S.type_name}"
            ps = 3.7
            props.draw(s, S, own, W - pw + (pw - ps) / 2, 0.75, ps, on=slot)
            s.shapes[-1].name = f"Infographic_cover_object_{S.type_name}"
        else:                                               # a curtain of light in the palette, drawn for this deck
            import hero_art
            F = _on_field(S, "dk1")
            art = hero_art.render("light_streaks", S, pw, H, os.path.join(d.out_dir, f"streaks_{S.seed}.png"), dark=True)
            pic = s.shapes.add_picture(art, h.Inches(W - pw), 0, h.Inches(pw), h.Inches(H))
            pic.name = f"Infographic_cover_streaks_{S.type_name}"
            h.describe_shape(pic, "Soft vertical streaks of light")
            foot = h.shape(s, MSO_SHAPE.RECTANGLE, W - pw, H - 3.2, pw, 3.2, f="dk1")      # the figure stands on calm ground
            foot.name = "Background_tint_veil"
            h.gradn(foot, [("dk1", None, None, 0), ("dk1", None, None, 88)], ang=90, positions=[0, 55])
        fw = pw - 1.0
        ns = _fit(S, [val], fw, 48, 110, "numeral")
        nh = ns / 72 * 1.12
        sd.text(s, F, W - pw + 0.5, H - 1.15 - nh, fw, nh, val, size=ns, role="numeral", color=F.ink, line=0.9)
        s.shapes[-1].name = f"Infographic_hero_number_{S.type_name}"
        more = "\u2003\u2003".join([lab] + [f"{v} {q}" for v, q in figs[1:3]])
        sd.text(s, F, W - pw + 0.5, H - 1.12, fw, 0.7, more, size=17 if len(more) < 45 else 14, role="strong", color=F.ink, line=1.15)
        tw = W - pw - S.margin - 0.7
        size, th, bw = _big_title(S, title, emphasis, tw, 76, 4.4, bool(d.rtl))
        d.cover_name(s, S, w=tw)
        sd.title(s, S, title, emphasis, move=_cover_move(S), x=S.margin, y=1.3, w=bw, hgt=th, size=size, fitted=True)
        if subtitle:
            sd.text(s, S, S.margin, H - 1.35, tw, 0.8, subtitle, size=17, color=S.ink, line=1.3)
    else:
        _paint_field(d, s, slot, "right", quiet=True)
        full = W - 2 * S.margin
        d.cover_name(s, F)
        size, th, bw = _big_title(S, title, emphasis, full, 88, 2.9, bool(d.rtl))
        sd.title(s, F, title, emphasis, move="plain", x=S.margin, y=1.02, w=bw, hgt=th, size=size, fitted=True)
        if subtitle:
            sd.text(s, F, S.margin, 1.05 + th, full * 0.8, 0.45, subtitle, size=17, color=F.ink, line=1.25)
        y = 4.72
        sd.card(s, F, S.margin, y, full, 0.03, fill=F.ink, radius=0, shadow=False).name = f"Infographic_cover_ground_{S.type_name}"
        side = 2.1 if own and len(figs) < 3 else 0             # the topic's object closes the line
        ns = _fit(S, [val], full * 0.48, 60, 150, "numeral")
        nw = min(full * 0.5, _wide(S, val, ns, "numeral") * 1.06 + 0.4)
        nh = H - 0.35 - y
        sd.text(s, F, S.margin, y, nw, nh, val, size=ns, role="numeral", color=F.ink, anchor=MSO_ANCHOR.MIDDLE, line=0.9)
        s.shapes[-1].name = f"Infographic_hero_number_{S.type_name}"
        rest = [(None, lab)] + list(figs[1:3])
        cw = (full - nw - 0.2 - side) / len(rest)
        for i, (v, q) in enumerate(rest):
            x = S.margin + nw + 0.2 + i * cw
            if v is None:
                sd.text(s, F, x, y, cw - 0.25, nh, q, size=24 if len(q) < 30 and cw > 3 else 18, role="strong", color=F.ink, anchor=MSO_ANCHOR.MIDDLE, line=1.15)
            else:
                sd.text(s, F, x, y + nh / 2 - 0.62, cw - 0.2, 0.6, v, size=_fit(S, [z for z, _ in figs[1:3]], cw - 0.2, 20, 34, "numeral"), role="numeral", color=F.ink, line=0.95)
                sd.text(s, F, x, y + nh / 2, cw - 0.2, 0.62, q, size=14, role="strong", color=F.ink, line=1.15)
        if side:
            props.draw(s, S, own, W - S.margin - 1.95, y + (nh - 1.95) / 2, 1.95, on=slot)
            s.shapes[-1].name = f"Infographic_cover_object_{S.type_name}"
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    if d.rtl:
        _mirror_slide(s, S)
    return s


def _own_colours(d: Deck, path: Optional[str]):
    """The deck takes the colours of its own cover picture and objects, as a designer would pick them; a palette chosen in
    roll_style(palette= or brand=) stays."""
    S = d.S
    weigh = {}
    for share, files in ((1.0, [path] if path else []), (0.5, [q["path"] for q in S.kit.items][:3] if S.kit else [])):
        for f in files:
            for hue, part in sd.picture_hues(f):
                weigh[hue] = weigh.get(hue, 0) + part * share / len(files)
    old = sd.recolour(S, sorted(weigh.items(), key=lambda q: -q[1])[:4])
    if old:
        h.set_theme_colours(d.prs, {k: v for k, v in S.palette.items() if k != "mode"})
        print(f"recipes.cover: colours taken from the picture: '{S.palette_name}' instead of '{old}' (to keep it: roll_style(..., palette='{old}'))")


def cover(d: Deck, title: str, emphasis: str = "", subtitle: str = "", figure: Optional[tuple] = None,
          picture: Optional[str] = None, credit: str = "", facts: Sequence = (), notes: str = "",
          layout: Optional[str] = None, screen: Sequence[str] = (), scene: Optional[str] = None):
    """The ask in one line + the headline figure + the topic's picture (
    a file path, or words such as "delivery van" or "ai: a night bus at an empty stop": made or fetched for this deck by visuals.py; None: the topic is drawn).
    facts: up to 2 more (value, label) pairs, shown as cards on the picture. layout: "field" (a strong colour field in the topic's material, the object large
    on it; most decks) or "calm" (light page, object on a disc); rolled when left out.
    With no picture, a flat illustration of the topic (scenery.py) fills the lower half when one fits: scene=
    names it ("park", "city" ...), scene="none" turns it off. screen: up to 3 short texts for the app screen
    when picture="phone" (drawn, with a live screen)."""
    S = d.S
    d.lang(title)
    title, emphasis = _two_lines(title, emphasis)
    path = _picture_path(picture, out_dir=d.out_dir, S=d.S)
    if not d.page:
        _own_colours(d, path if path and not scenery.device_of(path) else None)
    fits = scenery.for_topic(d.topic + " " + title + " " + emphasis)
    if scene and fits and (scene == "city" != fits or (scene, fits) == ("park", "playground") or (scene in ("home", "office", "campus", "road") and fits not in (scene, "city", "home", "office", "campus", "road"))):
        print(f"recipes.cover: scene '{fits}' shows this topic, so it replaces the general '{scene}'")
        scene = fits
    art = drawings.for_topic(f"{title} {emphasis} {d.topic}") if not path and not scene and getattr(d, "kind", "") == "lesson" else None
    kind = None if path or art or scene == "none" else (scene or fits)
    if not path and getattr(d, "kind", "") != "lesson":
        d.cover_idea = " ".join(q for q in (title, emphasis) if q).strip()
    if kind:
        return _scene_cover(d, title, emphasis, subtitle, figure, facts, kind, notes)
    cut = _is_cutout(path)
    figs = ([figure] if figure else []) + list(facts)
    if path and not cut and layout != "calm":                 # a picture with a calm side carries the whole cover
        import web_photo
        from PIL import Image
        with Image.open(path) as im:
            wide = im.width / im.height >= 1.45 and im.width >= 1200
        side = web_photo.calm_side(path)
        looks = ["full"] * (wide and side in ("left", "right")) + ["frame"] * (wide and side != "right") + ["edge"] * (not wide)
        look = d.variant("picture_cover", looks)
        if look == "full":
            return _full_cover(d, title, emphasis, subtitle, figs, path, side, credit, notes)
        if look == "frame":
            return stage.frame(d, title, emphasis, path, [(f[1], "", f[0]) for f in figs[:3]] if len(figs) > 1 else (), figure if len(figs) < 2 else None,
                               credit=credit or web_photo.credit_of(path), notes=notes, cover=True, subtitle=subtitle, focus=({"left": 0.6}.get(side, 0.5), 0.5))
    if cut and not screen and not scenery.device_of(path):
        look = d.variant("object_cover", ["stage", "panel"] + ["giant"] * bool(figure and len(str(figure[0])) <= 8 and not _plugged(d, title, emphasis, path)))
        if look == "giant":
            return stage.giant(d, title, emphasis, subtitle, figs, path, notes)
        return _object_cover(d, title, emphasis, subtitle, figure, facts, path, notes, look)
    if not path and not art and (figure or facts):
        return _word_cover(d, title, emphasis, subtitle, ([figure] if figure else []) + list(facts), notes)
    layout = layout or ("field" if S.rng.random() < 0.8 else "calm")
    s = d.slide(background="flat", title=title)
    left = S.rng.random() < 0.35 if path else False          # picture side varies per deck
    pw = 5.7
    px = S.margin if left else W - S.margin - pw
    tx = S.margin + pw + 0.5 if left else S.margin
    tw = W - 2 * S.margin - pw - 0.5
    T = S
    if layout == "field":
        slot = _field(d)
        T = _on_field(S, slot)
        _paint_field(d, s, slot, "left" if left else "right")
    if path and not cut:                                     # a photo runs off the edge, full height
        ph_x = 0 if left else W - pw - S.margin * 0.5
        sl.photo_or_art(s, S, ph_x, 0, pw + S.margin * 0.5, H, photo=path, mask="rect", out_dir=d.out_dir,
                        alt=title)
        if credit:
            sl.photo_credit(s, S, credit, ph_x + 0.15, H - 0.42, pw, on_photo=True)
    elif path and layout == "field":
        _hero(d, s, px - (0.25 if left else 0.1), 0.7, pw + 0.35, H - 1.5, path, screen, backdrop=None,
                       badges=(([figure] if figure else []) + list(facts))[:3] or None, out_dir=os.path.join(d.out_dir, "cutouts"), alt=title)
    elif path:
        _hero(d, s, px, 0.6, pw, H - 1.4, path, screen, badges=(([figure] if figure else []) + list(facts))[:3] or None,
                       out_dir=os.path.join(d.out_dir, "cutouts"), alt=title)
    elif art:                                                # a lesson opens on the thing it explains
        drawings.draw(s, S, art, px, 0.75, pw, on=slot if layout == "field" else None)
        s.shapes[-1].name = f"Infographic_cover_drawing_{S.type_name}"
        if figure:                                          # the figure stands between the words and the drawing, at the foot
            num = T if layout == "field" else S
            fw = 2.7
            fz = _fit(S, [figure[0]], fw, 28, 54, "numeral")
            sd.text(s, num, px - 1.75, H - 0.98 - fz / 72 * 1.15, fw, fz / 72 * 1.15, figure[0], size=fz, role="numeral", color=num.ink, line=0.95)
            sd.text(s, num, px - 1.75, H - 0.95, fw, 0.5, figure[1], size=14, role="strong", color=num.ink, line=1.05)
    else:
        tw = W - 2 * S.margin
    size = _fit(S, [title, emphasis], tw, 28, 84 if not path else 66)
    two = bool(emphasis) and emphasis not in title
    ar = 1.28 if d.rtl else 1.05
    th = size / 72 * ar * (2 if two else 1) + 0.3
    bw = tw
    if path or art:                                         # broken over more lines, the title can fill its column
        size, th, bw = _big_title(S, title, emphasis, tw, 84, 4.2, bool(d.rtl))
    d.cover_name(s, T, tx, w=tw)
    # The words sit apart from the figures: title in the middle (or top), one line at the foot, figures as
    # cards on the picture or one giant numeral. Never a stat row under the title (hard rule 10).
    sd.title(s, T, title, emphasis, x=tx, y=1.25 if art else max(1.15, (H - th) / 2 - 0.1) if path else 1.35, w=bw, hgt=th, size=size, fitted=bool(path or art))
    figs = ([figure] if figure else []) + list(facts)
    if path and not cut and figs:
        seam = pw + S.margin * 0.5 if left else ph_x           # cards step down the seam, clear of the subject
        for k, f in enumerate(figs[:3]):
            sl.float_badges(s, S, (seam + 0.6, 6.05 - 1.12 * (min(3, len(figs)) - k), 0.01, 0.01), [f])
    foot_w = tw if not (art and figure) else px - 1.95 - tx
    if subtitle:
        sd.text(s, T, tx, H - 1.2, foot_w, 0.6, subtitle, size=15, color=T.muted, line=1.3)
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    if d.rtl:
        _mirror_slide(s, S)
    return s


def _full_cover(d: Deck, title, emphasis, subtitle, figs, path, side, credit, notes):
    """One picture over the whole cover, the words large on its calm side and nothing else in the way."""
    import web_photo
    S = d.S
    s = d.slide(background="flat", title=title)
    pic = h.masked_picture(s, path, 0, 0, W, H, kind=MSO_SHAPE.RECTANGLE)
    pic.name = f"Infographic_cover_picture_{S.type_name}"
    h.describe_shape(pic, f"Picture: {title}")
    from PIL import Image, ImageStat
    with Image.open(path) as im:                               # a bright calm side takes dark words, a dark one light words
        half = im.convert("L").crop((0, 0, im.width // 2, im.height) if side == "left" else (im.width // 2, 0, im.width, im.height))
        bright = ImageStat.Stat(half).mean[0] > 150
    lum = lambda c: S._lum(S.palette[c])
    ends = sorted(("dk1", "lt1"), key=lum)
    veil, ink = (ends[1], ends[0]) if bright else (ends[0], ends[1])
    if d.rtl:                                                   # the slide is mirrored at the end, the picture is not
        side = "left" if side == "right" else "right"
    c = sd.card(s, S, 0, 0, W, H, fill=veil, radius=0, shadow=False)
    c.name = "Background_tint_veil"
    h.gradn(c, [(veil, None, None, 88), (veil, None, None, 66), (veil, None, None, 0)], ang=0 if side == "left" else 180, positions=[0, 40, 78])
    tw = 6.7
    x = S.margin if side == "left" else W - S.margin - tw
    if emphasis and emphasis not in title:                      # one sentence in one colour: it breaks where it reads best
        title, emphasis = f"{title} {emphasis}", ""
    size, th, bw = _big_title(S, title, emphasis, tw, 80, 3.6, bool(d.rtl))
    d.cover_name(s, S, x, w=tw, color=ink)
    y = max(1.4, (H - th) / 2 - (0.55 if figs else 0.2))
    sd.title(s, S, title, emphasis, move="plain", x=x, y=y, w=bw, hgt=th, size=size, color=ink, fitted=True)
    if subtitle:
        sd.text(s, S, x, y + th + 0.12, tw - 0.4, 0.6, subtitle, size=17, color=ink, line=1.25)
    fx = x
    for k, (value, label) in enumerate([f[:2] for f in figs[:3]]):   # figures on the ground line of the picture, the first one large
        z = 44 if k == 0 else 28
        fw = max(_wide(S, value, z, "numeral"), min(2.2, _wide(S, label, 14, "body"))) + 0.35
        sd.text(s, S, fx, H - 0.95 - z / 72 * 1.2, fw, z / 72 * 1.2, value, size=z, role="numeral", color=ink, line=0.95)
        sd.text(s, S, fx, H - 0.92, max(fw, 2.2), 0.4, label, size=14, color=ink)
        fx += max(fw, 2.2) + 0.2
    note = credit or web_photo.credit_of(path)
    if note:
        sl.photo_credit(s, S, note, 0.2 if side == "right" else W - 4.2, H - 0.12, 4.0, on_photo=True)
    d.used.append("cover_picture")
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    if d.rtl:
        _mirror_slide(s, S)
    return s


def _wrap(S, text: str, size: float, w: float, role: str = "title") -> List[str]:
    """The lines PowerPoint will break a title into at this size and width (4% kept free for font differences)."""
    lines: List[str] = []
    for word in (q for q in text.split(" ") if q):           # not at a non-breaking space
        joined = f"{lines[-1]} {word}" if lines else word
        if lines and _wide(S, joined, size, role) * 1.04 <= w - 0.2:
            lines[-1] = joined
        else:
            lines.append(word)
    return lines


def _big_title(S, title: str, emphasis: str, w: float, hi: float, tall: float, arabic: bool, lines: int = 3):
    """(size, height, width) of a cover title: whole words, at most two lines for each part (one sentence: `lines`), as large as fits
    unless a somewhat smaller size breaks better. The box is drawn in to the chosen breaks. Draw it with sd.title(..., fitted=True)."""
    lead = 1.5 if arabic else 1.22
    marker = S.title_move == "highlight_word"
    said = [t for t in (title, emphasis) if t]
    most, known = (2 if emphasis else lines), {}
    for t in said:
        sd._BREAKS.pop(t, None)

    def wd(t, size):
        if t not in known:
            known[t] = _wide(S, t, 100, "title")
        return known[t] * size / 100

    def broken(parts, size, width, slack):
        """The lines of every part when the letters run `slack` times as wide as measured, or None when a part does not fit; a marked
        part is split into two even lines by sd.title itself."""
        out = []
        for i, t in enumerate(parts):
            room = (width - (0.35 if marker and i else 0.03)) / slack
            got = []
            if marker and i:
                a, b = (t, "") if wd(t, size) <= room else sd._balanced(S, t, size, room)
                got = [a, b] if b else [a]
            else:
                for q in t.split(" "):
                    if got and wd(f"{got[-1]} {q}", size) <= room:
                        got[-1] = f"{got[-1]} {q}"
                    else:
                        got.append(q)
            if len(got) > most or any(wd(q, size) > room for q in got):
                return None
            out.append(tuple(got))
        return tuple(out)

    def careless(got, size):
        """How badly a part is broken: a small word alone or at a line's end, a last line far shorter than the rest."""
        if len(got) < 2:
            return 0.0
        long, cost = [wd(q, size) for q in got], 0.0
        for i, q in enumerate(got):
            words = q.replace("\u00a0", " ").split()
            if len(words) == 1 and (sd.small(words[0]) or len(words[0]) <= 3):
                cost += 3
            elif i < len(got) - 1 and sd.small(words[-1]):
                cost += 0.7
            elif len(words) == 1 and len(words[0]) <= 5:
                cost += 0.5
        return cost + 0.8 * max(0.0, max(long) / max(0.1, long[-1]) - 2.1) + 0.3 * max(0.0, max(long) / max(0.1, min(long)) - 2.4)

    both = [said] + ([tied] if (tied := [sd.tie(t) for t in said]) != said else [])
    widths = [w - 0.1 * k for k in range(int((w - 2.5) / 0.1) + 1)] or [w]
    top, best = 0, None
    for size in range(int(hi), 19, -1):
        if top and size < 0.76 * top:
            break
        for parts in both:
            for width in widths:
                got = broken(parts, size, width, 1.04)          # the same font runs up to 4% wider or 2% narrower elsewhere
                n = sum(len(g) for g in got or ())
                if not got or n * size / 72 * lead + 0.2 > tall:
                    break                                       # narrower boxes will not fit either
                top, tight = top or size, broken(parts, size, width, 0.98)
                cost = 5 * (top - size) / top + max(sum(careless(g, size) for g in q) for q in (got, tight or got)) + 0.02 * n + 0.3 * (got != tight)
                if best is None or cost < best[0] - 1e-6:
                    best = (cost, size, parts, got, n, [width])
                elif best[1:4] == (size, parts, got) and cost < best[0] + 1e-6:
                    best[5].append(width)
    if best is None:                                            # very long words or titles: the smallest size, wrapped
        size = 20
        n = sum(len(_wrap(S, sd.tie(t), size, w)) for t in said)
        return size, size / 72 * lead * n + 0.2, w
    _, size, parts, _, n, good = best
    sd._BREAKS.update(zip(said, parts))
    return size, size / 72 * lead * n + 0.2, (good[0] + good[-1]) / 2      # the middle of the widths that break it this way


_PLUGGED = re.compile(r"electric|charging|\be-?(bus|van)|كهرب|شحن الحافل")


def _plugged(d: Deck, title: str, emphasis: str, path: str) -> bool:
    return bool(_PLUGGED.search(f"{d.topic} {title} {emphasis}".lower()) and re.search(r"bus|van|truck|lorry|coach", os.path.splitext(os.path.basename(path))[0]))


def _object_cover(d: Deck, title, emphasis, subtitle, figure, facts, path, notes, look):
    """The topic's real object, large. "stage": it stands on a floor in front of a sun, the words beside it;
    "panel": it breaks out of a colour panel onto the page."""
    import cutout
    S = d.S
    slot = _field(d)
    k = scenery._colours(S, slot)
    s = d.slide(background="flat", title=title)
    ar = cutout.aspect(path)
    figs = ([figure] if figure else []) + list(facts)
    out = os.path.join(d.out_dir, "cutouts")
    clear = [None]

    def stand(cx, base, bw, bh, on):
        """The object with its feet on `base`, on a flat shadow as wide as itself."""
        ow = min(bw, bh * ar)
        oh = ow / ar
        sh = h.shape(s, MSO_SHAPE.OVAL, cx - ow * 0.49, base - 0.2, ow * 0.98, 0.34, f=("dk1", None, None, 34))
        sh.name = "Decor_ground_shadow"
        h.describe_shape(sh, None)
        pic, box = sl._place_cutout(s, S, path, cx - ow / 2, base - oh, ow, oh, out, False, title, on=on)
        if _plugged(d, title, emphasis, path):               # an electric vehicle looks like any other: a charger and its cable say it
            ph, px = min(2.7 if look == "stage" else 2.25, oh * 0.92), box[0] - 1.05
            behind = [on, slot] if look == "stage" else [slot, S.bg if isinstance(S.bg, str) else "lt1"]
            col = max(("lt1", "dk1", "accent2", "accent6"), key=lambda c: min(S._dist(S.palette[c], S.palette[q]) for q in behind))
            lamp = max(("accent6", "accent2", "accent1", "dk1", "lt1"), key=lambda c: min(S._dist(S.palette[c], S.palette[q]) for q in (col, behind[-1] if look == "stage" else S.bg if isinstance(S.bg, str) else "lt1")))
            by = base - 0.12
            g = s.shapes.add_group_shape()
            x0, y0, x1, y1 = px + 0.62, by - ph * 0.55, box[0] + ow * 0.06, by - oh * 0.42
            pts = [(x0 + (x1 - x0) * t / 14, y0 + (y1 - y0) * t / 14 + 2.6 * (t / 14) * (1 - t / 14)) for t in range(15)]
            h.shape(g, MSO_SHAPE.ROUNDED_RECTANGLE, px, by - ph, 0.66, ph, f=col, radius=0.1)
            h.shape(g, MSO_SHAPE.ROUNDED_RECTANGLE, px + 0.11, by - ph + 0.14, 0.44, 0.42, f=lamp, radius=0.05)
            bolt = [(0.38, 1.35), (0.18, 1.0), (0.31, 1.0), (0.26, 0.7), (0.5, 1.1), (0.36, 1.1), (0.46, 1.35)]
            h.freeform(g, [(px + a, by - ph + 1.98 - b) for a, b in bolt], f=lamp)
            h.freeform(g, pts, ln=lamp, lw=4.5, closed=False)
            g.name = "Object_charger"
            h.describe_shape(g, "Charging post")
            clear[0] = box[0]                                # the title may run above the post, the small print may not
            box = (px - 0.05, box[1], box[2] + box[0] - px + 0.05, box[3])
        return pic, box

    if look == "stage":
        T = _on_field(S, slot)
        _paint_field(d, s, slot, "right")
        fy = H - 1.45
        floor = next((c for c in (k["near"], k["back"], "dk2", "lt2", "dk1") if S._dist(S.palette[c], S.palette[slot]) > 55), "dk1")
        f = sd.card(s, S, 0, fy, W, H - fy, fill=floor, radius=0, shadow=False)
        f.name = f"Infographic_object_cover_{S.type_name}"
        cx = W - 3.75
        r = 2.45
        sun = sd.card(s, S, cx - r, fy - 2 * r - 0.35, 2 * r, 2 * r, fill=k["sun"], radius=r, shadow=False)
        sun.name = "Decor_sun"
        _, box = stand(cx, fy + 0.62, 6.9, 5.7, floor)
        w = min(6.6, box[0] - S.margin - 0.15) if ar < 1 else 5.9
        if ar >= 1:                                             # a wide object is low: the words may run over its roof
            w = min(6.1, (clear[0] or box[0]) - S.margin - 0.12)
        size, th, tw = _big_title(S, title, emphasis, w, 66, 2.6 if clear[0] else 3.3 if ar >= 1 else 4.3, bool(d.rtl))
        d.cover_name(s, T, w=w)
        sd.title(s, T, title, emphasis, move=_cover_move(T), x=S.margin, y=1.08, w=tw, hgt=th, size=size, fitted=True)
        if subtitle:
            sd.text(s, T, S.margin, 1.18 + th, min(w, box[0] - S.margin - 0.1 if ar >= 1 else w), 0.75, subtitle, size=17, color=T.ink, line=1.25)
        G = _on_field(S, floor)
        fw = max(2.4, box[0] - S.margin - 0.3)
        for i, (v, l) in enumerate(figs[:2 if fw > 5.2 else 1]):
            cw = fw / (2 if fw > 5.2 and len(figs) > 1 else 1)
            vs = _fit(S, [v], cw - 0.2, 24, 44, "numeral")
            sd.text(s, G, S.margin + i * cw, fy + 0.16, cw - 0.1, vs / 72 * 1.2, v, size=vs, role="numeral", color=G.ink, line=0.95)
            sd.text(s, G, S.margin + i * cw, fy + 0.2 + vs / 72 * 1.2, cw - 0.2, 0.34, l, size=14, role="strong", color=G.ink)
    else:
        P = _on_field(S, slot)
        pw = 5.0
        c = sd.card(s, S, W - pw, 0, pw, H, fill=slot, radius=0, shadow=False)
        c.name = f"Infographic_object_cover_{S.type_name}"
        wide = ar >= 1
        base = H - 0.75
        r = 1.95
        sun = sd.card(s, S, W - pw / 2 - r, base - 2 * r - 0.9, 2 * r, 2 * r, fill=k["sun"], radius=r, shadow=False)
        sun.name = "Decor_sun"
        _, box = stand(W - 3.55 if wide else W - pw / 2 - 0.5, base, 6.7, 5.4 if not figs else 4.9, slot)
        w = W - pw - S.margin - 0.35
        size, th, tw = _big_title(S, title, emphasis, w, 66, 3.0 if wide else 4.2, bool(d.rtl))
        d.cover_name(s, S, w=w)
        sd.title(s, S, title, emphasis, move=_cover_move(S), x=S.margin, y=1.15, w=tw, hgt=th, size=size, fitted=True)
        if subtitle:
            sd.text(s, S, S.margin, H - 1.25, max(3.0, box[0] - S.margin - 0.3), 0.85, subtitle, size=17, color=S.ink, line=1.25)
        x, n = W - pw + 0.5, min(2, len(figs))
        for i, (v, l) in enumerate(figs[:n]):
            cw = (pw - 0.8) / n
            vs = _fit(S, [v], cw - 0.15, 22, 48, "numeral")
            sd.text(s, P, x + i * cw, 0.5, cw - 0.1, vs / 72 * 1.2, v, size=vs, role="numeral", color=P.ink, line=0.95)
            sd.text(s, P, x + i * cw, 0.54 + vs / 72 * 1.2, cw - 0.2, 0.6, l, size=14, role="strong", color=P.ink, line=1.1)
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    if d.rtl:
        _mirror_slide(s, S)
    return s


def _side_subject(d: Deck, kicker, title, emphasis, picture, points, source, notes, credit, screen):
    """The subject stands large on a colour field at one side; the points fill a grid on the other."""
    S = d.S
    slot = _field(d)
    s = d.slide(background="flat", title=title)
    d.used.append("cutout_callouts")
    pw = 5.2
    c = sd.card(s, S, W - pw, 0, pw, H, fill=slot, radius=0, shadow=False)
    c.name = f"Infographic_side_subject_{S.type_name}"
    path = _picture_path(picture, out_dir=d.out_dir, S=d.S)
    if _is_cutout(path):
        sl._place_cutout(s, S, path, W - pw - 0.5, 0.9, pw + 0.1, H - 1.9, os.path.join(d.out_dir, "cutouts"), alt=title)
        _device_screen(d, s, path, screen)
    else:
        sl.photo_or_art(s, S, W - pw, 0, pw, H, photo=path, mask="rect", out_dir=d.out_dir, alt=title)
        if credit:
            sl.photo_credit(s, S, credit, W - pw + 0.15, H - 0.42, pw - 0.4, on_photo=True)
    tw = W - pw - S.margin - 0.9
    y0 = sd.head(s, S, kicker, title, emphasis, x=S.margin, w=tw,
                 size=min(S.type_spec["title_size"][0], _fit(S, [title, emphasis], tw, 24, 60)))
    pts = list(points)
    cols = 2
    rows = (len(pts) + 1) // 2
    cw, rh = tw / cols, (H - 1.0 - y0 - 0.1) / max(1, rows)
    for i, p in enumerate(pts):
        x, y = S.margin + (i % cols) * cw, y0 + 0.1 + (i // cols) * rh
        mark = p[2] if len(p) > 2 and p[2] else f"{i + 1}"
        sd.card(s, S, x, y, cw - 0.3, 0.02, fill=S.ink, radius=0, shadow=False)
        sd.text(s, S, x, y + 0.1, cw - 0.3, 0.66, mark, size=34 if len(mark) <= 6 else 24, role="numeral",
                color=S.accent_text() if i == 0 else S.ink, line=0.95)
        sd.text(s, S, x, y + 0.78, cw - 0.3, 0.36, p[0], size=16, role="strong", color=S.ink)
        sd.text(s, S, x, y + 1.14, cw - 0.4, max(0.4, rh - 1.25), p[1], size=13, color=S.muted, line=1.25)
    return d.finish(s, notes, source, x=S.margin, w=tw, side_panel=True)


def around(d: Deck, kicker: str, title: str, emphasis: str, picture: Optional[str], points: Sequence,
           source: str = "", notes: str = "", credit: str = "", center: Optional[tuple] = None,
           screen: Sequence[str] = ()):
    """One big subject in the middle with 4-6 numbered points around it. points: (head, body[, figure]);
    a short figure ("62%", "3x") replaces the point's number. picture: a cutout name or path, a photo, or None
    with center=("11 days", "average payout") to lead with the key figure instead, on a band, a mosaic or a disc (it must
    be the figure the slide is about, never a count of the points; None without one). screen: texts for the smartphone's app view."""
    S = d.S
    d.lang(title)
    if not picture and S.kit:                                  # the deck has pictures of its own: build around the one these words name
        picture = stage.named(d, title, emphasis, center[1] if center else "", *[p[0] for p in points], d.topic)
    if picture:
        own = _picture_path(picture, out_dir=d.out_dir, S=S)
        n = len(points)
        looks = ["ring", "side"] if n <= 4 else ["ring"]
        if own and _is_cutout(own):                          # a thing or a person: the slide is built around its outline
            person, figs = stage.is_cut(S, own), any(len(p) > 2 and p[2] for p in points)
            looks = ["split"] if center else (["split"] * (2 <= n <= 6) + ["cascade"] * (3 <= n <= 4 and not screen) + ["dome"] * (3 <= n <= 6)
                                              + ["flank"] * (n in (4, 6, 8) and not figs and not screen) + looks)
            look = d.variant("around", looks, prefer=("split", "dome", "flank") if person else ("split", "cascade", "dome"))
        else:
            look = d.variant("around_photo", looks)
        if look in ("split", "cascade", "dome", "flank"):
            d.used.append("cutout_callouts")
            return getattr(stage, look)(d, kicker, title, emphasis, points, own, center=center, source=source, notes=notes,
                                        credit=credit, screen=screen)
        if look == "side":
            return _side_subject(d, kicker, title, emphasis, picture, points, source, notes, credit, screen)
    if not picture:                                            # a circle in the middle says nothing unless it is a share
        n, val = len(points), str(center[0]) if center else ""
        looks = ["tiles"] if not center else ["band", "tiles", "core"] + (["ring"] if re.fullmatch(r"\s*\d{1,2}(\.\d+)?\s*[%٪]\s*", val) else [])
        looks = [q for q in looks if not (q == "band" and n > 4 or q == "core" and n > 5)]
        look = d.variant("around_figure", looks)
        if look != "ring":
            return {"band": _figure_band, "tiles": _figure_tiles, "core": _core_figure}[look](
                d, kicker, title, emphasis, points, center, source, notes)
    s = d.slide(background="flat", title=title)
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin)
    d.used.append("cutout_callouts")
    pts = list(points)[:6]
    nl = (len(pts) + 1) // 2
    top, bot = y0 + 0.15, H - (1.0 if source else 0.75)
    ow = 4.5
    ox = (W - ow) / 2
    path = _picture_path(picture, out_dir=d.out_dir, S=d.S)
    fill = _field(d)
    if _is_cutout(path):
        r = min(ow, bot - top) * 0.47
        disc = sd.card(s, S, W / 2 - r, bot - 2 * r, 2 * r, 2 * r, fill=fill, radius=r, shadow=False)
        disc.name = f"Infographic_around_{S.type_name}"
        sl._place_cutout(s, S, path, ox, top - 0.1, ow, bot - top - 0.05, os.path.join(d.out_dir, "cutouts"), alt=title)
        _device_screen(d, s, path, screen)
    elif path is None:
        F = _on_field(S, fill)
        r = min(ow, bot - top) * 0.47
        cy = (top + bot) / 2
        disc = sd.card(s, S, W / 2 - r, cy - r, 2 * r, 2 * r, fill=fill, radius=r, shadow=False)
        disc.name = f"Infographic_around_{S.type_name}"
        val, lab = center or (str(len(pts)), kicker)
        part = re.fullmatch(r"\s*(\d{1,2}(?:\.\d+)?)\s*[%٪]\s*", str(val))
        if part:                                               # a share of the whole: the ring is filled to that share
            share, rim = float(part.group(1)) / 100, r * 0.2
            rest = sd.card(s, S, W / 2 - r, cy - r, 2 * r, 2 * r, fill=S.faint, radius=r, shadow=False)
            rest.name = "Ring_rest"
            disc._element.getparent().remove(disc._element)
            pt = lambda q, z: (W / 2 + z * math.sin(q * 2 * math.pi), cy - z * math.cos(q * 2 * math.pi))
            steps_ = max(6, int(90 * share))
            arc = [pt(share * q / steps_, r) for q in range(steps_ + 1)]
            disc = h.freeform(s, arc + [pt(share * q / steps_, r - rim) for q in range(steps_, -1, -1)], f=fill)
            disc.name = f"Infographic_around_ring_{S.type_name}"
            sd.card(s, S, W / 2 - r + rim, cy - r + rim, 2 * (r - rim), 2 * (r - rim), fill=S.bg if isinstance(S.bg, str) else "lt1", radius=r, shadow=False).name = "Ring_hole"
            F, r = S, r - rim
        size = _fit(S, [val], (1.45 if part else 1.6) * r, 30, 88, "numeral")
        vh = size / 72 * 1.2
        lz = 15
        if part:                                               # the words stay inside the ring
            lh_ = lambda: _tall(S, lab, 1.45 * r, lz, "strong", 1.15)
            while lz > 11.5 and lh_() > 0.62 * r:
                lz -= 0.5
            cy -= max(0.0, lh_() - 0.35) * 0.45
        sd.text(s, F, W / 2 - 0.9 * r, cy - vh * 0.75, 1.8 * r, vh, val, size=size, role="numeral", color=F.ink,
                align=PP_ALIGN.CENTER, line=0.95)
        sd.text(s, F, W / 2 - 0.75 * r, cy + vh * 0.3, 1.5 * r, 0.7, lab, size=lz, role="strong", color=F.ink,
                align=PP_ALIGN.CENTER, line=1.15)
    else:
        sl.photo_or_art(s, S, ox + 0.2, top, ow - 0.4, bot - top, photo=path, mask="arch", out_dir=d.out_dir, alt=title)
        if credit:
            sl.photo_credit(s, S, credit, ox + 0.3, bot - 0.35, ow - 0.6, on_photo=True)
    lw = ox - S.margin - 0.25
    names = None                                               # a step or place without a figure gets its object
    if path is None and nl <= 2 and not any(len(p) > 2 and p[2] for p in pts):
        names = props.pick([(p[0], p[1]) for p in pts], S)
    for i, p in enumerate(pts):
        on_left = i < nl
        k, n = (i, nl) if on_left else (i - nl, len(pts) - nl)
        rh = (bot - top) / n
        y = top + k * rh
        x = S.margin if on_left else ox + ow + 0.25
        mark = p[2] if len(p) > 2 and p[2] else f"{i + 1}"
        al = PP_ALIGN.RIGHT if on_left and not d.rtl else PP_ALIGN.LEFT      # text leans toward the subject
        ms = 34 if max(len(str(q[2])) if len(q) > 2 and q[2] else 1 for q in pts) <= 6 else 24      # one size for all
        mh, hh = 0.62, 0.36
        if n > 2:                                              # three a side: one tight group per point
            ms, mh, hh = 24, 0.42, 0.3
        if names:
            mh = min(1.0, rh - hh - 0.75)
            props.draw(s, S, names[i], x + lw - mh if al == PP_ALIGN.RIGHT or (on_left and d.rtl) else x, y, mh)
            y += 0.06
        else:
            sd.text(s, S, x, y, lw, mh, mark, size=ms, role="numeral", align=al,
                    color=S.accent_text() if i == 0 else S.ink, line=0.95)
        sd.text(s, S, x, y + mh + 0.02, lw, hh, p[0], size=15.5, role="strong", color=S.ink, align=al)
        sd.text(s, S, x, y + mh + hh + 0.04, lw, max(0.28, rh - mh - hh - 0.14), p[1], size=13 if n < 3 else 12, color=S.muted, align=al, line=1.25)
    return d.finish(s, notes, source)


def _figure_band(d: Deck, kicker, title, emphasis, points, center, source, notes):
    """The key figure runs across the page on a colour band; the points stand as columns under it."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    s = d.slide(background="flat", title=title)
    full = W - 2 * S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    pts = list(points)[:4]
    n = max(1, len(pts))
    cw = full / n
    deep = max([_tall(S, p[1], cw - 0.3, 15, line=1.25) for p in pts] or [0])
    marks = [str(p[2]) if len(p) > 2 and p[2] else "" for p in pts]
    low = min(3.0, deep + 0.55 + (0.7 if any(marks) else 0))       # what the columns need
    band = min(2.7, H - 1.0 - low - y0 - 0.35)
    bx = S.margin - 0.15 if S.frame == "rail" else 0
    c = sd.card(s, S, bx, y0 + 0.05, W - bx, band, fill=slot, radius=0, shadow=False)
    c.name = f"Infographic_figure_band_{S.type_name}"
    val, lab = center
    size = min(_fit(S, [val], full * 0.56, 44, 150, "numeral"), band * 72 * 0.72)
    vw = min(full * 0.6, _wide(S, val, size, "numeral") * 1.05 + 0.45)
    sd.text(s, F, S.margin, y0 + 0.05, vw, band, val, size=size, role="numeral", color=F.ink, anchor=MSO_ANCHOR.MIDDLE, line=0.95)
    sd.text(s, F, S.margin + vw + 0.15, y0 + 0.05, full - vw - 0.15, band, lab, size=26 if len(lab) < 60 else 20, role="strong",
            color=F.ink, anchor=MSO_ANCHOR.MIDDLE, line=1.15)
    y = y0 + band + 0.35
    ms = _fit(S, [m for m in marks if m] or ["1"], cw - 0.3, 18, 34, "numeral")
    for i, p in enumerate(pts):
        x, yy = S.margin + i * cw, y
        if i:
            sd.card(s, S, x - 0.16, y + 0.05, 0.015, H - 1.05 - y, fill=S.faint, radius=0, shadow=False)
        if any(marks):
            sd.text(s, S, x, yy, cw - 0.3, 0.62, marks[i], size=ms, role="numeral", color=S.accent_text(), line=0.95)
            yy += 0.64
        sd.text(s, S, x, yy, cw - 0.3, 0.4, p[0], size=min(19, _fit(S, [q[0] for q in pts], cw - 0.3, 14, 19, "strong")), role="strong", color=S.ink)
        sd.text(s, S, x, yy + 0.42, cw - 0.3, max(0.35, H - 1.02 - yy - 0.42), p[1], size=15 if H - 1.02 - yy - 0.42 >= deep else 13, color=S.muted, line=1.25)
    return d.finish(s, notes, source)


def _figure_tiles(d: Deck, kicker, title, emphasis, points, center, source, notes):
    """A mosaic of colour tiles: one large tile for the key figure and one for each point. Without a figure the
    points fill the mosaic and the first one takes the strong colour."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    s = d.slide(background="flat", title=title)
    full = W - 2 * S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    pts = [tuple(p) for p in points][:6]
    n, gap = len(pts), 0.12
    top, bot = y0 + 0.1, H - (1.0 if source else 0.75)
    x0, fw = S.margin, full
    if center:
        big = full * (0.36 if n > 2 else 0.5)
        c = sd.card(s, S, x0, top, big, bot - top, fill=slot, radius=0, shadow=False)
        c.name = f"Infographic_figure_tiles_{S.type_name}"
        size = _fit(S, [center[0]], big - 0.6, 40, 120, "numeral")
        vh = size / 72 * 1.2
        lh = _tall(S, center[1], big - 0.7, 20, "strong", 1.15)
        sd.text(s, F, x0 + 0.3, top + 0.25, big - 0.6, vh, center[0], size=size, role="numeral", color=F.ink, line=0.95)
        sd.text(s, F, x0 + 0.3, bot - lh - 0.25, big - 0.6, lh, center[1], size=20, role="strong", color=F.ink, line=1.15)
        x0, fw = x0 + big + gap, full - big - gap
        rows = [1] * n if n <= 3 else [2] * (n // 2) + [1] * (n % 2)
    else:
        rows = {1: [1], 2: [2], 3: [3], 4: [2, 2], 5: [2, 3], 6: [3, 3]}[max(1, n)]
    rh = (bot - top - gap * (len(rows) - 1)) / len(rows)
    marks = [str(p[2]) if len(p) > 2 and p[2] else "" for p in pts]
    narrow = (fw - gap * (max(rows) - 1)) / max(rows)
    wide = max(rows) == 1                                      # one tile per row: the figure stands beside the words
    ms = _fit(S, [m for m in marks if m] or ["1"], 2.3 if wide else narrow - 0.5, 18, 44, "numeral")
    mw = 2.5 if wide and any(marks) else 0
    mh = 0 if wide or not any(marks) else ms / 72 * 1.2 + 0.02
    names = None if any(marks) or center else props.pick([(p[0], p[1]) for p in pts])
    if names and rh > 2.0:
        mh = min(1.3, rh * 0.42)
    else:
        names = None
    tw = narrow - 0.5 - mw
    hs = _fit(S, [p[0] for p in pts], tw, 15, 22 if not center else 19, "strong")
    hh = max(_tall(S, p[0], tw, hs, "strong", 1.1) for p in pts)
    bs = next((z for z in (17, 16, 15, 14, 13) if all(_tall(S, p[1], tw, z, line=1.25) <= rh - (0.1 if wide else 0.3) - mh - hh for p in pts)), 12)
    k = 0
    for r, cols in enumerate(rows):
        cw = (fw - gap * (cols - 1)) / cols
        for q in range(cols):
            if k >= n:
                break
            p, x, y = pts[k], x0 + q * (cw + gap), top + r * (rh + gap)
            strong = not center and k == 0
            T, tone = (F, slot) if strong else (S, S.faint)
            c = sd.card(s, S, x, y, cw, rh, fill=tone, radius=0, shadow=False)
            if strong:
                c.name = f"Infographic_figure_tiles_{S.type_name}"
            if names:
                props.draw(s, S, names[k], x + 0.22, y + 0.2, mh - 0.1, on=slot if strong else None)
            elif marks[k]:
                sd.text(s, T, x + 0.25, y + (0 if wide else 0.15), (mw or cw - 0.25) - 0.25, rh if wide else mh, marks[k], size=ms, role="numeral",
                        color=T.ink if strong or center else S.accent_text(), anchor=MSO_ANCHOR.MIDDLE if wide else MSO_ANCHOR.TOP, line=0.95)
            bh = _tall(S, p[1], cw - 0.5 - mw, bs, line=1.25)
            ty = y + (rh - hh - bh) / 2 if wide else y + 0.17 + mh
            sd.text(s, T, x + 0.25 + mw, ty, cw - 0.5 - mw, hh, p[0], size=hs, role="strong", color=T.ink, line=1.1)
            sd.text(s, T, x + 0.25 + mw, ty + hh, cw - 0.5 - mw, max(0.3, min(bh + 0.05, y + rh - ty - hh)), p[1], size=bs, color=T.ink, line=1.25)
            k += 1
    return d.finish(s, notes, source)


def _core_figure(d: Deck, kicker, title, emphasis, points, center, source, notes):
    """The key figure in a huge disc running off the right edge, the points as ruled rows beside it."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    s = d.slide(background="flat", title=title)
    r, cx, cy = 3.15, W - 1.75, H / 2 + 0.1
    disc = sd.card(s, S, cx - r, cy - r, W - cx + r, 2 * r, fill=None, shadow=False)
    disc._element.getparent().remove(disc._element)
    import math
    a0 = math.acos((W - cx) / r)
    arc = [(cx + r * math.cos(a0 + (2 * math.pi - 2 * a0) * i / 60), cy + r * math.sin(a0 + (2 * math.pi - 2 * a0) * i / 60))
           for i in range(61)]
    h.freeform(s, arc, f=slot).name = f"Infographic_core_figure_{S.type_name}"
    val, lab = center
    ix, iw = cx - r + 0.6, W - cx + r - 0.95
    size = _fit(S, [val], iw, 40, 110, "numeral")
    vh = size / 72 * 1.15
    sd.text(s, F, ix, cy - vh * 0.7, iw, vh, val, size=size, role="numeral", color=F.ink, line=0.95)
    sd.text(s, F, ix, cy + vh * 0.38, iw, 0.9, lab, size=19, role="strong", color=F.ink, line=1.15)
    tw = cx - r - S.margin - 0.35
    y0 = sd.head(s, S, kicker, title, emphasis, w=tw, size=min(S.type_spec["title_size"][0],
                                                              _fit(S, [title, emphasis], tw, 24, 60)))
    pts = list(points)[:5]
    top = y0 + 0.1
    rh = (H - 1.0 - top) / max(1, len(pts))
    marks = [p[2] if len(p) > 2 and p[2] else f"{i + 1}" for i, p in enumerate(pts)]
    vw = 2.1 if any(len(p) > 2 and p[2] for p in pts) else 0.75
    ms = _fit(S, marks, vw - 0.1, 16, 34, "numeral")
    hz = 20 if rh > 0.95 else 17
    bs = next((z for z in (17, 16, 15, 14.5) if all(_tall(S, p[1], tw - vw - 0.1, z) <= rh - 0.58 for p in pts)), 13 if rh > 0.9 else 12)
    while bs > 11 and any(_tall(S, p[1], tw - vw - 0.1, bs) > rh - 0.5 for p in pts):
        bs -= 0.5
    for i, p in enumerate(pts):
        y = top + i * rh
        sd.card(s, S, S.margin, y, tw, 0.018, fill=S.ink, radius=0, shadow=False)
        sd.text(s, S, S.margin, y + 0.06, vw, rh - 0.1, marks[i], size=ms, role="numeral",
                color=S.accent_text() if i == 0 else S.ink, anchor=MSO_ANCHOR.MIDDLE, line=0.95)
        sd.text(s, S, S.margin + vw + 0.1, y + 0.1, tw - vw - 0.1, 0.38, p[0], size=hz, role="strong", color=S.ink)
        sd.text(s, S, S.margin + vw + 0.1, y + 0.5, tw - vw - 0.1, max(0.32, rh - 0.53), p[1], size=bs, color=S.muted,
                line=1.2)
    return d.finish(s, notes, source, x=S.margin, w=tw, side_panel=True)


def route(d: Deck, kicker: str, title: str, emphasis: str, stops: Sequence, insight: str = "", source: str = "",
          notes: str = ""):
    """A real line with its stops, drawn like a transit map: a bus or tram route, a trail, a supply line, a
    patient's path. stops: (name, detail[, time or distance]), 3-7 of them, in order. For places and legs; dated
    phases belong in timeline, actions in process."""
    S = d.S
    slot = _field(d)
    s = d.slide(background="flat", title=title)
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin)
    d.used.append("route")
    full = W - 2 * S.margin
    own = stage.named(d, title, emphasis, kicker, d.topic) if 3 <= len(stops) <= 6 else None
    if own and stage.drive(d, s, y0, [tuple(t) for t in stops], own, insight):
        return d.finish(s, notes, source)
    if insight:
        sd.text(s, S, S.margin, y0 + 0.02, full * 0.75, 0.7, insight, size=16, color=S.ink, line=1.25)
        y0 += 0.72
    st = [tuple(t) for t in stops][:7]
    n = len(st)
    top, bot = y0 + 0.1, H - 1.0
    mid = (top + bot) / 2
    times = [str(t[2]) if len(t) > 2 and t[2] else "" for t in st]
    # bends need room for names above and below; otherwise a straight line: times above, names below
    straight = bot - top < 3.75 or n > 6
    rise = 0 if straight else 0.36
    cw = full / n
    xs = [S.margin + (i + 0.5) * cw for i in range(n)]
    first_up = S.rng.random() < 0.5
    up = [(i % 2 == 0) == first_up for i in range(n)]
    ys = [mid - rise if u else mid + rise for u in up]
    pts = [(S.margin, ys[0])]
    for i in range(n):
        pts.append((xs[i] + (cw * 0.22 if i < n - 1 else 0), ys[i]))
        if i < n - 1:                                       # 45-degree bend halfway, then level into the next stop
            m = (xs[i] + xs[i + 1]) / 2
            pts[-1] = (m - rise, ys[i])
            pts.append((m + rise, ys[i + 1]))
    pts.append((W - S.margin, ys[-1]))
    h.freeform(s, pts, ln=slot, lw=15, closed=False).name = f"Infographic_route_{S.type_name}"
    lab_w = min(cw * 1.55, 3.0) if n > 4 and not straight else cw - 0.25     # neighbours sit on opposite sides, so labels may be wide
    ts = _fit(S, times, lab_w if straight else cw * 0.62, 16, 34, "numeral") if any(times) else 0
    th = ts / 72 * 1.2 if ts else 0
    for i, t in enumerate(st):
        end = i in (0, n - 1)
        r = 0.27 if end else 0.2
        dot = h.shape(s, MSO_SHAPE.OVAL, xs[i] - r, ys[i] - r, 2 * r, 2 * r, f=S.bg if isinstance(S.bg, str) else "lt1",
                      ln=S.ink, lw=4 if end else 3)
        dot.name = "Marker"
        lx = min(max(xs[i] - lab_w / 2, S.margin), W - S.margin - lab_w)
        dh = 0.75
        block = 0.36 + dh
        y = ys[i] - 0.39 - block if up[i] and not straight else ys[i] + 0.27 + (0.2 if straight else 0.12)
        if times[i]:                                        # the time sits across the line from the name
            tw = lab_w if straight else cw * 0.62
            ty = ys[i] - 0.42 - th if straight or not up[i] else ys[i] + 0.4
            sd.text(s, S, xs[i] - tw / 2, ty, tw, th, times[i], size=ts, role="numeral",
                    color=S.accent_text() if end else S.ink, align=PP_ALIGN.CENTER, line=0.95)
        sd.text(s, S, lx, y, lab_w, 0.36, t[0], size=17, role="strong", color=S.ink, align=PP_ALIGN.CENTER)
        sd.text(s, S, lx, y + 0.36, lab_w, dh, t[1] if len(t) > 1 else "", size=13, color=S.muted,
                align=PP_ALIGN.CENTER, line=1.2)
    return d.finish(s, notes, source)


def _proof(d: Deck, s, F, slot, val: str, x, y, w, hgt) -> bool:
    """Show the lead figure as a picture in the box: a share fills a field of 100 dots, "1 in 5" fills a row.
    Returns False when the value is neither."""
    import re
    m = re.fullmatch(r"[~≈]?\s*(\d+(?:\.\d+)?)\s*%", val.strip())
    k = re.fullmatch(r"(\d+) in (\d+)", val.strip().lower())
    if m and 0 < float(m.group(1)) <= 100:
        cols, rows, on = 10, 10, round(float(m.group(1)))
    elif k and 0 < int(k.group(1)) < int(k.group(2)) <= 10:
        cols, rows, on = int(k.group(2)), 1, int(k.group(1))
    else:
        return False
    if rows > 1 and hgt < 2.6:                              # a flat box: 20 x 5 instead
        cols, rows = 20, 5
    step = min(w / cols, hgt / rows, 0.75)
    if step < 0.13:
        return False
    dia = step * 0.74
    g = s.shapes.add_group_shape()
    top = y + hgt - rows * step
    for i in range(cols * rows):
        c, r = i % cols, i // cols
        h.shape(g, MSO_SHAPE.OVAL, x + c * step, top + r * step, dia, dia, f=F.ink if i < on else (F.ink, None, None, 24))
    g.name = f"Infographic_proof_dots_{d.S.type_name}"
    h.describe_shape(g, f"{val} shown as {on} of {cols * rows} dots")
    return True


def _hero_number(d: Deck, s, kicker, title, emphasis, stats, insight, points):
    """The lead figure at display size on a colour panel that runs off the slide; the rest as rows."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    pw = 4.9
    right = S.rng.random() < 0.5
    px = W - pw if right else 0
    panel = sd.card(s, S, px, 0, pw, H, fill=slot, radius=0, shadow=False)
    panel.name = f"Infographic_hero_number_{S.type_name}"
    val, lab = stats[0][0], stats[0][1]
    ix = px + 0.55
    iw = pw - 1.1
    size = _fit(S, [val], iw, 40, 115, "numeral")
    vh = size / 72 * 1.15
    vy = 0.75
    lh = 0.95 if len(lab) * 0.125 < iw * 2 else 1.3          # three label lines need more air above the dots
    under = vy + vh + lh + 0.2
    if not _proof(d, s, F, slot, val, ix, under, iw, H - 0.6 - under):
        kind = d.scene or scenery.for_topic(f"{d.topic} {title} {emphasis}")
        own = props.for_text(f"{lab} {title} {emphasis}", S=S)
        if own and (d.scene_panel or not d.scene) and H - under > 2.4:      # the counted thing itself, large
            ps = min(3.2, H - under - 0.55)
            props.draw(s, S, own, ix, H - 0.45 - ps, ps, on=slot)
        elif kind and not d.scene_panel:                       # the deck's own scene, once, at the foot of the panel
            scenery.draw(s, S, kind, px, H - 3.0, pw, 3.0, on=slot, seed=S.seed + 1)
            d.scene_panel = True
        else:
            vy = (H - vh - 1.1) / 2
    sd.text(s, F, ix, vy, iw, vh, val, size=size, role="numeral", color=F.ink, line=0.9)
    sd.text(s, F, ix, vy + vh + 0.05, iw, lh, lab, size=18, role="strong", color=F.ink, line=1.2)
    x = S.margin if right else pw + 0.6
    w = (W - pw - 0.6 - S.margin) if right else W - S.margin - x
    y0 = sd.head(s, S, kicker, title, emphasis, x=x, w=w, size=min(S.type_spec["title_size"][0],
                                                              _fit(S, [title, emphasis], w, 24, 60)))
    y = y0 + 0.15
    if insight:
        ih = max(0.6, _tall(S, insight, w, 14, line=1.3))
        sd.text(s, S, x, y, w, ih, insight, size=14, color=S.ink, line=1.3)
        y += ih + 0.2
    rows = [(t[0], t[1]) for t in stats[1:]] + [(p if isinstance(p, (tuple, list)) else ("", p)) for p in points]
    rows = rows[:4]
    rh = min(1.45, (H - 1.0 - y) / max(1, len(rows)))
    vw = min(2.9, max([len(r[0]) for r in rows] or [1]) * (0.38 if rh > 1.15 else 0.3) + 0.5)
    for v, l in rows:
        sd.card(s, S, x, y, w, 0.014, fill=S.faint, radius=0, shadow=False)
        sd.text(s, S, x, y + 0.12, vw, rh - 0.16, v, size=38 if rh > 1.15 else 30, role="numeral", color=S.ink, anchor=MSO_ANCHOR.MIDDLE)
        sd.text(s, S, x + vw + 0.1, y + 0.12, w - vw - 0.1, rh - 0.16, l, size=18 if rh > 1.15 else 15, color=S.ink,
                anchor=MSO_ANCHOR.MIDDLE, line=1.2)
        y += rh
    return x, w, not right


def _giant_number(d: Deck, s, kicker, title, emphasis, stats, insight, points, source, notes):
    """No panel: the lead figure fills the left half at display size, the others stand in a ruled column."""
    S = d.S
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin)
    lw = 6.6
    val, lab = stats[0][0], stats[0][1]
    avail = H - 1.05 - y0
    size = min(_fit(S, [val], lw, 60, 230, "numeral"), (avail - 1.15) / 1.05 * 72)
    vh = size / 72 * 1.05
    sd.text(s, S, S.margin, y0 + 0.05, lw, vh, val, size=size, role="numeral", color=S.accent_text(), line=0.9)
    s.shapes[-1].name = f"Infographic_giant_number_{S.type_name}"
    sd.text(s, S, S.margin, y0 + vh + 0.1, lw - 0.4, 0.85, lab, size=20, role="strong", color=S.ink, line=1.15)
    x, w = S.margin + lw + 0.35, W - 2 * S.margin - lw - 0.35
    y = y0 + 0.1
    if insight:
        sd.text(s, S, x, y, w, 1.35, insight, size=16, color=S.ink, line=1.3)
        y += 1.5
    rows = ([(t[0], t[1]) for t in stats[1:]] + [(p if isinstance(p, (tuple, list)) else ("", p)) for p in points])[:4]
    rh = min(1.3, (H - 1.05 - y) / max(1, len(rows)))
    for v, l in rows:
        sd.card(s, S, x, y, w, 0.02, fill=S.ink, radius=0, shadow=False)
        if rh < 1.15 and v:                                  # tight: figure and label share the line
            vw = min(2.2, w * 0.42)
            sd.text(s, S, x, y + 0.04, vw, rh - 0.06, v, size=_fit(S, [q[0] for q in rows], vw, 16, 28, "numeral"),
                    role="numeral", color=S.ink, anchor=MSO_ANCHOR.MIDDLE)
            sd.text(s, S, x + vw + 0.1, y + 0.04, w - vw - 0.1, rh - 0.06, l, size=13, color=S.muted,
                    anchor=MSO_ANCHOR.MIDDLE, line=1.15)
        else:
            sd.text(s, S, x, y + 0.1, w, 0.55, v, size=28, role="numeral", color=S.ink, line=0.95)
            sd.text(s, S, x, y + 0.64, w, max(0.3, rh - 0.72), l, size=13, color=S.muted, line=1.15)
        y += rh
    return d.finish(s, notes, source)


def _poster_columns(d: Deck, s, kicker, title, emphasis, stats, insight, points, source, notes):
    """Touching colour columns that grow out of the slide's lower edge, to scale, with the topic's object at the
    foot of each; the words stand beside them."""
    S = d.S
    n = len(stats)
    tw = 5.1
    x0 = S.margin + tw + 0.4
    cw = (W - 0.55 - x0) / n
    top = max(t[2] for t in stats) or 1
    full = H - 1.25                                             # the tallest column, its label above it
    names = props.pick([t[1] for t in stats], S)
    size0 = min(_fit(S, [t[0] for t in stats], cw - 0.3, 18, 60, "numeral"), 60)
    for i, (t, f) in enumerate(zip(stats, _fills(d, n))):
        F = _on_field(S, f)
        ch = full * t[2] / top
        x = x0 + i * cw
        c = sd.card(s, S, x, H - ch, cw, ch, fill=f, radius=0, shadow=False)
        if i == 0:
            c.name = f"Infographic_poster_columns_{S.type_name}"
        vh = size0 / 72 * 1.15
        sd.text(s, S, x + 0.05, H - ch - 0.68, cw - 0.1, 0.64, t[1], size=15, role="strong", color=S.ink,
                anchor=MSO_ANCHOR.BOTTOM, line=1.05)
        sd.text(s, F, x + 0.15, H - ch + 0.15, cw - 0.2, vh, t[0], size=size0, role="numeral", color=F.ink, line=0.9)
        ps = min(cw * 0.7, ch - vh - 0.5, 1.7)
        if names and ps > 0.6:
            props.draw(s, S, names[i], x + (cw - ps) / 2, H - ps - 0.22, ps, on=f)
    d.used.append("stat_columns")
    y0 = sd.head(s, S, kicker, title, emphasis, x=S.margin, w=tw,
                 size=min(S.type_spec["title_size"][0], _fit(S, [title, emphasis], tw, 18, 60)))
    _insight(d, s, S.margin, y0 + 0.15, tw - 0.3, H - y0 - 1.3, insight, points)
    return d.finish(s, notes, source, x=S.margin, w=tw, side_panel=True)


def _number_tiles(d: Deck, s, kicker, title, emphasis, stats, insight, points, source, notes):
    """A mosaic: the lead figure on a big colour tile, the others on tiles whose sizes differ."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin) + 0.05
    bot, g = H - 1.05, 0.16
    rest = [tuple(t[:2]) for t in stats[1:]][:4]
    full = W - 2 * S.margin
    lw = full * 0.42
    c = sd.card(s, S, S.margin, y0, lw, bot - y0, fill=slot, shadow=False)
    c.name = f"Infographic_number_tiles_{S.type_name}"
    val, lab = stats[0][0], stats[0][1]
    room = bot - y0 - 1.5 - (1.3 if insight else 0)
    size = min(_fit(S, [val], lw - 0.6, 44, 150, "numeral"), max(44, room / 1.1 * 72))
    vh = size / 72 * 1.1
    sd.text(s, F, S.margin + 0.3, y0 + 0.25, lw - 0.6, vh, val, size=size, role="numeral", color=F.ink, line=0.9)
    sd.text(s, F, S.margin + 0.3, y0 + 0.35 + vh, lw - 0.6, 0.9, lab, size=18, role="strong", color=F.ink, line=1.2)
    left = bot - (y0 + 0.35 + vh + 0.9) - 0.15
    marks = [props.for_text(t[1], S=S) for t in stats]
    if left - (1.2 if insight else 0) > 1.2 and marks[0]:    # the counted thing fills the big tile's corner
        ps = min(2.1, left - (1.25 if insight else 0))
        props.draw(s, S, marks[0], S.margin + lw - ps - 0.3, bot - ps - 0.25 - (1.15 if insight else 0), ps, on=slot)
    if insight and left > 0.5:
        ih = min(1.25, left - 0.08)
        iz = next((z for z in (15, 14, 13, 12.5) if _tall(S, insight, lw - 0.6, z, line=1.2) <= ih), 12)
        sd.text(s, F, S.margin + 0.3, bot - 0.22 - ih, lw - 0.6, ih, insight, size=iz, color=F.ink, line=1.2,
                anchor=MSO_ANCHOR.BOTTOM)
    x0, rw = S.margin + lw + g, full - lw - g
    rows = [rest[:1], rest[1:]] if len(rest) == 3 else [rest[:2], rest[2:]] if len(rest) == 4 else [[t] for t in rest]
    rows = [q for q in rows if q]
    rh = (bot - y0 - g * (len(rows) - 1)) / max(1, len(rows))
    for i, row in enumerate(rows):
        n = len(row)
        for k, (v, l) in enumerate(row):
            tw = (rw - g * (n - 1)) / n
            tx, ty = x0 + k * (tw + g), y0 + i * (rh + g)
            sd.card(s, S, tx, ty, tw, rh, fill=S.faint, shadow=False)
            long = len(l) > (tw - 0.5) * 9.5                  # the label wraps: leave it room
            fs = min(_fit(S, [v], tw - 0.5, 26, 88, "numeral"), rh * (26 if long else 36))
            fh = fs / 72 * 1.15
            sd.text(s, S, tx + 0.25, ty + 0.15, tw - 0.5, fh, v, size=fs, role="numeral", color=S.ink, line=0.95)
            sd.text(s, S, tx + 0.25, ty + 0.2 + fh, tw - 0.5, max(0.35, rh - fh - 0.3), l, size=14 if long or rh < 1.6 else 16, color=S.ink, line=1.2)
            own = props.for_text(l, S=S) if all(marks[1:]) else None
            ps = min(1.5, rh - fh - 0.95, tw * 0.4)
            if own and ps > 0.7 and own != marks[0]:
                props.draw(s, S, own, tx + tw - ps - 0.22, ty + rh - ps - 0.2, ps)
    return d.finish(s, notes, source)


@_moment
def numbers(d: Deck, kicker: str, title: str, emphasis: str, stats: Sequence, insight: str = "",
            points: Sequence = (), source: str = "", notes: str = ""):
    """3-5 headline figures. stats: (value, label[, weight]). Give weights ONLY when the figures are the
    same measure (e.g. empty docks by district): the deck then draws them sized (columns or bubbles).
    Mixed measures (a count, a %, money) get no weights and are drawn as a row."""
    S = d.S
    figure = lambda t: re.sub(r"[^\d.]", "", str(t).lower().replace("million", "").replace(",000", "k"))
    if stats and figure(stats[0][0]) and figure(stats[0][0]) in [figure(w) for w in f"{title} {emphasis}".split()]:
        print(f"recipes.numbers: '{stats[0][0]}' is in the title and again as the big figure; let the title say what "
              "it means instead", file=sys.stderr)
    d.lang(title)
    weighted = all(len(t) >= 3 and isinstance(t[2], (int, float)) for t in stats)
    n = len(stats)
    lead = props.for_text(f"{stats[0][1]}", S=S) or props.for_text(f"{title} {emphasis}", S=S) if 3 <= n <= 5 and not weighted else None
    if S.kit and 3 <= n <= 5:
        lead = S.kit.lead(stats[0][1], title, emphasis)
    looks = ["panel", "giant", "tiles"] if n >= 3 else ["panel", "giant"]
    looks = [o for o in looks if o != "panel" or not S.__dict__.get("_ground")]
    look = ""
    if weighted and S.kit and 3 <= n <= 5 and min(t[2] for t in stats) >= 0.3 * max(t[2] for t in stats):
        look = d.variant("weighted_kit", ["bubbles", "columns"], prefer=("bubbles",))
    elif not weighted:
        cuts = (["showcase"] if lead else []) + (["bubbles"] if lead and S.kit and max(len(str(t[1])) for t in stats) <= 48 else [])
        look = d.variant("numbers", looks + cuts, prefer=cuts if S.kit else ())
    if look == "bubbles":
        return stage.bubbles(d, d.slide(background="flat", title=title), kicker, title, emphasis, stats, insight, points, S.kit.item(lead)["path"], source, notes,
                             shares=[t[2] for t in stats] if weighted else None)
    if look == "showcase":
        others = []
        for t in stats[1:]:
            others.append(props.for_text(str(t[1]), [lead] + [o for o in others if o], S))
        return stage.showcase(d, d.slide(title=title), kicker, title, emphasis, stats, insight, points, [lead] + others, source, notes)
    s = d.slide(title=title)
    if weighted and 3 <= len(stats) <= 5 and max(len(t[1]) for t in stats) <= 22 \
            and min(t[2] for t in stats) >= 0.25 * max(t[2] for t in stats) \
            and d.variant("weighted", ["poster", "chart"]) == "poster":
        return _poster_columns(d, s, kicker, title, emphasis, stats, insight, points, source, notes)
    if not weighted:
        if look == "giant":
            return _giant_number(d, s, kicker, title, emphasis, stats, insight, points, source, notes)
        if look == "tiles":
            return _number_tiles(d, s, kicker, title, emphasis, stats, insight, points, source, notes)
        x, w, panel_left = _hero_number(d, s, kicker, title, emphasis, stats, insight, points)
        return d.finish(s, notes, source, x=x, w=w, side_panel=True)
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin)
    allowed = ["stat_columns", "bubble_cluster"] if weighted else ["kpi_strip"]
    if weighted and (min(t[2] for t in stats) < 0.45 * max(t[2] for t in stats) or max(len(t[1]) for t in stats) > 18):
        allowed = ["stat_columns"]                           # small bubbles could not hold their label at true scale
    shape = d.pick("numbers", allowed)
    cw = 3.7
    _insight(d, s, S.margin, y0 + 0.2, cw, H - y0 - 1.2, insight, points)
    x, w, hgt = S.margin + cw + 0.5, W - 2 * S.margin - cw - 0.5, H - y0 - 1.25
    if shape == "kpi_strip":
        sl.kpi_strip(s, S, x, y0 + 0.4, w, min(2.4, hgt), [tuple(t[:2]) for t in stats])
    else:
        top = max(t[2] for t in stats) or 1
        if shape == "stat_columns":
            sl.stat_columns(s, S, x, y0 + 0.55, w, hgt - 0.35, [(t[0], t[1], t[2] / top) for t in stats])
        else:
            sl.bubble_cluster(s, S, x, y0 + 0.1, w, hgt, [(t[0], t[1], max(0.2, t[2] / top)) for t in stats])
    return d.finish(s, notes, source)


def _share_bar(d: Deck, s, y0, parts, insight):
    """The whole as one slide-wide bar cut to scale, with every part's figure and note under its own cut."""
    S = d.S
    slot = _field(d)
    full = W - 2 * S.margin
    total = sum(p[1] for p in parts) or 1
    y = y0 + 0.05
    if insight:
        sd.text(s, S, S.margin, y, full * 0.72, 0.8, insight, size=17, color=S.ink, line=1.3)
        y += 0.95
    bh = max(0.7, min(1.7, H - 1.0 - y - 2.17))
    names = props.pick([p[0] for p in parts], S)
    n = len(parts)
    inks = [(S.ink, None, None, a) for a in ((62, 42, 26, 16, 10) if n > 2 else (30,))]
    x = S.margin
    lx = S.margin                                           # labels keep a readable width even under thin cuts
    minw = min(1.75, full / n)
    for i, p in enumerate(parts):
        pw = full * p[1] / total
        c = sd.card(s, S, x, y, max(0.05, pw - 0.05), bh, fill=slot if i == 0 else inks[min(i - 1, 4)], radius=0, shadow=False)
        if i == 0:
            c.name = f"Infographic_share_bar_{S.type_name}"
        if names and pw > bh * 0.9:                           # the part's own object stands in its cut
            ps = bh * 0.8
            props.draw(s, S, names[i], x + 0.2, y + bh - ps, ps, on=slot if i == 0 else None)
        left_need = minw * (n - 1 - i)
        lx = min(max(lx, x), W - S.margin - left_need - minw)
        nxt = max(x + pw, lx + minw)
        lw = min(nxt, W - S.margin - left_need) - lx - 0.12
        ty = y + bh + 0.3
        mid, foot = x + max(0.05, pw - 0.05) / 2, lx + 0.12       # the label under a narrow cut is tied to it
        shift = lx > x + 0.05 or (i == n - 1 and n > 1 and lx < x - 0.02)
        if i == n - 1 and lx < x - 0.02 and pw > 0.8:          # a short last label ends under its own cut
            shift = False
        if shift:
            to = W - S.margin - 0.2 if i == n - 1 and lx < x - 0.02 else foot
            h.freeform(s, [(mid, y + bh + 0.04), (mid, y + bh + 0.14), (to, y + bh + 0.14), (to, ty + 0.1)], ln=S.ink, lw=1.25, closed=False).name = "Leader"
        pct = f"{100 * p[1] / total:.0f}%"
        al = None
        if i == n - 1 and n > 1 and lx < x - 0.02:           # a thin last cut: its label ends where the bar ends
            al, lw = PP_ALIGN.RIGHT, W - S.margin - 0.05 - lx
        sd.text(s, S, lx, ty, lw, 0.75, pct, align=al, size=40 if p[1] == parts[0][1] else 28, role="numeral", anchor=MSO_ANCHOR.BOTTOM,
                color=S.accent_text() if i == 0 else S.ink, line=0.95)
        sd.text(s, S, lx, ty + 0.8, lw, 0.36, p[0], align=al, size=14.5, role="strong", color=S.ink)
        if len(p) > 2:
            sd.text(s, S, lx, ty + 1.16, lw, 0.66, p[2], align=al, size=14, color=S.muted, line=1.15)
        x += pw
        lx = nxt


@_moment
def pictogram(d: Deck, kicker: str, title: str, emphasis: str, rows: Sequence, item: str = "", insight: str = "",
              source: str = "", notes: str = ""):
    """People, buildings or things counted as objects: "7 in 10 schools have no library". rows: 1-4 of
    (label, count, total[, value text]); totals of 3-20. One row fills the slide, several compare. item: an object
    name (props.NAMES) or left out: then it is found from the labels and the title."""
    S = d.S
    s = d.slide(background="flat", title=title)
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin)
    d.lang(title)
    d.used.append("pictogram")
    item = item or props.first(f"{title} {emphasis}", S) or props.first(" ".join(r[0] for r in rows), S) or "person"
    rows = list(rows)[:4]
    top, bot = y0 + 0.15, H - 1.0
    if insight:
        sd.text(s, S, S.margin, top, W - 2 * S.margin, 0.5, insight, size=17, color=S.ink, line=1.25)
        top += 0.65
    slot = S.accent_text()
    slot = slot if isinstance(slot, str) else _field(d)
    bg = S.bg if isinstance(S.bg, str) else "lt1"
    off = next((c for c in ("accent3", "lt2", "accent5", "accent4", "dk2") if 28 < S._dist(S.palette[c], S.palette[bg]) < 170
                and S._dist(S.palette[c], S.palette[slot]) > 90), "accent4")
    rh = (bot - top) / len(rows)
    lw = 3.5
    n = max(int(r[2]) for r in rows)
    lines = 2 if len(rows) == 1 and n > 7 else 1
    per = -(-n // lines)
    ow = W - 2 * S.margin - lw - 0.2
    size = min(ow / per * 0.9, (rh - 0.25) / lines * 0.92)
    for i, r in enumerate(rows):
        y = top + i * rh
        if len(rows) > 1:
            sd.card(s, S, S.margin, y, W - 2 * S.margin, 0.018, fill=S.ink, radius=0, shadow=False)
        val = r[3] if len(r) > 3 and r[3] else (f"{r[1]} من {r[2]}" if d.rtl else f"{r[1]} in {r[2]}")
        fs = min(_fit(S, [val], lw - 0.2, 18, 88 if len(rows) == 1 else 44, "numeral"), (rh - 0.5) * 60)
        vh = fs / 72 * 1.15
        lh = 0.62 if len(rows) == 1 else 0.36
        ty = y + (rh - vh - lh) / 2
        sd.text(s, S, S.margin, ty, lw - 0.1, vh, val, size=fs, role="numeral", color=slot if i == 0 else S.ink, line=0.95)
        sd.text(s, S, S.margin, ty + vh, lw - 0.1, lh, r[0], size=17 if len(rows) == 1 else 15, role="strong", color=S.ink, line=1.1)
        step = ow / per
        for k in range(int(r[2])):
            px = S.margin + lw + 0.2 + (k % per) * step + (step - size) / 2
            py = y + (rh - lines * (rh - 0.2) / lines) / 2 + (k // per) * (rh - 0.2) / lines + ((rh - 0.2) / lines - size) / 2
            faded = None if k < int(r[1]) or not (S.kit and S.kit.item(item)) else "faded"
            g = props.draw(s, S, item, px, py, size, one=slot if k < int(r[1]) else off, on=faded)
            if i == 0 and k == 0:
                g.name = f"Infographic_pictogram_{S.type_name}"
    return d.finish(s, notes, source)


def _photo_split(d: Deck, title, emphasis, picture, figure, text, kicker, credit, side, source, notes, calm):
    """The photo untouched on more than half of the slide, from edge to edge, and the statement beside it on the page."""
    S = d.S
    s = d.slide(background="flat", title=title)
    pw = W * 0.56
    left = (side or random.Random(f"{S.seed}-{picture}").choice(["left", "right"])) != "right"      # where the words go
    if S.frame == "rail":
        left = True                                         # the rail frame writes the deck name down the left edge
    px, x = (W - pw, S.margin) if left else (0, pw + 0.6)
    focus = {"left": 0.78, "right": 0.22}.get(calm, 0.5)      # keep the subject, cut the empty side
    pic = h.masked_picture(s, picture, px, 0, pw, H, kind=MSO_SHAPE.RECTANGLE, focus=(focus, 0.5))
    pic.name = f"Infographic_photo_split_{S.type_name}"
    h.describe_shape(pic, f"Photo: {title}")
    tw = W - pw - S.margin - 0.6
    said = f"{title} {emphasis}" if emphasis and emphasis not in title else title      # one sentence, free to wrap in the narrow column
    longest = max(said.split(), key=len)
    size = next((z for z in range(44 if figure else 54, 23, -1) if _tall(S, said, tw, z, "title", 1.0) <= (2.6 if figure else 3.3)
                 and _wide(S, longest, z, "title") <= tw - 0.25), 24)
    y = 0.62
    if kicker:
        sd.label(s, S, x, y, tw, kicker)
        y += 0.4
    qh = _tall(S, said, tw, size, "title", 1.15 if d.rtl else 1.0) + 0.06
    sd.text(s, S, x, y, tw, qh, said, size=size, role="title", color=S.ink, line=1.2 if d.rtl else 1.0)
    y += qh
    bot = H - (1.15 if source else 0.75)
    if text:
        room = bot - y - (1.6 if figure else 0.2)
        z = next((z for z in (20, 19, 18, 17, 16, 15, 14) if _tall(S, text, tw, z, line=1.3) <= room), 13)
        sd.text(s, S, x, y + 0.15, tw, _tall(S, text, tw, z, line=1.3), text, size=z, color=S.ink, line=1.3)
        y += _tall(S, text, tw, z, line=1.3) + 0.2
    if figure:
        lh = _tall(S, figure[1], tw, 17, "strong", 1.15)
        fs = _fit(S, [figure[0]], tw, 30, min(110, max(30, (bot - y - lh - 0.2) * 72 / 1.15)), "numeral")
        fh = fs / 72 * 1.12
        sd.text(s, S, x, bot - lh - fh, tw, fh, figure[0], size=fs, role="numeral", color=S.accent_text(), line=0.9)
        sd.text(s, S, x, bot - lh, tw, lh, figure[1], size=17, role="strong", color=S.ink, line=1.15)
    if credit:
        sl.photo_credit(s, S, credit, px + pw - 4.1, H - 0.12, 4.0, on_photo=True)
    return d.finish(s, notes, source, side_panel=True, x=x, w=tw)


def photo(d: Deck, title: str, emphasis: str = "", picture: Optional[str] = None, figure: Optional[tuple] = None,
          text: str = "", kicker: str = "", credit: str = "", side: str = "", source: str = "", notes: str = "", points: Sequence = ()):
    """One photo or generated picture over the whole slide with one strong statement on its calm side: the deck's pause between
    charts, at most twice a deck. picture: a photo path, or the scene in concrete words ("tram at a wet crossing", or "ai: ..." /
    "photo: ..." to choose): then it is made or fetched, and you must look at it. figure: (value, label) set large with the statement.
    side: left | right | top, the photo's calm side (measured when left out). points: 2-4 short (head, body[, figure]) set on frosted
    glass over the picture's foot. The photographer is credited by itself."""
    import web_photo
    S = d.S
    d.lang(title)
    if not picture:
        raise ValueError('recipes.photo: say what the photo shows, in concrete words ("nurses changing shift at night"), or pass a file path')
    if not os.path.isfile(picture):
        if os.path.splitext(picture)[1].lower() in (".png", ".jpg", ".jpeg", ".webp"):
            raise ValueError(f"picture file not found: {picture}")
        import visuals
        kind, words = visuals.split(picture)
        picture = visuals.get(words, S, kind if kind in ("ai", "photo") else "auto", role="scene")["path"]
        print(f"recipes.photo: is {picture} this slide's subject, in the right country and period? Another one: "
              f"visuals.get('{words}', S, 'photo', role='scene', pick=2)")
    credit = credit or web_photo.credit_of(picture)
    d.photos.append(os.path.abspath(picture))
    calm = web_photo.calm_side(picture)
    side = side or (calm if calm != "none" else "")
    look = "frame" if points else d.variant("photo", ["split", "frame"] if calm == "none" else ["full", "split", "frame"])      # a busy photo has no quiet place for words
    if look == "frame":
        return stage.frame(d, title, emphasis, picture, points, figure, text, kicker, credit, source, notes,
                           focus=({"left": 0.7, "right": 0.3}.get(calm, 0.5), 0.5))
    if look == "split":
        return _photo_split(d, title, emphasis, picture, figure, text, kicker, credit, side, source, notes, calm)
    d._strong = d.page + 1
    side = side if side in ("left", "right", "top") else "left"
    P = copy.copy(S)                                            # words on a dark veil, in any deck
    P.palette = {**S.palette, "mode": "dark"}
    dark = min(("dk1", "dk2", "lt1"), key=lambda c: S._lum(S.palette[c]))
    light = "lt1" if dark != "lt1" else "dk1"
    s = d.slide(background="flat", title=title)
    pic = h.masked_picture(s, picture, 0, 0, W, H, kind=MSO_SHAPE.RECTANGLE)
    pic.name = f"Infographic_photo_{S.type_name}"
    h.describe_shape(pic, f"Photo: {title}")
    if d.rtl and side != "top":                                 # the slide is mirrored at the end, the photo is not
        side = "left" if side == "right" else "right"
    veil = sd.card(s, S, 0, 0, W, H, fill=dark, radius=0, shadow=False)
    veil.name = "Background_tint_veil"
    flip = side == "right"
    if side == "top":                                           # words in the sky, the subject stays clear below them
        deep = 10 if text and figure else 0                      # the words reach lower: so does the veil
        h.gradn(veil, [(dark, None, None, 90), (dark, None, None, 74 + deep), (dark, None, None, 0), (dark, None, None, 0), (dark, None, None, 82)],
                ang=90, positions=[0, 36 + deep, 66 + deep, 80 + deep // 2, 100])
    else:
        h.gradn(veil, [(dark, None, None, 90), (dark, None, None, 72), (dark, None, None, 8)], ang=180 if flip else 0,
                positions=[0, 42, 88])
    fw = 4.1 if side == "top" and (figure or text) else 0
    tw = min(8.4, W - 2 * S.margin - fw - (0.5 if fw else 0)) if side == "top" else 6.6
    x = W - S.margin - tw if flip else S.margin
    size = _fit(S, [title, emphasis], tw, 30, 58)
    two = bool(emphasis) and emphasis not in title
    th = size / 72 * (1.3 if d.rtl else 1.1) * (2 if two else 1) + 0.25
    y = 1.0 if side == "top" else 1.35 if figure else (H - th - (1.2 if text else 0)) / 2
    if kicker:
        sd.text(s, S, x, 0.6, tw, 0.35, kicker, size=13, role="strong", color=light)
    sd.title(s, S, title, emphasis, move="plain", x=x, y=y, w=tw, hgt=th, size=size, color=light)
    y += th + 0.1
    if text and side == "top" and not figure:                    # beside the statement, still in the calm sky
        sd.text(s, S, W - S.margin - fw, 1.1, fw, 1.6, text, size=19, color=light, line=1.3)
    elif text:
        sd.text(s, S, x, y, tw - 0.4, 1.0, text, size=18, color=light, line=1.3)
        y += 1.1
    if figure and side == "top":
        fs = _fit(S, [figure[0]], fw, 40, 96, "numeral")
        fh = fs / 72 * 1.15
        fx = W - S.margin - fw
        sd.text(s, S, fx, 0.95, fw, fh, figure[0], size=fs, role="numeral", color=light, line=0.9)
        sd.text(s, S, fx, 1.0 + fh, fw, 0.95, figure[1], size=18, role="strong", color=light, line=1.15)
    elif figure:
        fs = _fit(S, [figure[0]], tw, 60, 130, "numeral")
        fh = fs / 72 * 1.12
        fy = max(y, H - 1.75 - fh)
        sd.text(s, S, x, fy, tw, fh, figure[0], size=fs, role="numeral", color=light, line=0.9)
        sd.text(s, S, x, fy + fh, tw - 0.4, 0.62, figure[1], size=18, role="strong", color=light, line=1.15)
    if source:
        d.cite(s, S, source, x, tw, color=light)
    sd.deck_line(s, S, x, H - 0.42, tw, d.footer, d.page, color=light)
    if credit:
        sl.photo_credit(s, S, credit, 0.2 if flip else W - 4.2, H - 0.12, 4.0, on_photo=True)
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    if d.rtl:
        _mirror_slide(s, S)
    return s


_PEOPLE = re.compile(r"people|adult|resident|patient|student|customer|employee|staff|visitor|worker|caller|famil|household|voter|nurse|"
                     r"driver|parent|teacher|women|\bmen\b|children|member|user|شخص|سكان|طلاب|موظف|عملاء|مرضى|أسر|زوار")


def _share_field(d: Deck, s, y0, title, parts, insight):
    """One share as 100 marks, the story's part in colour, its figure beside them at display size."""
    S = d.S
    slot = _field(d)
    total = sum(p[1] for p in parts) or 1
    on = round(100 * parts[0][1] / total)
    full = W - 2 * S.margin
    lw = full * 0.36
    top, bot = y0 + 0.2, H - 1.1
    val = f"{on}%"
    fs = _fit(S, [val], lw, 70, 150, "numeral")
    vh = fs / 72 * 1.1
    sd.text(s, S, S.margin, top - 0.1, lw, vh, val, size=fs, role="numeral", color=S.accent_text(), line=0.9)
    lh = _tall(S, parts[0][0], lw - 0.2, 20, "strong")
    sd.text(s, S, S.margin, top + vh - 0.05, lw - 0.1, lh, parts[0][0], size=20, role="strong", color=S.ink, line=1.15)
    y = top + vh + lh + 0.1
    if insight and bot - y > 0.5:
        isz = next((z for z in (16, 15, 14, 13) if _tall(S, insight, lw - 0.1, z, line=1.25) <= bot - y), 12.5)
        sd.text(s, S, S.margin, y, lw - 0.1, bot - y, insight, size=isz, color=S.ink, line=1.25)
    x0, w = S.margin + lw + 0.35, full - lw - 0.35
    room = bot - top - 0.5
    cols, rows = 20, 5
    dx, dy = w / cols, room / rows
    people = bool(_PEOPLE.search(f"{title} {parts[0][0]} {parts[1][0]} {insight}".lower()))
    g = s.shapes.add_group_shape()
    for i in range(100):                                    # column by column, so the colour ends on a straight edge
        c, r = divmod(i, rows)
        c = cols - 1 - c if d.rtl else c                    # an Arabic reader starts counting at the right
        f = slot if i < on else S.faint
        x, yy, mw, mh = x0 + c * dx, top + r * dy, dx * 0.66, dy * 0.84
        if people:
            hd = min(mw * 0.62, mh * 0.34)
            h.shape(g, MSO_SHAPE.OVAL, x + (mw - hd) / 2, yy, hd, hd, f=f)
            h.shape(g, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, x, yy + hd * 1.12, mw, mh - hd * 1.12, f=f)
        else:
            h.shape(g, MSO_SHAPE.ROUNDED_RECTANGLE, x, yy, mw, mh, f=f, radius=mw * 0.3)
    g.name = f"Infographic_share_field_{S.type_name}"
    h.describe_shape(g, f"{on} of 100 marks: {parts[0][0]}")
    ly, half = top + room + 0.08, w / 2
    for k, (share, part) in enumerate(((on, parts[0]), (100 - on, parts[1]))):       # both colours are named
        sd.card(s, S, x0 + k * half, ly + 0.1, 0.2, 0.2, fill=S.faint if k else slot, radius=0.1, shadow=False)
        name = f"{part[0]}  {share}%"
        sd.text(s, S, x0 + k * half + 0.3, ly, half - 0.4, 0.4, name, size=_fit(S, [parts[0][0] + "  00%", parts[1][0] + "  00%"], half - 0.45, 11, 15, "body"),
                color=S.ink, anchor=MSO_ANCHOR.MIDDLE)


@_moment
def share(d: Deck, kicker: str, title: str, emphasis: str, parts: Sequence, center: str = "",
          center_sub: str = "", insight: str = "", source: str = "", notes: str = ""):
    """Part of a whole (shares adding to 100). parts: (label, share[, note]); the part the story is
    about first."""
    S = d.S
    s = d.slide(title=title)
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin)
    d.used.append("donut")
    own = stage.named(d, title, emphasis, center_sub, insight) if len(parts) <= 5 and not center else None
    if own and stage.slices(d, s, y0, parts, f"{center_sub}. {insight}" if center_sub and insight else insight or center_sub, own):       # the thing itself, cut to scale
        return d.finish(s, notes, source)
    grounded = bool(S.__dict__.get("_ground"))
    flat = len(parts) == 2 or grounded or d.variant("share", ["donut", "bar"]) == "bar"
    if flat and center_sub:                                 # these layouts have no ring to hold it
        insight = f"{center_sub[:1].upper()}{center_sub[1:]}: {insight}" if insight else center_sub
    if len(parts) == 2:                                     # one figure is the story: count it out instead of a two-slice ring
        _share_field(d, s, y0, f"{title} {emphasis}", parts, insight)
        return d.finish(s, notes, source)
    if flat:
        _share_bar(d, s, y0, parts, insight)
        return d.finish(s, notes, source)
    r = min(2.4, (H - y0 - 1.2) / 2)
    if not center and parts:
        center = f"{100 * parts[0][1] / (sum(p[1] for p in parts) or 1):.0f}%"
    cx = S.margin + r + 0.2
    lx = cx + r + 0.7
    lw = W - S.margin - lx
    ih = _tall(S, insight, lw, 17, line=1.25) + 0.15 if insight else 0
    row = min(1.15, (H - 1.0 - y0 - 0.15 - ih) / len(parts))
    sl.donut(s, S, cx, y0 + 0.15 + r, r, parts, center=center, center_sub=center_sub, legend_x=lx, legend_w=lw, legend_y=y0 + 0.15, row=row)
    if insight:
        iy = y0 + 0.15 + row * len(parts) + 0.12
        sd.card(s, S, lx, iy - 0.04, lw, 0.02, fill=S.ink, radius=0, shadow=False)
        sd.text(s, S, lx, iy + 0.06, lw, ih, insight, size=17, color=S.ink, line=1.25)
    return d.finish(s, notes, source)


def _process_panels(d: Deck, s, y0, steps, names):
    """Tall colour panels side by side, the step's own object large in each."""
    S = d.S
    n = len(steps)
    full = W - 2 * S.margin
    top, bot = y0 + 0.1, H - 1.0
    cw = full / n
    mh = 0.65 if any(len(t) > 2 and t[2] for t in steps) else 0.05
    need = lambda z: max(_tall(S, t[1], cw - 0.12, z, line=1.1) for t in steps)      # room for the longest text under the panels
    bz = next((z for z in (18, 17, 16, 15, 14) if bot - top - 0.7 - need(z) - mh >= 2.1), 14)
    ph = min(3.9, bot - top - 0.7 - need(bz) - mh)
    size = min(cw * 0.84, ph - 0.5)
    for i, (t, name, f) in enumerate(zip(steps, names, _fills(d, n))):
        x = S.margin + i * cw
        F = _on_field(S, f)
        c = sd.card(s, S, x, top, cw, ph, fill=f, radius=0, shadow=False)
        if i == 0:
            c.name = f"Infographic_process_panels_{S.type_name}"
        props.draw(s, S, name, x + (cw - size) / 2, top + ph - size, size, on=f)
        sd.text(s, F, x + 0.18, top + 0.1, 0.8, 0.5, f"{i + 1}", size=24, role="numeral", color=F.ink)
        sd.text(s, S, x, top + ph + 0.18, cw - 0.25, 0.42, t[0], size=_fit(S, [q[0] for q in steps], cw - 0.25, 14, 20, "strong"),
                role="strong", color=S.ink)
        met = len(t) > 2 and t[2]
        ty = top + ph + 0.64
        sd.text(s, S, x, ty, cw - 0.3, bot - ty - (0.55 if met else 0), t[1], size=bz, color=S.muted, line=1.25)
        if met:
            sd.text(s, S, x, bot - 0.52, cw - 0.3, 0.5, t[2], size=_fit(S, [q[2] for q in steps if len(q) > 2 and q[2]], cw - 0.35, 13, 22, "numeral"),
                    role="numeral", color=S.ink)


def _process_spine(d: Deck, s, y0, steps, names):
    """A full-height colour band with the step numbers; every object on its left, every text on its right."""
    S = d.S
    n = len(steps)
    slot = _field(d)
    F = _on_field(S, slot)
    top, bot = y0 + 0.05, H - 1.0
    rh = (bot - top) / n
    bw = 1.25
    size = min(rh * 0.94, 1.7)
    bx = S.margin + size + 0.5
    c = sd.card(s, S, bx, top, bw, bot - top, fill=slot, radius=0, shadow=False)
    c.name = f"Infographic_process_spine_{S.type_name}"
    tx = bx + bw + 0.4
    tw = W - S.margin - tx
    hh, big = (0.46, 24) if rh > 1.05 else (0.4, 20)
    body = 17 if all(_tall(S, t[1], tw, 17) <= rh - hh - 0.1 for t in steps) else 14
    for i, (t, name) in enumerate(zip(steps, names)):
        y = top + i * rh
        if i:                                                    # a hairline carries each step across the slide
            sd.card(s, S, tx, y, tw, 0.014, fill=S.faint, radius=0, shadow=False)
        sd.text(s, F, bx, y, bw, rh, f"{i + 1:02d}", size=min(44, rh * 34), role="numeral", color=F.ink,
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        met = f"{'،' if d.rtl else ','} {t[2]}" if len(t) > 2 and t[2] else ""
        bh = min(rh - hh - 0.08, max(0.36, _tall(S, t[1], tw, body)))
        ty = y + (rh - hh - bh) / 2
        sd.text(s, S, tx, ty, tw, hh, t[0] + met, size=big, role="strong", color=S.ink)
        sd.text(s, S, tx, ty + hh, tw, bh, t[1], size=body, color=S.muted, line=1.2)
        props.draw(s, S, name, S.margin + 0.05, y + (rh - size) / 2, size)


def _process_belt(d: Deck, s, y0, steps, names):
    """The objects stand on one line across the slide, like stations of a journey; the words hang below."""
    S = d.S
    n = len(steps)
    slot = _field(d)
    full = W - 2 * S.margin
    cw = full / n
    top, bot = y0 + 0.1, H - 1.0
    lines = max(-(-len(t[1]) * 0.118 // (cw - 0.3)) for t in steps)            # room for the longest text under the line
    mh = 0.6 if any(len(t) > 2 and t[2] for t in steps) else 0.1
    bz, th = next(((z, q) for z in (17, 16, 15, 14) for q in [max(_tall(S, t[1], cw - 0.3, z) for t in steps)] if bot - top - 1.0 - q - mh > min(cw * 0.74, 1.9)),
                  (14, 0.26 * max(2, lines)))
    size = min(cw * 0.86, 2.7, bot - top - 1.0 - th - mh)
    top += max(0.0, bot - top - size - 1.0 - th - mh) * 0.4
    bot = min(bot, top + size + 1.0 + th + mh + 0.1)
    gy = top + size + 0.12
    edge = S.margin if S.frame == "rail" else 0            # the rail frame writes the deck name down the left edge
    c = sd.card(s, S, edge, gy, W - edge, 0.16, fill=slot, radius=0, shadow=False)
    c.name = f"Infographic_process_belt_{S.type_name}"
    for i, (t, name) in enumerate(zip(steps, names)):
        x = S.margin + i * cw
        props.draw(s, S, name, x, gy - size, size)
        if i < n - 1:                                        # which way the journey runs
            ax, ay = x + cw - 0.32, gy - 0.02
            h.freeform(s, [(ax, ay - 0.1), (ax + 0.24, ay + 0.1), (ax, ay + 0.3)], f=S.ink).name = "Direction"
        ty = gy + 0.34
        met = len(t) > 2 and t[2]
        sd.text(s, S, x, ty, cw - 0.25, 0.42, f"{i + 1}  {t[0]}", size=_fit(S, ["0  " + q[0] for q in steps], cw - 0.25, 14, 20, "strong"),
                role="strong", color=S.ink)
        sd.text(s, S, x, ty + 0.46, cw - 0.3, max(0.36, bot - ty - 0.46 - (0.55 if met else 0)), t[1], size=bz, color=S.muted, line=1.25)
        if met:
            sd.text(s, S, x, bot - 0.52, cw - 0.3, 0.5, t[2], size=_fit(S, [q[2] for q in steps if len(q) > 2 and q[2]], cw - 0.35, 13, 22, "numeral"),
                    role="numeral", color=S.ink)


def _process_outputs(d: Deck, s, y0, steps, names):
    """Steps that each deliver several things: a coloured step head with its object, then one ruled line per output."""
    S = d.S
    n = len(steps)
    outs = [[t[1]] if isinstance(t[1], str) else [str(q) for q in t[1]] for t in steps]
    mets = [t[2] if len(t) > 2 else "" for t in steps]
    slot = _field(d)
    F = _on_field(S, slot)
    top, bot = y0 + 0.1, H - 1.02
    full = W - 2 * S.margin
    if n <= 4 and d.variant("process_outputs", ["columns", "rows"]) == "rows":
        rh = (bot - top) / n
        hw = 3.5
        size = _fit(S, [t[0] for t in steps], hw - (1.75 if names else 0.75), 13, 22, "strong")
        most = max(len(o) for o in outs)
        ow = (full - hw - 0.35) / most
        z = next((q for q in (17, 16, 15, 14, 13, 12) if all(_tall(S, o, ow - 0.25, q) <= rh - 0.3 for row in outs for o in row)), 11.5)
        for i, t in enumerate(steps):
            y = top + i * rh
            c = sd.card(s, S, S.margin, y, hw, rh - 0.1, fill=slot, radius=min(0.1, S.radius), shadow=False)
            c.name = f"Infographic_process_outputs_{S.type_name}" if i == 0 else "Infographic_step"
            ps = min(rh - 0.3, 1.05) if names else 0
            if names:
                props.draw(s, S, names[i], S.margin + hw - ps - 0.15, y + (rh - 0.1 - ps) / 2, ps, on=slot)
            sd.text(s, F, S.margin + 0.12, y, 0.55, rh - 0.1, str(i + 1), size=30, role="numeral", color=F.ink, anchor=MSO_ANCHOR.MIDDLE)
            sd.text(s, F, S.margin + 0.62, y, hw - 0.7 - (ps + 0.15 if ps else 0), rh - 0.1, t[0] + (f"\n{mets[i]}" if mets[i] else ""), size=size, role="strong",
                    color=F.ink, anchor=MSO_ANCHOR.MIDDLE, line=1.05)
            for k, o in enumerate(outs[i]):
                x = S.margin + hw + 0.35 + k * ow
                sd.card(s, S, x, y + 0.08, 0.03, rh - 0.26, fill=slot, radius=0, shadow=False).name = "Rule"
                sd.text(s, S, x + 0.1, y, ow - 0.15, rh - 0.1, o, size=z, color=S.ink, anchor=MSO_ANCHOR.MIDDLE, line=1.18)
        return
    gap = 0.18
    cw = (full - gap * (n - 1)) / n
    hh = 1.75 if names else 1.05
    met = 0.6 if any(mets) else 0
    most = max(len(o) for o in outs)
    tw = cw - (0.25 if names else 0.85)
    size = _fit(S, [t[0] for t in steps], tw, 12, 22, "strong")
    if not names and size < 18:                            # room for two lines beside the number
        size = next((q for q in (18, 17, 16, 15, 14) if all(_tall(S, t[0], tw, q, "strong", 1.05) <= hh - 0.1
                     and all(_wide(S, w, q, "strong") < tw - 0.22 for w in t[0].split()) for t in steps)), size)
    rh = (bot - top - hh - 0.12 - met) / most
    z = next((q for q in (17, 16, 15, 14, 13, 12) if all(_tall(S, o, cw - 0.05, q) <= rh - 0.03 for row in outs for o in row)), 11.5)
    rh = min(rh, max(_tall(S, o, cw - 0.05, z) for row in outs for o in row) + 0.5)
    for i, t in enumerate(steps):
        x = S.margin + i * (cw + gap)
        tip = 0.22
        pts = [(x, top), (x + cw, top), (x + cw + (tip if i < n - 1 else 0) * 0.7, top + hh / 2), (x + cw, top + hh), (x, top + hh), (x + (tip * 0.7 if i else 0), top + hh / 2)]
        c = h.freeform(s, pts, f=slot)
        c.name = f"Infographic_process_outputs_{S.type_name}" if i == 0 else "Infographic_step"
        if names:
            props.draw(s, S, names[i], x + cw - 1.15, top + 0.12, 0.95, on=slot)
        sd.text(s, F, x + 0.2, top + (0.1 if names else 0), 0.6, 0.7 if names else hh, str(i + 1), size=32, role="numeral",
                color=F.ink, line=0.95, anchor=MSO_ANCHOR.TOP if names else MSO_ANCHOR.MIDDLE)
        sd.text(s, F, x + (0.2 if names else 0.8), top + (hh - 0.55 if names else 0), tw, 0.45 if names else hh, t[0], size=size, role="strong",
                color=F.ink, anchor=MSO_ANCHOR.MIDDLE, line=1.0)
        y = top + hh + 0.12
        for k, o in enumerate(outs[i]):
            if k:
                sd.card(s, S, x, y + k * rh, cw - 0.05, 0.014, fill=S.faint, radius=0, shadow=False).name = "Rule"
            sd.text(s, S, x, y + k * rh + 0.04, cw - 0.05, rh - 0.08, o, size=z, color=S.ink, anchor=MSO_ANCHOR.MIDDLE, line=1.18)
        if mets[i]:
            sd.text(s, S, x, bot - 0.55, cw, 0.5, mets[i], size=_fit(S, mets, cw, 13, 22, "numeral"), role="numeral", color=S.ink)


@_moment
def process(d: Deck, kicker: str, title: str, emphasis: str, steps: Sequence, source: str = "",
            notes: str = "", icons: Optional[Sequence[str]] = None, objects=None):
    """3-5 steps. steps: (title, body[, metric]) where metric is a short figure ("6 weeks", "-8 min"). body may be a list
    of 2-4 short texts when a step has several outputs or tasks.
    When every step names something drawable (truck, kitchen, contract ...), its flat object is drawn with it;
    objects= names them yourself (props.NAMES, or "vector: hospital", "icon: signature", "3d: rocket", a file), objects=False keeps a plain layout."""
    S = d.S
    d.lang(title)
    n = len(steps)
    names = None
    several = any(not isinstance(t[1], str) for t in steps)
    if objects is not False and not icons and 3 <= n <= 5:
        names = list(objects) if objects else props.pick([(t[0], t[1] if isinstance(t[1], str) else " ".join(t[1])) for t in steps], S)
    look = ""
    if names and len(names) == n and not several:              # every step has its own object: draw the journey
        cuts = ["popout", "checker", "podium"]
        look = d.variant("process_drawn", ["panels", "belt"] + ["spine"] * (n <= 4) + cuts, prefer=cuts if S.kit else ())
    elif S.kit and objects is not False and not icons and not several and 3 <= n <= 4 and not S.__dict__.get("_ground"):
        look = d.variant("process_kit", ["cascade", "plain"], prefer=("cascade",))      # no object per step: the deck's own thing leads them
        if look == "cascade":
            d.used.append("process")
            return stage.cascade(d, kicker, title, emphasis, steps, S.kit.item(S.kit.lead(title, emphasis))["path"], source=source, notes=notes)
        look = ""
    s = d.slide(title=title)
    if look == "podium":
        d.used.append("process")
        stage.podium(d, s, kicker, title, emphasis, steps, names)
        return d.finish(s, notes, source)
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin)
    if several:
        _process_outputs(d, s, y0, steps, names if names and len(names) == len(steps) else None)
        d.used.append("process")
        return d.finish(s, notes, source)
    if look:
        {"panels": _process_panels, "belt": _process_belt, "spine": _process_spine, "popout": stage.pop_cards, "checker": stage.checker}[look](d, s, y0, steps, names)
        d.used.append("process")
        return d.finish(s, notes, source)
    shape = d.pick("process", ["winding_road", "spine_list", "numeral_rows"])
    if d.variant("process", ["shape", "columns", "shape2"]) == "columns":
        shape = "columns"
    x, w, hgt = S.margin, W - 2 * S.margin, H - y0 - 1.2
    if shape == "winding_road" and sum(str(t[2])[:1] in "$€£¥" for t in steps if len(t) > 2 and t[2]) > 1:
        shape = "columns"                                    # a budget is no journey: amounts line up in columns
    if shape == "columns":                                   # tall ruled columns, big numerals, metric at the foot
        n = max(1, len(steps))
        cw = w / n
        top, tw = y0 + 0.15, cw - 0.45
        mets = [str(t[2]) for t in steps if len(t) > 2 and t[2]]
        hz = _fit(S, [t[0] for t in steps], tw, 19, 26, "strong")
        hh = max(_tall(S, t[0], tw, hz, "strong", 1.1) for t in steps)
        room = H - 1.02 - top - 1.3 - hh - (0.8 if mets else 0.1)
        bz = next((z for z in (20, 19, 18, 17, 16, 15, 14, 13.5) if max(_tall(S, t[1], tw, z, line=1.3) for t in steps) <= room), 13)
        bh = max(_tall(S, t[1], tw, bz, line=1.3) for t in steps)
        end = min(H - 1.02, top + 1.3 + hh + bh + (0.95 if mets else 0.15))       # the rules end where the words end
        top += max(0.0, H - 1.02 - end) * 0.35
        end += max(0.0, H - 1.02 - end) * 0.35
        for i, t in enumerate(steps):
            cx = x + i * cw
            c = sd.card(s, S, cx, top, 0.02, end - top, fill=S.ink, radius=0, shadow=False)
            if i == 0:
                c.name = f"Infographic_process_columns_{S.type_name}"
            sd.text(s, S, cx + 0.22, top - 0.05, tw, 1.15, f"{i + 1}", size=66, role="numeral",
                    color=S.accent_text() if i == 0 else S.ink, line=0.95)
            sd.text(s, S, cx + 0.22, top + 1.2, tw, hh, t[0], size=hz, role="strong", color=S.ink, line=1.1)
            sd.text(s, S, cx + 0.22, top + 1.27 + hh, tw, bh, t[1], size=bz, color=S.muted, line=1.3)
            if len(t) > 2 and t[2]:
                sd.text(s, S, cx + 0.22, end - 0.6, tw, 0.6, t[2], size=_fit(S, mets, tw, 18, 28, "numeral"), role="numeral", color=S.ink)
    elif shape == "winding_road":
        sl.winding_road(s, S, x, y0 + 0.1, w, hgt, [(f"{i + 1:02d}", t[0], t[1]) + tuple(t[2:3])
                                                     for i, t in enumerate(steps)], icons=icons)
    elif shape == "spine_list":
        sl.spine_list(s, S, x + 0.4, y0 + 0.1, w - 0.8, hgt, [(f"{i + 1:02d}",) + tuple(t[:3])
                                                            for i, t in enumerate(steps)])
    else:
        sl.numeral_rows(s, S, x, y0 + 0.1, w, hgt, [(f"{i + 1:02d}", t[0] + (f"{'،' if d.rtl else ','} {t[2]}" if len(t) > 2 and t[2] else ""), t[1])
                                                    for i, t in enumerate(steps)], side="left")      # the number leads its step
    return d.finish(s, notes, source)


def _switches(d: Deck, s, x, y, w, hgt, rows, labels):
    """All or nothing (40 markets on diesel -> none): on a scale both ends look alike, so the two counts carry the slide."""
    S = d.S
    rh = hgt / len(rows)
    texts = [(str(r[4]) if len(r) > 4 else f"{r[1]}", str(r[5]) if len(r) > 5 else f"{r[2]}") for r in rows]
    half = (w - 1.3) / 2
    size = min(_fit(S, [q for p in texts for q in p], half, 30, 110, "numeral"), (rh - 0.95) * 72 / 1.15)
    nh = size / 72 * 1.15
    for i, (r, (a, b)) in enumerate(zip(rows, texts)):
        ty = y + i * rh
        if i:
            sd.card(s, S, x, ty, w, 0.015, fill=S.faint, radius=0, shadow=False)
        sd.text(s, S, x, ty + 0.12, w, 0.4, r[0], size=18, role="strong", color=S.ink)
        sd.text(s, S, x, ty + 0.5, half, nh, a, size=size, role="numeral", color=S.muted, line=0.95)
        if i == 0:
            s.shapes[-1].name = f"Infographic_switch_{S.type_name}"
        aw = min(half, _wide(S, a, size, "numeral") * 1.05 + 0.3)
        h.path_arrow(s, [(x + aw + 0.1, ty + 0.5 + nh / 2), (x + half + 1.05, ty + 0.5 + nh / 2)], c=S.ink, w=3).name = "Changes_to"
        sd.text(s, S, x + half + 1.3, ty + 0.5, half, nh, b, size=size, role="numeral", color=S.accent_text(), line=0.95)
        if rh - 0.5 - nh > 0.3:
            sd.text(s, S, x, ty + 0.5 + nh, half, 0.32, labels[0], size=13, color=S.muted)
            sd.text(s, S, x + half + 1.3, ty + 0.5 + nh, half, 0.32, labels[1], size=13, color=S.muted)


def today_vs_target(d: Deck, kicker: str, title: str, emphasis: str, rows: Sequence, insight: str = "",
                    labels=None, source: str = "", notes: str = ""):
    """Baseline -> target per measure. rows: (label, today, target[, scale_max[, today_text, target_text]]); without scale_max the
    scale ends at 100 when every value is 100 or less (percentages), else a little above the row's larger value."""
    S = d.S
    most = max((float(v) for r in rows for v in r[1:3]), default=100.0)
    rows = [tuple(r) if len(r) > 3 and r[3] else (*r[:3], 100 if most <= 100 else max(float(r[1]), float(r[2])) * 1.1, *r[4:]) for r in rows]
    s = d.slide(title=title)
    y0 = sd.head(s, S, kicker, title, emphasis, w=8.4 if emphasis else W - 2 * S.margin)
    d.used.append("dumbbell")
    d.lang(title)
    labels = labels or (d.L("today"), d.L("target"))
    cw = 3.5 if insight else 0
    if insight:
        _insight(d, s, S.margin, y0 + 0.25, cw, 3, insight)
    x = S.margin + (cw + 0.5 if cw else 0)
    if len(rows) <= 3 and all({float(r[1]), float(r[2])} == {0.0, float(r[3])} for r in rows):
        _switches(d, s, x, y0 + 0.1, W - S.margin - x, H - y0 - 1.15, rows, labels)
        return d.finish(s, notes, source)
    sl.dumbbell(s, S, x, y0 + 0.2, W - S.margin - x, H - y0 - 1.3, rows, labels=labels)
    return d.finish(s, notes, source)


def growth(d: Deck, kicker: str, title: str, emphasis: str, periods, series_names, values, unit: str = "",
           target=None, target_label="", forecast_from=None, source: str = "", notes: str = ""):
    """Growth over time as stacked columns (values[i][k] = series k in period i)."""
    S = d.S
    s = d.slide(title=title)
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin)
    d.used.append("build_up")
    sl.build_up(s, S, S.margin, y0 + 0.1, W - 2 * S.margin, H - y0 - 1.25, periods, series_names, values,
                unit=unit, target=target, target_label=target_label or d.L("target"), forecast_from=forecast_from,
                plan_label=d.L("plan"))
    return d.finish(s, notes, source)


def _heading(S, texts: Sequence[str], w: float, size: float, lines: int = 2) -> tuple:
    """(size, height) for headings that stand side by side: the largest size at which each fits in `lines` lines."""
    for z in range(int(size), 12, -1):
        if max(len(_wrap(S, t, z, w, "strong")) for t in texts) <= lines:
            break
    return z, max(_tall(S, t, w, z, "strong", 1.1) for t in texts)


def _timeline_band(d: Deck, s, y0, phases, slot, F):
    """One thick band split into the phases, dates on the band, the work hanging below each part."""
    S = d.S
    n = len(phases)
    full = W - 2 * S.margin
    cw = full / n
    by, bh, drop = y0 + 0.35, 1.25, 0.4
    names = props.pick([(p[1], p[2]) for p in phases], S)
    rows = max(len(_wrap(S, p[2], 14, cw - 0.4, "body")) for p in phases)
    tz, th = _heading(S, [p[1] for p in phases], cw - 0.4, 18)       # the longest step name decides where the texts start
    spare = H - 1.1 - (y0 + 0.95 + 0.2 + 0.14 + th) - rows * 14 / 72 * 1.3 - 0.1      # what the longest text leaves for the objects
    if names and spare >= 0.8:                                  # each phase's object stands on the band
        ps = min(1.45, cw * 0.6, spare - 0.05)
        by, bh, drop = y0 + ps + 0.05, 0.95, 0.2
        for i, name in enumerate(names):
            props.draw(s, S, name, S.margin + i * cw + 0.2, by - ps, ps)
    size = _fit(S, [p[0] for p in phases], cw - 0.45, 14, 30, "numeral")
    for i, (when, t, b) in enumerate(phases):
        x = S.margin + i * cw
        last = i == (n - 1 if d.lead_date is None else d.lead_date)
        T = F if last else S
        c = h.shape(s, MSO_SHAPE.PENTAGON if i == n - 1 else MSO_SHAPE.RECTANGLE, x, by, cw - (0 if i == n - 1 else 0.06), bh,
                    f=slot if last else S.faint)
        if i == 0:
            c.name = f"Infographic_timeline_{S.type_name}"
        sd.text(s, T, x + 0.2, by, cw - 0.45, bh, when, size=size, role="numeral", color=T.ink, anchor=MSO_ANCHOR.MIDDLE)
        sd.card(s, S, x + 0.2, by + bh, 0.02, drop, fill=S.ink, radius=0, shadow=False)
        sd.text(s, S, x + 0.2, by + bh + drop + 0.1, cw - 0.4, th, t, size=tz, role="strong", color=S.ink, line=1.1)
        sd.text(s, S, x + 0.2, by + bh + drop + 0.14 + th, cw - 0.4, max(0.6, H - 1.02 - by - bh - drop - 0.14 - th), b, size=14, color=S.muted,
                line=1.3)


def _timeline_rows(d: Deck, s, y0, phases, slot, F):
    """A ruled schedule: big dates on the left, the work beside them, the finish on a colour bar."""
    S = d.S
    n = len(phases)
    full = W - 2 * S.margin
    top = y0 + 0.05
    rh = (H - 1.02 - top) / n
    dw = 3.3
    size = min(_fit(S, [p[0] for p in phases], dw - 0.4, 16, 40, "numeral"), rh * 34)
    for i, (when, t, b) in enumerate(phases):
        y = top + i * rh
        last = i == (n - 1 if d.lead_date is None else d.lead_date)
        T = F if last else S
        c = sd.card(s, S, S.margin, y, full, rh if last else 0.02, fill=slot if last else S.ink, radius=0, shadow=False)
        if i == 0:
            c.name = f"Infographic_timeline_{S.type_name}"
        sd.text(s, T, S.margin + 0.2, y, dw - 0.3, rh, when, size=size, role="numeral", color=T.ink, anchor=MSO_ANCHOR.MIDDLE)
        sd.text(s, T, S.margin + dw, y, 3.6, rh, t, size=19, role="strong", color=T.ink, anchor=MSO_ANCHOR.MIDDLE, line=1.1)
        sd.text(s, T, S.margin + dw + 3.8, y, full - dw - 4.0, rh, b, size=14, color=T.ink if last else S.muted,
                anchor=MSO_ANCHOR.MIDDLE, line=1.25)


def _land(d: Deck, picture: str) -> tuple:
    """(object, None) or (None, landscape with a transparent sky) for a timeline's picture; (None, None) when it is neither."""
    import cutout
    S = d.S
    out = os.path.join(d.out_dir, "cutouts")
    if os.path.isfile(picture) or S.kit and S.kit.item(picture):
        path = _picture_path(picture, S=S)
    else:
        import visuals
        kind, words = visuals.split(picture)
        if kind not in ("auto", "ai"):
            path = _picture_path(picture, out_dir=d.out_dir, S=S)
        else:
            try:
                path = visuals.get(words, S, kind, role="horizon")["path"]
            except RuntimeError as e:
                print(f"recipes.timeline: no picture of '{words}'. {e}")
                return None, None
    if not path:
        return None, None
    if _is_cutout(path):
        from PIL import Image
        with Image.open(path) as im:
            ar = im.width / im.height
            a = im.getchannel("A").point(lambda v: 255 if v > 60 else 0)
            a.thumbnail((200, 200))
            box = a.crop((0, int(a.height * 0.8), a.width, a.height)).getbbox() or (0, 0, 0, 0)
        if ar < 1.4 or box[0] > 2 or box[2] < a.width - 2:      # it does not run from edge to edge: a thing, not a land
            return path, None
        return None, path
    land = cutout.skyline(path, out)
    if not land:
        print(f"recipes.timeline: {os.path.basename(path)} has no plain sky, so the dates cannot stand behind it. Ask for a picture with "
              'visuals.ai_prompt("<landscape or row of things>", S, role="horizon")')
    return None, land


@_moment
def timeline(d: Deck, kicker: str, title: str, emphasis: str, phases: Sequence, source: str = "",
             notes: str = "", picture: Optional[str] = None, credit: str = ""):
    """Dated phases. phases: (when, title, body), e.g. ("Q2 2027", "Fit-out", "Benches, power, storage").
    picture: a landscape, a street or a row of the topic's things under a plain white or transparent sky (words, or a file made with
    visuals.ai_prompt(..., role="horizon")): the dates then rise from behind it. An object or person (cut-out, or a name from the kit)
    stands in a grid of dates instead."""
    S = d.S
    d.lang(title)
    n = max(1, len(phases))
    d.lead_date = _named([p[:2] for p in phases], title, emphasis)       # "First night in June 2027": that date takes the colour, not the last
    path, land = _land(d, picture) if picture else (None, None)
    if land and 2 <= n <= 5:
        d.used.append("timeline")
        return stage.horizon(d, kicker, title, emphasis, phases, land, source=source, notes=notes, credit=credit)
    names = props.pick([(p[1], p[2]) for p in phases], S) if S.kit and 3 <= n <= 5 else None
    looks = ["steps", "band"] + ["rows"] * (n <= 4) + ["podium"] * bool(names)
    grid = 4 <= n <= 6 and (path or S.kit and not S.__dict__.get("_ground")) and (n == 4 or d.lead_date in (None, n - 1))
    look = d.variant("timeline", looks + ["cells"] * bool(grid), prefer=("cells", "podium") if S.kit else ()) if not (path and 4 <= n <= 6) else "cells"
    if look == "cells":
        d.used.append("timeline")
        path = path or S.kit.item(S.kit.lead(phases[-1][1], title, emphasis))["path"]
        return stage.cells(d, kicker, title, emphasis, phases, path, source=source, notes=notes, credit=credit)
    s = d.slide(title=title)
    if look == "podium":
        d.used.append("timeline")
        stage.podium(d, s, kicker, title, emphasis, phases, names, dated=True)
        return d.finish(s, notes, source)
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin)
    slot = _field(d)
    F = _on_field(S, slot)
    if look != "steps":
        d.used.append("timeline")
        (_timeline_band if look == "band" else _timeline_rows)(d, s, y0, phases, slot, F)
        return d.finish(s, notes, source)
    gap = 0.14
    cw = (W - 2 * S.margin - gap * (n - 1)) / n
    bot = H - 1.02                                               # clear of the source and any large page number
    top0 = y0 + 0.15
    size = _fit(S, [p[0] for p in phases], cw - 0.4, 15, 30, "numeral")
    big = n <= 3                                                # wide cards carry larger words, not empty space
    tz, th = _heading(S, [p[1] for p in phases], cw - 0.4, 22 if big else 16)
    th = max(th, 0.6 if big else 0.42)
    head_ = 0.2 + size / 72 * 1.3 + 0.12 + th + 0.04
    room = bot - top0 - 0.34 * (n - 1) - head_ - 0.2
    bs = next((z for z in (18, 17, 16, 15, 14, 13.5) if all(_tall(S, p[2], cw - 0.4, z, line=1.3) <= room for p in phases)), 13)
    need = head_ + max(_tall(S, p[2], cw - 0.4, bs, line=1.3) for p in phases) + 0.3
    rise = min(0.8, max(0.3 if n < 5 else 0.22, (bot - top0 - need) / max(1, n - 1)))   # a real climb, no half-empty cards
    tight = bot - (top0 + (n - 1) * rise) - 0.2 - size / 72 * 1.3 - 0.12 - max(th, 0.62) - (1.45 if big else 1.05) - 0.12
    names = props.pick([(p[1], p[2]) for p in phases], S) if n <= 4 and tight > 0.7 else None      # on all cards or none
    for i, (when, t, b) in enumerate(phases):
        x = S.margin + i * (cw + gap)
        top = top0 + (n - 1 - i) * rise
        last = i == (n - 1 if d.lead_date is None else d.lead_date)      # the finish carries the colour, or the date the title names
        T = F if last else S
        c = sd.card(s, S, x, top, cw, bot - top, fill=slot if last else S.faint, shadow=False)
        if i == 0:
            c.name = f"Infographic_timeline_{S.type_name}"
        sd.text(s, T, x + 0.22, top + 0.2, cw - 0.4, size / 72 * 1.3, when, size=size, role="numeral", color=T.ink)
        ty = top + 0.2 + size / 72 * 1.3 + 0.12
        sd.text(s, T, x + 0.22, ty, cw - 0.4, th, t, size=tz, role="strong", color=T.ink, line=1.1)
        sd.text(s, T, x + 0.22, ty + th + 0.04, cw - 0.4, bot - ty - th - 0.18, b, size=bs,
                color=T.muted, line=1.3)
        ps = min(1.25, tight)
        if names:                                  # the phase's object stands in the card's free corner
            props.draw(s, S, names[i], x + cw - ps - 0.22, bot - ps - 0.18, ps, on=slot if last else None)
    d.used.append("timeline")
    return d.finish(s, notes, source)


def _risk_cards(d: Deck, s, y0, items):
    """One column per risk: the threat on top, the answer on a colour block below it."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    heads = d.L("risk_headers")
    n = len(items)
    g = 0.2
    cw = (W - 2 * S.margin - g * (n - 1)) / n
    top, bot = y0 + 0.05, H - 1.02
    iw = cw - 0.44
    ts = 20 if n < 4 else 18
    tagged = any(len(t) > 3 for t in items)
    ty = top + (0.5 if tagged else 0.22)
    for ts, bz, az in ((ts, 16, 18), (ts, 15, 17), (ts, 14, 16), (17, 13, 15), (15, 12.5, 14), (14, 12, 13), (13, 11, 12)):
        th = max(_tall(S, t[0], iw, ts, "strong", 1.05) for t in items)      # the largest sizes at which every card holds its words
        bh = max(_tall(S, t[1], iw, bz, line=1.25) for t in items)
        ah = max(_tall(S, t[2], iw, az, "strong") for t in items)
        if ty - top + th + bh + 0.2 + ah + 0.62 <= bot - top:
            break
    need = ty - top + th + bh + 0.2                             # what the threat needs; the answer takes the rest
    mid = top + min(max(need, (bot - top) * 0.42), bot - top - ah - 0.62)
    ps = min(1.25, bot - mid - 0.5 - ah - 0.15)
    names = [props.for_text(t[0], S=S) for t in items] if ps >= 0.85 else None      # the risk's own name must call for it
    names = names if names and all(names) and len(set(names)) == n else None
    for i, t in enumerate(items):
        x = S.margin + i * (cw + g)
        c = sd.card(s, S, x, top, cw, mid - top, fill=S.faint, radius=0, shadow=False)
        if i == 0:
            c.name = f"Infographic_risk_cards_{S.type_name}"
        if len(t) > 3:
            sd.label(s, S, x + 0.22, top + 0.16, iw, f"{heads[0]}\u2003{t[3]}")
        sd.text(s, S, x + 0.22, ty, iw, th, t[0], size=ts, role="strong", color=S.ink, line=1.05)
        sd.text(s, S, x + 0.22, ty + th + 0.02, iw, mid - ty - th - 0.08, t[1], size=bz, color=S.muted, line=1.25)
        sd.card(s, S, x, mid, cw, bot - mid, fill=slot, radius=0, shadow=False)
        sd.label(s, F, x + 0.22, mid + 0.16, iw, heads[2], color=F.ink)
        sd.text(s, F, x + 0.22, mid + 0.48, iw, ah, t[2], size=az, role="strong", color=F.ink, line=1.2)
        if names:                                               # the thing at risk stands at the foot of the answer
            props.draw(s, S, names[i], x + cw - ps - 0.2, bot - ps - 0.12, ps, on=slot)


def _risk_panel(d: Deck, kicker, title, emphasis, items, source, notes):
    """The worries on the page, the answers beside them on a colour panel that fills the right side, row by row."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    heads = d.L("risk_headers")
    s = d.slide(background="flat", title=title)
    px = W * 0.54
    lw = px - S.margin - 0.45
    pan = sd.card(s, S, px, 0, W - px, H, fill=slot, radius=0, shadow=False)
    pan.name = f"Infographic_risk_panel_{S.type_name}"
    y0 = max(1.9, sd.head(s, S, kicker, title, emphasis, w=lw))
    n = len(items)
    top, bot = y0 + 0.1, H - 1.1
    rh = (bot - top) / n
    aw = W - px - 0.55 - S.margin
    u, v, z = next(((u, v, z) for u, v, z in ((22, 16, 20), (20, 15.5, 19), (19, 15, 18), (18, 14.5, 17), (17, 14, 16), (16, 13, 15), (15, 12.5, 14), (14, 12, 13)) if all(
        max(_tall(S, t[0], lw, u, "strong", 1.05) + _tall(S, t[1], lw, v), _tall(S, t[2], aw, z, "strong")) + 0.16 <= rh for t in items)), (13, 11.5, 12))
    sd.label(s, F, px + 0.55, top - 0.42, aw, heads[2], color=F.ink)
    for i, t in enumerate(items):
        y = top + i * rh
        sd.card(s, S, S.margin, y, lw, 0.014, fill=S.faint, radius=0, shadow=False)
        sd.card(s, S, px + 0.55, y, aw, 0.014, fill=F.ink, radius=0, shadow=False)
        th = _tall(S, t[0], lw, u, "strong", 1.05)
        sd.text(s, S, S.margin, y + 0.08, lw, th, t[0], size=u, role="strong", color=S.ink, line=1.05)
        sd.text(s, S, S.margin, y + 0.06 + th, lw, rh - th - 0.08, t[1], size=v, color=S.muted, line=1.2)
        sd.text(s, F, px + 0.55, y + 0.08, aw, rh - 0.12, t[2], size=z, role="strong", color=F.ink, line=1.2)
    return d.finish(s, notes, source, side_panel=True, x=S.margin, w=lw)


def risks(d: Deck, kicker: str, title: str, emphasis: str, items: Sequence, source: str = "", notes: str = ""):
    """Risks as rows. items: (risk, why it matters, what we do[, "High"|"Medium"|"Low"])."""
    S = d.S
    d.lang(title)
    d.used.append("risk_rows")
    lv = d.L("levels")
    items = [tuple(t[:3]) + tuple(lv.get(str(v).lower(), v) for v in t[3:4]) for t in items]
    rated = any(len(t) > 3 for t in items)
    names = S.kit.pick([(t[0], f"{t[1]} {t[2]}") for t in items]) if S.kit and len(items) <= 4 else None
    if names:                                                 # every risk has its own thing in the kit
        s = d.slide(title=title)
        stage.risk_strips(d, s, sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin), items, names, d.L("risk_headers"))
        return d.finish(s, notes, source)
    look = d.variant("risks", ["rows", "cards"] if rated else ["rows", "cards", "panel"]) if len(items) <= 4 else "rows"
    if look == "panel":
        return _risk_panel(d, kicker, title, emphasis, items, source, notes)
    s = d.slide(title=title)
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin)
    if look == "cards":
        _risk_cards(d, s, y0, items)
        return d.finish(s, notes, source)
    sl.risk_rows(s, S, S.margin, y0 + 0.1, W - 2 * S.margin, H - y0 - 1.25, items, headers=d.L("risk_headers"))
    return d.finish(s, notes, source)


def table(d: Deck, kicker: str, title: str, emphasis: str, headers: Sequence[str], rows: Sequence[Sequence[str]],
          lead_col: int = -1, lead_row: Optional[int] = None, insight: str = "", source: str = "", notes: str = ""):
    """A native, editable table (timetable, price list, options against criteria): up to 7 columns and 8 rows of short
    cells, set large enough to read. The column (lead_col, the last by default; None for none) or the row (lead_row,
    from 0) that the title is about stands in the deck's strong colour; everything else is type and hairlines."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    s = d.slide(background="flat", title=title)
    d.lang(title)
    full = W - 2 * S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    d.used.append("table")
    rows = [[str(c) for c in r] for r in rows]
    m = max([len(headers)] + [len(r) for r in rows])
    grid = [list(map(str, headers)) + [""] * (m - len(headers))] + [r + [""] * (m - len(r)) for r in rows]
    if lead_row is not None:
        lead_col = None
    lead_col = None if lead_col is None or m < 2 else lead_col % m
    key = 0                                                    # the column that names the rows
    if d.rtl:                                                  # columns run from the right in every program
        grid = [r[::-1] for r in grid]
        key, lead_col = m - 1, None if lead_col is None else m - 1 - lead_col
    foot = 0.55 if insight else 0
    top, room = y0 + 0.15, H - 1.1 - foot - y0 - 0.15
    own = stage.named(d, title, emphasis, " ".join(grid[0]), " ".join(r[0] for r in rows), d.topic) if m <= 4 and len(rows) <= 6 else None
    wide = full - 3.75 if own else full                      # a small table leaves room for the thing it is about
    figure = lambda t: bool(re.search(r"\d", t)) and len(t) <= 14
    role = lambda i, j: "strong" if i == 0 or j == key else "numeral" if figure(grid[i][j]) else "body"

    def layout(z):
        """(column widths, row heights) at body size z: every column as wide as its words ask, long ones wrap."""
        zz = lambda i, j: z * (0.85 if i == 0 else 1.25 if role(i, j) == "numeral" else 1)
        want = [max(_wide(S, grid[i][j], zz(i, j), role(i, j)) for i in range(len(grid))) * 1.06 + 0.5 for j in range(m)]
        least = [max(_wide(S, w_, zz(i, j), role(i, j)) for i in range(len(grid)) for w_ in (grid[i][j].split() or [""])) * 1.06 + 0.45
                 for j in range(m)]
        if sum(want) <= wide:
            extra = (wide - sum(want)) / m
            ws = [w_ + extra for w_ in want]
        else:
            slack = [max(0.0, a - b) for a, b in zip(want, least)]
            over = sum(want) - wide
            if over > sum(slack):
                return None
            ws = [a - over * q / (sum(slack) or 1) for a, q in zip(want, slack)]
        hs = [max(_tall(S, grid[i][j], ws[j] - 0.14, zz(i, j), role(i, j), 1.1) for j in range(m)) + 0.16 for i in range(len(grid))]
        return ws, hs
    look = d.variant("table", ["fill", "line"])              # the lead in a colour field, or in coloured type under a thick rule
    size, got = 11.5, None
    for z in (24, 22, 20, 18, 17, 16, 15, 14, 13, 12, 11.5):
        if own and z < 17:                                   # no: the words come first
            own, wide = None, full
        got = layout(z)
        if got and sum(got[1]) <= room:
            size = z
            break
    if not got:
        print("recipes.table: too many or too long columns for one slide; split the table")
        got = ([wide / m] * m, [room / len(grid)] * len(grid))
    ws, hs = got
    grow = min(room / sum(hs), 1.9)
    hs = [q * grow for q in hs]
    top += max(0.0, (room - sum(hs)) * 0.3)
    shp = h.styled_table(s, S.margin, top, wide, sum(hs), grid[0], grid[1:], col_widths=ws, font=S.fonts["body"],
                         cs_font=S.fonts.get("arabic"), rtl_mode=d.rtl)
    shp.name = f"Infographic_table_{S.type_name}"
    tb = shp.table
    for i, q in enumerate(hs):
        tb.rows[i].height = h.Inches(q)
    for i, line in enumerate(grid):
        for j, val in enumerate(line):
            on = (j == lead_col) or (lead_row is not None and i == lead_row + 1)
            T = F if on and look == "fill" else S
            tc = tb.cell(i, j)
            pr = tc._tc.tcPr
            for e in list(pr):
                if e.tag.endswith(("}solidFill", "}noFill")):
                    pr.remove(e)
                elif e.tag.endswith("}lnB"):                    # a firm rule under the header, hairlines after it
                    e.set("w", str(int((4.5 if i == 0 and on and look == "line" else 1.75 if i == 0 else 0.75) * 12700)))
                    for f_ in list(e):
                        e.remove(f_)
                    h.clr(h.etree.SubElement(e, h.qn("a:solidFill")), S.accent_text() if on and look == "line" and (i == 0 or lead_row is not None) else T.ink if i == 0 or on and look == "fill" else S.faint)
            if on and look == "fill":
                h.clr(h.etree.SubElement(pr, h.qn("a:solidFill")), slot)
            else:
                h.etree.SubElement(pr, h.qn("a:noFill"))
            pr.set("marL", str(int(h.Inches(0.16 if on or j != key or d.rtl else 0.02))))
            pr.set("marR", str(int(h.Inches(0.12))))
            r_ = role(i, j)
            z = size * (0.85 if i == 0 else 1.25 if r_ == "numeral" else 1)
            par = tc.text_frame.paragraphs[0]
            for q in list(par.runs):
                par._p.remove(q._r)
            sd.srun(S, par, val, S.accent_text() if on and look == "line" else T.ink if on or i or j == key else S.muted, size=round(z * 2) / 2, font=S.fonts[r_],
                    bold=r_ == "strong" or on and look == "line" or (r_ == "numeral" and d.rtl))
    if insight:
        sd.text(s, S, S.margin, H - 1.5, full, 0.42, insight, size=min(18, _fit(S, [insight], full, 13, 18, "strong")), role="strong", color=S.ink,
                anchor=MSO_ANCHOR.MIDDLE)
    if own:                                                  # it stands on the table's last line, drawn on across the slide
        base, x_ = top + sum(hs), S.margin + wide + 0.3
        sd.card(s, S, S.margin, base, full, 0.025, fill=S.ink, radius=0, shadow=False).name = "Ground"
        up = 0.6 if _free_head(s, S)[1] >= W - S.margin - x_ else y0
        stage.thing(s, S, own, x_, up, W - S.margin - x_, base - up + 0.02)
    return d.finish(s, notes, source)


def product(d: Deck, kicker: str, title: str, emphasis: str, picture: str, callouts: Sequence,
            source: str = "", notes: str = ""):
    """The thing itself (a cutout object or product photo) with 3-6 callouts: (head, body)."""
    S = d.S
    d.lang(title)
    path = _picture_path(picture, needed=True, out_dir=d.out_dir, S=d.S)
    d.used.append("cutout_callouts")
    n = len(callouts)
    if _is_cutout(path) and not scenery.device_of(path):
        look = d.variant("around", ["callouts", "split"] + ["cascade"] * (3 <= n <= 4) + ["dome"] * (3 <= n <= 6), prefer=("split", "cascade", "dome"))
        if look != "callouts":
            return getattr(stage, look)(d, kicker, title, emphasis, callouts, path, source=source, notes=notes)
    s = d.slide(title=title)
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin)
    sl.cutout_callouts(s, S, S.margin, y0 + 0.1, W - 2 * S.margin, H - y0 - 1.2, path,
                       callouts, out_dir=os.path.join(d.out_dir, "cutouts"))
    _device_screen(d, s, path, ())
    return d.finish(s, notes, source)


def _ask_close(d: Deck, s, T, x, w, source, notes, edge: bool = False):
    if source:
        d.cite(s, T, source, x, w)
    wide = edge and getattr(d.S, "frame", "") == "topline"     # where the other slides have it, unless another colour lies there
    d.name_line(s, T, W - d.S.margin - 6 if wide else x, 6 if wide else w)
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    if d.rtl:
        _mirror_slide(s, d.S)
    return s


def _ask_split(d: Deck, title, emphasis, decision, figures, steps, kicker, source, notes):
    """The motion on the page, the money stacked large on a colour panel beside it."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    s = d.slide(background="flat", title=title)
    pw = 4.7
    c = sd.card(s, S, W - pw, 0, pw, H, fill=slot, radius=0, shadow=False)
    c.name = f"Infographic_ask_split_{S.type_name}"
    figs = list(figures)[:3]
    fh = (H - 1.3) / max(1, len(figs))
    for i, (v, l) in enumerate(figs):
        y = 0.65 + i * fh
        fs = min(_fit(S, [v], pw - 1.0, 30, (76 if i == 0 else 50) + (30 if len(figs) < 3 else 0), "numeral"), fh * 34)
        vh = fs / 72 * 1.12
        if i:
            sd.card(s, F, W - pw + 0.5, y - 0.12, pw - 1.0, 0.018, fill=F.ink, radius=0, shadow=False)
        sd.text(s, F, W - pw + 0.5, y, pw - 1.0, vh, v, size=fs, role="numeral", color=F.ink, line=0.95)
        sd.text(s, F, W - pw + 0.5, y + vh + 0.05, pw - 1.0, 0.6, l, size=15, role="strong", color=F.ink, line=1.15)
    w = W - pw - S.margin - 0.6
    y0 = sd.head(s, S, kicker, title, emphasis, x=S.margin, w=w,
                 size=min(S.type_spec["title_size"][0] + 4, _fit(S, [title, emphasis], w, 24, 60)))
    sd.text(s, S, S.margin, y0 + 0.05, w, 1.35, decision, size=18, color=S.ink, line=1.3)
    st = list(steps)[:4]
    y = max(y0 + 1.6, 4.2)
    cw = w / max(1, len(st))
    sd.card(s, S, S.margin, y + 0.09, w - 0.2, 0.02, fill=S.ink, radius=0, shadow=False)
    for i, (when, what) in enumerate(st):
        x = S.margin + i * cw
        dot = sd.card(s, S, x, y, 0.2, 0.2, fill=slot, radius=0.1, shadow=False)
        dot.name = "Marker"
        sd.text(s, S, x, y + 0.35, cw - 0.2, 0.42, when, size=_fit(S, [t[0] for t in st], cw - 0.2, 14, 22, "numeral"),
                role="numeral", color=S.ink)
        sd.text(s, S, x, y + 0.82, cw - 0.25, 1.0, what, size=14, color=S.muted, line=1.25)
    return _ask_close(d, s, S, S.margin, w, source, notes)


def _ask_motion(d: Deck, title, emphasis, decision, figures, steps, kicker, source, notes):
    """The decision as one very large statement over the whole slide, figures and dates on one line below."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    s = d.slide(background="flat", title=title)
    sd.paint_background(s, S, "flat", fill_role=slot)
    full = W - 2 * S.margin
    sd.label(s, F, S.margin, 0.6, full, kicker)
    two = bool(emphasis) and emphasis not in title
    lead = 1.62 if d.rtl else 1.22                          # dots hang far below an Arabic line
    size = min(_fit(S, [title, emphasis], full, 30, 80), 2.45 * 72 / (lead * (2 if two else 1)))
    th = size / 72 * lead * (2 if two else 1) + 0.18
    ty = 1.0 + max(0.0, min(0.6, (3.45 - th - 1.2) / 2))     # a one-line title sits lower, not over a hole
    sd.title(s, F, title, emphasis, x=S.margin, y=ty, w=full, hgt=th, size=size)
    sd.text(s, F, S.margin, ty + 0.1 + th, full * 0.8, 1.1, decision, size=20, color=F.ink, line=1.3)
    y = 4.8
    figs, st = list(figures)[:3], list(steps)[:3]
    lw = full * 0.54
    sd.card(s, F, S.margin, y, lw, 0.03, fill=F.ink, radius=0, shadow=False).name = f"Infographic_ask_motion_{S.type_name}"
    cw = lw / max(1, len(figs))
    fs = _fit(S, [v for v, _ in figs] or [""], cw - 0.25, 20, 44, "numeral")
    vh = fs / 72 * 1.2
    for i, (v, l) in enumerate(figs):
        sd.text(s, F, S.margin + i * cw, y + 0.15, cw - 0.2, vh, v, size=fs, role="numeral", color=F.ink, line=0.95)
        sd.text(s, F, S.margin + i * cw, y + 0.2 + vh, cw - 0.25, 0.6, l, size=13, role="strong", color=F.ink, line=1.15)
    rx, rw = S.margin + lw + 0.5, full - lw - 0.5
    sd.card(s, F, rx, y, rw, 0.03, fill=F.ink, radius=0, shadow=False)
    ws = min(14, _fit(S, [t[0] for t in st] or [""], 1.65, 11, 14, "strong"))
    for i, (when, what) in enumerate(st):
        yy = y + 0.14 + i * 0.6
        sd.text(s, F, rx, yy, 1.65, 0.4, when, size=ws, role="strong", color=F.ink, line=1.15)
        sd.text(s, F, rx + 1.7, yy, rw - 1.7, 0.52, what, size=ws, color=F.ink, line=1.15)
    return _ask_close(d, s, F, S.margin, full, source, notes)


def _ask_slip(d: Deck, title, emphasis, decision, figures, steps, kicker, source, notes):
    """The decision as an approval sheet lying on the colour field: the figures are its lines, ruled like a form."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    s = d.slide(background="flat", title=title)
    sd.paint_background(s, S, "flat", fill_role=slot)
    pw = 5.3
    px, py = W - S.margin - pw, 0.7
    P = copy.copy(S)
    if S.dark:
        P.palette = {**S.palette, "mode": "light"}
        P.muted = "dk1"
        P.title_move = "plain"
    bot = H - 0.42                                           # the whole sheet is seen: cut off by the edge it reads as a mistake
    sheet = sd.card(s, S, px, py, pw, bot - py, fill="lt1", radius=0, shadow=False)
    sheet.name = f"Infographic_ask_slip_{S.type_name}"
    figs = list(figures)[:3]
    st = list(steps)[:4]
    ix, iw = px + 0.4, pw - 0.8
    fh = min(1.05 if len(steps) < 3 else 0.95, 2.7 / max(1, len(figs)))
    vs = _fit(S, [v for v, _ in figs] or ["1"], iw * 0.52, 22, 44, "numeral")
    y = py + 0.3
    for i, (v, l) in enumerate(figs):
        sd.text(s, P, ix, y, iw * 0.44, fh, l, size=15, role="strong", color="dk1", anchor=MSO_ANCHOR.MIDDLE, line=1.15)
        sd.text(s, P, ix + iw * 0.45, y, iw * 0.55, fh, v, size=vs, role="numeral", color="dk1", align=PP_ALIGN.RIGHT,
                anchor=MSO_ANCHOR.MIDDLE, line=0.95)
        y += fh
        sd.card(s, P, ix, y, iw, 0.045 if i == len(figs) - 1 else 0.014, fill="dk1", radius=0, shadow=False)
    y += 0.3
    sh = min(1.05, (bot - 0.12 - y) / max(1, len(st)))
    for i, (when, what) in enumerate(st):
        yy = y + i * sh
        box = h.shape(s, MSO_SHAPE.RECTANGLE, ix + 0.02, yy + 0.07, 0.22, 0.22, f=None, ln="dk1", lw=1.75)
        box.name = "Tick_box"
        sd.text(s, P, ix + 0.45, yy, iw - 0.45, 0.34, when, size=15, role="strong", color="dk1")
        sd.text(s, P, ix + 0.45, yy + 0.31, iw - 0.45, max(0.3, sh - 0.33), what, size=14 if sh > 0.85 else 13, color="dk1", line=1.15)
    lw = px - S.margin - 0.6
    sd.label(s, F, S.margin, 0.75, lw, kicker)
    size, th, bw = _big_title(S, title, emphasis, lw, 72, 3.9, bool(d.rtl))
    sd.title(s, F, title, emphasis, move="plain", x=S.margin, y=1.15, w=bw, hgt=th, size=size, fitted=True)
    dz = 22 if th < 2.6 else 19                              # the decision stands at the sheet's foot, not lost in mid-air
    dh = min(H - 1.75 - th - 1.15, _tall(S, decision, lw, dz, line=1.3) + 0.1)
    dy = max(1.15 + th + 0.15, min(H - 1.55 - dh, 1.15 + th + 0.9))
    sd.text(s, F, S.margin, dy, lw, max(0.9, dh), decision, size=dz, color=F.ink, line=1.3)
    return _ask_close(d, s, F, S.margin, lw, source, notes, edge=True)


def _ask_path(d: Deck, title, emphasis, decision, figures, steps, kicker, source, notes):
    """The dates as wide steps climbing out of the slide's foot in the strong colour, the decision and its money above."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    s = d.slide(background="flat", title=title)
    full = W - 2 * S.margin
    st = list(steps)[:4]
    figs = list(figures)[:3]
    fw = 3.5
    size, th, bw = _big_title(S, title, emphasis, full - fw - 0.5, 54, 2.0, bool(d.rtl))
    sd.label(s, S, S.margin, 0.6, full - fw - 0.5, kicker)
    sd.title(s, S, title, emphasis, move="plain", x=S.margin, y=0.92, w=bw, hgt=th, size=size, fitted=True)
    dy = 0.92 + th + 0.05
    sd.text(s, S, S.margin, dy, full - fw - 1.0, max(0.7, 4.0 - dy), decision, size=17, color=S.ink, line=1.3)
    fh = 3.2 / max(1, len(figs))
    fx = W - S.margin - fw
    vs = min(_fit(S, [v for v, _ in figs] or ["1"], fw, 24, 60, "numeral"), (fh - 0.4) * 58)
    vh = vs / 72 * 1.18
    for i, (v, l) in enumerate(figs):
        y = 0.6 + i * fh
        sd.text(s, S, fx, y, fw, vh, v, size=vs, role="numeral", color=S.accent_text() if i == 0 else S.ink, line=0.95)
        sd.text(s, S, fx, y + vh, fw, 0.34, l, size=min(14, _fit(S, [q for _, q in figs], fw, 11, 14, "strong")), role="strong", color=S.ink)
    n = max(1, len(st))
    x0 = S.margin - 0.15 if S.frame == "rail" else 0
    cw = (W - x0) / n
    low, rise = 1.85, min(0.3, 0.75 / max(1, n - 1))
    for i, (when, what) in enumerate(st):
        x, y = x0 + i * cw, H - low - 0.55 - i * rise
        c = sd.card(s, S, x, y, cw + (0.01 if i < n - 1 else 0), H - y, fill=slot, radius=0, shadow=False)
        if i == 0:
            c.name = f"Infographic_ask_path_{S.type_name}"
        else:                                                  # a thin riser parts two steps of one colour
            sd.card(s, F, x, y, 0.015, H - y - 0.62, fill=F.ink, radius=0, shadow=False)
        ix = S.margin if i == 0 else x + 0.25
        iw = x + cw - ix - (S.margin if i == n - 1 else 0.2)
        sd.text(s, F, ix, y + 0.18, iw, 0.46, when, size=_fit(S, [q[0] for q in st], cw - S.margin - 0.2, 15, 24, "numeral"), role="numeral", color=F.ink)
        sd.text(s, F, ix, y + 0.66, iw, max(0.5, min(0.95, H - 0.86 - y - 0.66)), what, size=14, color=F.ink, line=1.2)
    if source:
        d.cite(s, F, source, S.margin, full, color=F.ink)
    d.name_line(s, S if getattr(S, "frame", "") == "topline" else F, S.margin, full)
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    if d.rtl:
        _mirror_slide(s, S)
    return s


def ask(d: Deck, title: str, emphasis: str, decision: str, figures: Sequence, steps: Sequence,
        kicker: str = "", source: str = "", notes: str = ""):
    """The ask: what is approved, the money and the date as figures, then the next dated steps.
    figures: (value, label), e.g. ("$180k", "one-off budget"), ("Sep 2027", "opening"). steps: (when, what)."""
    S = d.S
    d.lang(title)
    unit = [f for f in figures if len(str(f[0]).strip()) <= 4 and not re.search(r"\d", str(f[0]))]
    if unit and len(unit) < len(figures):                       # a bare unit is no figure
        print(f"recipes.ask: left out {unit}: a figure needs a number")
        figures = [f for f in figures if f not in unit]
    title, emphasis = _two_lines(title, emphasis)
    kicker = kicker or d.L("decision")
    look = d.variant("ask", ["field", "split", "motion", "slip", "path"] + ["object"] * bool(S.kit), prefer=("object",) if S.kit else ())
    if look == "object":
        return stage.closing(d, title, emphasis, decision, figures, steps, kicker, source, notes, S.kit.item(S.kit.main(f"{title} {emphasis}"))["path"])
    if look != "field":
        return {"split": _ask_split, "motion": _ask_motion, "slip": _ask_slip, "path": _ask_path}[look](d, title, emphasis, decision, figures, steps, kicker,
                                                                source, notes)
    slot = _field(d)
    F = _on_field(S, slot)
    s = d.slide(background="flat", title=title)
    if d.scene:                                    # a flat drawn cover: no foreign texture on the last slide
        sd.paint_background(s, S, "flat", fill_role=slot)
    else:
        _paint_field(d, s, slot, "right", quiet=True)
    if d.material == "torn" and not d.scene:                       # the torn sheet covers the right 40%: the steps sit on it
        lw = W * 0.57 - S.margin
        rx, rw, R_ = W * 0.66, W - S.margin - W * 0.66, S
        if S.dark:
            R_ = copy.copy(S)
            R_.palette = {**S.palette, "mode": "light"}
            R_.muted = "dk1"
    else:
        lw = W * 0.55 - S.margin
        rx, rw, R_ = W * 0.6, W - S.margin - W * 0.6, F
    sd.label(s, F, S.margin, 0.75, lw, kicker)
    size = _fit(S, [title, emphasis], lw, 28, 54)
    two = bool(emphasis) and emphasis not in title
    lead = (1.62 if d.rtl else 1.22) * (2 if two else 1)
    dh = _tall(S, decision, lw - 0.3, 20, line=1.3) * (1.25 if d.rtl else 1)            # the title gives way to the decision under it
    size = max(24, min(size, (3.35 - dh) * 72 / lead))
    th = size / 72 * lead + 0.18
    sd.title(s, F, title, emphasis, x=S.margin, y=1.2, w=lw, hgt=th, size=size)
    sd.text(s, F, S.margin, 1.2 + th + 0.15, lw - 0.3, max(0.5, min(1.9, 3.6 - th)), decision, size=20, color=F.ink, line=1.3)
    sl.kpi_strip(s, F, S.margin, 5.05, lw, 1.35, list(figures)[:3], lead=None)
    n = max(1, len(list(steps)[:4]))
    sh = min(1.3, 5.2 / n)
    y = 1.2
    for when, what in list(steps)[:4]:
        sd.card(s, R_, rx, y, rw, 0.018, fill=R_.ink, radius=0, shadow=False)
        sd.text(s, R_, rx, y + 0.12, rw, 0.42, when, size=20, role="numeral", color=R_.ink)
        sd.text(s, R_, rx, y + 0.56, rw, sh - 0.6, what, size=14, color=R_.ink, line=1.2)
        y += sh
    if source:
        d.cite(s, F, source, S.margin, lw, color=F.ink)
    sd.deck_line(s, F, S.margin, H - 0.42, lw, d.footer, d.page)
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    if d.rtl:
        _mirror_slide(s, S)
    return s


def payback(d: Deck, kicker: str, title: str, emphasis: str, cost: float, scenarios: Sequence, years: int = 5,
            unit: str = "$k", insight: str = "", source: str = "", notes: str = ""):
    """When the money comes back: cumulative net position per scenario, drawn to scale, with the break-even
    marked. cost: the upfront amount (a positive number in `unit`, e.g. 500 with "$k", 4.2 with "€M");
    scenarios: (label, net saving per year after running costs[, its own upfront cost]), the expected case first."""
    S = d.S
    s = d.slide(title=title)
    y0 = sd.head(s, S, kicker, title, emphasis, w=W - 2 * S.margin)
    d.used.append("payback")
    d.lang(title)

    def fmt(v, end=False):
        if not d.rtl:
            return _money(v, unit, False)
        word = ("فائض " if v > 0 else "عجز " if v < 0 else "") if end else ""      # words, not signs: a sign jumps to the wrong side
        return word + _money(abs(v), unit, True, sign=False)

    k_, unit = _one_unit([cost] + [float(t[1]) * years for t in scenarios], unit)
    cost = float(cost) / k_
    sc = [(str(t[0]), float(t[1]) / k_) for t in scenarios][:4]
    out = [float(t[2]) / k_ if len(t) > 2 and t[2] else float(cost) for t in scenarios][:4]
    cost = out[0] if out else cost
    ends = [-c + years * n for (_, n), c in zip(sc, out)]
    hi, lo = max(ends + [cost * 0.32]), min(ends + [-float(cost)] + [-c for c in out])
    lab_w = max(1.9, min(2.6, 0.45 + 0.11 * max(len(n) for n, _ in sc))) + (0.6 if d.rtl else 0)
    x1 = W - S.margin - lab_w
    top, bot = y0 + 0.25, H - 1.45
    Y = lambda v: top + (bot - top) * (hi - v) / (hi - lo)
    zero = Y(0)
    back = [c / n if n > 0 else 99.0 for (_, n), c in zip(sc, out)]      # years until each case has its money back
    when = f"{back[0]:.1f}".rstrip("0").rstrip(".") if back else ""
    span_ar = ("سنوات" if back and back[0] == int(back[0]) and 3 <= back[0] <= 10 else "سنة") if d.rtl else ""
    free = min(back + [years]) / years * (x1 - S.margin - 1.0)      # above the zero line nothing is drawn before the first money is back
    said = (f"{when} {span_ar}" if d.rtl else f"{when} years") if back and back[0] <= years else ""
    placed = _standfirst(d, s, y0, insight)
    corner = bool(said) and free >= 2.4 and zero - top >= 1.1 and (placed or not insight)
    x0 = S.margin + 1.0 if placed or not insight else S.margin + 4.45
    X = lambda t: x0 + (x1 - x0) * t / years
    clear = top
    if corner:                                              # the answer stands there, as large as the corner lets it
        fw = min(free - 0.3, 5.2)
        fz = min(_fit(S, [said], fw, 30, 72, "numeral"), (zero - top - 0.55) * 72 / 1.1)
        sd.text(s, S, x0, top - 0.12, fw + 0.2, fz / 72 * 1.2, said, size=fz, role="numeral", color=S.accent_text(), line=0.95)
        sd.text(s, S, x0, top - 0.08 + fz / 72 * 1.15, fw, 0.36, "حتى يعود المال" if d.rtl else "until the money is back", size=17, role="strong", color=S.ink)
        clear = (x0 + max(_wide(S, said, fz, "numeral"), _wide(S, "until the money is back", 17, "strong")) + 0.25, top + fz / 72 * 1.15 + 0.35)
    elif insight and not placed:
        _insight(d, s, S.margin, y0 + 0.1, 3.1, 3, insight)
    if sc and sc[0][1] > 0 and cost / sc[0][1] < years:     # money still out, then money back, as two areas
        be = X(cost / sc[0][1])
        h.freeform(s, [(x0, zero), (be, zero), (x0, Y(-cost))], f=S.faint)
        h.freeform(s, [(be, zero), (x1, zero), (x1, Y(ends[0]))], f=(_field(d), None, None, 30))
    ax = sd.card(s, S, x0, zero, x1 - x0, 0.02, fill=S.ink, radius=0, shadow=False)
    ax.name = f"Infographic_payback_{S.type_name}"
    word = "سنة" if d.rtl else "Year"
    yw = min(1.0, (x1 - x0) / years)
    crowded = yw < 0.75                                      # long horizons: say "Year" once, then only numbers
    every = 2 if years > 10 else 1
    if crowded:
        yw = min(0.75, every * yw * 0.96)
    for t in range(years + 1):
        if t % every == 0:
            sd.text(s, S, X(t) - yw / 2, bot + 0.08, yw, 0.3, f"{t}" if crowded and t else f"{word} {t}", size=12,
                    color=S.muted, align=PP_ALIGN.CENTER)
        if t:                                               # the grid starts under the answer in the corner
            y_ = clear[1] if corner and X(t) < clear[0] else top
            sd.card(s, S, X(t), y_, 0.01, bot - y_, fill=S.faint, radius=0, shadow=False)
    sd.text(s, S, x0 - 1.0, zero - 0.16, 0.92, 0.32, "0", size=12, color=S.muted, align=PP_ALIGN.RIGHT)
    sd.text(s, S, x0 - 1.2, Y(-cost) - 0.16, 1.12, 0.32, fmt(-cost), size=11 if d.rtl else 12, role="strong", color=S.ink, align=PP_ALIGN.RIGHT)
    for c in sorted(set(out)):                               # another start is written out where the scale has room for it
        if abs(Y(-c) - Y(-cost)) > 0.3 and abs(Y(-c) - zero) > 0.3:
            sd.text(s, S, x0 - 1.2, Y(-c) - 0.16, 1.12, 0.32, fmt(-c), size=11 if d.rtl else 12, color=S.muted, align=PP_ALIGN.RIGHT)
    main, tag = S.accent_text(), None
    lab = sorted(range(len(sc)), key=lambda k: Y(ends[k]))   # end labels, pushed apart so they never collide
    ly, prev = {}, top - 1
    for k in lab:
        ly[k] = max(Y(ends[k]) - 0.2, prev + 0.68)            # the figure sits level with its line's end
        prev = ly[k]
    over = max(0.0, prev + 0.64 - (bot + 0.05))
    for k in reversed(range(len(sc))):
        name, net = sc[k]
        lead = k == 0
        col = main if lead else (S.ink, None, None, 55)
        h.freeform(s, [(X(0), Y(-out[k])), (X(years), Y(ends[k]))], ln=col, lw=5 if lead else 2.25, closed=False,
                   dash=None if lead else "dash")
        if net > 0 and out[k] / net <= years:
            t = out[k] / net
            r = 0.13 if lead else 0.08
            h.shape(s, MSO_SHAPE.OVAL, X(t) - r, zero - r + 0.01, 2 * r, 2 * r, f=S.pop if lead else col, ln=S.bg, lw=1.5)
            if lead and not corner:
                tag = (X(t), 2.35, f"تعادل بعد {when} {span_ar}" if d.rtl else f"Pays back in {when} years")
        yy = ly[k] - over
        sd.text(s, S, x1 + 0.18, yy, lab_w - 0.18, 0.36, fmt(ends[k], True), size=(18 if d.rtl else 26) if lead else (15 if d.rtl else 18), role="strong" if d.rtl else "numeral",
                color=main if lead else S.ink, line=0.95)
        sd.text(s, S, x1 + 0.18, yy + (0.42 if lead else 0.35), lab_w - 0.18, 0.3, name, size=13, color=S.ink if lead else S.muted)
    if tag:
        tx, bw, txt = tag
        spots = [(bx, by) for by in (zero - 0.72, zero + 0.3, zero - 1.2, zero + 0.75, zero - 1.7)
                 for bx in (tx - bw / 2, tx - bw - 0.1, tx + 0.15, tx - bw * 0.8, tx - bw * 0.2)
                 if bx >= x0 + 0.05 and bx + bw <= x1 and by >= top and by + 0.42 <= bot]

        def hits(p):                                        # how much of any line the label would cover
            return sum(p[0] - 0.08 < X(years * q / 60) < p[0] + bw + 0.08 and p[1] - 0.08 < Y(-c + years * q / 60 * n) < p[1] + 0.5
                       for (_, n), c in zip(sc, out) for q in range(61))
        far = lambda p: ((min(max(tx, p[0]), p[0] + bw) - tx) ** 2 + (min(max(zero, p[1]), p[1] + 0.42) - zero) ** 2) ** 0.5
        bx, by = min(spots, key=lambda p: 3 * hits(p) + 3 * far(p)) if spots else (min(max(x0, tx - bw), x1 - bw), zero - 0.72)
        ex, ey = min(max(tx, bx + 0.25), bx + bw - 0.25), by + 0.42 if by < zero else by
        h.freeform(s, [(tx, zero), (ex, ey)], ln=S.pop, lw=2, closed=False)       # ties the label to its marker
        sd.card(s, S, bx, by, bw, 0.42, fill=S.pop, radius=0.21, shadow=False)
        sd.text(s, S, bx, by, bw, 0.42, txt, size=13, role="strong", color=S.on(S.pop), align=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE)
    return d.finish(s, notes, source)


@_moment
def compare(d: Deck, kicker: str, title: str, emphasis: str, items: Sequence, delta: Optional[tuple] = None,
            insight: str = "", lead: Optional[int] = None, objects=None, source: str = "", notes: str = ""):
    """The same measure for 2-5 options, side by side and true to scale: today's cost against the new cost, urban
    against rural, us against others. items: (label, value, value_text[, note]); lead: the option the title is
    about (by default the one it names, else the last); delta: (value, label) for the gap, e.g. ("$29,000", "saved a year").
    With a kit the options' own objects stand on the bars."""
    S = d.S
    slot = _field(d)
    s = d.slide(title=title)
    full = W - 2 * S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    d.used.append("compare")
    it = [tuple(t) for t in items][:5]
    n = len(it)
    top = max(float(t[1]) for t in it) or 1.0
    _one_measure("compare", [t[2] for t in it])
    names = _objects(objects, [t[0] for t in it], S)
    if not objects and names and not S.kit and not set(names) <= _THINGS:     # a flag or a first-aid bag says nothing about a value
        names = None
    if not objects and names and len({props.for_text(t[0], S=S) or k for k, t in enumerate(it)}) < n:
        names = None                                        # the same thing twice tells nobody which is which
    if lead is None:
        lead = _named([t[:1] for t in it], title, emphasis)
        if lead is None and names:                          # "The charger works while the city sleeps": the option with the charger
            lead = next((names.index(q) for q in (props.for_text(title, S=S), props.for_text(emphasis, S=S)) if q in names), None)
    lead = n - 1 if lead is None else lead % n
    large = bool(delta) and _answer(d, s, y0, *delta[:2])             # the gap stands large in the header, the chart keeps the whole width
    gone = bool(insight) and not large and not delta and _standfirst(d, s, y0, insight)
    rest = "" if gone else insight
    under = bool(rest) and (large or not delta) and len(rest) <= 110       # a short remark runs under a chart of full width
    side = 3.6 if (delta and not large) or (rest and not under) else 0
    foot = 0.6 if under else 0
    noted = any(len(t) > 3 and t[3] for t in it)
    close = min(float(t[1]) for t in it) / top > 0.7            # columns of nearly one height look alike
    own = names or ([S.kit.lead(it[lead][0], title, emphasis) if i == lead else None for i in range(n)] if S.kit and objects is not False else None)
    if S.kit and own and (n <= 3 or names and not side):       # the deck's own objects stand on the bars
        tops = n <= 3 and not side and stage.plinth_room(S, it, y0, foot)[2] >= 0.6
        look = "shelf" if n > 3 else d.variant("compare_kit", ["plinths", "ride"]) if tops else "ride"
        if look == "ride":
            stage.ride(d, s, y0, it, own, lead, full - (side + 0.5 if side else 0), foot)
        else:
            getattr(stage, look)(d, s, y0, it, own, lead, foot)
    else:
        look = "bars" if n > 3 or close else d.variant("compare", ["bars", "columns"])
    tone = lambda i: slot if i == lead else S.faint
    if look == "columns":
        x0, span, bot = S.margin, full - (side + 0.5 if side else 0), H - (1.95 if noted else 1.6) - foot
        cw = span / n
        bw = min(cw * (0.8 if side else 0.94), 2.9 if side else 5.6)
        fs = _fit(S, [t[2] for t in it], bw + 0.3 if side else bw, 22, 48 if side else 72, "numeral")
        ytop = y0 + fs / 72 * 1.25 + 0.15
        shortest = (bot - ytop) * min(float(t[1]) for t in it) / top
        for i, t in enumerate(it):
            x = x0 + i * cw
            bh = max(0.06, (bot - ytop) * float(t[1]) / top)
            T = _on_field(S, slot) if i == lead else S
            c = sd.card(s, S, x, bot - bh, bw, bh, fill=tone(i), radius=0, shadow=False)
            if i == 0:
                c.name = f"Infographic_compare_{S.type_name}"
            sd.text(s, S, x, bot - bh - fs / 72 * 1.25, bw + 0.3, fs / 72 * 1.2, t[2], size=fs, role="numeral",
                    color=S.accent_text() if i == lead else S.ink, line=0.95)
            if names and shortest > 0.8:                        # an object in every column, or in none
                ps = min(1.7, bh - 0.16, bw * 0.7)
                props.draw(s, S, names[i], x + (bw - ps) / 2, bot - ps - 0.1, ps, on=slot if i == lead else None)
            sd.text(s, S, x, bot + 0.1, bw + 0.2, 0.36, t[0], size=16, role="strong", color=S.ink)
            if len(t) > 3 and t[3]:
                sd.text(s, S, x, bot + 0.46, bw + 0.2, 0.5, t[3], size=13, color=S.muted, line=1.15)
    elif look == "bars":
        x0, span = S.margin, full - (side + 0.5 if side else 0)
        ytop, bot = y0 + 0.15, H - 1.05 - foot
        rh = (bot - ytop) / n
        bh = min(1.9, rh * 0.62, rh - 0.5)
        fs = _fit(S, [t[2] for t in it], 2.3 if side else 3.0, 18, min(44 if side else 60, bh * 46), "numeral")
        vw = min(2.6 if side else 3.2, max(_wide(S, t[2], fs, "numeral") for t in it) + 0.25)
        for i, t in enumerate(it):
            y = ytop + i * rh
            note = f"{'،' if d.rtl else ','} {t[3]}" if len(t) > 3 and t[3] else ""
            sd.text(s, S, x0, y, span, 0.36, t[0] + note, size=16, role="strong", color=S.ink)
            bw = max(0.08, (span - vw - 0.15) * float(t[1]) / top)
            c = sd.card(s, S, x0, y + 0.42, bw, bh, fill=tone(i), radius=0, shadow=False)
            if i == 0:
                c.name = f"Infographic_compare_{S.type_name}"
            if names and bw > bh * 1.6:
                props.draw(s, S, names[i], x0 + 0.18, y + 0.42 + bh * 0.08, bh * 0.86, on=slot if i == lead else None)
            sd.text(s, S, x0 + bw + 0.18, y + 0.42, vw, bh, t[2], size=fs, role="numeral",
                    color=S.accent_text() if i == lead else S.ink, anchor=MSO_ANCHOR.MIDDLE, line=0.95)
    sx = W - S.margin - side
    if under:
        sd.text(s, S, S.margin, H - 1.52, full, 0.42, rest, size=18, color=S.ink, line=1.2, anchor=MSO_ANCHOR.MIDDLE)
    if side:
        yy = y0 + 0.3
        if delta and not large:
            ds = _fit(S, [delta[0]], side, 34, 76, "numeral")
            sd.card(s, S, sx, yy - 0.12, side, 0.03, fill=S.ink, radius=0, shadow=False)
            sd.text(s, S, sx, yy, side, ds / 72 * 1.2, delta[0], size=ds, role="numeral", color=S.accent_text(), line=0.95)
            yy += ds / 72 * 1.2 + 0.05
            sd.text(s, S, sx, yy, side, 0.7, delta[1], size=18, role="strong", color=S.ink, line=1.15)
            yy += 0.9
        if rest:
            sd.text(s, S, sx, yy, side, max(1.0, H - 1.1 - yy), rest, size=16, color=S.ink, line=1.3)
    return d.finish(s, notes, source)


@_moment
def _equation_ledger(d: Deck, s, y0, fc, sg, result, insight):
    """The sum written down the page like a bill, its answer on a colour band across the whole slide."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    full = W - 2 * S.margin
    n = len(fc)
    band = 1.75
    top, bot = y0 + 0.1, H - 1.05 - band
    rh = min(1.15, (bot - top) / n)
    top += (bot - top - n * rh) * 0.4
    fs = _fit(S, [v for v, _ in fc], full * 0.36, 24, min(60, rh * 72 * 0.72), "numeral")
    ls = _fit(S, [l for _, l in fc], full * 0.52, 15, 24, "strong")
    for i, (v, l) in enumerate(fc):
        y = top + i * rh
        if i:
            sd.card(s, S, S.margin, y, full, 0.014, fill=S.faint, radius=0, shadow=False)
            sd.text(s, S, S.margin, y, 0.6, rh, sg[i - 1], size=30, role="strong", color=S.accent_text(), anchor=MSO_ANCHOR.MIDDLE, line=0.95)
        sd.text(s, S, S.margin + 0.7, y, full * 0.36, rh, v, size=fs, role="numeral", color=S.ink, anchor=MSO_ANCHOR.MIDDLE, line=0.95)
        sd.text(s, S, S.margin + 0.7 + full * 0.37, y, full * 0.56, rh, l, size=ls, role="strong", color=S.ink, anchor=MSO_ANCHOR.MIDDLE, line=1.1)
    y = top + n * rh + (bot - top - n * rh) * 0.5
    bx = S.margin - 0.15 if S.frame == "rail" else 0      # the rail frame writes the deck name down the left edge
    c = sd.card(s, S, bx, y, W - bx, band, fill=slot, radius=0, shadow=False)
    c.name = f"Infographic_equation_ledger_{S.type_name}"
    sd.text(s, F, S.margin, y, 0.6, band, "=", size=36, role="strong", color=F.ink, anchor=MSO_ANCHOR.MIDDLE, line=0.95)
    rs = _fit(S, [result[0]], full * 0.36, 40, 84, "numeral")
    sd.text(s, F, S.margin + 0.7, y, full * 0.36, band, result[0], size=rs, role="numeral", color=F.ink, anchor=MSO_ANCHOR.MIDDLE, line=0.95)
    tx, tw = S.margin + 0.7 + full * 0.37, full * 0.63 - 0.7
    lh = _tall(S, result[1], tw, 20, "strong", 1.1)
    iz = next((z for z in (16, 15, 14, 13, 12) if lh + _tall(S, insight, tw, z) <= band - 0.2), 11.5) if insight else 0
    ih = _tall(S, insight, tw, iz) if insight else 0
    ty = y + (band - lh - ih) / 2
    sd.text(s, F, tx, ty, tw, lh, result[1], size=20, role="strong", color=F.ink, line=1.1)
    if insight:
        sd.text(s, F, tx, ty + lh, tw, ih, insight, size=iz, color=F.ink, line=1.2)


def equation(d: Deck, kicker: str, title: str, emphasis: str, factors: Sequence, result: tuple, signs: Sequence[str] = (),
             insight: str = "", objects=None, source: str = "", notes: str = ""):
    """How one number is worked out, as a picture sum: 100 bikes x 2 rides x 360 days = 72,000 rides. factors: 2-4
    (value, label); result: (value, label); signs: between the factors ("×" by default; "÷", "+", "−")."""
    S = d.S
    slot = _field(d)
    F = _on_field(S, slot)
    s = d.slide(background="flat", title=title)
    full = W - 2 * S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    d.used.append("equation")
    fc = [tuple(t[:2]) for t in factors][:4]
    n = len(fc)
    sg = [str(q) for q in signs] + ["×"] * n
    names = _objects(objects, [f"{v} {l}" for v, l in fc], S)
    own = stage.named(d, title, emphasis, result[1], *[l for _, l in fc], d.topic) if objects is not False else None
    if own and n <= 4 and not (names and d.variant("equation_kit", ["bill", "tiles"]) == "tiles"):       # what the sum is about stands on its answer
        stage.bill(d, s, y0, fc, sg, result, insight, own)
        return d.finish(s, notes, source)
    if not names and n <= 3 and d.variant("equation", ["tiles", "ledger"]) == "ledger":
        _equation_ledger(d, s, y0, fc, sg, result, insight)
        return d.finish(s, notes, source)
    rw = min(4.3, full * (0.34 if n < 4 else 0.29))
    iz = 17
    foot = _tall(S, insight, full * 0.86, iz, line=1.25) + 0.3 if insight else 0
    top, bot = y0 + 0.2, H - 1.05 - foot
    bh = bot - top
    op, pad = (0.62 if n < 4 else 0.5), (0.24 if n < 4 else 0.18)      # each factor stands on its own tile, signs between
    room = full - rw - n * op
    words = [max([_wide(S, q, 16, "strong") for q in l.split()] or [0.5]) for _, l in fc]
    rs = _fit(S, [result[0]], rw - 0.7, 34, 96, "numeral")
    rl = _tall(S, result[1], rw - 0.7, 19, "strong", 1.15)
    while rs < 60 and rw < (5.4 if n < 3 else 4.6):          # a long result ("US$30,000") gets a wider panel
        rw += 0.1
        room -= 0.1
        rs = _fit(S, [result[0]], rw - 0.7, 34, 96, "numeral")
    while rs > 40 and rs / 72 * 1.2 + rl + 0.45 > bh:         # figure and label both stand clear of the panel's edge
        rs -= 2
    for fs in range(max(24, int(rs * 0.86)), 21, -2):        # the answer is the largest figure on the slide
        ws = [max(_wide(S, v, fs, "numeral") * 1.04, lw_, 0.8) + 2 * pad + 0.1 for (v, _), lw_ in zip(fc, words)]
        if sum(ws) <= room:
            break
    else:                                                    # words too long for tiles side by side: the bill has a line for each
        _equation_ledger(d, s, y0, fc, sg, result, insight)
        return d.finish(s, notes, source)
    spare = max(0.0, room - sum(ws)) / n
    ws = [w_ + spare for w_ in ws]
    vh = fs / 72 * 1.2
    lh = max(_tall(S, l, w_ - 2 * pad, 16, "strong", 1.15) for (_, l), w_ in zip(fc, ws))
    ps = min(1.8, bh - vh - lh - 0.7, min(ws) - 2 * pad) if names else 0
    names = names if ps > 0.6 else None
    if not names:                                           # no pictures: blocks as tall as their words need, not half empty
        want = min(bh, max(vh + lh + 1.1, rs / 72 * 1.2 + rl + 0.75))
        top, bh = top + (bh - want) * 0.3, want
    c = sd.card(s, S, W - S.margin - rw, top, rw, bh, fill=slot, radius=S.radius, shadow=False)
    c.name = f"Infographic_equation_{S.type_name}"
    x = S.margin
    for i, (v, l) in enumerate(fc):
        sd.card(s, S, x, top, ws[i], bh, fill=S.faint, radius=S.radius, shadow=False)
        ty = top + 0.25 if names else top + (bh - vh - lh) / 2
        sd.text(s, S, x + pad, ty, ws[i] - 2 * pad + 0.1, vh, v, size=fs, role="numeral", color=S.ink, line=0.95)
        sd.text(s, S, x + pad, ty + vh, ws[i] - 2 * pad + 0.1, lh, l, size=16, role="strong", color=S.ink, line=1.15)
        if names:
            props.draw(s, S, names[i], x + pad, top + bh - ps - 0.25, ps)
        sign = "=" if i == n - 1 else sg[i]
        sd.text(s, S, x + ws[i], top, op, bh, sign, size=34 if n < 4 else 28, role="strong", color=S.accent_text(),
                align=PP_ALIGN.CENTER, line=0.95, anchor=MSO_ANCHOR.MIDDLE)
        x += ws[i] + op
    rh = rs / 72 * 1.2
    lh = _tall(S, result[1], rw - 0.7, 19, "strong", 1.15)
    own = None                                              # the result's object fills the panel's foot
    if bh - rh - lh > 1.7:
        own = props.for_text(f"{result[1]} {title} {emphasis}", S=S) if names else None
        own = None if names and own in names else own
    os_ = min(1.9, bh - rh - lh - 0.75) if own else 0
    ry = top + (0.25 if own else max(0.2, (bh - rh - lh) / 2))
    if own:
        props.draw(s, S, own, W - S.margin - 0.35 - os_, top + bh - os_ - 0.25, os_, on=slot)
    sd.text(s, F, W - S.margin - rw + 0.35, ry, rw - 0.6, rh, result[0], size=rs, role="numeral", color=F.ink, line=0.95)
    sd.text(s, F, W - S.margin - rw + 0.35, ry + rh + 0.05, rw - 0.7, lh + 0.05, result[1], size=19, role="strong", color=F.ink, line=1.15)
    if insight:
        sd.text(s, S, S.margin, top + bh + 0.22, full * 0.86, foot - 0.26, insight, size=iz, color=S.ink, line=1.25)
    return d.finish(s, notes, source)


@_moment
def scale(d: Deck, kicker: str, title: str, emphasis: str, points: Sequence, limit: Optional[float] = None, end: Optional[float] = None,
          obj: Optional[str] = None, insight: str = "", source: str = "", notes: str = ""):
    """Several values of one measure on a single line that starts at zero: today's route, our limit and the van's
    range in miles; a target between two benchmarks. points: 2-5 (value, value_text, label). limit: the value up to
    which the line is filled (the title's figure; the first point by default). obj: an object from props.NAMES that
    stands at the limit."""
    S = d.S
    slot = _field(d)
    s = d.slide(background="flat", title=title)
    full = W - 2 * S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    d.used.append("scale")
    pts = sorted([(float(t[0]), str(t[1]), str(t[2])) for t in points][:5])
    _one_measure("scale", [t[1] for t in pts])
    given = float(points[0][0])
    limit = given if limit is None else float(limit)
    end = float(end) if end else pts[-1][0] * 1.08
    top = y0 + 0.1
    own = obj if obj and S.kit and S.kit.item(obj) else stage.named(d, title, emphasis, *[l for _, _, l in pts], d.topic) if not obj else None
    said = bool(insight) and _standfirst(d, s, y0, insight)
    if own and stage.road(d, s, y0 + (0 if not insight or said else 0.6), pts, limit, end, own):
        if insight and not said:
            sd.text(s, S, S.margin, y0 + 0.02, full * 0.8, 0.55, insight, size=16, color=S.ink, line=1.25)
        return d.finish(s, notes, source)
    if insight and not said:
        sd.text(s, S, S.margin, top, full * 0.8, 0.75, insight, size=17, color=S.ink, line=1.3)
        top += 0.8
    X = lambda v: S.margin + full * v / end
    name = obj if obj and props.known(obj, S) else props.for_text(f"{d.topic} {title} {emphasis}", S=S)
    th = 0.62 if insight else 0.95
    mid = top + (H - 1.1 - top) * 0.5
    ps = min(1.35, mid - top - 0.15)
    b = sd.card(s, S, S.margin, mid - th / 2, full, th, fill=S.faint, radius=0, shadow=False)
    b.name = f"Infographic_scale_{S.type_name}"
    sd.card(s, S, S.margin, mid - th / 2, X(limit) - S.margin, th, fill=slot, radius=0, shadow=False)
    ticks = [0.25, 0.5, 1, 2, 2.5, 5, 10, 20, 25, 50, 100, 200, 250, 500, 1000, 2000, 2500, 5000, 10000, 50000, 100000]
    step = next((t for t in ticks if end / t <= 10), end)
    q = step
    while q < end:                                              # a ruler's marks, without numbers of their own
        sd.card(s, S, X(q), mid + th / 2 - 0.16, 0.015, 0.16, fill=S.ink, radius=0, shadow=False)
        q += step
    fs = _fit(S, [t for _, t, _ in pts], 2.5, 20, 40 if insight else 50, "numeral")
    vh, stem = fs / 72 * 1.2, 0.25
    room = {v: min(2.9, max(_wide(S, t, fs, "numeral"), _wide(S, l, 15, "strong")) * 1.06 + 0.25) for v, t, l in pts}
    lw = room.get(limit, 2.9)
    edge = W - S.margin
    lx = X(limit)
    ends = lx + lw > edge                                       # the limit's words need the object's side
    if ends:
        name = None
    above = [(lx - lw, lx + 0.1) if ends else (lx - (ps + 0.2 if name else 0), lx + lw)]
    below = []
    for v, t, l in sorted(pts, key=lambda q: q[0] != limit):    # the limit first, the others where there is room
        lead = v == limit
        x, lw = X(v), room[v]
        right = x + lw > edge
        span_ = (x - lw, x) if right else (x, x + lw)
        free = lambda used: all(span_[1] <= u[0] or span_[0] >= u[1] for u in used)
        up = lead or (not free(below) and free(above))
        if not lead:
            (above if up else below).append(span_)
        elif limit not in [q[0] for q in pts]:
            continue
        al = PP_ALIGN.RIGHT if right else None
        sd.card(s, S, x - 0.02, mid - th / 2 - (stem if up else 0), 0.04, th + stem, fill=S.ink, radius=0, shadow=False)
        yy = mid - th / 2 - stem - vh - 0.42 if up else mid + th / 2 + stem
        shift = 0.12 if up else 0                               # words beside the mark above, under it below
        tx = x - lw - shift if right else x + shift
        if up:
            yy += 0.12
        sd.text(s, S, tx, yy, lw, vh, t, size=fs, role="numeral", color=S.accent_text() if lead else S.ink, align=al, line=0.95)
        sd.text(s, S, tx, yy + vh, lw, 0.4, l, size=15, role="strong", color=S.ink, align=al, line=1.1)
    if name:
        props.draw(s, S, name, max(S.margin, lx - ps - 0.12), mid - th / 2 - ps, ps)
    return d.finish(s, notes, source)


_THINGS = {"ambulance", "train", "bus", "bike", "plane", "ship", "truck", "car", "solar", "turbine", "phone", "laptop", "house", "tree",
           "cup", "plate", "book", "bag", "crate"}


def _one_measure(recipe: str, values: Sequence[str]):
    """Bars and lines hold one measure. Say so when the figures look like two ("$24" beside "35 min")."""
    unit = lambda t: re.sub(r"(?i)[\d.,\s+\-−–~<>≈]|\b(k|m|bn|b|million|billion|thousand|and|to|about)\b|(?<=\d)(k|m|bn|b)\b|ألف|مليون|مليار", "", re.sub(r"(?i)(\d)\s?(k|m|bn|b)\b", r"\1", str(t))).strip(".s").lower()
    kinds = {unit(v) for v in values}
    kinds.discard("")
    if len(kinds) > 1 and not all(a.startswith(min(kinds, key=len)) for a in kinds):
        print(f"recipes.{recipe}: these figures are in different units ({', '.join(sorted(kinds))}). One scale shows one measure: give each its own chart, or use rc.numbers.")


def _named(items: Sequence, *texts) -> Optional[int]:
    """The item (its short texts: a date, a name) that a title is about, or None when it names none or several."""
    said = " ".join(re.sub(r"[^\w%$€£]+", " ", str(t).lower()) for t in texts if t)
    hits = [i for i, own in enumerate(items) for q in own if len(str(q)) > 2 and f" {re.sub(r'[^0-9a-z_%$€£؀-ۿ]+', ' ', str(q).lower()).strip()} " in f" {said} "]
    return hits[0] if len(set(hits)) == 1 else None


def _objects(objects, texts, S=None) -> Optional[list]:
    """The objects a recipe draws: the names given, none (False), or whatever the words call for."""
    if objects is False:
        return None
    if objects:
        return list(objects)[:len(texts)] if all(props.known(q, S) for q in objects) and len(objects) >= len(texts) else None
    got = [props.for_text(t, S=S) for t in texts]
    return got if all(got) and len(set(got)) in (1, len(got)) else None


def _wide(S, text: str, size: float, role: str) -> float:
    """Width in inches of one line in the deck's own font."""
    from qa_check import _pil_font
    if role == "title" and S.type_spec.get("title_case") == "upper":
        text = text.upper()
    arabic = sd.is_arabic(text)
    f = _pil_font(S.fonts.get("arabic") if arabic else S.fonts[role],
                  (S.type_name == "brand" and role in ("title", "strong", "numeral")) or (arabic and role == "title") or (role == "numeral" and S.fonts[role] == S.fonts.get("arabic")), 100)
    return (f.getlength(text) / 400 if f else len(text) * 0.58) * size / 72


def bridge(d: Deck, kicker: str, title: str, emphasis: str, steps: Sequence, factors: Sequence = (), unit: str = "$k",
           insight: str = "", source: str = "", notes: str = ""):
    """How a result is built up, as a waterfall drawn to scale: gains rise, costs fall, the last column is the
    result (computed, so it always adds up). steps: (label, signed amount), e.g. ("Fewer calls", 160),
    ("Support", -60); the result's label is the last item with None: ("Net saving a year", None).
    factors: up to 5 (value, label) pairs that multiply into the first step, shown as a chain above it."""
    S = d.S
    slot = _field(d)
    s = d.slide(background="flat", title=title)
    full = W - 2 * S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    d.used.append("bridge")
    top = y0 + 0.05
    fc = [tuple(t[:2]) for t in factors][:5]
    if fc:                                                  # 100,000 x 50% x 0.4 x $8
        cw = full / len(fc)
        fs = _fit(S, [t[0] for t in fc], cw - 0.75, 16, 30, "numeral")
        for i, (v, l) in enumerate(fc):
            x = S.margin + i * cw
            sd.text(s, S, x, top, cw - 0.5, 0.55, str(v).lstrip("×x* "), size=fs, role="numeral", color=S.ink, line=0.95)
            sd.text(s, S, x, top + 0.55, cw - 0.45, 0.5, l, size=12.5, color=S.muted, line=1.15)
            if i < len(fc) - 1:
                sd.text(s, S, x + cw - 0.5, top + 0.03, 0.35, 0.5, "×", size=20, role="strong", color=S.muted,
                        align=PP_ALIGN.CENTER)
        top += 1.2
    k_, unit = _one_unit([t[1] for t in steps], unit)
    st = [(str(t[0]), None if t[1] is None else float(t[1]) / k_) for t in steps][:7]
    if not st or st[-1][1] is not None:
        st.append(("الإجمالي" if d.rtl else "Total", None))
    total = sum(float(v) for _, v in st if v is not None)
    run, spans = 0.0, []
    for _, v in st:
        a, b = (0.0, total) if v is None else (run, run + float(v))
        spans.append((a, b))
        run = b
    hi, lo = max(max(q) for q in spans + [(0, 0)]), min(min(q) for q in spans + [(0, 0)])
    bot = H - 1.55
    ytop = top + 0.5
    Y = lambda v: ytop + (bot - ytop) * (hi - v) / ((hi - lo) or 1)
    n = len(st)
    cw_ = 0
    if insight and not _standfirst(d, s, y0, insight):
        cw_ = 3.3
        _insight(d, s, S.margin, top + 0.1, cw_ - 0.1, 3, insight)
    x0 = S.margin + (cw_ + 0.4 if cw_ else 0)
    span = W - S.margin - x0
    cw = span / n
    bw = cw * 0.82

    fmt = lambda v, sign: _money(v, unit, d.rtl, sign)
    vals = [fmt(total if v is None else float(v), v is not None and i > 0) for i, (_, v) in enumerate(st)]
    fs = _fit(S, vals, cw - 0.15, 14, 34, "numeral")
    for i, ((lab, v), (a, b)) in enumerate(zip(st, spans)):
        x = x0 + i * cw + (cw - bw) / 2
        up, lowr = Y(max(a, b)), Y(min(a, b))
        last = v is None
        fill = slot if last else (S.ink, None, None, 62) if float(v) >= 0 else (S.ink, None, None, 24)
        c = sd.card(s, S, x, up, bw, max(0.03, lowr - up), fill=fill, radius=0, shadow=False)
        if i == 0:
            c.name = f"Infographic_bridge_{S.type_name}"
        if i < n - 1:                                       # the running level carries over to the next column
            h.connector(s, x + bw, Y(b), x + cw, Y(b), c=S.muted, w=1.0, dash="dash")
        sd.text(s, S, x0 + i * cw, up - 0.04 - fs / 72 * 1.2, cw, fs / 72 * 1.2, vals[i], size=fs, role="numeral", align=PP_ALIGN.CENTER,
                color=S.accent_text() if last else S.ink, line=0.95, anchor=MSO_ANCHOR.BOTTOM)
        sd.text(s, S, x0 + i * cw + 0.05, bot + 0.08, cw - 0.1, 0.5, lab, size=min(16, _fit(S, [t[0] for t in st], cw - 0.15, 12, 16, "strong")), role="strong",
                align=PP_ALIGN.CENTER, color=S.ink, line=1.1)
    sd.card(s, S, x0, Y(0), span, 0.02, fill=S.ink, radius=0, shadow=False)
    float_ = [min(a, b) for (a, b) in spans[1:-1]]             # under the hanging columns the axis is free: what the money is for stands there
    own = stage.named(d, title, emphasis, st[-1][0], d.topic) if len(float_) > 1 and lo >= 0 else None
    if own and Y(0) - Y(min(float_)) > 1.35:
        stage.thing(s, S, own, x0 + cw + 0.1, Y(min(float_)) + 0.22, cw * (n - 2) - 0.2, Y(0) - Y(min(float_)) - 0.2)
    return d.finish(s, notes, source)


# --------------------------------------------------------------------------- how work is organised
def _soft(S, strong: str) -> str:
    """The palette's quiet second surface, for the parts that frame the strong one."""
    import lessons
    bg = S.bg if isinstance(S.bg, str) else "lt1"
    for c, far in (("lt2", 20), ("dk2", 25)):
        if far <= S._dist(S.palette[c], S.palette[bg]) < 90 and c != strong:
            return c
    return lessons._soft_slot(S, strong)


def _role_text(s, T, x, y, w, hgt, part, sizes, anchor=MSO_ANCHOR.MIDDLE, lead=None):
    """(layer, who, what they do) as one text block at the largest size that fits: the layer small, the actor strong."""
    layer, who, does = (tuple(part) + ("", "", ""))[:3]
    for hi in sizes:
        rows = [(t, z, r) for t, z, r in ((layer, max(11.5, hi * 0.7), "body"), (who, hi, "strong"), (does, max(12, hi * 0.78), "body")) if t]
        need = sum((_tall(T, t, w, z, r, 1.05) - 0.1) for t, z, r in rows) + 0.08 * len(rows)
        if need <= hgt and all(_wide(T, q, z, r) <= w - 0.06 for t, z, r in rows for q in t.split()):
            break
    tf = h.textbox(s, x, y, w, hgt, anchor)
    for i, (t, z, r) in enumerate(rows):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        h.line_spacing(p, 1.05)
        if i:
            p.space_before = Pt(4)
        sd.srun(T, p, sd._glue(t), (lead or T.ink) if r == "strong" else T.ink, size=round(z * 2) / 2, font=T.fonts[r], bold=r == "strong" and T.type_name == "brand")
    return hi


def operating_model(d: Deck, kicker: str, title: str, emphasis: str, work: Sequence, directs: Sequence = (), assesses: Optional[Sequence] = None,
                    supports: Optional[Sequence] = None, feedback: Optional[Sequence] = None, insight: str = "", picture: str = "", source: str = "", notes: str = ""):
    """Who directs, does, checks, supports and learns, drawn as what they do to the work instead of a stack of equal bars.
    Every part is (layer, who, what they do); leave the layer "" when it repeats. work: where the work happens, the largest
    field. directs: 1-4 parts, first the highest: a beam that widens into the work. assesses: stands apart and looks in.
    supports: the ground under the work. feedback: (layer, who, what[, back to]): runs over the whole model, and returns to a
    directing part only when "back to" names one. Use only links the source states; a part you leave out is not drawn.
    picture: an object for the work ("laptop", "vector: hospital", a file)."""
    S = d.S
    d.lang(title)
    s = d.slide(background="flat", title=title)
    full, m = W - 2 * S.margin, S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    d.used.append("operating_model")
    directs = [tuple(p) for p in directs][:4]
    slot = _field(d)
    F, soft = _on_field(S, slot), _soft(S, slot)
    top, bot = y0 + 0.12, H - 0.95 - (0.5 if insight else 0)
    fh = 0.5 if feedback else 0
    sh = 0.66 if supports else 0
    my, mb = top + (fh + 0.12 if fh else 0), bot - (sh + 0.22 if sh else 0)
    aw = 2.05 if assesses else 0
    room = full - (aw + 0.5 if aw else 0)
    n = len(directs)
    ww = room if not n else max(3.3, room * {1: 0.68, 2: 0.5, 3: 0.37, 4: 0.33}[n])
    bw = (room - ww) / n if n else 0
    wx = m + n * bw
    mid, tall = (my + mb) / 2, mb - my
    low = tall * 0.72                       # the beam starts as high as its first text needs
    at = lambda x: low + (tall * 0.94 - low) * (x - m) / max(0.01, wx - m)
    for i, p in enumerate(directs):                             # each part pushes into the next, the last into the work
        x, r, tip = m + i * bw, m + (i + 1) * bw - 0.07, 0.2
        a, b = at(x) / 2, at(r) / 2
        pts = [(x, mid - a), (r, mid - b), (r + tip, mid), (r, mid + b), (x, mid + a)] + ([(x + tip, mid)] if i else [])
        c = h.freeform(s, pts, f=soft)
        c.name = "Infographic_direction"
    c = h.freeform(s, [(wx, my), (wx + ww, my), (wx + ww, mb), (wx, mb)] + ([(wx + 0.2, mid)] if n else []), f=slot)
    c.name = f"Infographic_operating_model_{S.type_name}"
    P = _on_field(S, soft)
    sizes, hz = [z / 2 for z in range(36, 23, -1)], 18
    for i, p in enumerate(directs):                             # one size for all of them: the smallest that any needs
        x = m + i * bw
        box = (x + (0.3 if i else 0.16), mid - at(x) / 2 + 0.1, bw - (0.42 if i else 0.28), at(x) - 0.2)
        with _dry(s):
            hz = min(hz, _role_text(s, P, *box, p, sizes))
    for i, p in enumerate(directs):
        x = m + i * bw
        _role_text(s, P, x + (0.3 if i else 0.16), mid - at(x) / 2 + 0.1, bw - (0.42 if i else 0.28), at(x) - 0.2, p, [hz])
    own = picture
    if own and not props.known(own, S):
        raise ValueError(f"operating_model: no picture {own!r}. Use props.NAMES, 'vector: ...', 'icon: ...' or a file")
    ps = min(1.6, tall * 0.42) if own else 0
    if ps:
        props.draw(s, S, own, wx + ww - ps - 0.25, mb - ps - 0.2, ps, on=slot)
    _role_text(s, F, wx + 0.42, my + 0.2, ww - 0.6, tall - ps - 0.4, work, [38, 36, 34, 32, 30, 28, 26, 24, 22, 20, 18, 16], anchor=MSO_ANCHOR.TOP if ps else MSO_ANCHOR.MIDDLE)
    tone = S.accent_text() if S.accent_text() != slot else S.ink
    if assesses:                                                # apart from the work: a gap, an open frame and a look inwards
        ax, ah = W - m - aw, tall * 0.86
        c = h.freeform(s, [(ax + 0.35, mid - ah / 2), (W - m, mid - ah / 2), (W - m, mid + ah / 2), (ax + 0.35, mid + ah / 2)], ln=tone, lw=3, closed=False)
        c.name = "Infographic_assessor"
        h.path_arrow(s, [(ax + 0.22, mid), (wx + ww + 0.06, mid)], c=tone, w=3).name = "Assesses"
        if assesses[0] == work[0]:                               # the same layer is not named twice
            assesses = ("",) + tuple(assesses[1:])
        _role_text(s, S, ax + 0.4, mid - ah / 2 + 0.1, aw - 0.55, ah - 0.2, assesses, [20, 19, 18, 17, 16, 15, 14, 13, 12])
    if supports:                                                # the ground: wider than the work, with two pillars that carry it
        sy = bot - sh
        a, b = wx + ww * 0.12, wx + ww * 0.88
        up = lambda q: [(q - 0.28, sy), (q - 0.28, mb + 0.02), (q + 0.28, mb + 0.02), (q + 0.28, sy)]
        c = h.freeform(s, [(m, sy)] + up(a) + up(b) + [(W - m, sy), (W - m, bot), (m, bot)], f=soft)
        c.name = "Infographic_support"
        _line_text(s, P, m + 0.25, sy, full - 0.5, sh, supports)
    if feedback:
        back = next((i for i, p in enumerate(directs) if len(feedback) > 3 and feedback[3] and feedback[3] in (p[0], p[1])), None)
        if len(feedback) > 3 and feedback[3] and back is None:
            raise ValueError(f"operating_model: feedback goes back to {feedback[3]!r}, which is not one of the directing parts")
        end, ry = m + room, top + fh
        left = m if back is None else m + (back + 0.5) * bw
        h.freeform(s, [(end, my - 0.04), (end, ry), (left, ry)] if back is not None else [(end, my - 0.04), (end, ry), (left, ry), (left, ry + 0.14)],
                   ln=tone, lw=3, closed=False).name = "Infographic_feedback"
        if back is not None:
            h.path_arrow(s, [(left, ry), (left, mid - at(left) / 2 - 0.05)], c=tone, w=3).name = "Feeds_back"
        _line_text(s, S, left + (0.1 if back is not None else 0), top, end - left - 0.1, fh - 0.06, feedback[:3])
    if insight:
        sd.text(s, S, m, H - 1.42, full, 0.42, insight, size=_fit(S, [insight], full, 13, 18, "strong"), role="strong", color=S.ink, anchor=MSO_ANCHOR.MIDDLE)
    return d.finish(s, notes, source)


@contextlib.contextmanager
def _dry(s):
    """Draw to measure: whatever is added to the slide inside is taken away again."""
    tree = s.shapes._spTree
    had = set(tree)
    yield
    for e in [e for e in tree if e not in had]:
        tree.remove(e)


def _line_text(s, T, x, y, w, hgt, part):
    """(layer, who, what) along a wide, low band, on one line when it fits."""
    layer, who, does = (tuple(part) + ("", "", ""))[:3]
    runs = [(layer + "   ", "body"), (who + " ", "strong"), (does, "body")]
    z = next((q for q in (18, 17, 16, 15, 14, 13, 12.5) if sum(_wide(T, t, q, r) for t, r in runs) * 1.03 <= w), 12)
    tf = h.textbox(s, x, y, w, hgt, MSO_ANCHOR.MIDDLE)
    h.line_spacing(tf.paragraphs[0], 1.0)
    for t, r in runs:
        if t.strip():
            sd.srun(T, tf.paragraphs[0], t, T.ink, size=z, font=T.fonts[r], bold=r == "strong" and T.type_name == "brand")


def handovers(d: Deck, kicker: str, title: str, emphasis: str, steps: Sequence, labels: Optional[Sequence[str]] = None,
              insight: str = "", source: str = "", notes: str = ""):
    """A process where the point is who does what: one lane per owner, the work crossing from lane to lane. steps: 3-6 of
    (step, owner, what this owner hands over). An owner who comes back keeps the same lane. labels: ("Owner", "Hands over") in
    the deck's language."""
    S = d.S
    d.lang(title)
    labels = labels or d.L("lane")
    s = d.slide(background="flat", title=title)
    full, m = W - 2 * S.margin, S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    d.used.append("handovers")
    steps = [tuple(map(str, t)) for t in steps][:6]
    n = len(steps)
    owners = list(dict.fromkeys(t[1] for t in steps))
    lane = [owners.index(t[1]) for t in steps]
    slot = _field(d)
    F = _on_field(S, slot)
    top, bot = y0 + 0.5, H - 0.95 - (0.5 if insight else 0)
    rh = (bot - top) / len(owners)
    ow = min(2.6, max(1.7, max(_wide(S, o, 16, "strong") for o in owners) + 0.3))
    oz = next((z for z in (18, 17, 16, 15, 14, 13) if all(_tall(S, o, ow - 0.15, z, "strong", 1.05) <= rh - 0.1 for o in owners)), 12)
    ax, aw = m + ow + 0.1, full - ow - 0.1
    alone = len(owners) == n                                    # every step in its own lane: the free lane holds the deliverable
    if alone:
        tw = 2.9
        bw = min(2.75, (aw - tw - 0.2) * 0.55)
        step = (aw - bw - tw - 0.2) / (n - 1)
        bh = min(rh - 0.12, 0.85)
    else:
        step = aw / n
        bw, bh = step - 0.36, min(0.7, rh * 0.5)
        tw = step - 0.12
    sd.text(s, S, m, top - 0.42, ow, 0.36, labels[0], size=13, color=S.muted, anchor=MSO_ANCHOR.MIDDLE)
    for i in range(len(owners) + 1):
        c = sd.card(s, S, m, top + i * rh, full, 0.014, fill=S.faint, radius=0, shadow=False)
        c.name = "Rule"
    for i, o in enumerate(owners):
        sd.text(s, S, m, top + i * rh, ow - 0.1, rh, o, size=oz, role="strong", color=S.ink, anchor=MSO_ANCHOR.MIDDLE, line=1.05)
    nw = 0.5 if bw >= 1.9 else 0.32
    z = next((q for q in (18, 17, 16, 15, 14, 13, 12) if all(_tall(S, t[0], bw - nw - 0.22, q, "strong", 1.0) <= bh and
              all(_wide(S, w_, q, "strong") <= bw - nw - 0.27 for w_ in t[0].split()) for t in steps)), 11.5)
    room = rh - 0.1 if alone else rh - bh - 0.2
    dz = next((q for q in (18, 17, 16, 15, 14, 13, 12) if all(_tall(S, t[2], tw - 0.1, q, line=1.08) <= room for t in steps)), 11.5)
    boxes = []
    for i, t in enumerate(steps):
        x = ax + i * step
        ly = top + lane[i] * rh
        y = ly + ((rh - bh) / 2 if alone else 0.12)
        boxes.append((x, y))
        tip = 0.2
        c = h.freeform(s, [(x, y), (x + bw - tip, y), (x + bw, y + bh / 2), (x + bw - tip, y + bh), (x, y + bh)], f=slot)
        c.name = f"Infographic_handovers_{S.type_name}" if i == 0 else "Infographic_step"
        sd.text(s, F, x + 0.1, y, nw, bh, str(i + 1), size=26 if nw == 0.5 else 18, role="numeral", color=F.ink, anchor=MSO_ANCHOR.MIDDLE, line=1.0)
        sd.text(s, F, x + 0.1 + nw, y, bw - nw - 0.22, bh, t[0], size=z, role="strong", color=F.ink, anchor=MSO_ANCHOR.MIDDLE, line=1.0)
        if alone:
            sd.text(s, S, x + bw + 0.15, ly, tw, rh, t[2], size=dz, color=S.ink, anchor=MSO_ANCHOR.MIDDLE, line=1.08)
        else:
            sd.text(s, S, x, y + bh + 0.04, tw, room, t[2], size=dz, color=S.ink, line=1.08)
    tone = S.accent_text() if S.accent_text() != slot else S.ink
    lx = boxes[0][0] + bw + 0.15 if alone else ax
    sd.text(s, S, lx, top - 0.42, 3.5, 0.36, labels[1], size=13, color=S.muted, anchor=MSO_ANCHOR.MIDDLE)
    for i in range(1, n):
        (x1, y1), (x2, y2) = boxes[i - 1], boxes[i]
        if alone:
            gx = x1 + min(0.4, step * 0.4)
            pts = [(gx, y1 + bh + 0.02), (gx, y2 + bh / 2), (x2 - 0.05, y2 + bh / 2)]
        elif lane[i] == lane[i - 1]:
            pts = [(x1 + bw + 0.04, y1 + bh / 2), (x2 - 0.05, y2 + bh / 2)]
        else:
            gx = x2 - 0.24
            pts = [(x1 + bw + 0.02, y1 + bh / 2), (gx, y1 + bh / 2), (gx, y2 + bh / 2), (x2 - 0.04, y2 + bh / 2)]
        h.path_arrow(s, pts, c=tone, w=2.25).name = "Handover"
    if insight:
        sd.text(s, S, m, H - 1.42, full, 0.42, insight, size=_fit(S, [insight], full, 13, 18, "strong"), role="strong", color=S.ink, anchor=MSO_ANCHOR.MIDDLE)
    return d.finish(s, notes, source)


def _verdicts(rows, words):
    """(state, status text, share of the target) per row. A status is never guessed: a row that does not settle it is refused."""
    got = []
    for r in rows:
        name, target, actual, said = (r + ("",))[:4]
        real = fx.judge(target, actual)
        if said:
            state = fx.state(said, words)
            if real in ("met", "missed") and state in ("met", "missed") and state != real:
                raise ValueError(f"scorecard: '{name}' says '{said}', but {actual} against {target} is {real}. Correct the figures, the target's "
                                 "sign (≤, ≥, <, >) or the status.")
            if real == "unknown" and state != "neutral":
                raise ValueError(f"scorecard: '{name}' says '{said}', but has no result or no target ({target} / {actual}).")
        elif real is None:
            raise ValueError(f"scorecard: '{name}': {actual} against {target} does not settle whether the target was met. Write the target with its sign "
                             "(≤10 days, ≥95%, 90-95%) and both values in one unit, or give the status as the fourth value.")
        else:
            state = "neutral" if real == "unknown" else real
        got.append((state, said or {"met": words[0], "missed": words[1], "neutral": words[2]}[state], fx.ratio(target, actual)))
    return got


def scorecard(d: Deck, kicker: str, title: str, emphasis: str, rows: Sequence, headers: Optional[Sequence[str]] = None,
              words: Optional[Sequence[str]] = None, source: str = "", notes: str = ""):
    """Results against targets: a native table in which the misses stand out and every gap is drawn to scale. rows: 2-8 of
    (measure, target, actual[, status]). Write a target with its sign or range ("≤10 days", "≥95%", "90-95%"); the status is
    then worked out, and "N/A" or "TBD" reads "Not measured", never missed. A row that does not settle it needs the status as fourth value (your own
    words are kept; "At risk" or "Partly" stay neutral). All bars share one target line, so 86% of 100% and 13 days against 10 can be
    compared. The bars are shapes beside the table: after changing a figure, build the slide again (qa_check finds a stale bar).
    headers: five, for example ("KPI", "Target", "Actual", "Against target", "Status"); words: met, missed[, not measured]; both come in the
    deck's language when left out."""
    S = d.S
    d.lang(title)
    headers = headers or d.L("kpi")
    words = tuple(words or d.L("verdict"))
    s = d.slide(background="flat", title=title)
    full, m = W - 2 * S.margin, S.margin
    y0 = sd.head(s, S, kicker, title, emphasis, w=full)
    d.used.append("scorecard")
    rows = [tuple(map(str, r)) for r in rows]
    if not 1 <= len(rows) <= 8:
        raise ValueError(f"scorecard: {len(rows)} rows, one slide holds 8. Split them over two slides, for example by theme.")
    words = words if len(words) > 2 else words + d.L("verdict")[2:]
    got = _verdicts(rows, words)
    drawn = any(g[2] is not None for g in got)
    cols = [0, 1, 2] + ([3] if drawn else []) + [4]
    head = [headers[c] for c in cols]
    grid = [head] + [[r[0], r[1], r[2]] + ([""] if drawn else []) + [{"met": "✓  ", "missed": "✕  ", "neutral": "–  "}[g[0]] + g[1]] for r, g in zip(rows, got)]
    top, room = y0 + 0.15, H - 1.1 - y0 - 0.15
    strong = [0, len(cols) - 1]
    for z in (22, 20, 19, 18, 17, 16, 15, 14, 13, 12):
        role = lambda i, j: "strong" if j in strong or i == 0 else "numeral"
        size = lambda i, j: 13 if i == 0 else z
        ws = [max(_wide(S, line[j], size(i, j), role(i, j)) for i, line in enumerate(grid)) * 1.06 + (0.5 if j else 0.3) for j in range(len(cols))]
        left = full - sum(ws)
        if left >= (2.2 if drawn else 0) and z / 72 * 1.2 + 0.2 <= (room - 0.5) / len(rows):
            break
    else:
        ws[0] = max(2.0, ws[0] + left - (2.0 if drawn else 0))      # a long name wraps, the figures never do
        left = full - sum(ws)
    if drawn:
        ws[3] += max(0.0, left)
    else:
        ws[0] += max(0.0, left)
    rh = min(0.95, (room - 0.5) / len(rows))
    hs = [0.5] + [rh] * len(rows)
    order = list(range(len(cols)))[::-1] if d.rtl else list(range(len(cols)))
    lines = [[line[j] for j in order] for line in grid]
    shp = h.styled_table(s, m, top, full, sum(hs), lines[0], lines[1:], col_widths=[ws[j] for j in order], font=S.fonts["body"],
                         cs_font=S.fonts.get("arabic"), rtl_mode=d.rtl)
    shp.name = f"Infographic_table_scorecard_{S.type_name}"
    miss = _field(d)                                            # the strong colour is for the rows that need a decision
    M = _on_field(S, miss)
    near, far = (PP_ALIGN.RIGHT, PP_ALIGN.LEFT) if d.rtl else (PP_ALIGN.LEFT, PP_ALIGN.RIGHT)
    for i in range(len(grid)):
        shp.table.rows[i].height = h.Inches(hs[i])
        for k, j in enumerate(order):
            tc = shp.table.cell(i, k)
            pr = tc._tc.tcPr
            flag = i > 0 and j == len(cols) - 1 and got[i - 1][0] == "missed"
            for e in list(pr):
                if e.tag.endswith(("}solidFill", "}noFill")):
                    pr.remove(e)
                elif e.tag.endswith("}lnB"):
                    e.set("w", str(int((1.75 if i == 0 else 0.75) * 12700)))
                    for q in list(e):
                        e.remove(q)
                    h.clr(h.etree.SubElement(e, h.qn("a:solidFill")), S.ink if i == 0 else S.faint)
            if flag:
                h.clr(h.etree.SubElement(pr, h.qn("a:solidFill")), miss)
            else:
                h.etree.SubElement(pr, h.qn("a:noFill"))
            tc.margin_left = tc.margin_right = h.Inches(0.16 if j else 0.04)
            tc.margin_top = tc.margin_bottom = h.Inches(0.03)
            tc.vertical_anchor = MSO_ANCHOR.MIDDLE
            par = tc.text_frame.paragraphs[0]
            for q in list(par.runs):
                par._p.remove(q._r)
            par.alignment = far if j in (1, 2) else near
            heavy = i > 0 and j == 2 and got[i - 1][0] == "missed"
            sd.srun(S, par, grid[i][j], M.ink if flag else S.muted if i == 0 or j == 1 else S.ink, size=size(i, j), font=S.fonts[role(i, j)],
                    bold=role(i, j) == "strong" or heavy)
    if drawn:
        bx, bw = m + sum(ws[:3]) + 0.25, ws[3] - 0.5
        most = max(1.12, max(g[2] or 0 for g in got) * 1.02)
        tx = bx + bw / most
        over = S.accent_text() if S.accent_text() != miss else S.ink
        for i, g in enumerate(got):
            if g[2] is None:
                continue
            y, bh = top + 0.5 + i * rh + rh * 0.32, rh * 0.36
            end = bx + bw * g[2] / most
            c = sd.card(s, S, bx, y, max(0.04, min(end, tx) - bx), bh, fill=miss if g[0] == "missed" else S.faint, radius=0, shadow=False)
            c.name = f"Infographic_scorecard_bar_{i + 1}"
            h.describe_shape(c, f"{rows[i][0]}: {rows[i][2]} against {rows[i][1]}")      # qa_check compares this with the table
            if end > tx + 0.02:                                  # past the target line: too many days, or more than asked
                sd.card(s, S, tx, y, end - tx, bh, fill=over if g[0] == "missed" else S.faint, radius=0, shadow=False).name = "Past_target"
            elif g[0] == "missed":                                      # what is missing up to the line
                h.shape(s, MSO_SHAPE.RECTANGLE, end, y, tx - end, bh, ln=miss, lw=1.25, dash="sysDash").name = "Missing"
        sd.card(s, S, tx - 0.012, top + 0.5, 0.024, rh * len(rows), fill=S.ink, radius=0, shadow=False).name = "Target_line"
        lab = "الهدف" if d.rtl else "Target"
        lw = _wide(S, lab, 11, "body") + 0.3
        if tx + 0.05 + lw < m + sum(ws[:4]) and tx - _wide(S, headers[3], 13, "strong") - 0.3 > bx - 0.25:   # what the line means, where the header leaves room
            sd.text(s, S, tx - lw / 2, top + 0.23, lw, 0.26, lab, size=11, color=S.ink, align=PP_ALIGN.CENTER)
    return d.finish(s, notes, source)


fx.guard(sys.modules[__name__])                              # no recipe leaves out a text without saying so
