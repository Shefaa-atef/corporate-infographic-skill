"""Style DNA: a seeded design randomiser that keeps every deck inside one curated look.

The look (colour, type, cards, ornaments, hero art) is distilled from a reference board of ~230
contemporary corporate decks (see references/design-dna.md). Each call to ``roll_style(seed)``
draws one coherent combination from that family, so two decks never look alike while both still
read as the same design language. The same seed always gives the same style.

    import style_dna as sd
    S = sd.roll_style(seed=7, brand=None, mood=None)   # or seed=None for a fresh random deck
    prs = sd.new_deck(S)                              # 16:9 deck with theme colours + fonts applied
    s = sd.blank(prs, S)                              # slide with the style's background
    sd.title(s, S, "Grow the grid", "without new lines", x=0.8, y=0.7, w=8)
    print(S.manifest())                               # paste into design-plan.md

Every colour is a theme slot (a:schemeClr) so Design > Variants > Colors re-skins the deck in
PowerPoint. Every text stays a native, editable text box.
"""
from __future__ import annotations

import os
import random
import re
import sys
from dataclasses import dataclass, field
from typing import Optional, Sequence

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import pptx_helpers as h  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402
from pptx.util import Inches  # noqa: E402

W, H = 13.333, 7.5

# --------------------------------------------------------------------------- palettes
# Theme slots: dk1 ink, lt1 paper, dk2 deep support, lt2 soft surface,
# accent1 primary, accent2 pop, accent3 primary tint, accent4 support, accent5 muted, accent6 alert/warm.
# "mode" says which slot is the page: light pages use lt1, dark pages use dk1.
PALETTES: dict[str, dict] = {
    "acid-mono": dict(mode="light", dk1="0E0E0E", lt1="F3F3EF", dk2="2B2B2B", lt2="E4E4DE",
                      accent1="0E0E0E", accent2="C8F542", accent3="D6D6CF", accent4="6E6E69",
                      accent5="A9A9A3", accent6="FF5A36", tags={"bold", "tech", "minimal"}),
    "royal-lime": dict(mode="light", dk1="0B1033", lt1="F4F6FF", dk2="1C2A7A", lt2="E2E8FF",
                       accent1="2E4BFF", accent2="D4FF3A", accent3="B3C2FF", accent4="0B1033",
                       accent5="7C8DD9", accent6="FF6B3D", tags={"bold", "tech", "finance"}),
    "royal-night": dict(mode="dark", dk1="070B24", lt1="F2F5FF", dk2="111C52", lt2="C2CEF5",
                        accent1="2F6BFF", accent2="8FB4FF", accent3="1B2C80", accent4="5CE1FF",
                        accent5="5B6696", accent6="FFB13D", tags={"tech", "finance", "premium"}),
    "emerald-forest": dict(mode="dark", dk1="0A2A20", lt1="F0F6F1", dk2="12443A", lt2="CBE7D7",
                           accent1="23A26B", accent2="C6F25A", accent3="2E6B57", accent4="9ED9B8",
                           accent5="6B8C80", accent6="FFB547", tags={"green", "energy", "premium"}),
    "mint-paper": dict(mode="light", dk1="0F2A22", lt1="F1F6F2", dk2="1B4D3E", lt2="DAEEE2",
                       accent1="1E7A56", accent2="B8F04A", accent3="A5D8BD", accent4="0F2A22",
                       accent5="6F9A88", accent6="F2994A", tags={"green", "health", "calm"}),
    "noir-neon": dict(mode="dark", dk1="0A0B0A", lt1="F2F4EE", dk2="1B1D1A", lt2="B7BCB1",
                      accent1="C6FF3D", accent2="7DFFB2", accent3="2C2F2A", accent4="8E9489",
                      accent5="4A4E47", accent6="FF5A36", tags={"bold", "tech", "premium"}),
    "cream-signal": dict(mode="light", dk1="161311", lt1="F3EEE4", dk2="3A2E27", lt2="E6DECF",
                         accent1="FF4A1C", accent2="161311", accent3="F6B9A4", accent4="8C7E70",
                         accent5="C8BAA7", accent6="2E5BFF", tags={"editorial", "bold", "warm"}),
    "ice-glass": dict(mode="light", dk1="0C1B3A", lt1="F3F7FD", dk2="1D3B78", lt2="DCE7F7",
                      accent1="1F5BFF", accent2="7CC8FF", accent3="B8D2FF", accent4="0C1B3A",
                      accent5="8EA3C7", accent6="FF7A45", tags={"tech", "health", "calm"}),
    "violet-lime": dict(mode="light", dk1="1B1440", lt1="F5F3FC", dk2="3A2D86", lt2="E6E1FA",
                        accent1="6A4DFF", accent2="D2F54A", accent3="C9BEFF", accent4="1B1440",
                        accent5="9A90C9", accent6="FF6FAE", tags={"bold", "tech", "creative"}),
    "deep-teal": dict(mode="dark", dk1="0C3236", lt1="F1F6F4", dk2="134A4F", lt2="CFE3DE",
                      accent1="3FB6A8", accent2="F2C879", accent3="1F6B6B", accent4="A7DCD3",
                      accent5="6D9792", accent6="FF8A5B", tags={"health", "calm", "premium"}),
    "redline-editorial": dict(mode="light", dk1="111111", lt1="EDEDEA", dk2="333333", lt2="DBDBD6",
                              accent1="E3242B", accent2="111111", accent3="F4B1B3", accent4="77776F",
                              accent5="BCBCB6", accent6="1F4FFF", tags={"editorial", "bold", "minimal"}),
    "cocoa-blush": dict(mode="light", dk1="3A1F15", lt1="F7EFE6", dk2="5A3426", lt2="F3D2DE",
                        accent1="3A1F15", accent2="F59BC0", accent3="E7D3BF", accent4="C7E86A",
                        accent5="A38575", accent6="FF8A3D", tags={"editorial", "warm", "creative"}),
    "aurora-ink": dict(mode="dark", dk1="0B0C14", lt1="F2F1FA", dk2="1A1C2E", lt2="C8C6E0",
                       accent1="7B5CFF", accent2="3FD6FF", accent3="2A2D4A", accent4="FF8F5C",
                       accent5="6E6C8F", accent6="C6FF3D", tags={"creative", "tech", "premium"}),
    "butter-ink": dict(mode="light", dk1="141414", lt1="FAF3D2", dk2="2E2A1E", lt2="F1E27C",
                       accent1="141414", accent2="FF5A1F", accent3="EBDD9A", accent4="7C7356",
                       accent5="BDB38A", accent6="2E5BFF", tags={"bold", "creative", "warm"}),
    "teal-coral": dict(mode="light", dk1="06262B", lt1="F0F7F5", dk2="0E4A50", lt2="D5E9E5",
                       accent1="00737A", accent2="FF8B66", accent3="9FD3CC", accent4="06262B",
                       accent5="7DA3A1", accent6="FFC24A", tags={"health", "calm", "energy"}),
    "crimson-cream": dict(mode="light", dk1="2A0E10", lt1="FBF4E9", dk2="5C1A20", lt2="F0E2CD",
                          accent1="A3171F", accent2="F2B8A8", accent3="E8CDB0", accent4="2A0E10",
                          accent5="B59A86", accent6="F5A300", tags={"warm", "editorial", "finance"}),
    "plum-peach": dict(mode="light", dk1="2A0E2E", lt1="FBF3EF", dk2="4D1B54", lt2="F0DFE4",
                       accent1="7A1F6B", accent2="FFB38A", accent3="E3BFD6", accent4="2A0E2E",
                       accent5="A88AA5", accent6="FF6A3D", tags={"creative", "premium", "health"}),
    "leaf-navy": dict(mode="light", dk1="0E1C36", lt1="F5F8F0", dk2="1C355E", lt2="DFEAD2",
                      accent1="2F8A3B", accent2="8FD0F5", accent3="BFE0A8", accent4="5C7A99",
                      accent5="94A89A", accent6="FFB000", tags={"green", "energy", "finance"}),
    "sun-ink": dict(mode="light", dk1="16150F", lt1="FFFBEF", dk2="3B3725", lt2="F4EBCB",
                    accent1="FFC21A", accent2="16150F", accent3="FFE59A", accent4="8A8063",
                    accent5="C2B48A", accent6="E4432B", tags={"bold", "energy", "warm"}),
    "wine-apricot": dict(mode="dark", dk1="2B0A16", lt1="FBF1EC", dk2="4A1527", lt2="EBCFC9",
                         accent1="FF7A59", accent2="FFC79A", accent3="6E2238", accent4="E8A0A8",
                         accent5="9A6570", accent6="FFD23F", tags={"premium", "creative", "warm", "finance"}),
    # from here on rolled on their own stream (_LATER), so older seeds keep their palette
    "azure-sand": dict(mode="light", dk1="0A2239", lt1="FAF7F0", dk2="134B78", lt2="EBE3D2",
                       accent1="1273B8", accent2="F6C56B", accent3="A9D2EE", accent4="0A2239",
                       accent5="8A9CAB", accent6="F0623D", tags={"calm", "editorial", "finance", "energy"}),
    "sky-graphite": dict(mode="light", dk1="1A1F25", lt1="F1F4F6", dk2="38424D", lt2="DAE2E8",
                         accent1="1583BF", accent2="9BE4FF", accent3="BFD3DF", accent4="1A1F25",
                         accent5="8996A1", accent6="FF6B4A", tags={"tech", "minimal", "health"}),
    "steel-night": dict(mode="dark", dk1="0A1D2B", lt1="F1F6F9", dk2="133549", lt2="C5D9E6",
                        accent1="2E9FD8", accent2="FFD166", accent3="1D5170", accent4="8CD3F2",
                        accent5="5F7F92", accent6="FF7F50", tags={"tech", "energy", "premium"}),
    "olive-linen": dict(mode="light", dk1="23260F", lt1="F8F6EB", dk2="404621", lt2="E6E6CE",
                        accent1="66732B", accent2="F2BC4E", accent3="CCD49E", accent4="23260F",
                        accent5="9A9C7C", accent6="D9552B", tags={"green", "calm", "editorial", "warm"}),
    "moss-night": dict(mode="dark", dk1="161C10", lt1="F4F5E9", dk2="2A341C", lt2="D3D9BE",
                       accent1="A9C23F", accent2="F3E0A6", accent3="475629", accent4="D6E38A",
                       accent5="7D8768", accent6="FF8A4C", tags={"green", "energy", "premium"}),
    "terracotta-petrol": dict(mode="light", dk1="2B1A12", lt1="FBF5EC", dk2="5B3322", lt2="F0E1CD",
                              accent1="B5532B", accent2="8CC7C4", accent3="EBC2A6", accent4="1F5C63",
                              accent5="A88F7C", accent6="E9A23B", tags={"warm", "editorial", "calm"}),
    "lilac-ink": dict(mode="light", dk1="1F1433", lt1="F8F5FC", dk2="43276E", lt2="E7DDF5",
                      accent1="7D43C4", accent2="FFB7CF", accent3="D2BBEE", accent4="1F1433",
                      accent5="9C8BB3", accent6="FFA630", tags={"creative", "health", "calm"}),
}
_LATER = ("azure-sand", "sky-graphite", "steel-night", "olive-linen", "moss-night", "terracotta-petrol", "lilac-ink")

# --------------------------------------------------------------------------- type systems
# Families come only from scripts/install_fonts.py (all OFL). Each role lists fallbacks.
TYPE_SYSTEMS: dict[str, dict] = {
    "grotesk-light": dict(title=["Inter Tight Light", "Manrope Light"], title_case="sentence",
                          title_size=(40, 54), strong=["Inter Tight SemiBold", "Manrope SemiBold"],
                          body=["Inter Tight", "Manrope"], label=["Inter Tight Medium", "Manrope Medium"],
                          numeral=["Inter Tight Light", "Manrope Light"], label_case="upper", tags={"calm", "premium"}),
    "geometric-heavy": dict(title=["Manrope ExtraBold", "Inter Tight ExtraBold"], title_case="sentence",
                            title_size=(36, 48), strong=["Manrope ExtraBold"], body=["Manrope", "Inter Tight"],
                            label=["Manrope SemiBold"], numeral=["Manrope ExtraBold"], label_case="upper",
                            tags={"bold", "tech"}),
    "condensed-caps": dict(title=["Oswald SemiBold", "Oswald"], title_case="upper", title_size=(44, 60),
                           strong=["Oswald Medium"], body=["Inter Tight", "Manrope"],
                           label=["Oswald Medium"], numeral=["Oswald SemiBold"], label_case="upper",
                           tags={"bold", "editorial"}),
    "editorial-serif": dict(title=["Fraunces Light", "Newsreader Light", "Fraunces"], title_case="sentence",
                            title_size=(40, 56), strong=["Inter Tight SemiBold", "Manrope SemiBold"],
                            body=["Inter Tight", "Manrope"], label=["Inter Tight Medium"],
                            numeral=["Fraunces Light", "Newsreader Light"], label_case="upper",
                            tags={"editorial", "premium", "calm", "warm"}),
    "tech-mono": dict(title=["Space Grotesk Medium", "Space Grotesk"], title_case="sentence",
                      title_size=(38, 50), strong=["Space Grotesk Medium", "Space Grotesk"],
                      body=["Space Grotesk", "Inter Tight"], label=["JetBrains Mono", "JetBrains Mono Medium"],
                      numeral=["Space Grotesk Light", "Space Grotesk"], label_case="upper", tags={"tech", "bold"}),
    "wide-display": dict(title=["Unbounded Medium", "Unbounded"], title_case="sentence", title_size=(30, 40),
                         strong=["Manrope SemiBold"], body=["Manrope", "Inter Tight"], label=["JetBrains Mono"],
                         numeral=["Unbounded Light", "Unbounded"], label_case="upper", tags={"tech", "creative"}),
}
ARABIC_FONTS = ["IBM Plex Sans Arabic", "Tajawal"]

TITLE_MOVES = ["color_word", "highlight_word", "muted_tail", "plain"]
_MOVE_WEIGHTS = {"plain": 4, "accent": 1.5, "color_word": 1.2}        # one coloured phrase in every title is a habit too; "accent" sets the whole title in colour
CARD_RADIUS = {"sharp": 0.02, "soft": 0.12, "round": 0.26}
CARD_SURFACES = ["filled", "hairline", "inverted", "frosted"]
BACKGROUNDS = ["flat", "grid", "dots", "glow"]   # + "tint" in the per-slide rhythm; "corner_shape", "band",
#   "spot" stay available by name but are never rolled (they can collide with charts)
ORNAMENTS = ["asterisk", "sparkle", "rings", "ribbon", "none"]
NUMERALS = ["outlined", "solid", "index"]
# House taste: weights learned from the owner's picks on the 12-cover review (liked: bento covers on
# noir-neon / royal-lime / emerald-forest / ice-glass, the redline light-streak split, the cocoa-blush
# serif marker; passed over: abstract wave art, spheres, glowing arches, butter-ink, violet serif).
# roll_style(taste=None) gives a uniform roll; pass your own dict with the same keys to steer it.
HOUSE_TASTE = {
    "palette": {"noir-neon": 3, "royal-lime": 3, "redline-editorial": 3, "cocoa-blush": 3,
                "emerald-forest": 3, "ice-glass": 2, "teal-coral": 2, "crimson-cream": 2, "plum-peach": 2, "leaf-navy": 2, "sun-ink": 2,
                "wine-apricot": 2, "cream-signal": 1, "violet-lime": 1,
                "royal-night": 1, "butter-ink": 1, "azure-sand": 3, "sky-graphite": 2.5, "steel-night": 2.5, "lilac-ink": 1},
    "cover": {"bento": 3, "split": 2.5, "scene": 2.5, "giant": 1, "fullbleed": 1},
}
FRAMES = ("classic", "topline", "ledger", "rail", "corner")   # deck chrome: where the deck name + page live
#   classic  deck name bottom-left, page bottom-right
#   topline  deck name + page in the top-right corner, nothing at the bottom (more room for content)
#   ledger   a full-width hairline over the footer, page number big in the pop colour
#   rail     deck name runs vertically up the left edge, page at the bottom of the rail
#   corner   a large faint page numeral in the bottom-right corner, deck name small bottom-left

# which shapes a deck reaches for first, per job; each deck rolls its own order so two decks on similar
# briefs do not end up with the same diagrams (manifest prints the deck's picks)
ROLE_SHAPES = {
    "process":   ["branch_flow", "winding_road", "staircase", "fan_steps", "spine_list", "ring_cycle", "numeral_rows"],
    "numbers":   ["kpi_strip", "stat_columns", "bubble_cluster", "donut", "tube_bars", "build_up", "dumbbell"],
    "compare":   ["dumbbell", "balance", "harvey_row", "heat_matrix", "petal_quad", "venn_chain"],
    "structure": ["layer_stack", "honeycomb", "orbit_hub", "half_dome", "target_rings", "petal_quad"],
    "risks":     ["risk_rows", "risk_map", "heat_matrix"],
    "people":    ["team_cards", "person_hub", "cutout_cards"],
    "object":    ["cutout_callouts", "object_split", "cutout_hero", "cutout_row"],
}
PICTURES = ("photo",)          # real photos, photo cutouts and flat drawings


def _wchoice(rng, options, weights: Optional[dict], default: float = 2.0):
    """Seeded weighted choice; weights missing from the table get `default`."""
    opts = list(options)
    if not weights:
        return rng.choice(opts)
    w = [max(0.0, float(weights.get(o, default))) for o in opts]
    if sum(w) <= 0:
        return rng.choice(opts)
    return rng.choices(opts, weights=w, k=1)[0]


PHOTO_MASKS = ["pill", "arch", "circle", "rounded", "tab"]

# Pairings that look wrong together are simply excluded.
_AVOID = {
    ("condensed-caps", "ice-glass"), ("wide-display", "cocoa-blush"), ("editorial-serif", "noir-neon"),
    ("editorial-serif", "royal-lime"), ("wide-display", "redline-editorial"), ("condensed-caps", "deep-teal"),
}


@dataclass
class Style:
    seed: int
    palette_name: str
    palette: dict
    type_name: str
    type_spec: dict
    fonts: dict
    title_move: str
    radius_name: str
    surface: str
    background: str
    ornament: str
    numeral: str
    photo_mask: str
    shadow: bool
    margin: float
    rng: random.Random = field(repr=False)
    roll_args: dict = field(default_factory=dict)
    title_count: int = 0
    taste: Optional[dict] = None

    # ---- semantic colour roles (theme references) ----
    @property
    def dark(self) -> bool:
        return self.palette["mode"] == "dark"

    @property
    def bg(self):
        ground = self.__dict__.get("_ground")               # a slide on the deck's colour field (recipes.Deck)
        if ground:
            return ground
        return "dk1" if self.dark else "lt1"

    @property
    def ink(self):
        return "lt1" if self.dark else "dk1"

    @property
    def muted(self):
        """Secondary text colour. Darker than a plain tint so captions stay readable on light paper;
        override per deck with `S.muted = ("dk1", 80, 20)` (slot, lumMod, lumOff)."""
        if getattr(self, "_muted", None) is not None:
            return self._muted
        return ("lt1", 78, None) if self.dark else ("dk1", 76, 18)   # >= 4.5:1 on every light palette (tested)

    @muted.setter
    def muted(self, value):
        self._muted = value

    @property
    def faint(self):
        a = 8 if self.__dict__.get("_ground") else 0         # tints need more body on a strong colour
        return ("lt1", None, None, 14 + a) if self.dark else ("dk1", None, None, 12 + a)

    @property
    def card_fill(self):
        if self.surface == "inverted":
            return "lt1" if self.dark else "dk1"
        if self.surface == "frosted":
            return ("lt1", None, None, 10) if self.dark else ("lt1", 30, 70)
        if self.dark:
            return "dk2"
        return ("lt1", 25, 75)

    @property
    def card_ink(self):
        if self.surface == "inverted":
            return "dk1" if self.dark else "lt1"
        return self.ink

    @property
    def card_muted(self):
        if self.surface == "inverted":
            return ("dk1", 76, 18) if self.dark else ("lt1", 75, None)
        return self.muted

    @property
    def primary(self):
        return "accent1"

    @property
    def radius(self) -> float:
        return CARD_RADIUS[self.radius_name]

    @property
    def pop(self) -> str:
        """The palette's pop colour: one element per slide at most (a sticker, the top risk, the key
        badge). It is accent2 (the palette's own pop, e.g. the blush in cocoa-blush) unless accent2 is
        just the ink or the primary again; then accent6, so one-hue palettes still get a standout."""
        a2 = self.palette["accent2"]
        ground = self.__dict__.get("_ground")
        if ground:
            far = [c for c in ("accent2", "accent6", "accent3") if self._dist(self.palette[c], self.palette[ground]) >= 110]
            return far[0] if far else self.ink
        import shape_library as _sl                  # the pop must differ from the deck's main data fills
        mains = {_sl.P(self), _sl.Q(self)}
        mains = {m if isinstance(m, str) else m[0] for m in mains}
        if "accent2" not in mains and a2 not in (self.palette["dk1"], self.palette["lt1"], self.palette["accent1"]) \
                and self._dist(a2, self.palette["accent1"]) >= 90:
            return "accent2"
        return "accent6"

    def on(self, fill_role: str):
        """Readable text colour on a filled shape of a given theme slot."""
        hexv = self.palette.get(fill_role) or self.palette.get({"bg1": "lt1", "tx1": "dk1"}.get(fill_role, ""), "")
        if not hexv:
            return self.ink
        r, g, b = int(hexv[0:2], 16), int(hexv[2:4], 16), int(hexv[4:6], 16)
        lum = 0.2126 * r + 0.7152 * g + 0.0722 * b
        L = self._lum(hexv)
        light = (max(self._lum(self.palette["lt1"]), L) + 0.05) / (min(self._lum(self.palette["lt1"]), L) + 0.05)
        return "dk1" if lum > 150 or light < 3 else "lt1"       # white on orange or lime is too weak for small type

    @staticmethod
    def _lum(hexv: str) -> float:
        def ch(v):
            v = v / 255
            return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
        r, g, b = (int(hexv[i:i + 2], 16) for i in (0, 2, 4))
        return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)

    @staticmethod
    def _dist(a: str, b: str) -> float:
        """Plain RGB distance between two hex colours (0..441): below ~90 they read as the same colour."""
        return sum((int(a[i:i + 2], 16) - int(b[i:i + 2], 16)) ** 2 for i in (0, 2, 4)) ** 0.5

    def contrast(self, a: str, b: str) -> float:
        """WCAG contrast ratio between two theme slots."""
        la, lb = self._lum(self.palette[a]), self._lum(self.palette[b])
        hi, lo = max(la, lb), min(la, lb)
        return (hi + 0.05) / (lo + 0.05)

    def accent_text(self, min_ratio: float = 3.0, bg: Optional[str] = None) -> str:
        """The accent slot that reads best as large text on the slide background, or on `bg` (a theme slot,
        e.g. an inverted card); falls back to ink."""
        on_bg = bg
        bg = bg or self.bg
        ink = self.ink if not on_bg else "lt1" if bg == "dk1" else "dk1"
        # an accent that is the ink again (cocoa-blush, acid-mono, butter-ink) shows no emphasis at all
        cands = [k for k in ("accent1", "accent2", "accent3")
                 if self.palette[k] not in (self.palette["dk1"], self.palette["lt1"])
                 and self._dist(self.palette[k], self.palette[ink]) >= 90]
        for k in cands:
            if self.contrast(k, bg) >= min_ratio:
                return k
        return ("lt1" if bg == "dk1" else "dk1") if on_bg else self.ink

    def pick_cover(self, options: Sequence) -> str:
        """Cover layout, weighted by the roll's taste table (uniform when taste=None)."""
        return _wchoice(self.rng, options, (self.taste or {}).get("cover"))

    def pick(self, options: Sequence, avoid: Sequence = ()):
        pool = [o for o in options if o not in avoid] or list(options)
        return self.rng.choice(pool)

    def manifest(self) -> str:
        f = self.fonts
        return (
            f"Style DNA seed {self.seed}  (reproduce: sd.roll_style("
            + ", ".join(f"{k}={v!r}" for k, v in (self.roll_args or {"seed": self.seed}).items()) + "))\n"
            f"- Picture language: {getattr(self, 'picture', 'photo')}\n"
            f"- Palette: {self.palette_name} ({self.palette['mode']}), highlight #{self.palette['accent2']}, pop (S.pop) #{self.palette['accent6']}, "
            f"primary #{self.palette['accent1']}\n"
            f"- Type: {self.type_name} (title {f['title']}, strong {f['strong']}, body {f['body']}, "
            f"labels {f['label']}, numerals {f['numeral']}, Arabic {f.get('arabic')}), "
            f"title move: {self.title_move}\n"
            f"- Cards: {self.radius_name} {self.surface}{' + soft shadow' if self.shadow else ''}; "
            f"background: {self.background}; ornament: {self.ornament}; numerals: {self.numeral}\n"
            f"- Photo mask: {self.photo_mask}; margin {self.margin:.2f} in\n"
            f"- Frame: {getattr(self, 'frame', 'classic')}; header: {self.deck_head}\n"
            + "- Shape set (use these first, in this order; never the same shape on two slides): "
            + "; ".join(f"{r} -> {', '.join(v[:3])}" for r, v in getattr(self, "shape_set", {}).items())
        )

    @property
    def deck_head(self) -> str:
        if getattr(self, "_deck_head", None) is None:
            self._deck_head = _wchoice(random.Random(self.seed * 7919 + 3), [k for k in HEAD_KINDS if k != "index"], _HEAD_WEIGHTS, 1.0)
        return self._deck_head

    def shapes_for(self, role: str, used: Sequence = ()) -> list:
        """This deck's preferred shapes for a job (process, numbers, compare, structure, risks, people,
        object), best first, minus the ones already used in the deck."""
        return [n for n in getattr(self, "shape_set", ROLE_SHAPES).get(role, []) if n not in used]

    def signature(self) -> tuple:
        return (self.palette_name, self.type_name, self.title_move, self.radius_name, self.surface,
                self.background, self.ornament, self.numeral, self.photo_mask)


# --------------------------------------------------------------------------- font resolution
_INSTALLED: Optional[set] = None


def installed_families() -> set:
    global _INSTALLED
    if _INSTALLED is None:
        fams = set()
        for fam, _sub in {**h.font_families("*.ttf"), **h.font_families("*.otf")}.values():
            if fam:
                fams.add(fam)
        _INSTALLED = fams
    return _INSTALLED


def _resolve(cands: Sequence[str], warn: list) -> str:
    have = installed_families()
    for c in cands:
        if c in have:
            return c
    warn.append(cands[0])
    return cands[0]  # keep the intended name; PowerPoint substitutes until the font is installed


def resolve_fonts(type_spec: dict) -> dict:
    warn: list = []
    out = {k: _resolve(type_spec[k], warn) for k in ("title", "strong", "body", "label", "numeral")}
    out["arabic"] = _resolve(ARABIC_FONTS, warn)
    out["code"] = _resolve(["JetBrains Mono"], warn)
    if warn and installed_families():
        print("style_dna: fonts not installed: " + ", ".join(sorted(set(warn))) +
              " -> run `python scripts/install_fonts.py` for the intended look.", file=sys.stderr)
    return out


# --------------------------------------------------------------------------- the client's brand
def _mix(a: str, b: str, t: float) -> str:
    """Hex colour a moved towards b by t (0..1)."""
    return "".join(f"{round(int(a[i:i + 2], 16) * (1 - t) + int(b[i:i + 2], 16) * t):02X}" for i in (0, 2, 4))


def read_brand(brand) -> Optional[dict]:
    """Any way a brand is given -> {"slots": {...}, "colours": [...], "heading", "body", "arabic", "logo", "frame"}.
    brand: a list of hex colours (main colour first), a client .pptx/.potx (its theme colours and fonts are read), or a
    dict with colours=[...], heading=, body=, arabic=, logo=<image>, frame=, template=<file>, and/or theme slots."""
    if not brand:
        return None
    if isinstance(brand, str):
        brand = {"template": brand} if brand.lower().endswith((".pptx", ".potx")) else [brand]
    if isinstance(brand, (list, tuple)):
        brand = {"colours": list(brand)}
    known = {"colours", "colors", "heading", "body", "arabic", "logo", "frame", "template"} | set(PALETTE_SLOTS)
    unknown = set(brand) - known
    if unknown:
        raise ValueError(f"brand: unknown key(s) {sorted(unknown)}; use {sorted(known)}")
    out = {"slots": {}, "colours": [], "heading": None, "body": None, "arabic": None, "logo": None, "frame": None}
    if brand.get("template"):
        out.update(_template_brand(brand["template"]))
    clean = lambda v: v.strip().lstrip("#").upper()
    if brand.get("colours") or brand.get("colors"):
        out["colours"], out["slots"] = [clean(v) for v in brand.get("colours") or brand.get("colors")], {}
    out["slots"].update({k: clean(v) for k, v in brand.items() if k in PALETTE_SLOTS})
    out.update({k: brand[k] for k in ("heading", "body", "arabic", "logo", "frame") if brand.get(k)})
    for v in [*out["colours"], *out["slots"].values()]:
        if not re.fullmatch(r"[0-9A-F]{6}", v):
            raise ValueError(f"brand: {v!r} is not a six-digit hex colour")
    if out["logo"] and not os.path.isfile(out["logo"]):
        raise ValueError(f"brand: logo file not found: {out['logo']}")
    return out


PALETTE_SLOTS = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6")


def _template_brand(path: str) -> dict:
    """Theme colours and fonts of a client's .pptx or .potx."""
    import zipfile

    from lxml import etree
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    with zipfile.ZipFile(path) as z:
        name = sorted(n for n in z.namelist() if re.fullmatch(r"ppt/theme/theme\d+\.xml", n))[0]
        root = etree.fromstring(z.read(name))
    slots = {}
    for k in PALETTE_SLOTS:
        el = root.find(f".//a:clrScheme/a:{k}", ns)
        if el is not None and len(el):
            slots[k] = (el[0].get("lastClr") or el[0].get("val")).upper()
    face = lambda which: ((root.find(f".//a:fontScheme/a:{which}/a:latin", ns)).get("typeface") or None)
    return {"slots": slots, "heading": face("majorFont"), "body": face("minorFont")}


def _brand_palette(b: dict, dark: Optional[bool]) -> dict:
    """A whole palette made of the brand's own colours and their tints: nothing from the board palettes leaks in.
    Slots the brand names itself are kept exactly."""
    white, black = "FFFFFF", "101418"
    cols = b["colours"] or [b["slots"][k] for k in ("accent1", "accent2", "accent6") if k in b["slots"]]
    main = b["slots"].get("accent1") or (cols[0] if cols else b["slots"].get("dk2", "1F3A5F"))
    rest = [c for c in cols if c != main]
    second = b["slots"].get("accent2") or (rest[0] if rest else _mix(main, white, 0.55))
    third = rest[1] if len(rest) > 1 else rest[0] if rest else _mix(main, black, 0.55)
    pal = dict(mode="dark" if dark else "light", dk1=_mix(main, black, 0.84), lt1=white, dk2=_mix(main, black, 0.55),
               lt2=_mix(main, white, 0.88), accent1=main, accent2=second, accent3=_mix(main, white, 0.72),
               accent4=_mix(main, black, 0.42), accent5=_mix(_mix(main, "808080", 0.6), white, 0.3), accent6=third)
    pal.update(b["slots"])
    if Style._lum(pal["dk1"]) > Style._lum(pal["lt1"]):       # some templates name their page colour dk1
        pal["dk1"], pal["lt1"] = pal["lt1"], pal["dk1"]
    return pal


# --------------------------------------------------------------------------- the roll
def roll_style(seed: Optional[int] = None, brand=None, mood: Optional[str] = None,
               palette: Optional[str] = None, type_system: Optional[str] = None, dark: Optional[bool] = None,
               taste="house", picture: Optional[str] = None, frame: Optional[str] = None,
               keep: Optional[str] = None) -> Style:
    """Draw one coherent style. seed=None picks a fresh random seed (printed in the manifest).

    keep:  a small file for the seed, e.g. "style_seed.txt" next to the build script: the first run rolls a
           fresh look and writes it, rebuilds reuse it, deleting the file gives another version.
    brand: the client's own look, which beats the roll: ["#0057B8", "#FFC72C"] (main colour first), a client
           "template.potx" / .pptx (its colours and fonts are read), or a dict: colours=[...], heading="Font",
           body="Font", arabic="Font", logo="logo.png" (placed on every slide), frame=, or theme slots
           (accent1=...). The whole palette is then built from these colours; only the layouts still vary.
    mood:  optional tag(s) to bias the roll (several words: the palettes matching the most of them): bold, tech, finance, green, energy, health, calm, editorial,
           premium, creative, warm, minimal.
    palette / type_system / dark: pin one axis, randomise the rest.
    taste: "house" (default; HOUSE_TASTE weights), None (uniform), or a dict like HOUSE_TASTE.
    frame: deck chrome (classic | topline | ledger | rail | corner; default rolled, see FRAMES).
    picture: always "photo". The kind of each picture (generated, photo, vector, icon, 3D) is chosen per slide: visuals.py.
    """
    if seed is None and keep and os.path.isfile(keep):
        seed = int(open(keep, encoding="utf-8").read().strip() or 0) or None
    taste_tbl = HOUSE_TASTE if taste == "house" else (taste or None)
    if seed is None:
        seed = random.SystemRandom().randrange(1, 10 ** 6)
        if keep:
            os.makedirs(os.path.dirname(os.path.abspath(keep)), exist_ok=True)
            with open(keep, "w", encoding="utf-8") as fh:
                fh.write(str(seed))
    rng = random.Random(seed)

    pal_names = list(PALETTES)
    if palette:
        pal_names = [palette]
    else:
        if dark is not None:
            pal_names = [p for p in pal_names if (PALETTES[p]["mode"] == "dark") == dark] or pal_names
        if mood:
            words = [m for m in re.split(r"[\s,;/+]+", mood.lower()) if m]
            known = {t for p in PALETTES.values() for t in p["tags"]}
            bad = [m for m in words if m not in known]
            if bad:
                print(f"style_dna: mood word(s) {bad} match no palette; known: {sorted(known)}", file=sys.stderr)
            score = {p: sum(m in PALETTES[p]["tags"] for m in words) for p in pal_names}
            best = max(score.values()) if score else 0
            tagged = [p for p in pal_names if best and score[p] == best]   # palettes matching the most words
            pal_names = tagged or pal_names
    likes = (taste_tbl or {}).get("palette")
    late = [p for p in pal_names if p in _LATER]
    pal_names = [p for p in pal_names if p not in _LATER] or late
    pname = _wchoice(rng, pal_names, likes)
    own_stream, share = random.Random(seed * 71 + 3), lambda ps: sum((likes or {}).get(p, 2.0) for p in ps)
    if late and pname not in late and own_stream.random() < share(late) / (share(late) + share(pal_names)):
        pname = _wchoice(own_stream, late, likes)
    pal = {k: v for k, v in PALETTES[pname].items() if k != "tags"}
    own = read_brand(brand)
    if own and (own["colours"] or own["slots"]):
        pal, pname = _brand_palette(own, dark), "brand"

    type_names = [type_system] if type_system else [t for t in TYPE_SYSTEMS if (t, pname) not in _AVOID]
    if not type_system:
        ptags = PALETTES[pname]["tags"] if pname in PALETTES else {"calm", "minimal"}
        weighted = []
        for t in type_names:
            weighted += [t] * (1 + 2 * len(TYPE_SYSTEMS[t]["tags"] & ptags))
        tname = rng.choice(weighted)
    else:
        tname = type_system
    spec = TYPE_SYSTEMS[tname]
    if own and (own["heading"] or own["body"]):               # the brand's faces take every role; case stays normal
        hd, bd = own["heading"] or own["body"], own["body"] or own["heading"]
        tname, spec = "brand", dict(title=[hd], strong=[hd], body=[bd], label=[bd], numeral=[hd], title_case="sentence",
                                    title_size=(36, 50), label_case="upper", tags=set())

    surface_opts = list(CARD_SURFACES)
    if pal["mode"] == "light":
        surface_opts.remove("frosted")
    bg_opts = list(BACKGROUNDS)
    if pal["mode"] == "light":
        bg_opts.remove("glow")
    title_moves = list(TITLE_MOVES)
    if tname == "condensed-caps":
        title_moves.remove("highlight_word")
    fonts = resolve_fonts(spec)
    if own and own["arabic"]:
        fonts["arabic"] = own["arabic"]

    S = Style(
        seed=seed, palette_name=pname, palette=pal, type_name=tname, type_spec=spec,
        fonts=fonts, title_move=rng.choice(title_moves),
        radius_name=rng.choice(list(CARD_RADIUS)), surface=rng.choice(surface_opts),
        background=rng.choice(bg_opts), ornament=rng.choice(ORNAMENTS), numeral=rng.choice(NUMERALS),
        photo_mask=(rng.random(), rng.choice(PHOTO_MASKS))[1], shadow=rng.random() < 0.55,
        margin=rng.choice([0.6, 0.7, 0.8]), rng=rng,
    )
    S.roll_args = {k: v for k, v in dict(seed=seed, brand=brand, mood=mood, palette=palette,
                                          type_system=type_system, dark=dark).items() if v is not None}
    if taste != "house":
        S.roll_args["taste"] = taste
    if picture:
        S.roll_args["picture"] = picture
    # rolled on its own stream so adding this axis did not change any other axis of an existing seed
    if picture and picture not in PICTURES:
        raise ValueError(f"picture={picture!r}: decks use real photos and flat drawings only (leave picture out)")
    S.picture = "photo"
    frng = random.Random(seed * 53 + 11)                       # own stream: older seeds keep every other axis
    S.frame = frame or (own or {}).get("frame") or frng.choice(FRAMES)
    S.brand = own
    if frame:
        S.roll_args["frame"] = frame
    if S.frame == "rail":
        S.margin = max(S.margin, 0.9)                          # room for the vertical rail
    S.shape_set = {role: frng.sample(opts, len(opts)) for role, opts in ROLE_SHAPES.items()}
    S.taste = taste_tbl
    S.title_move = _wchoice(random.Random(seed * 97 + 5), [*title_moves, "accent"], _MOVE_WEIGHTS, 1.0)       # own stream
    _check_move(S)
    return S


# --------------------------------------------------------------------------- colours from the deck's own picture
_WEIGHT = {"accent1": 1.0, "accent2": 0.6, "accent6": 0.3, "dk1": 0.3, "dk2": 0.3}      # how much of a deck a slot colours


def picture_hues(path: str, n: int = 3) -> list:
    """The strongest colours of a picture as [((hue in degrees, brightness 0..1), share), ...]; [] when it is close to grey. Clear
    parts do not count, and vivid pixels count more than skin, wood or concrete."""
    import numpy as np
    from PIL import Image
    with Image.open(path) as im:
        im = im.convert("RGBA")
        im.thumbnail((160, 160))
        seen = np.asarray(im.getchannel("A")) > 128
        hue, sat, val = (np.asarray(c, dtype=float) for c in im.convert("RGB").convert("HSV").split())
    vivid = (sat / 255) ** 2 * (val / 255) * ((sat > 64) & (val > 40) & seen)
    if not seen.any() or vivid.sum() / seen.sum() < 0.02:
        return []
    at = (hue.astype(int) * 36 // 256).ravel()
    count = lambda w: np.bincount(at, weights=w.ravel(), minlength=36)[:36]
    raw, light = count(vivid), count(vivid * val / 255)
    bins = (np.roll(raw, 1) + 2 * raw + np.roll(raw, -1)) / (4 * vivid.sum())
    out = []
    while len(out) < n:
        k = int(bins.argmax())
        near = [(k + q) % 36 for q in (-2, -1, 0, 1, 2)]
        share = float(bins[near].sum())
        if share < 0.12:
            break
        out.append(((k * 10 + 5, round(float(light[near].sum() / max(1e-9, raw[near].sum())), 2)), round(share, 2)))
        bins[near] = 0
    return out


def palette_fit(name: str, hues: Sequence) -> float:
    """0..1: how well a palette sits with a picture (picture_hues): the same colours, or their opposite on the colour wheel."""
    import colorsys
    total = 0.0
    for (hue, bright), share in hues:
        best = 0.0
        for slot, weight in _WEIGHT.items():
            c = PALETTES[name][slot]
            a, s, v = colorsys.rgb_to_hsv(*(int(c[i:i + 2], 16) / 255 for i in (0, 2, 4)))
            if s > 0.25 and v > 0.12:                       # a grey has no hue
                far = abs((hue - a * 360 + 180) % 360 - 180)
                best = max(best, weight * max(1 - far / 45, 0.7 * (1 - (180 - far) / 40), 0.0) * (1 - 0.5 * abs(v - bright)))
        total += share * best
    return total / max(0.01, sum(q[1] for q in hues))


def recolour(S: Style, hues: Sequence) -> str:
    """Give the style a palette that goes with the deck's own picture. The rolled palette stays when it goes with it too, or was
    chosen (palette=, brand=); mood= and dark= still hold. Returns the name of the palette that was replaced, or ""."""
    if not hues or S.palette_name not in PALETTES or any(S.roll_args.get(k) for k in ("palette", "brand")):
        return ""
    fits = {p: palette_fit(p, hues) for p in PALETTES if (S.type_name, p) not in _AVOID}
    if S.roll_args.get("dark") is not None:
        fits = {p: v for p, v in fits.items() if PALETTES[p]["mode"] == S.palette["mode"]}
    if S.roll_args.get("mood"):
        fits = {p: v for p, v in fits.items() if PALETTES[p]["tags"] & PALETTES[S.palette_name]["tags"]}
    top = max(fits.values(), default=0)
    if top < 0.35 or fits.get(S.palette_name, 0) >= 0.5 * top:
        return ""
    likes = (S.taste or {}).get("palette") or {}
    good = {p: v ** 2 * likes.get(p, 2.0) for p, v in fits.items() if v >= 0.5 * top}      # several fit: the seed still decides
    old, S.palette_name = S.palette_name, _wchoice(random.Random(f"{S.seed}-picture"), list(good), good)
    S.palette = {k: v for k, v in PALETTES[S.palette_name].items() if k != "tags"}
    if not S.dark:                                          # glass cards and glows live on dark pages only
        S.surface = "filled" if S.surface == "frosted" else S.surface
        S.background = "flat" if S.background == "glow" else S.background
    _check_move(S)
    return old


def _check_move(S: Style):
    """A coloured title needs an accent that reads on the page; otherwise it is set another way."""
    if S.title_move == "accent" and (S.accent_text() == S.ink or S.contrast(S.accent_text(), S.bg) < 4.5):
        S.title_move = "plain"
    if S.title_move == "color_word" and S.accent_text() == S.ink:
        S.title_move = "muted_tail" if S.type_name == "condensed-caps" else "highlight_word"


# --------------------------------------------------------------------------- deck + chrome
def new_deck(S: Style, template: Optional[str] = None):
    prs = Presentation(_as_pptx(template)) if template else Presentation()
    if template:                                            # keep the client's masters, drop its sample slides
        ids = prs.slides._sldIdLst
        for sid in list(ids):
            prs.part.drop_rel(sid.rId)
            ids.remove(sid)
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    if S.type_name == "brand":
        prs.core_properties.keywords = "brand-fonts:" + "|".join(sorted({S.fonts[k] for k in ("title", "body", "arabic")}))
    h.set_theme_colours(prs, {k: v for k, v in S.palette.items() if k != "mode"})
    h.set_theme_fonts(prs, S.fonts["body"], S.fonts["arabic"])
    return prs


def _as_pptx(path: str):
    """python-pptx opens .pptx only; a .potx is the same package under another content type."""
    if not str(path).lower().endswith(".potx"):
        return path
    import io
    import zipfile
    buf = io.BytesIO()
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as out:
        for n in src.namelist():
            data = src.read(n)
            if n == "[Content_Types].xml":
                data = data.replace(b"presentationml.template.main+xml", b"presentationml.presentation.main+xml")
            out.writestr(n, data)
    buf.seek(0)
    return buf


def _empty_layout(prs):
    """The layout that holds a title and nothing else to fill in; a template without one: the layout with the fewest placeholders."""
    kinds = lambda q: [(p._element.xpath(".//p:ph/@type") or ["obj"])[0] for p in q.placeholders]
    bare = [q for q in prs.slide_layouts if any(k in ("title", "ctrTitle") for k in kinds(q))
            and all(k in ("title", "ctrTitle", "dt", "ftr", "sldNum") for k in kinds(q))]
    return min(bare or prs.slide_layouts, key=lambda q: len(q.placeholders))


def place_logo(prs, S: Style, path: str, tall: float = 0.42):
    """The brand's logo on every slide, in the first free corner; on a light chip where the slide is not light."""
    from PIL import Image
    with Image.open(path) as im:
        ratio = im.width / im.height
    lw, lh = (tall * ratio, tall) if tall * ratio <= 1.9 else (1.9, 1.9 / ratio)
    I = lambda v: v / 914400
    for s in prs.slides:
        boxes = [(I(q.left), I(q.top), I(q.left + q.width), I(q.top + q.height), q.has_text_frame and bool(q.text_frame.text.strip()))
                 for q in s.shapes if q.left is not None and q.width]
        solid = [b for b in boxes if (b[2] - b[0]) * (b[3] - b[1]) < 0.3 * W * H]
        spots = [(W - S.margin - lw, 0.3), (S.margin, 0.3), (W - S.margin - 1.0 - lw, H - 0.25 - lh), ((W - lw) / 2, H - 0.25 - lh)]
        free = lambda x, y: not any(b[0] < x + lw + 0.12 and b[2] > x - 0.12 and b[1] < y + lh + 0.08 and b[3] > y - 0.08 for b in solid)
        x, y = next((q for q in spots if free(*q)), spots[0])
        chip = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x - 0.1, y - 0.07, lw + 0.2, lh + 0.14, f="lt1", radius=0.08)
        chip.name = "Badge_card"
        h.describe_shape(chip, None)
        pic = s.shapes.add_picture(path, Inches(x), Inches(y), Inches(lw), Inches(lh))
        pic.name = "Brand_logo"
        h.describe_shape(pic, "Logo")


def blank(prs, S: Style, background: Optional[str] = None, fill_role=None, rhythm: bool = True):
    """Add a blank slide painted with the style background (or an override). With no override the
    background follows a rhythm (the rolled background, then flat, a soft colour band, the rolled
    background again, a large soft spot), so mid-deck slides do not all look alike. rhythm=False keeps
    the rolled background on every slide."""
    layout = _empty_layout(prs)
    s = prs.slides.add_slide(layout)
    for ph in list(s.placeholders):                        # title() makes its own box the slide's title
        ph._element.getparent().remove(ph._element)
    s._element.set("showMasterSp", "0")                    # the page is painted here, without the template's own pictures and bars
    kind = background
    if kind is None:
        n = getattr(S, "_blank_n", 0)
        S._blank_n = n + 1
        cycle = [S.background, "flat", "tint", S.background, "flat"] if rhythm else [S.background]
        kind = cycle[n % len(cycle)]
    paint_background(s, S, kind, fill_role=fill_role)
    return s


def paint_background(s, S: Style, kind: str, fill_role=None):
    for sp in [q for q in s.shapes if re.match(r"Background_(grid|glow|corner|tint|band|spot)$", q.name)]:
        sp._element.getparent().remove(sp._element)        # painted again: the first coat goes
    h.slide_fill(s, fill_role or S.bg)
    if kind == "grid":
        step = 0.42
        c = ("lt1", None, None, 7) if (S.dark or fill_role in ("accent1", "dk1", "dk2")) else ("dk1", None, None, 6)
        # one decorative custGeom with a sub-path per line (QA sees background, not 50 rules)
        E = lambda v: int(round(v * 914400))
        b = s.shapes.build_freeform(E(step), 0, scale=1.0)
        b.add_line_segments([(E(step), E(H))], close=False)
        x = step * 2
        while x < W:
            b.move_to(E(x), 0)
            b.add_line_segments([(E(x), E(H))], close=False)
            x += step
        y = step
        while y < H:
            b.move_to(0, E(y))
            b.add_line_segments([(E(W), E(y))], close=False)
            y += step
        g = h.nostyle(b.convert_to_shape())
        h.nofill(g)
        h.line(g, c, 0.5)
        g.name = "Background_grid"
        h.describe_shape(g, None)
    elif kind == "dots" and fill_role == "force":           # rolled decks stay clean: a dot patch reads as dirt
        c = ("lt1", None, None, 16) if S.dark else ("dk1", None, None, 12)
        for i in range(10):          # small dot patch tucked into the top-right margin
            for j in range(3):
                d = h.shape(s, MSO_SHAPE.OVAL, W - 2.55 + i * 0.2, 0.22 + j * 0.2, 0.04, 0.04, f=c)
                h.describe_shape(d, None)
    elif kind == "glow":
        g = h.shape(s, MSO_SHAPE.RECTANGLE, 0, 0, W, H, f="accent1")      # one even wash: round glows show rings on projectors
        h.gradn(g, [("accent1", None, None, 0), ("accent1", None, None, 5), ("accent1", None, None, 26)], ang=315, positions=[0, 45, 100])
        g.name = "Background_glow"
        h.describe_shape(g, None)
    elif kind == "corner_shape":
        r = 3.6
        c = ("accent1", None, None, 7) if not S.dark else ("accent1", None, None, 12)
        rr = r * 0.55                                  # quarter disc in the bottom-right corner
        pts = [(W, H)] + h._arc_pts(W, H, rr, 180, 270, steps=24)
        cs = h.freeform(s, pts, f=c)
        cs.name = "Background_corner"
        h.describe_shape(cs, None)
    elif kind == "tint":                               # the whole slide one step deeper/warmer: no edges
        t = h.shape(s, MSO_SHAPE.RECTANGLE, 0, 0, W, H, f=("accent1", None, None, 9 if S.dark else 5))
        t.name = "Background_tint"
        h.describe_shape(t, None)
    elif kind == "band":                               # soft colour field under the lower half
        b = h.shape(s, MSO_SHAPE.RECTANGLE, 0, H * 0.46, W, H * 0.54,
                    f=("accent1", None, None, 11 if S.dark else 6))
        b.name = "Background_band"
        h.describe_shape(b, None)
    elif kind == "spot":                               # one big soft disc bleeding off the top right
        d = 7.2
        c = h.shape(s, MSO_SHAPE.OVAL, W - d * 0.55, -d * 0.45, d, d,
                    f=("accent1", None, None, 12 if S.dark else 7))
        c.name = "Background_spot"
        h.describe_shape(c, None)
    return s


# --------------------------------------------------------------------------- bilingual runs
def is_arabic(*texts) -> bool:
    return any(h.ARABIC_RE.search(str(t) or "") for t in texts)


def srun(S: "Style", par, text, c, size=11, font=None, **kw):
    """h.run() that is Arabic-aware: the Arabic face is always bound as the complex-script font, and a
    paragraph containing Arabic is switched to right-to-left (left alignment mirrors to right). Titles and
    strong labels turn bold in Arabic: the Latin display weights have no Arabic cut, so it would look thin."""
    if h.ARABIC_RE.search(text or "") and font in (S.fonts["title"], S.fonts["strong"]) and font != S.fonts["body"]:
        kw["bold"] = True
    elif S.type_name == "brand" and font == S.fonts["strong"] != S.fonts["body"]:
        kw["bold"] = True                                   # a brand face has one name for every weight
    r = h.run(par, text, c, size=size, font=font, cs_font=S.fonts.get("arabic") or font, **kw)
    if h.ARABIC_RE.search(text or ""):
        pPr = par._p.get_or_add_pPr()
        algn = pPr.get("algn")
        if algn is None:               # remembered so a mirrored RTL slide leaves these alone
            S.__dict__.setdefault("_auto_rtl", []).append(par._p)
        # explicit alignment is kept; unset (left default) becomes right
        h.rtl(par, algn if algn in ("ctr", "r", "l", "just") else "r")
    return r


def text(s, S: Style, x, y, w, hgt, txt, size=12, role="body", color=None, bold=False, align=None,
         anchor=MSO_ANCHOR.TOP, line=1.15, upper=None, spc=None):
    font = S.fonts[role]
    if role == "numeral" and font == S.fonts.get("arabic"):
        bold = True                                         # Arabic decks: figures in the same bold face as the words
    if role in ("title", "strong", "numeral") and S.type_name == "brand":
        bold = True
    if upper is None:
        upper = role == "label" and S.type_spec.get("label_case") == "upper"
    if upper:
        txt = txt.upper()
        spc = 120 if spc is None else spc
    tf = h.textbox(s, x, y, w, hgt, anchor)
    for i, para in enumerate(str(txt).split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align is not None:
            p.alignment = align
        h.line_spacing(p, line)
        srun(S, p, _glue(para), color or S.ink, bold=bold, size=size, font=font, spc=spc)
    return tf


_MONEY = re.compile(r"\b(USD|EUR|GBP|JOD|AED|SAR|CHF|CAD|AUD|INR|US\$) (?=\d)")
_UNIT = re.compile(r"(?<=\d) (?=(?:km|m|cm|mm|kg|g|t|l|ml|kWh|MWh|GWh|kW|MW|GW|dB|°C|h|min|s|ha|bn|million|billion|points?|years?|months?|weeks?|days?|"
                   r"hours?|minutes?|[ap]\.?m\.?)(?!\w))", re.I)


def _glue(t: str) -> str:
    """Non-breaking spaces where a line break would look careless: between a currency and its amount, a number and its unit, and before
    a short last word, so a paragraph never ends on a stray "year."."""
    t = _MONEY.sub(lambda m: m.group(1) + "\u00a0", t)
    if len(t) > 18:                                        # a short figure stands on one line anyway
        t = _UNIT.sub("\u00a0", t)
    cut = t.rfind(" ")
    pair = len(t) - t.rfind(" ", 0, max(0, cut)) - 1
    if 0 < len(t) - cut - 1 <= 9 and (len(t) > 44 and pair < 21 or len(t) > 18 and t.count(" ") > 2 and pair <= 13):
        t = t[:cut] + "\u00a0" + t[cut + 1:]
    return t


def label(s, S: Style, x, y, w, txt, color=None, size=11, align=None):
    return text(s, S, x, y, w, 0.3, txt, size=size, role="label", color=color or S.muted, align=align)


HEAD_KINDS = ("plain", "nav", "stack", "rule", "index", "tab", "kicker_line")
_HEAD_WEIGHTS = {"plain": 3, "nav": 2.5}                       # a small label over every title is a habit, not a design: most decks go without


def eyebrow(s, S: Style, x, y, w, kicker: str, color=None):
    """The section name over a title a recipe draws itself; decks whose header has none (plain, nav) skip it."""
    if S.deck_head == "nav":
        S.__dict__.setdefault("_nav", []).append((s, kicker, S, x, w))
    elif kicker and S.deck_head != "plain":
        label(s, S, x, y, w, kicker, color=color or S.ink)


def sections(S: Style, rtl: bool = False):
    """Header "nav": the names of the deck's sections in one line at the top of every slide, the current one marked. Called once,
    when the deck is saved and all sections are known; a narrow title column shows only its own section."""
    from qa_check import _pil_font
    rows = [r for r in S.__dict__.get("_nav", []) if r[1]]
    S.__dict__["_nav"] = []
    names = list(dict.fromkeys(r[1] for r in rows))
    size, gap = 11, 0.36

    def wide(t, role, size=size):
        arabic = is_arabic(t)
        f = _pil_font(S.fonts.get("arabic") if arabic else S.fonts[role], role == "strong", 100)
        return (f.getlength(t) / 400 if f else len(t) * 0.56) * size / 72 * 1.05 + 0.08

    def deck_name(s):                                      # what the deck's own name takes of the same line
        return max([W - S.margin - sp.left / 914400 + 0.2 for sp in s.shapes if sp.name == "Deck_name" and sp.top < 0.34 * 914400] or [0])
    for s, name, T, x, w in rows:
        room = min(w, W - S.margin - deck_name(s) - x)
        if wide(name, "strong") > room:
            continue
        show = names if len(names) <= 7 and sum(wide(n, "strong") + gap for n in names) - gap <= room else [name]
        at = x
        for n in show:
            on = n == name
            nw = wide(n, "strong")
            px = W - at - nw if rtl else at
            text(s, T, px, 0.36, nw, 0.27, n, size=size, role="strong" if on else "body", color=T.ink if on else T.muted, upper=False)
            s.shapes[-1].name = "Section_name"
            if on:
                bar = h.shape(s, MSO_SHAPE.RECTANGLE, px, 0.64, nw - 0.08, 0.03, f=T.pop if T.contrast(T.pop, T.bg if isinstance(T.bg, str) else "lt1") > 1.6 else T.ink)
                bar.name = "Section_mark"
                h.describe_shape(bar, None)
            at += nw + gap


def head(s, S: Style, kicker: str, title_text: str, emphasis: str = "", w: float = 8.6, x=None,
         kind: Optional[str] = None, size=None, no: Optional[int] = None) -> float:
    """Slide header (kicker + title). ONE composition per deck, rolled from the seed, so the header is consistent while
    different decks differ. Returns the y (inches) where content can start. kind overrides it for this call
    (index is never rolled: pass kind="index" with no= on every content slide to use it).
      plain       the title alone, larger; the kicker is not shown
      nav         the deck's sections as one line at the top, this one marked (drawn when the deck is saved)
      stack       small kicker over a two-line title
      rule        kicker followed by a thin rule to the end of w, title below
      index       big number in the pop colour beside the title (only when no= is given, e.g. the
                  slide or section number; it stays within w and shrinks the title rather than wrap)
      tab         kicker in a filled pill over the title
      kicker_line short accent bar + kicker over the title"""
    x = S.margin if x is None else x
    if kind is None:
        kind = S.deck_head
    if kind == "index" and no is None:
        kind = "stack"
    if emphasis and emphasis not in title_text and len(emphasis) <= 9:      # "Each repair could contribute / $70": one line
        z = size or S.type_spec["title_size"][0]
        if _one_line(S, f"{title_text} {emphasis}", z, w - 0.6):
            title_text = f"{title_text} {emphasis}"
    S._last_head = kind
    S._head_no = getattr(S, "_head_no", 0) + 1
    size = size or S.type_spec["title_size"][0]
    if kind == "nav":
        S.__dict__.setdefault("_nav", []).append((s, kicker, S, x, w))
    lines = [title_text, emphasis] if emphasis and emphasis not in title_text else None
    fits = lambda z: (all(_one_line(S, q, z, w - 0.15) for q in lines) if lines
                      else _one_line(S, title_text, z, w - 0.2) or bool(_balanced(S, title_text, z, w - 0.2)[1]))
    while size > 20 and not fits(size):                     # never a third title line on top of the content
        size -= 1
    one = (not emphasis or emphasis in title_text) and len(title_text) > 2 and _one_line(S, title_text, size, w - 0.2)
    th = size / 72 * (1 if one else 2) * (1.45 if is_arabic(title_text) else 1.25) + (0.2 if one else 0.15)      # title lines (frame, with QA headroom)
    if kind == "plain":
        title(s, S, title_text, emphasis, x=x, y=0.6, w=w, hgt=th, size=size)
        return 0.6 + th + 0.15
    if kind == "nav":
        title(s, S, title_text, emphasis, x=x, y=0.86, w=w, hgt=th, size=size)
        return 0.86 + th + 0.1
    if kind == "rule":
        kw = min(w * 0.75, len(kicker) * 0.128 + 0.3)
        label(s, S, x, 0.55, kw, kicker)
        h.shape(s, MSO_SHAPE.RECTANGLE, x + kw + 0.1, 0.69, max(0.5, w - kw - 0.1), 0.012, f=S.faint)
        title(s, S, title_text, emphasis, x=x, y=0.9, w=w, hgt=th, size=size)
        return 0.9 + th + 0.1
    if kind == "index":
        num = f"{(no if no is not None else S._head_no):02d}"
        nw = 1.25
        tw = w - nw                                             # stays inside the same footprint
        longest = max(len(title_text), len(emphasis)) if emphasis and emphasis not in title_text else len(title_text)
        size = max(22, min(size, tw * 72 / (max(1, longest) * 0.5)))   # shrink rather than wrap to 3 lines
        text(s, S, x, 0.5, nw, 0.9, num, size=44, role="numeral", color=S.pop)
        label(s, S, x + nw, 0.55, tw, kicker)
        title(s, S, title_text, emphasis, x=x + nw, y=0.85, w=tw, hgt=th, size=size)
        return 0.85 + th + 0.1
    if kind == "tab":
        pill(s, S, x, 0.5, kicker, fill=S.pop)
        title(s, S, title_text, emphasis, x=x, y=0.95, w=w, hgt=th, size=size)
        return 0.95 + th + 0.1
    if kind == "kicker_line":
        h.shape(s, MSO_SHAPE.RECTANGLE, x, 0.66, 0.42, 0.05, f=S.pop)
        label(s, S, x + 0.55, 0.55, w - 0.55, kicker)
        title(s, S, title_text, emphasis, x=x, y=0.9, w=w, hgt=th, size=size)
        return 0.9 + th + 0.1
    label(s, S, x, 0.55, w, kicker)
    title(s, S, title_text, emphasis, x=x, y=0.85, w=w, hgt=th, size=size)
    return 0.85 + th + 0.1


_SMALL = set("the and for our its per with from that than into في من على إلى عن مع أن كل ثم بين".split())


def small(word: str) -> bool:
    """A word that belongs to the next one ("at", "the", "of"): a line should neither end on it nor hold it alone."""
    w = word.strip(".,:;!?()").lower()
    return w.isalpha() and (len(w) <= 2 or w in _SMALL)


def _balanced(S, text_: str, size: float, w: float):
    """(first, second) line of a title that needs two lines, split where the longer one is shortest and not after a small word."""
    from qa_check import _pil_font
    words = [q for q in text_.split(" ") if q]
    arabic = is_arabic(text_)
    f = _pil_font(S.fonts.get("arabic") if arabic else S.fonts["title"], arabic or S.type_name == "brand", 100)
    t_ = lambda q: q.upper() if S.type_spec["title_case"] == "upper" else q
    width = lambda q: (f.getlength(t_(q)) / 400 if f else len(q) * 0.55) * size / 72
    if len(words) < 2 or width(text_) <= w:
        return text_, ""
    cuts = [(max(width(" ".join(words[:i])), width(" ".join(words[i:]))), small(words[i - 1]), i) for i in range(1, len(words))]
    cut = min([c for c in cuts if c[0] <= w] or cuts, key=lambda c: c[0] * (1.15 if c[1] else 1))[2]
    a, b = " ".join(words[:cut]), " ".join(words[cut:])
    return (a, b) if max(width(a), width(b)) <= w else (text_, "")


def _line_width(S, text_: str, size: float) -> float:
    """Width in inches of a title line, measured with the real font (a wide guess when it is not installed)."""
    from qa_check import _pil_font
    arabic = is_arabic(text_)
    f = _pil_font(S.fonts.get("arabic") if arabic else S.fonts["title"], arabic or S.type_name == "brand", 100)
    t_ = text_.upper() if S.type_spec["title_case"] == "upper" else text_
    return (f.getlength(t_) / 400 if f else len(t_) * 0.56) * size / 72


def _one_line(S, text_: str, size: float, w: float) -> bool:
    from qa_check import _pil_font
    arabic = is_arabic(text_)
    f = _pil_font(S.fonts.get("arabic") if arabic else S.fonts["title"], arabic or S.type_name == "brand", 100)
    t_ = text_.upper() if S.type_spec["title_case"] == "upper" else text_
    return (f.getlength(t_) / 400 * 1.04 if f else len(t_) * 0.58) * size / 72 <= w


_BREAKS: dict = {}                                             # titles as recipes._big_title measured them, with their non-breaking spaces


def tie(t: str) -> str:
    """A title whose last word could stand alone on its line keeps its last two words together."""
    if t in _BREAKS:
        return _BREAKS[t]
    words = str(t).split(" ")
    if len(words) > 2 and len(words[-1]) <= 10 and len(words[-1]) + len(words[-2]) < 18:
        return " ".join(words[:-1]) + "\u00a0" + words[-1]
    return t


def title(s, S: Style, head: str, emphasis: str = "", *args, **kw):
    """The slide's title with the style's title move (see _title for x, y, w, hgt, size, color, align, move, fitted). It becomes the
    slide's real title: the outline and screen readers show it."""
    tf = _title(s, S, head, emphasis, *args, **kw)
    h.as_title(s, tf)
    return tf


def _title(s, S: Style, head: str, emphasis: str = "", x=None, y=0.62, w=8.6, hgt=1.6, size=None,
           color=None, align=None, anchor=MSO_ANCHOR.TOP, move=None, fitted=False):
    """Slide title with the style's title move applied to `emphasis` (a word or phrase in head, or a
    second line). move: color_word | highlight_word | muted_tail | plain (default: the style's).
    fitted: the caller has measured the title, so no warning about long lines."""
    x = S.margin if x is None else x
    size = size or S.type_spec["title_size"][0]
    for line in ([head, emphasis] if emphasis and emphasis not in head else [head]):
        est = len(line) * size * 0.5 / 72          # rough width of the line at this size (inches)
        lines = (est // max(0.5, w - 0.1)) + 1
        if not fitted and (lines >= 2 and est > w * 1.15 and emphasis and emphasis not in head or lines >= 3):
            print(f"style_dna.title: '{line[:40]}' likely wraps to {int(lines) + (1 if emphasis and emphasis not in head else 0)}"
                  f"+ lines at {size:.0f} pt in {w:.1f} in; widen w, shorten it or pass a smaller size=",
                  file=sys.stderr)
    if move is None:
        move = S.title_move
        if move == "accent" and color is None:
            color = S.accent_text()
        S.title_count += 1
        if move == "highlight_word" and (S.title_count - 1) % 3 != 0:
            move = "muted_tail"          # a marker on every slide is too loud: cover + every third title
    if fitted and not (emphasis and emphasis in head):      # as measured: the last word of a part never stands alone
        head, emphasis = tie(head), tie(emphasis)
    upper = S.type_spec["title_case"] == "upper"
    ink = color or S.ink
    tf = h.textbox(s, x, y, w, hgt, anchor)
    p = tf.paragraphs[0]
    if align is not None:
        p.alignment = align
    lead = 1.22 if is_arabic(head, emphasis) else 0.98   # Arabic needs room for ascenders/descenders
    h.line_spacing(p, lead)
    font = S.fonts["title"]

    def R(par, t, c, hl=None):
        srun(S, par, t.upper() if upper else t, c, size=size, font=font, highlight=hl,
              spc=-20 if not upper else 10)

    inverted = color in ("lt1", "dk1") and color != S.ink      # title sits on an inverted card
    card_bg = ("lt1" if color == "dk1" else "dk1") if inverted else None
    accent = S.accent_text(bg=card_bg)
    muted = ((color, 75, None) if color == "lt1" else (color, 55, 45)) if inverted else S.muted

    def emph(par, t):
        if move == "color_word":
            R(par, t, accent)
        elif move == "highlight_word":
            R(par, f"\u00a0{t}\u00a0", S.on("accent2"), hl="accent2")     # the marker runs a little past the words
        elif move == "muted_tail":
            R(par, t, muted)
        else:
            R(par, t, ink)

    if move == "highlight_word" and emphasis and emphasis not in head and align in (None, PP_ALIGN.LEFT):
        # PowerPoint cuts a text highlight at the last letter, so the marker is a filled box that holds the line
        R(p, head, ink)
        rows = 1 if _one_line(S, head, size, w * 1.05 if fitted else w) else 2      # a fitted box is drawn in to the words
        ar = is_arabic(emphasis)
        yy = y + rows * size / 72 * 1.2 * lead + size / 72 * (0.3 if ar else 0.13)      # the dots under an Arabic line stay clear of the marker
        bh = size / 72 * (1.5 if ar else 1.24)
        one, two = (emphasis, "") if _one_line(S, emphasis, size, w - 0.3) else _balanced(S, emphasis, size, w - 0.3)
        for k, line in enumerate(q for q in (one, two) if q):
            bw = min(w, _line_width(S, line, size) + size / 72 * 0.44)
            box = h.shape(s, MSO_SHAPE.RECTANGLE, x, yy + k * (bh + 0.05), bw, bh, f="accent2")
            box.name = "Title_marker"
            bf = box.text_frame
            bf.word_wrap = False
            bf.margin_left = bf.margin_right = bf.margin_top = bf.margin_bottom = 0
            bf.vertical_anchor = MSO_ANCHOR.MIDDLE
            if ar:                                          # in line with the words above, whatever the font's true width
                bf.margin_left = bf.margin_right = h.Inches(size / 72 * 0.2)
                bf.margin_bottom = h.Inches(size / 72 * 0.08)      # the letters sit a little low in an Arabic line
            else:
                bf.paragraphs[0].alignment = PP_ALIGN.CENTER
            h.line_spacing(bf.paragraphs[0], 1.0)
            R(bf.paragraphs[0], line, S.on("accent2"))
        s.shapes[-1 - (1 if two else 0) - 1].height = h.Inches(rows * size / 72 * 1.2 * lead + 0.02)
        return tf
    if emphasis and emphasis in head:          # emphasis is a word or phrase inside the title
        pre, post = head.split(emphasis, 1)
        if pre:
            R(p, pre, ink)
        emph(p, emphasis)
        if post:
            R(p, post, ink)
    else:                                      # emphasis is a second line
        first, second = (head, "") if emphasis else _balanced(S, head, size, w - 0.2)
        R(p, first, ink)
        if second:                             # one long title: two even lines, never a single word left over
            p2 = tf.add_paragraph()
            if align is not None:
                p2.alignment = align
            h.line_spacing(p2, lead)
            R(p2, second, ink)
        if emphasis:
            p2 = tf.add_paragraph()
            if align is not None:
                p2.alignment = align
            h.line_spacing(p2, lead)
            if move == "highlight_word":           # the marker band must not cut the letters above it
                h.para_spacing(p2, before_pt=size * 0.14)
            emph(p2, emphasis)
    return tf


def card(s, S: Style, x, y, w, hgt, fill=None, outline=None, radius=None, shadow=None, kind=None):
    """A container in the style's card language."""
    r = S.radius if radius is None else radius
    f = fill if fill is not None else S.card_fill
    ln = outline
    if ln is None and S.surface in ("hairline", "frosted"):
        ln = ("lt1", None, None, 22) if S.dark else ("dk1", None, None, 18)
    if S.surface == "hairline" and fill is None:
        f = None if not S.dark else ("lt1", None, None, 4)
    sp = h.shape(s, kind or MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, hgt, f=f, ln=ln, lw=0.75,
                 radius=max(r, 0.015))
    if (S.shadow if shadow is None else shadow) and S.surface != "hairline":
        h.shadow(sp, blur=18, dist=5, alpha=10 if not S.dark else 30)
    return sp


def pill(s, S: Style, x, y, txt, fill="accent2", color=None, size=10.5, hgt=0.32, pad=0.16, outline=None):
    """Small tag pill (status chips, section labels)."""
    est = max(0.5, len(txt) * size * 0.0105 + pad * 2)
    sp = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, est, hgt, f=fill, ln=outline, lw=0.75, radius=hgt / 2)
    tf = sp.text_frame
    tf.margin_left = tf.margin_right = Inches(pad * 0.6)
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    c = color or (S.on(fill) if isinstance(fill, str) else S.ink)
    srun(S, p, txt.upper() if S.type_spec.get("label_case") == "upper" else txt, c, size=size,
          font=S.fonts["label"], spc=60)
    return sp, est


def arrow_button(s, S: Style, x, y, d=0.46, fill="accent2", color=None):
    """Round arrow button. Web/UI motif: use it only in decks shown as clickable (product tours, app
    pitches); never on content cards in a printed or presented deck, where it implies a click."""
    b = h.shape(s, MSO_SHAPE.OVAL, x, y, d, d, f=fill)
    c = color or S.on(fill)
    m = d * 0.3
    h.freeform(s, [(x + m, y + d - m), (x + d - m, y + m)], ln=c, lw=1.6, closed=False, arrow=True)
    return b


def ornament(s, S: Style, x, y, size=0.5, color=None, kind=None):
    kind = kind or S.ornament
    c = color or "accent2"
    if kind == "asterisk":
        import math
        for i in range(3):
            a = math.radians(90 + i * 60)
            dx, dy = math.cos(a) * size / 2, math.sin(a) * size / 2
            h.freeform(s, [(x - dx, y - dy), (x + dx, y + dy)], ln=c, lw=max(2.0, size * 7), closed=False)
    elif kind == "sparkle":
        r, t = size / 2, size * 0.09
        pts = [(x, y - r), (x + t, y - t), (x + r, y), (x + t, y + t), (x, y + r), (x - t, y + t), (x - r, y),
               (x - t, y - t)]
        h.freeform(s, pts, f=c)
    elif kind == "rings":
        for i in range(4):
            rr = size * (0.5 + i * 0.45)
            h.shape(s, MSO_SHAPE.OVAL, x - rr, y - rr, rr * 2, rr * 2, ln=(c if isinstance(c, str) else c[0],
                    None, None, 55 - i * 12), lw=0.9)
    elif kind == "ribbon":
        pts = [(x - size * 4, y + size), (x - size * 1.5, y - size * 0.8), (x + size, y + size * 0.6),
               (x + size * 3.5, y - size * 0.9)]
        h.path_arrow(s, pts, c=c, w=max(6, size * 22), curve=True, head=False)
    return s


def big_numeral(s, S: Style, x, y, txt, size=120, color=None, kind=None, w=None, align=None):
    """Giant index numeral: outlined (stroke only), solid, or a small index chip."""
    kind = kind or S.numeral
    w = w or (len(str(txt)) * size * 0.0095 + 0.4)
    if kind == "index":
        return pill(s, S, x, y, str(txt), fill=S.faint if not S.dark else ("lt1", None, None, 14),
                    color=S.ink, size=10)
    tf = h.textbox(s, x, y, w, size / 72 * 1.05)
    p = tf.paragraphs[0]
    if align is not None:
        p.alignment = align
    h.line_spacing(p, 0.85)
    c = color or ("accent1" if kind == "solid" else S.ink)
    r = srun(S, p, str(txt), c, size=size, font=S.fonts["numeral"], spc=-30)
    if kind == "outlined":
        rPr = r._r.get_or_add_rPr()
        from lxml import etree
        ln = etree.Element(h.qn("a:ln"), w=str(int(1.1 * 12700)))
        h.clr(etree.SubElement(ln, h.qn("a:solidFill")), color or S.ink)
        sf = rPr.find(h.qn("a:solidFill"))
        rPr.insert(0, ln)
        if sf is not None:
            rPr.remove(sf)
        rPr.insert(1, etree.Element(h.qn("a:noFill")))
    return tf


def deck_line(s, S: Style, x, y, w, name: str, page: Optional[int] = None, right: bool = False, color=None):
    """Deck name and page number on one line, the number a step apart in the ink colour. The box is only as wide as its words, at the
    left or (right=True) the right end of w."""
    from qa_check import _pil_font
    said = name.upper() if S.type_spec.get("label_case") == "upper" and not is_arabic(name) else name
    num = f"\u2003\u2003{page:02d}" if page is not None and right else ""
    if page is not None and not right:                     # the number keeps one place on every slide, at the end of the line
        nb = h.textbox(s, x + w - 0.6, y, 0.6, 0.28)
        q = nb.paragraphs[0]
        q.alignment = PP_ALIGN.RIGHT
        h.line_spacing(q, 1.15)
        srun(S, q, f"{page:02d}", color or S.ink, size=10.5, font=S.fonts["label"], spc=60)
        nb._txBody.getparent().nvSpPr.cNvPr.set("name", "Page_number")
        w -= 0.75
    f = _pil_font(S.fonts.get("arabic") if is_arabic(name) else S.fonts["label"], False, 100)
    wide = ((f.getlength(said) / 400 if f else len(said) * 0.62) + 0.7 * len(num)) * 10.5 / 72 + len(said) * 1.2 / 72
    bw = min(w, wide * 1.06 + 0.1)
    tf = h.textbox(s, x + w - bw if right else x, y, bw, 0.28)
    p = tf.paragraphs[0]
    if right:
        p.alignment = PP_ALIGN.RIGHT
    h.line_spacing(p, 1.15)
    srun(S, p, said, color or S.muted, size=10.5, font=S.fonts["label"], spc=120)
    if num:
        srun(S, p, num, color or S.ink, size=10.5, font=S.fonts["label"], spc=60)
    tf._txBody.getparent().nvSpPr.cNvPr.set("name", "Deck_name")
    return tf


def footer(s, S: Style, left: str, right: str = "", page: Optional[int] = None):
    """Deck chrome: deck name and page number, drawn in the deck's rolled frame (S.frame)."""
    y = H - 0.42
    rt = (f"{right}   {page:02d}" if right else f"{page:02d}") if page is not None else right
    frame = getattr(S, "frame", "classic")
    if getattr(S, "_scene_slide", None) is s:     # over a picture: a small chip keeps the number readable
        plate = (S.bg if isinstance(S.bg, str) else "lt1", None, None, 85)
        if left:
            lw = min(6.0, _line_width(S, left.upper() if S.type_spec.get("label_case") == "upper" else left, 10.5) * 1.35 + 0.35)
            chip = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, S.margin - 0.12, y - 0.02, lw, 0.32, f=plate, radius=0.16)
            chip.name = "Badge_card"
            label(s, S, S.margin, y, lw - 0.12, left, size=10.5, color=S.ink)
        if rt:
            cw = max(0.55, len(rt) * 0.085 + 0.3)
            chip = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, W - S.margin - cw + 0.12, y - 0.02, cw, 0.32,
                           f=plate, radius=0.16)
            chip.name = "Badge_card"
            label(s, S, W - S.margin - cw + 0.12, y, cw, rt, size=10.5, align=PP_ALIGN.CENTER, color=S.ink)
        return
    if frame == "topline":
        deck_line(s, S, W - S.margin - 6, 0.2, 6, f"{left}\u2003\u2003{right}" if right else left, page, right=True)
        return
    if frame == "ledger":
        h.shape(s, MSO_SHAPE.RECTANGLE, S.margin, H - 0.56, W - 2 * S.margin, 0.01, f=S.faint)
        label(s, S, S.margin, y, 7, left + (f"\u2003\u2003{right}" if right else ""), size=10.5)
        if page is not None:
            text(s, S, W - S.margin - 1.0, y - 0.1, 1.0, 0.4, f"{page:02d}", size=15, role="numeral",
                 color=S.accent_text(), bold=True, align=PP_ALIGN.RIGHT)
        return
    if frame == "rail":
        tb = s.shapes.add_textbox(h.Inches(0.26), h.Inches(1.55), h.Inches(0.32), h.Inches(H - 2.4))
        tb.name = "Rail_label"
        tf = tb.text_frame
        tf.word_wrap = False
        tf._txBody.bodyPr.set("vert", "vert270")
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        srun(S, p, (left + (f"\u2003\u2003{right}" if right else "")).upper(), S.muted, size=10.5, font=S.fonts["label"],
             spc=200)
        if page is not None:
            text(s, S, 0.2, y - 0.08, 0.5, 0.36, f"{page:02d}", size=12, role="numeral", color=S.ink, bold=True,
                 align=PP_ALIGN.CENTER)
        h.shape(s, MSO_SHAPE.RECTANGLE, 0.415, 0.5, 0.01, 0.85, f=S.faint)
        return
    if frame == "corner":
        label(s, S, S.margin, y, 6, left + (f"\u2003\u2003{right}" if right else ""), size=10.5)
        if page is not None:
            text(s, S, W - S.margin - 1.2, H - 0.66, 1.2, 0.5, f"{page:02d}", size=22, role="numeral",
                 color=S.muted, bold=True, align=PP_ALIGN.RIGHT)
        return
    label(s, S, S.margin, y, 6, left, size=10.5)
    if rt:
        label(s, S, W - S.margin - 4, y, 4, rt, size=10.5, align=PP_ALIGN.RIGHT)
