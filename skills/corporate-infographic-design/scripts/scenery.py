"""Flat topic illustrations drawn as native, editable shapes in the deck's own palette, plus the screens that
go on the phone and laptop cutouts (a blank screen reads as an unfilled placeholder).

    import scenery
    scenery.draw(s, S, "railpark", 0, 3.4, 13.333, 4.1)          # one grouped scene, flat colour
    scenery.for_topic("turn an old railway into a public park")  # -> "railpark" (None when nothing fits)
    scenery.screen(s, S, "smartphone", box, ("Claim 2041", "Photos received", "Adjuster calls tomorrow"))

Kinds: rooftop, nightbus, cars, hospital, market, park, railpark, city, coast, farm, industry, energy, campus, road, home,
airport, stadium, beach, stage, playground, pool, week (five days of work, one of them free), and the interiors office, kitchen and servers. Each has two depths of ground and the topic's own things on it. Recipes use it when a slide has no photo.
"""
from __future__ import annotations

import math
import os
import random
import re
import sys
from typing import Optional, Sequence

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from pptx.enum.shapes import MSO_SHAPE  # noqa: E402

import pptx_helpers as h  # noqa: E402

_TOPICS = [
    ("pool", r"swimm(ing|ers?)\b|\bpools?\b|aquatic|leisure cent(re|er)|سباحة|مسبح|مسابح"),
    ("week", r"(four|4|five|5).?day.{0,6}(work|week)|work(ing)? week|shorter week|compressed (hours|week)|hybrid work|remote work|flexible (work|hours)|أسبوع العمل|العمل المرن|العمل عن بعد"),
    ("kitchen", r"restaurant|kitchen|\bchefs?\b|\bcooks?\b|cooking|dish ?wash|\bcater|\bmenus?\b|مطعم|مطاعم|مطبخ|مطابخ"),
    ("playground", r"playgrounds?\b|schoolyards?|play (area|space|equipment)|kindergarten|nurser(y|ies)|day ?care|early childhood|ملاعب? الأطفال|ملعب أطفال|رياض الأطفال|روضة|حضانة"),
    ("pipes", r"(water|gas|main|pipe|network).*leak|leak.*(water|gas|main|pipe|network)|water (mains?|loss|network|supply|utilit)|pipe ?(lines?|network|s\b)|sewer|plumb|تسرب|تسرّب|أنابيب|شبكة المياه"),
    ("exam", r"\bexams?\b|examination|classroom|امتحان|اختبارات الطلاب|قاعات? الدراس"),
    ("supermarket", r"supermarket|grocers\b|grocery (store|chain|shop|retail)|food waste|\baisle|سوبرماركت|بقال|هدر (الطعام|الغذاء)"),
    ("ebus", r"electric.*\bbus|\bbus.*electric|\be-?bus|حافل.*كهرب|كهرب.*حافل"),
    ("library", r"librar(y|ies)|\bbook ?(shop|store|club|fair)|مكتبة|مكتبات"),
    ("museum", r"museum|\bgaller(y|ies)\b|\bart (show|exhib|centre|center|collection)|heritage|متحف|متاحف|تراث"),
    ("rooftop", r"roof.*(solar|panel)|solar.*roof|(mall|store|warehouse|school|hospital|office).*solar|solar.*(mall|store|warehouse|school|hospital|office)"),
    ("nightbus", r"(night|late).*(bus|shuttle|transit|transport)|(bus|shuttle).*night"),
    ("cycle", r"\bbikes?\b|bicycl|\bcycling\b|\bcyclists?\b|\bcycle (hire|lane|path|track|shar|route|network|scheme)|\be-?bikes?\b|دراج(ة|ات)"),
    ("road", r"(electric|delivery|cargo|freight).*(\bvans?\b|\bbus(es)?\b|\btrucks?\b|\bbikes?\b|fleet)"),
    ("ambulance", r"ambulance|paramedic|emergency (medical|care|response|service)|\bems\b|إسعاف"),
    ("cars", r"car insur|auto (insur|claim|damage)|vehicle|accident|collision|motor|insur.*claim|claims? app|\bcars?\b|parking"),
    ("railpark", r"(rail|train|track|viaduct).*(park|trail|green|garden|path)|(park|trail|greenway).*(rail|track|viaduct)|high line"),
    ("airport", r"airport|airline|aviation|flights?\b|aircraft|air travel|مطار|طيران"),
    ("stadium", r"football|soccer|stadium|\bsports?\b|athlet|league|\bgyms?\b|fitness|tournament|olympi|كرة القدم|رياض|ملعب"),
    ("beach", r"touris|holiday|resort|island|\bhotels?\b|beach|vacation|سياح|فندق|فنادق|شاطئ|جزر"),
    ("office", r"(\bwho\b|\brules?\b|polic(y|ies)|govern|accountab|responsib|approv|oversight|\bethic).*(\bai\b|\bdata\b|artificial intel|algorithm)|(\bai\b|\bdata\b|artificial intel|algorithm).*(\bwho\b|\brules?\b|polic(y|ies)|govern|accountab|responsib|approv|oversight|\bethic)|حوكمة"),
    ("servers", r"data cent|server|cloud|cyber|artificial intel|\bai\b|machine learning|software|\bdata\b|digital|\bit\b (system|service|depart|strategy|upgrade)|الذكاء|رقمي|بيانات|سيبران|برمجي"),
    ("energy", r"solar|wind|energy|power|electric|renewab|climate|carbon|battery|grid|طاق|كهرب|شمسي"),
    ("farm", r"farm|agri|crop|food grow|harvest|rural|dairy|vineyard|winer|\bwines?\b|honey|beehive|orchard|soil|زراع|مزرع|مزارع"),
    ("hospital", r"hospital|\bclinic|dental|dentist|patient|nurs|health|medical|ambulance|مستشف|صحي|الصحة"),
    ("market", r"food|meal|kitchen|grocer|farmers.? market|restaurant|\bmalls?\b|caf[eé]\b|bakery|retail|\bshops?\b|\bstores?\b|\bcater|طعام|غذاء|مطعم"),
    ("coast", r"coast|harbou?r|\bport\b|\bships?\b|shipping|\bsea\b|ocean|river|water|flood|marine|fish|ميناء|بحر|مياه"),
    ("industry", r"factor|manufactur|industr|plant upgrade|steel|chemical|warehouse|refiner|مصنع|مصانع|صناع"),
    ("campus", r"school|universit|campus|student|teacher|college|education|مدرس|مدارس|مكتب|تعليم|جامع"),
    ("stage", r"theat(re|er)|concert|music|festival|orchestra|opera|\bfilms?\b|cinema|podcast|perform(ing|ance) art|conference|\bevents?\b|exhibition|ballet|مسرح|مهرجان|موسيق|مؤتمر|فعالي"),
    ("road", r"\broads?\b|traffic|\bbus\b|buses|transport|\bcycl|\bbikes?\b|bicycl|logistic|\bdeliver(y|ies)\b|fleet|highway|street|mobility|نقل|حافل|طريق|طرق"),
    ("office", r"office|law firm|legal|\bhr\b|human resources|hiring|recruit|onboard|staff|employee|workforce|workplace|bank|financ|account|insur|audit|consult|governance|complian|procurement|customer service|call cent|sales team|بنك|بنوك|مصرف|موظف|توظيف|موارد بشرية|حوكمة|تأمين|مالي|محاسب"),
    ("home", r"\bhomes?\b|housing|house|neighbo|communit|village|resident|family|property|سكن|منزل|منازل|إسكان"),
    ("park", r"park|garden|green|trail|forest|tree|nature|outdoor|wildlife|حديق|حدائق"),
    ("city", r"city|cities|urban|town|real estate|tower|council|downtown|construction|مدين|مدن"),
]
_TOPICS = [(k, rf"(?<![a-z])(?:{rx})") for k, rx in _TOPICS]        # a topic starts where a word starts
KINDS = tuple(dict.fromkeys(k for k, _ in _TOPICS))


def for_topic(topic: str) -> Optional[str]:
    """The scene that suits a topic, or None when no scene fits (then use a photo or a cutout)."""
    for name, rx in _TOPICS:
        if re.search(rx, (topic or "").lower()):
            return name
    return None


class _Canvas:
    """Maps a 0..100 x 0..50 drawing onto a box on the slide; everything lands in one group."""

    def __init__(self, s, x, y, w, hgt, flip=False):
        self.flip = flip                                   # the same scene seen from the other side
        self.group = s.shapes.add_group_shape()
        self.shapes = self.group.shapes
        self.x, self.y, self.w, self.h = x, y, w, hgt
        self.u = w / 100                                   # one unit in inches, the same on both axes
        self.rows = hgt / self.u                           # drawing height in units

    def _clip(self, px, py):
        return min(max(px, 0), 100), min(max(py, 0), self.rows)

    def poly(self, pts, f):
        pts = [self._clip(100 - a if self.flip else a, b) for a, b in pts]
        return h.freeform(self, [(self.x + a * self.u, self.y + b * self.u) for a, b in pts], f=f)

    def rect(self, x, y, w, hgt, f, r=0.0):
        if self.flip:
            x = 100 - x - w
        x0, y0 = self._clip(x, y)
        x1, y1 = self._clip(x + w, y + hgt)
        if x1 - x0 < 0.05 or y1 - y0 < 0.05:
            return None
        kind = MSO_SHAPE.ROUNDED_RECTANGLE if r else MSO_SHAPE.RECTANGLE
        return h.shape(self, kind, self.x + x0 * self.u, self.y + y0 * self.u, (x1 - x0) * self.u, (y1 - y0) * self.u,
                       f=f, radius=r * self.u if r else None)

    def disc(self, cx, cy, r, f):
        if self.flip and not (cx - r < 0 or cx + r > 100 or cy - r < 0 or cy + r > self.rows):
            cx = 100 - cx                                  # a clipped disc goes through poly, which flips it
        if cx - r < 0 or cx + r > 100 or cy - r < 0 or cy + r > self.rows:   # clip against the frame
            return self.poly([(cx + r * math.cos(t / 24 * math.pi), cy + r * math.sin(t / 24 * math.pi))
                              for t in range(48)], f)
        return h.shape(self, MSO_SHAPE.OVAL, self.x + (cx - r) * self.u, self.y + (cy - r) * self.u,
                       2 * r * self.u, 2 * r * self.u, f=f)


def _lum(S, slot: str) -> float:
    hx = S.palette[slot]
    r, g, b = (int(hx[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _colours(S, on: str) -> dict:
    """Give each part of a scene a palette slot that differs from the field it stands on and from its
    neighbours: ground near / far, tree crowns, sun, path, building faces."""
    far = lambda a, b: S._dist(S.palette[a], S.palette[b])
    slots = ["accent1", "accent2", "accent3", "accent4", "accent5", "dk2", "lt2", "dk1", "lt1"]
    ok = [c for c in slots if far(c, on) > 60]
    vivid = lambda c: max(int(S.palette[c][i:i + 2], 16) for i in (0, 2, 4)) - min(int(S.palette[c][i:i + 2], 16) for i in (0, 2, 4))
    sun = next((c for c in ("accent6", "accent2", "accent1") if far(c, on) > 90 and vivid(c) > 90), "accent6")
    dark_on = _lum(S, on) < 110
    mids = sorted((c for c in ok if c not in (sun, "lt1", "dk1")), key=lambda c: _lum(S, c)) or ["dk2"]
    near = mids[0] if not dark_on else mids[len(mids) // 2]
    rest = [c for c in mids if far(c, near) > 45] or mids
    back = rest[len(rest) // 2]
    crowns = [c for c in rest if c != back and far(c, back) > 30][:3] or [near]
    if any(vivid(c) > 50 for c in crowns):                  # one grey tree among coloured ones looks like a mistake
        crowns = [c for c in crowns if vivid(c) > 25]
    path = "lt1" if _lum(S, near) < 170 else "dk1"
    return dict(sun=sun, near=near, back=back, crowns=crowns, path=path, trunk="dk1" if _lum(S, near) > 60 else "lt1",
                face=[c for c in (rest + [near]) if c != back][:3] or [near], glass="lt1", ink="dk1",
                line="lt1" if dark_on else near)       # thin things that stand against the sky


def _hill(c, y0, amp, phase, f):
    pts = [(x, y0 - amp * math.sin(x / 100 * math.pi * 1.6 + phase)) for x in range(0, 101, 4)]
    c.poly([(0, c.rows)] + pts + [(100, c.rows)], f)
    return lambda x: y0 - amp * math.sin(x / 100 * math.pi * 1.6 + phase)


def _tree(c, x, base, size, crown, trunk, pine=False):
    if pine:
        c.rect(x - 0.25, base - size * 0.3, 0.5, size * 0.3, trunk)
        c.poly([(x, base - size), (x + size * 0.28, base - size * 0.22), (x - size * 0.28, base - size * 0.22)], crown)
        return
    r = size * 0.32
    c.disc(x, base - size + r, r, crown)
    c.rect(x - 0.22, base - size * 0.62, 0.44, size * 0.62, trunk)


def _person(c, x, base, f, skin, size=4.6):
    c.disc(x, base - size + 0.55, 0.55, skin)
    c.poly([(x - 0.62, base - size * 0.42), (x - 0.5, base - size + 1.25), (x + 0.5, base - size + 1.25),
            (x + 0.62, base - size * 0.42)], f)
    c.poly([(x - 0.45, base - size * 0.44), (x - 0.05, base - size * 0.44), (x - 0.35, base), (x - 0.75, base)], skin)
    c.poly([(x + 0.05, base - size * 0.44), (x + 0.45, base - size * 0.44), (x + 0.75, base), (x + 0.35, base)], skin)


def _bench(c, x, base, f):
    c.rect(x, base - 1.5, 5, 0.4, f)
    c.rect(x, base - 2.7, 5, 0.6, f)
    for k in (0.5, 4.1):
        c.rect(x + k, base - 2.5, 0.35, 2.5, f)


def _tower(c, x, base, w, hgt, f, glass, cols=3, step=2.2):
    c.rect(x, base - hgt, w, hgt, f)
    gw = w / (cols * 1.8 + 0.8)
    y = base - hgt + 1.3
    while y < base - 2.2:
        for k in range(cols):
            c.rect(x + gw * 0.8 + k * gw * 1.8, y, gw, step * 0.5, glass)
        y += step


def _house(c, x, base, w, wall, roof, door):
    hgt = w * 0.62
    c.rect(x, base - hgt, w, hgt, wall)
    c.poly([(x - w * 0.12, base - hgt), (x + w / 2, base - hgt - w * 0.45), (x + w * 1.12, base - hgt)], roof)
    c.rect(x + w * 0.42, base - hgt * 0.55, w * 0.2, hgt * 0.55, door)
    c.rect(x + w * 0.12, base - hgt * 0.7, w * 0.18, hgt * 0.28, door)


def _viaduct(c, y, base, f, deck=1.6, arches=5):
    """A deck with arched openings: the openings are left empty, so whatever is behind shows through."""
    c.rect(0, y, 100, deck, f)
    span = 100 / arches
    for k in range(arches + 1):
        x = k * span
        pts = [(x - span / 2, y + deck), (x + span / 2, y + deck)]
        right = [(x + span / 2 - (span / 2 - 1.5) * math.sin(t / 8 * math.pi / 2),
                  y + deck + (span / 2 - 1.5) * 0.55 * (1 - math.cos(t / 8 * math.pi / 2)) + 0.3) for t in range(9)]
        left = [(2 * x - a, b) for a, b in reversed(right)]
        c.poly(pts[:1] + pts[1:] + right + [(x + 1.5, base), (x - 1.5, base)] + left, f)


def _rails(c, y, f, sleeper, x0=0, x1=100):
    x = x0
    while x < x1:
        c.rect(x, y + 0.35, 1.3, 0.45, sleeper)
        x += 2.8
    c.rect(x0, y, x1 - x0, 0.38, f)


def _turbine(c, x, base, hgt, f, turn=0.3):
    c.poly([(x - 0.35, base), (x - 0.15, base - hgt), (x + 0.15, base - hgt), (x + 0.35, base)], f)
    for k in range(3):
        a = turn + k * 2 * math.pi / 3
        r = hgt * 0.48
        c.poly([(x, base - hgt), (x + r * 0.3 * math.cos(a + 0.16), base - hgt + r * 0.3 * math.sin(a + 0.16)),
                (x + r * math.cos(a), base - hgt + r * math.sin(a)),
                (x + r * 0.3 * math.cos(a - 0.08), base - hgt + r * 0.3 * math.sin(a - 0.08))], f)
    c.disc(x, base - hgt, 0.5, f)


def _bus(c, x, base, body, glass, wheel):
    c.rect(x, base - 6.2, 14, 5.2, body, r=0.8)
    for k in range(4):
        c.rect(x + 0.9 + k * 3.2, base - 5.4, 2.6, 1.9, glass, r=0.2)
    for k in (3, 11):
        c.disc(x + k, base - 1, 1.1, wheel)


def _car(c, x, base, size, body, glass, wheel, crashed=False):
    """A side view facing right, `size` units long; crashed: the front end is folded in."""
    q = size / 24
    p = lambda a, b: (x + a * q, base - b * q)
    nose = [(24, 5.2), (24, 2)] if not crashed else [(20.4, 6.6), (21.8, 5.0), (20.2, 4.0), (22, 2)]
    c.poly([p(0, 2), p(0, 6), p(1.5, 7), p(5, 7.3), p(8, 11), p(15, 11), p(18.4, 7), *[p(a, b) for a, b in nose]], body)
    c.poly([p(6.6, 7.3), p(8.6, 10.1), p(11.2, 10.1), p(11.2, 7.3)], glass)
    c.poly([p(12, 7.3), p(12, 10.1), p(14.5, 10.1), p(16.8, 7.3)], glass)
    for k in (5, 18):
        c.disc(x + k * q, base - 2 * q, 2.3 * q, wheel)
        c.disc(x + k * q, base - 2 * q, 0.9 * q, glass)


def _figure(c, x, base, sz, shirt, ink, arm=0):
    """A larger person (sz units tall) with legs, a torso and, with arm=1 or -1, a raised arm on that side."""
    for q in (-0.14, 0.03):
        c.rect(x + q * sz, base - sz * 0.45, sz * 0.11, sz * 0.45, ink)
    c.poly([(x - sz * 0.17, base - sz * 0.42), (x - sz * 0.15, base - sz * 0.77), (x + sz * 0.15, base - sz * 0.77), (x + sz * 0.17, base - sz * 0.42)], shirt)
    if arm:
        c.poly([(x + arm * sz * 0.13, base - sz * 0.76), (x + arm * sz * 0.36, base - sz), (x + arm * sz * 0.41, base - sz * 0.94),
                (x + arm * sz * 0.15, base - sz * 0.64)], shirt)
    c.disc(x, base - sz * 0.89, sz * 0.1, ink)


def _palm(c, x, base, size, crown, trunk):
    lean = size * 0.14
    c.poly([(x - 0.5, base), (x + 0.5, base), (x + lean + 0.3, base - size * 0.8), (x + lean - 0.3, base - size * 0.8)], trunk)
    cx, cy, r = x + lean, base - size * 0.8, size * 0.36
    for a in (-160, -120, -60, -20, 15, 165):               # leaves bend down from the crown
        t = math.radians(a)
        ex, ey = cx + r * math.cos(t), cy + r * 0.62 * math.sin(t) + r * 0.3
        mx, my = cx + r * 0.5 * math.cos(t), cy + r * 0.75 * math.sin(t) - r * 0.12
        c.poly([(cx, cy - 0.3), (mx, my - r * 0.1), (ex, ey), (mx, my + r * 0.16), (cx, cy + 0.5)], crown)


def _airliner(c, x, base, size, body, trim, glass, wing):
    """An airliner in side view, nose to the right; size = length."""
    q = size / 40
    top, low = base - 7.6 * q, base - 2.2 * q
    c.poly([(x + 1 * q, top + 0.6 * q), (x - 0.5 * q, top - 6.5 * q), (x + 3.6 * q, top - 6.5 * q), (x + 9 * q, top + 0.4 * q)], trim)
    nose = [(x + (33 + 6.5 * math.sin(t / 10 * math.pi)) * q, (top + low) / 2 - (low - top) / 2 * math.cos(t / 10 * math.pi)) for t in range(11)]
    c.poly([(x, top)] + nose + [(x + 6 * q, low), (x + 0.4 * q, top + 2 * q)], body)
    c.poly([(x + 35 * q, top + 0.9 * q), (x + 37.6 * q, top + 0.9 * q), (x + 38.8 * q, top + 2.1 * q), (x + 35 * q, top + 2.1 * q)], glass)
    for t in range(10):
        c.rect(x + (8 + t * 2.4) * q, top + 1.3 * q, 1.1 * q, 1.2 * q, glass, r=0.2)
    c.poly([(x + 16 * q, low - 1.4 * q), (x + 23 * q, low - 1.4 * q), (x + 13 * q, low + 1.4 * q), (x + 10 * q, low + 1.4 * q)], wing)
    c.rect(x + 17.5 * q, low - 0.1 * q, 4.4 * q, 1.7 * q, trim, r=0.4)
    for t in (14.5, 32):
        c.rect(x + t * q - 0.2 * q, low - 0.1, 0.4 * q, 1.4 * q, wing), c.disc(x + t * q, base - 0.7 * q, 0.7 * q, wing)


def _apart(S, *against, least=80, choose=("lt1", "accent2", "accent3", "accent6", "accent1", "accent4", "accent5", "dk2", "dk1", "lt2")):
    """The palette slots that stand out from all of `against`, in order of choice (the farthest one when none does)."""
    gap = lambda q: min(S._dist(S.palette[q], S.palette[a]) for a in against)
    return [q for q in choose if gap(q) > least] or [max(choose, key=gap)]


def _pool(c, S, k, sky, rng):
    """Swimming lanes seen from above: ropes of floats, starting blocks, a swimmer in most lanes."""
    R = c.rows
    n = max(3, min(7, round(R / 8)))
    top, bot = R * 0.05, R * 0.97
    lane = (bot - top) / n
    cool = lambda q: int(S.palette[q][4:6], 16) + int(S.palette[q][2:4], 16) * 0.5 - int(S.palette[q][0:2], 16)      # the bluest slot is the water
    water = max(_apart(S, sky, least=45, choose=("accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "dk2", "lt2")), key=cool)
    deck = _apart(S, water, sky, least=60, choose=("lt1", "lt2", "accent5", "dk1", "accent2"))[0]
    light = "lt1" if S.contrast("lt1", water) >= S.contrast("dk1", water) else "dk1"
    floats = _apart(S, water, least=90, choose=(k["sun"], "accent2", "accent6", "lt1", "dk1"))[0]
    caps = _apart(S, water, least=110, choose=("accent6", k["sun"], "accent2", "dk1", "lt1", "accent3"))
    c.rect(0, 0, 100, R, water)
    c.rect(0, 0, 9, R, deck)
    c.rect(9, 0, 0.9, R, _apart(S, deck, water, least=50)[0])
    for i in range(n + 1):                                 # ropes: a run of floats in two colours
        y, x = top + i * lane, 10.5
        while 0 < i < n and x < 100:
            c.rect(x, y - 0.35, 2.3, 0.7, floats if int((x - 10.5) / 3) % 4 < 2 else light, r=0.3)
            x += 3
    q = min(2.6, lane / 7.2)
    start = [(p_ + rng.uniform(-3, 3)) for p_ in (70, 38, 56, 82, 30, 64, 46)]
    for i in range(n):
        y = top + (i + 0.5) * lane
        c.rect(2.2, y - lane * 0.2, 4.8, lane * 0.4, _apart(S, deck, least=90, choose=("dk1", "accent1", "accent6", "lt1"))[0], r=0.3)
        if i % 4 == 3 and n > 3:
            continue
        x, cap = max(start[i], 12 + 21 * q), caps[i % len(caps)]
        for j, reach in enumerate((14, 11, 8)):            # the wake behind the swimmer
            c.rect(x - (7 + reach) * q, y + (j - 1) * 1.1 * q - 0.12 * q, reach * 0.8 * q, 0.26 * q, light)
        c.poly([(x - 7.2 * q, y - 0.35 * q), (x - 3, y - 1.0 * q), (x, y - 1.25 * q), (x + 1.2 * q, y), (x, y + 1.25 * q), (x - 3, y + 1.0 * q), (x - 7.2 * q, y + 0.35 * q)], light)
        up = 1 if i % 2 else -1
        c.poly([(x - 0.8 * q, y + up * 0.9 * q), (x + 2.2 * q, y + up * 2.3 * q), (x + 5.6 * q, y + up * 1.3 * q), (x + 5.4 * q, y + up * 0.7 * q), (x + 2.3 * q, y + up * 1.5 * q), (x + 0.4 * q, y + up * 0.4 * q)], light)
        c.poly([(x - 0.6 * q, y - up * 0.9 * q), (x - 3.6 * q, y - up * 2.2 * q), (x - 4 * q, y - up * 1.7 * q), (x - 2 * q, y - up * 0.6 * q)], light)
        c.disc(x + 1.9 * q, y, 1.15 * q, cap)


def _week(c, S, k, sky, rng):
    """Five days standing side by side: four with a laptop on them, the last one free, with a sun over a hill."""
    R = c.rows
    c.flip = bool(getattr(S, "_reads_rtl", False))         # the free day is the last one read
    tall = R > 60
    page = _apart(S, sky, least=70, choose=("lt1", "lt2", "dk1", "accent5"))[0]
    ink = "dk1" if S.contrast("dk1", page) > S.contrast("lt1", page) else "lt1"
    bar = _apart(S, page, sky, least=70, choose=("accent1", "accent2", "accent3", "accent4", "dk2", "dk1"))[0]
    free = _apart(S, page, sky, bar, least=60, choose=("accent2", "accent6", "accent3", "accent1", "accent4"))[0]
    sun = _apart(S, free, least=80, choose=("lt1", "accent6", "accent2", "dk1"))[0]
    hill = _apart(S, free, sun, least=60, choose=("dk1", "accent1", "dk2", "accent3"))[0]
    cols = 2 if tall else 5
    gap, x0 = 3.0, 4.0
    cw = (100 - 2 * x0 - gap * (cols - 1)) / cols
    ch = (R - 8 - 2 * gap) / 3 if tall else R * 0.84
    for i in range(5):
        r_, q_ = (i // 2, i % 2) if tall else (0, i)
        x, y = x0 + q_ * (cw + gap), (4 + r_ * (ch + gap) if tall else R * 0.09)
        w_ = 2 * cw + gap if tall and i == 4 else cw       # the free day is the widest one
        c.rect(x, y, w_, ch, free if i == 4 else page)
        head = min(3.4, ch * 0.16)
        c.rect(x, y, w_, head, hill if i == 4 else bar)
        for p_ in (0.22, 0.78):                            # the rings of a desk calendar
            c.rect(x + w_ * p_ - 0.45, y - head * 0.45, 0.9, head * 0.95, ink if S._dist(S.palette[ink], S.palette[sky]) > 60 else page, r=0.3)
        mx, base = x + w_ / 2, y + ch
        if i == 4:
            rr = min(w_, ch) * 0.2
            c.disc(mx + w_ * 0.12, y + ch * 0.45, rr, sun)
            pts = [(x + w_ * t / 16, base - ch * (0.2 + 0.12 * math.sin(t / 16 * math.pi * 1.3 + 0.4))) for t in range(17)]
            c.poly([(x, base)] + pts + [(x + w_, base)], hill)
            _tree(c, x + w_ * 0.24, base - ch * 0.26, ch * 0.42, _apart(S, free, sun, hill, least=60, choose=("accent1", "accent3", "accent4", "lt2", "dk2", "dk1", "lt1"))[0], page if hill != page else ink)
        else:
            u = min(w_ / 13, ch / 14)
            by = y + head + (ch - head) * 0.72
            c.rect(mx - 4.4 * u, by - 5.8 * u, 8.8 * u, 5.4 * u, ink, r=0.3)
            c.rect(mx - 3.8 * u, by - 5.2 * u, 7.6 * u, 4.2 * u, bar)
            c.poly([(mx - 5.6 * u, by), (mx - 4.8 * u, by - 0.5 * u), (mx + 4.8 * u, by - 0.5 * u), (mx + 5.6 * u, by), (mx + 5.2 * u, by + 0.45 * u), (mx - 5.2 * u, by + 0.45 * u)], ink)
            for j in range(3):                             # a different piece of work every day
                hh = (1.2, 2.6, 1.9, 3.2)[(i + j) % 4] * u
                c.rect(mx + (-2.6 + j * 2) * u, by - 1.3 * u - hh, 1.3 * u, hh, page)


def _kitchen(c, S, k, sky, rng):
    """A restaurant kitchen: pans on the rail, a pot on the flame, a tap running over the sink and clean plates."""
    R = c.rows
    tall = R > 60
    v = min(1.9, R / 21) if not tall else 2.7
    steel = _apart(S, sky, least=60, choose=("lt2", "accent5", "accent4", "accent3", "dk2", "lt1"))[0]
    ink = _apart(S, sky, steel, least=70, choose=("dk1", "lt1", "dk2", "accent1"))[0]
    warm = _apart(S, sky, steel, ink, least=50, choose=(k["sun"], "accent6", "accent2", "accent1"))[0]
    water = _apart(S, sky, ink, warm, least=60, choose=("accent1", "accent3", "lt1", "accent2", "accent4"))[0]
    plate = _apart(S, sky, least=70, choose=("lt1", "lt2", "dk1"))[0]
    top = R - 8.2 * v
    c.rect(0, top, 100, 0.9 * v, ink)                      # worktop, cupboards, plinth
    c.rect(0, top + 0.9 * v, 100, R - top, steel)
    doors = 4 if tall else 8
    for i in range(doors):
        w_ = 100 / doors
        c.rect(i * w_ - 0.15, top + 0.9 * v, 0.3, R - top, ink)
        c.rect(i * w_ + w_ * 0.36, top + 2.3 * v, w_ * 0.28, 0.5 * v, ink, r=0.2)
    rail = max(1.2, R * (0.12 if tall else 0.07))
    c.rect(3, rail, 94, 0.5 * v, ink)
    spots = (14, 38, 66, 88) if tall else (6, 36, 58, 94) if R < 38 else (7, 17, 27, 64, 74, 84, 94)
    for i, px in enumerate(spots):                         # pans of different sizes, a ladle and a slice
        kind_ = i % 3
        col = (warm, ink, steel)[i % 3] if S._dist(S.palette[steel], S.palette[sky]) > 60 else (warm, ink)[i % 2]
        drop = (3.0 + (i % 2) * 0.8) * v * (1.6 if tall else 1)
        c.rect(px - 0.2 * v, rail, 0.45 * v, drop, col)
        if kind_ == 2:
            c.rect(px - 0.9 * v, rail + drop, 1.8 * v, 2.2 * v * (1.4 if tall else 1), col, r=0.4)
        else:
            c.disc(px, rail + drop + (1.5 + 0.35 * kind_) * v, (1.6 + 0.35 * kind_) * v, col)
    sx = 27 if tall else 47                                # the sink, its high curved tap and the water
    c.rect(sx - 7.5 * v, top + 0.0 * v, 15 * v, 3.9 * v, ink, r=0.5)
    c.rect(sx - 6.7 * v, top - 0.3 * v, 13.4 * v, 3.4 * v, plate if plate != ink else steel, r=0.5)
    tx, th = sx + 4.2 * v, 7.0 * v
    c.rect(tx - 0.45 * v, top - th, 0.9 * v, th, ink)
    bow = [(tx - 2.1 * v + 2.55 * v * math.cos(a / 12 * math.pi), top - th - 2.55 * v * math.sin(a / 12 * math.pi)) for a in range(13)]
    low = [(tx - 2.1 * v + 1.65 * v * math.cos(a / 12 * math.pi), top - th - 1.65 * v * math.sin(a / 12 * math.pi)) for a in range(12, -1, -1)]
    c.poly(bow + low, ink)
    wx = tx - 4.2 * v
    c.rect(wx - 0.6 * v, top - th, 1.2 * v, 1.0 * v, ink)
    c.rect(wx - 0.4 * v, top - th + 1.0 * v, 0.8 * v, th + 0.4 * v, water)
    c.poly([(wx - 3.4 * v, top + 1.6 * v), (wx - 2 * v, top + 0.8 * v), (wx + 2 * v, top + 0.8 * v), (wx + 3.4 * v, top + 1.6 * v), (wx + 2.6 * v, top + 2.4 * v), (wx - 2.6 * v, top + 2.4 * v)], water)
    hx = 76 if tall else 75                                # the pot on its burner, with steam
    for j in range(5):
        c.poly([(hx + (j - 2) * 1.5 * v - 0.55 * v, top), (hx + (j - 2) * 1.5 * v, top - 1.3 * v), (hx + (j - 2) * 1.5 * v + 0.55 * v, top)], warm)
    c.rect(hx - 4.8 * v, top - 1.6 * v, 9.6 * v, 0.4 * v, ink)
    c.rect(hx - 4.3 * v, top - 6.2 * v, 8.6 * v, 4.6 * v, warm, r=0.6)
    c.rect(hx - 4.9 * v, top - 6.7 * v, 9.8 * v, 0.7 * v, ink, r=0.3), c.rect(hx - 0.7 * v, top - 7.5 * v, 1.4 * v, 0.9 * v, ink, r=0.3)
    for sd_ in (-1, 1):
        c.rect(hx + sd_ * 4.9 * v - 0.65 * v, top - 5.2 * v, 1.3 * v, 0.7 * v, ink, r=0.3)
    if not tall:
        for px, n in ((20, 6), (29, 4)):                   # stacks of clean plates
            for j in range(n):
                c.rect(px - 3.2 * v, top - (j + 1) * 0.72 * v, 6.4 * v, 0.5 * v, plate if j % 2 == 0 else water, r=0.25)


def _bar(c, x0, y0, x1, y1, t, f):
    """A straight bar t thick between two points."""
    n = math.hypot(x1 - x0, y1 - y0) or 1
    a, b = (y0 - y1) / n * t / 2, (x1 - x0) / n * t / 2
    c.poly([(x0 + a, y0 + b), (x1 + a, y1 + b), (x1 - a, y1 - b), (x0 - a, y0 - b)], f)


def _bike(c, cx, base, q, ink, frame):
    """A bicycle standing on `base`, about 13q long; it points to the right."""
    r = 2.75 * q
    for wx in (cx - 3.9 * q, cx + 3.9 * q):
        ring = [(wx + p * math.cos(t / 14 * math.pi), base - r + p * math.sin(t / 14 * math.pi)) for p, turn in ((r, range(29)), (r - 0.55 * q, range(28, -1, -1))) for t in turn]
        c.poly(ring, ink)
    hub, crank, seat, head, front = (cx - 3.9 * q, base - r), (cx - 0.3 * q, base - r + 0.2 * q), (cx - 1.6 * q, base - r - 3.6 * q), (cx + 2.6 * q, base - r - 3.5 * q), (cx + 3.9 * q, base - r)
    for a, b in ((hub, crank), (hub, seat), (crank, seat), (crank, head), (seat, head), (head, front)):
        _bar(c, *a, *b, 0.55 * q, frame)
    _bar(c, seat[0] - 0.1 * q, seat[1], seat[0] - 0.4 * q, seat[1] - 0.9 * q, 0.45 * q, ink)
    c.rect(seat[0] - 1.6 * q, seat[1] - 1.4 * q, 2.4 * q, 0.6 * q, ink, r=0.2)
    _bar(c, head[0], head[1], head[0] - 0.35 * q, head[1] - 1.5 * q, 0.45 * q, ink)
    _bar(c, head[0] - 0.9 * q, head[1] - 1.5 * q, head[0] + 0.9 * q, head[1] - 1.7 * q, 0.5 * q, ink)


def _rider(c, cx, base, q, ink, frame, coat, skin):
    """Somebody riding a bicycle to the right."""
    _bike(c, cx, base, q, ink, frame)
    top = base - 2.75 * q
    hip, knee, foot = (cx - 1.9 * q, top - 5.0 * q), (cx + 1.0 * q, top - 2.7 * q), (cx - 0.1 * q, top + 0.9 * q)
    neck, hand = (cx + 0.1 * q, top - 9.3 * q), (cx + 2.3 * q, top - 5.3 * q)
    _bar(c, *hip, *knee, 1.5 * q, "dk2" if ink != "dk2" else "accent5"), _bar(c, *knee, *foot, 1.15 * q, "dk2" if ink != "dk2" else "accent5")
    c.disc(*knee, 0.72 * q, "dk2" if ink != "dk2" else "accent5")
    c.poly([(hip[0] - 1.1 * q, hip[1] + 0.5 * q), (hip[0] + 1.1 * q, hip[1] + 0.6 * q), (neck[0] + 1.2 * q, neck[1] + 0.7 * q), (neck[0] - 0.5 * q, neck[1] - 0.2 * q)], coat)
    _bar(c, neck[0] + 0.3 * q, neck[1] + 1.2 * q, *hand, 0.95 * q, coat)
    c.disc(neck[0] + 0.9 * q, neck[1] - 1.3 * q, 1.35 * q, skin)
    c.poly([(neck[0] + 0.9 * q + 1.55 * q * math.cos(t), neck[1] - 1.5 * q - 1.45 * q * math.sin(t)) for t in (z / 10 * math.pi for z in range(11))], frame)      # the helmet


def draw(s, S, kind: str, x: float, y: float, w: float, hgt: float, on: Optional[str] = None,
         seed: Optional[int] = None, night: bool = False):
    """Draw a scene in the box (x, y, w, hgt); wide boxes (about 3:1 to 1.2:1) work best. on: the palette slot
    behind it (default the slide background); nothing is painted for the sky, so the field shows through.
    Returns the group (native shapes, one per object)."""
    if kind not in KINDS:
        raise ValueError(f"No scene '{kind}'. Use one of: " + ", ".join(KINDS))
    rng = random.Random(f"{seed if seed is not None else S.seed}-{kind}")
    c = _Canvas(s, x, y, w, hgt, flip=rng.random() < 0.5)
    k = _colours(S, on or (S.bg if isinstance(S.bg, str) else "lt1"))
    R = c.rows
    crown = lambda: rng.choice(k["crowns"])
    sr = min(9, R * 0.24)
    sx = rng.choice((22, 70, 78)) + rng.uniform(-3, 3)
    sky = on if isinstance(on, str) else S.bg
    if night and kind not in ("stage", "servers", "nightbus", "exam", "supermarket", "kitchen", "pool", "week") and isinstance(sky, str):      # a crescent and a few stars
        sr *= 0.62
        sx = 90 if sx > 50 else 10
        moon = "lt1" if S.contrast("lt1", sky) > 2 else k["sun"]
        c.disc(sx, sr + R * 0.05, sr, moon)
        c.disc(sx + sr * 0.5, sr * 0.8 + R * 0.05, sr * 0.86, sky)
        for _ in range(16):
            c.disc(rng.uniform(2, 98), rng.uniform(1, R * 0.4), rng.choice((0.16, 0.22, 0.32)), moon)
        k["glass"] = k["sun"]
    elif kind not in ("stage", "servers", "exam", "supermarket", "kitchen", "pool", "week"):                 # indoors there is no sun
        c.disc(sx, sr + R * 0.05, sr, k["sun"])
    ground = R * 0.78
    unit = min(1.35, R / 30)                               # objects grow with the frame's height

    if kind in ("park", "railpark", "farm", "energy", "home", "ambulance"):
        _hill(c, R * 0.66, R * 0.07, rng.uniform(0, 3), k["back"])
    if kind in ("pool", "week", "kitchen"):
        {"pool": _pool, "week": _week, "kitchen": _kitchen}[kind](c, S, k, on if isinstance(on, str) else (S.bg if isinstance(S.bg, str) else "lt1"), rng)
        return _done(c, kind, S)
    if kind == "city":
        px = -2.0
        while px < 98:
            tw = rng.uniform(6, 10)
            _tower(c, px, ground + 2, tw, rng.uniform(R * 0.25, R * 0.58), k["back"], k["near"], cols=rng.choice((2, 3)))
            px += tw + rng.uniform(0.4, 2.5)
    if kind == "railpark":
        # the old viaduct with a planted path on its deck
        deck = R * 0.5
        c.rect(0, ground, 100, R - ground, k["near"])
        for tx in range(4, 100, 9):
            _tree(c, tx + rng.uniform(-1.5, 1.5), deck + 0.2, rng.uniform(9, 15) * unit, crown(), k["ink"],
                  pine=rng.random() < 0.2)
        _viaduct(c, deck, ground + 1.5, k["ink"], deck=2.0 * unit)
        c.rect(0, deck - 0.5, 100, 0.55, k["path"])
        for tx in (18, 39, 62, 84):
            _person(c, tx + rng.uniform(-3, 3), deck - 0.45, rng.choice((k["sun"], k["path"])), k["ink"], 5.2 * unit)
        _bench(c, 48, deck - 0.45, k["sun"])
        _rails(c, R * 0.9, k["path"], k["ink"], 0, 100)
        return _done(c, kind, S)
    if kind == "coast":
        c.rect(0, R * 0.62, 100, R, k["back"])
        for q in range(3):
            yy = R * (0.7 + 0.1 * q)
            pts = [(a, yy + 0.7 * math.sin(a / 3.2 + q)) for a in range(0, 101, 2)]
            c.poly(pts + [(a, b + 0.5) for a, b in reversed(pts)], k["path"])
        tall = R > 60
        q = min(1.35, R / 30) * (1.5 if tall else 1.2)
        wl = R * 0.62
        bx = 12 if tall else 26                             # a container ship, a crane on the quay and a lighthouse
        c.poly([(bx, wl - 4 * q), (bx + 40 * q, wl - 4 * q), (bx + 36 * q, wl + 3 * q), (bx + 4 * q, wl + 3 * q)], k["ink"])
        box = [z for z in (k["sun"], k["near"], k["path"], "accent2") if S._dist(S.palette[z], S.palette[on if isinstance(on, str) else "lt1"]) > 60] or [k["sun"]]
        for a in range(5):
            for lv in range((2, 3, 3, 2, 3)[a]):
                c.rect(bx + (5 + a * 5.2) * q, wl - (4 + 3.1 * (lv + 1)) * q, 5 * q, 2.9 * q, box[(a + lv) % len(box)])
        c.rect(bx + 32 * q, wl - 14 * q, 4.6 * q, 10 * q, k["line"])
        for lv in range(2):
            c.rect(bx + 32.7 * q, wl - (12.6 - lv * 2.6) * q, 3.2 * q, 1.3 * q, k["ink"] if k["line"] != k["ink"] else "lt1")
        if not tall:
            lx = 90
            c.poly([(76, wl + 4 * q), (84, wl - 1.5 * q), (100, wl - 1.5 * q), (100, wl + 4 * q)], k["near"])
            for a in range(4):                              # the striped tower narrows as it rises
                w0, w1 = 3.2 - a * 0.32, 3.2 - (a + 1) * 0.32
                y0, y1 = wl - (1.5 + a * 3.6) * q, wl - (1.5 + (a + 1) * 3.6) * q
                c.poly([(lx - w0, y0), (lx - w1, y1), (lx + w1, y1), (lx + w0, y0)], k["line"] if a % 2 == 0 else (k["sun"] if abs(sx - 78) > 14 or c.flip else k["ink"]))
            c.rect(lx - 2.6, wl - 16.6 * q, 5.2, 0.8 * q, k["ink"]), c.rect(lx - 1.4, wl - 18.8 * q, 2.8, 2.2 * q, k["path"])
            c.poly([(lx - 2, wl - 18.8 * q), (lx, wl - 20.8 * q), (lx + 2, wl - 18.8 * q)], k["ink"])
        return _done(c, kind, S)

    c.rect(0, ground, 100, R - ground, k["near"])
    if kind == "nightbus":
        sky = on if isinstance(on, str) else (S.bg if isinstance(S.bg, str) else "lt1")
        for q in range(16):                                # stars, clear of the moon's row of towers
            px = rng.uniform(2, 98)
            if abs(px - sx) < sr + 2:
                continue
            star = max(("lt1", k["sun"], k["path"]), key=lambda q_: S.contrast(q_, sky))      # a dark dot on a dark sky is dirt
            c.disc(px, rng.uniform(1, R * 0.34), rng.choice((0.18, 0.28)), star)
        for tx in (3, 15, 26, 62, 74, 87):
            th, tw = R * rng.uniform(0.24, 0.5), rng.uniform(8, 10.5)
            c.rect(tx, ground - th, tw, th, k["back"])
            for q in range(rng.randint(3, 6)):             # only a few windows are still lit
                c.rect(tx + 1.2 + rng.randint(0, 2) * tw * 0.28, ground - th + 1.6 + rng.randint(0, max(1, int(th / 3) - 1)) * 2.6,
                       1.3, 1.3, k["sun"])
        c.rect(0, ground + (R - ground) * 0.3, 100, (R - ground) * 0.7, k["ink"])
        c.rect(72, ground - 9 * unit, 17, 0.8, k["path"])   # the stop: roof, posts, bench, someone waiting
        for px in (73, 87.4):
            c.rect(px, ground - 9 * unit, 0.5, 9 * unit + 0.6, k["path"])
        _bench(c, 76, ground + 0.5, k["path"])
        _person(c, 84, ground + 0.6, k["sun"], k["path"], 5.4 * unit)
        q = 1.4 * unit
        bx, base = 27, ground + (R - ground) * 0.62
        c.rect(bx, base - 8.2 * q, 21 * q, 7 * q, k["sun"], r=1.0)
        for w_ in range(5):
            c.rect(bx + 1 * q + w_ * 3.9 * q, base - 7.2 * q, 3.2 * q, 2.7 * q, "lt1", r=0.25)
        c.rect(bx, base - 3.3 * q, 21 * q, 0.5 * q, k["ink"])
        for w_ in (4.5, 16):
            c.disc(bx + w_ * q, base - 1.1 * q, 1.5 * q, "dk2")
            c.disc(bx + w_ * q, base - 1.1 * q, 0.6 * q, "lt1")
        c.poly([(bx + 21 * q, base - 3 * q), (bx + 21 * q + 13, base - 0.6), (bx + 21 * q, base - 0.6)],
               (k["path"], None, None, 35))                # headlight
    elif kind == "cars":
        for tx in (2, 14, 27, 69, 82, 92):
            _tower(c, tx, ground, 9, R * rng.uniform(0.16, 0.36), rng.choice(k["face"]), k["path"])
        c.rect(0, ground + (R - ground) * 0.18, 100, (R - ground) * 0.82, k["ink"])
        for q in range(9):
            c.rect(3 + q * 11.5, ground + (R - ground) * 0.72, 5, 0.5, "lt1")
        base, size = ground + (R - ground) * 0.5, 27 * unit
        _car(c, 50 - size - 0.6, base, size, k["sun"], "lt1", "dk2", crashed=True)
        body = next((q for q in k["face"] + [k["near"], k["path"]] if S._dist(S.palette[q], S.palette[k["ink"]]) > 90
                     and q != k["sun"]), "lt1")
        c.rect(51, base - 7 * unit, 3, 5 * unit, body)
        _car(c, 51.6, base, size * 0.96, body, "lt1" if body != "lt1" else "dk2", "dk2")
        for a in (-0.9, -0.35, 0.35, 0.9):                 # the bump
            cx, cy = 50.4, base - 9.5 * unit
            c.poly([(cx + 1.6 * math.sin(a) - 0.25, cy - 1.6 * math.cos(a)), (cx + 5.4 * unit * math.sin(a), cy - 5.4 * unit * math.cos(a)),
                    (cx + 1.6 * math.sin(a) + 0.35, cy - 1.6 * math.cos(a))], k["path"])
    elif kind == "market":
        for tx in (1, 12, 80, 90):
            _tower(c, tx, ground, 9, R * rng.uniform(0.26, 0.46), k["back"], k["near"])
        body = next((q for q in ("lt1", "dk1") if S._dist(S.palette[q], S.palette[on if isinstance(on, str) else "lt1"]) > 90), "lt1")
        dark = "dk1" if body == "lt1" else "lt1"
        fruit = [q for q in ("accent1", "accent2", "accent3", "accent6", "accent4") if S._dist(S.palette[q], S.palette[dark]) > 90
                 and S._dist(S.palette[q], S.palette[on if isinstance(on, str) else "lt1"]) > 90][:3] or [k["sun"]]
        tall = R > 60                                       # a tall frame: two large stalls instead of three small ones
        if tall:
            unit *= 1.75
        for i, tx in enumerate((15, 53) if tall else (22, 42, 62)):
            tw, top = 32 if tall else 17, ground - 15.5 * unit
            for px in (tx + 1, tx + tw - 1.6):
                c.rect(px, top, 0.6, ground - top, k["ink"])
            c.rect(tx + 0.5, ground - 5.4 * unit, tw - 1, 5.4 * unit, dark)          # the counter
            for q in range(5):                                                      # heaped produce
                for lv in range(2 - (q in (0, 4))):
                    c.disc(tx + tw * (0.176 + q * 0.162), ground - (6.5 + lv * 1.8) * unit, 1.3 * unit, fruit[(q + i) % len(fruit)] if lv == 0
                           else fruit[i % len(fruit)])
            c.rect(tx + 2.4, ground - 4.2 * unit, tw - 4.8, 2.6 * unit, k["sun"] if i == 1 else body)
            for q in range(6):                                                      # striped awning with a scalloped edge
                f = k["sun"] if q % 2 == 0 else body
                sw = tw / 6
                x0 = tx + q * sw
                c.poly([(tx + 1.5 + q * (tw - 3) / 6, top - 3.2 * unit), (tx + 1.5 + (q + 1) * (tw - 3) / 6, top - 3.2 * unit),
                        (x0 + sw, top + 0.6), (x0, top + 0.6)], f)
                c.disc(x0 + sw / 2, top + 0.6, sw / 2, f)
        for tx in ((11, 50, 90) if tall else (19, 40.4, 82)):
            _person(c, tx, ground + (0.2 if k["near"] == k["ink"] else 2.0), k["path"], k["ink"], 6.0 * unit)
    elif kind == "hospital":
        bh = 19 * unit
        win = lambda f: "lt1" if _lum(S, f) < 140 else "dk1"
        c.rect(28, ground - bh, 24, bh, k["face"][0])
        c.rect(52, ground - bh * 0.62, 26, bh * 0.62, k["back"])
        for r_ in range(3):
            for q in range(5):
                if not (q in (1, 2, 3) and r_ == 0):
                    c.rect(30.2 + q * 4.2, ground - bh + 2 * unit + r_ * 4.8 * unit, 2.6, 2.4 * unit, win(k["face"][0]))
        for r_ in range(2):
            for q in range(5):
                c.rect(54.5 + q * 4.6, ground - bh * 0.62 + 2 * unit + r_ * 4.6 * unit, 2.8, 2.2 * unit, win(k["back"]))
        cx, cy = 40, ground - bh + 3.4 * unit
        c.rect(cx - 0.9 * unit, cy - 2.6 * unit, 1.8 * unit, 5.2 * unit, k["sun"])
        c.rect(cx - 2.6 * unit, cy - 0.9 * unit, 5.2 * unit, 1.8 * unit, k["sun"])
        c.rect(37, ground - 4.2 * unit, 6, 4.2 * unit, k["sun"])
        for tx in (7, 18, 84, 94):
            _tree(c, tx, ground + 0.5, rng.uniform(10, 15) * unit, crown(), k["ink"])
        for tx in (13, 24, 81):
            _person(c, tx, ground + (0.2 if k["near"] == k["ink"] else 2.4), k["path"], k["ink"] if k["face"][0] != k["ink"] else k["sun"], 5.4 * unit)
    elif kind == "park":
        pts = [(38 + 12 * math.sin(t / 10 * 2.4) + t * 1.4, ground + (R - ground) * t / 10) for t in range(11)]
        c.poly([(a - 0.6 - t * 0.55, b) for t, (a, b) in enumerate(pts)]
               + [(a + 0.6 + t * 0.55, b) for t, (a, b) in reversed(list(enumerate(pts)))], k["path"])
        for tx in (6, 15, 27, 60, 73, 85, 94):
            _tree(c, tx + rng.uniform(-2, 2), ground + rng.uniform(0.3, 2), rng.uniform(11, 19) * unit, crown(), k["ink"],
                  pine=rng.random() < 0.3)
        _bench(c, 49, ground + 1.2, k["ink"])
        _person(c, 44, ground + 1.6, k["sun"], k["ink"], 5.6 * unit)
    elif kind == "city":
        for tx in (12, 34, 58, 80):
            _tower(c, tx, ground, 9, R * rng.uniform(0.32, 0.6), rng.choice(k["face"]), k["path"])
        for tx in (7, 28, 50, 74, 95):
            _tree(c, tx, ground + 0.4, rng.uniform(6, 9) * unit, crown(), k["ink"])
    elif kind == "farm":
        for q in range(9):
            c.poly([(50 + (q - 4) * 2.2 - 0.45, ground), (50 + (q - 4) * 2.2 + 0.45, ground), (50 + (q - 4) * 15 + 2.3, R),
                    (50 + (q - 4) * 15 - 2.3, R)], k["path"] if q % 2 else k["back"])
        _house(c, 66, ground + 0.5, 13 * unit, k["sun"], k["ink"], k["path"])
        for tx in (10, 19, 30, 90):
            _tree(c, tx, ground + 0.6, rng.uniform(9, 14) * unit, crown(), k["ink"])
    elif kind == "industry":
        base = ground
        unit *= 1.8 if R > 60 else 1
        for q in range(4):
            x0 = 30 + q * 9
            c.poly([(x0, base), (x0, base - 12 * unit), (x0 + 9, base - 7.5 * unit), (x0 + 9, base)], k["face"][0])
            c.rect(x0 + 2, base - 5 * unit, 5, 2.4 * unit, k["path"])
        for q, hh in enumerate((24, 19)):
            c.rect(72 + q * 7, base - hh * unit, 4, hh * unit, k["ink"])
            c.rect(72 + q * 7, base - (hh - 2) * unit, 4, 1.6, k["sun"])
        c.rect(12, base - 9 * unit, 17, 9 * unit, k["back"])    # the loading hall with a truck at its door
        c.rect(15, base - 6.4 * unit, 11, 6.4 * unit, k["path"] if k["path"] != k["back"] else k["ink"])
        for q in range(1, 5):
            c.rect(15, base - 6.4 * unit + q * 1.2 * unit, 11, 0.22, k["back"])
        for tx in (68, 90):
            _figure(c, tx, base + (R - base) * 0.45, 7.5 * unit, k["sun"], "lt1" if _lum(S, k["near"]) < 110 else "dk1")
    elif kind == "rooftop":                                 # a flat-roofed shopping building carrying the panels
        bh, x0, bw = 13 * unit, 16, 68
        body = k["face"][0]
        glass = "lt1" if _lum(S, body) < 140 else "dk1"
        for tx in (0, 9, 82, 91):
            _tower(c, tx, ground, 8, R * rng.uniform(0.24, 0.42), k["back"], k["near"])
        c.rect(x0, ground - bh, bw, bh, body)
        c.rect(x0 - 1, ground - bh - 1.1, bw + 2, 1.3, k["line"])
        n, pw = 6, 9.0
        roof = ground - bh - 1.1
        panel = next((q for q in ("dk2", "dk1", "accent1", "accent4") if S._dist(S.palette[q], S.palette[on if isinstance(on, str) else "lt1"]) > 60), "dk1")
        for q in range(n):                                  # tilted panels on their stands
            px = x0 + 3 + q * (bw - 4) / n
            rise = 5.2 * unit
            c.poly([(px, roof - 0.9), (px + pw - 1.6, roof - rise - 0.9), (px + pw - 0.6, roof - rise), (px + 1, roof)], panel)
            for g in (1, 2):
                a, b = px + g * (pw - 1.6) / 3, roof - 0.9 - g * rise / 3
                c.poly([(a, b), (a + 0.3, b - 0.2), (a + 1.3, b + 0.7), (a + 1, b + 0.9)], k["path"] if k["path"] != panel else "lt1")
            c.rect(px + pw - 1.9, roof - rise + 0.6, 0.35, rise - 0.6, k["line"])
        for q in range(5):                                  # shop windows under awnings, the entrance in the middle
            sx_, sw = x0 + 3 + q * 12.8, 10.6
            if q == 2:
                c.rect(sx_ + 1.4, ground - 9.4 * unit, sw - 2.8, 9.4 * unit, k["sun"])
                c.rect(sx_ + 2.4, ground - 7.6 * unit, (sw - 5.2) / 2, 7.6 * unit, glass)
                c.rect(sx_ + 2.8 + (sw - 5.2) / 2, ground - 7.6 * unit, (sw - 5.2) / 2, 7.6 * unit, glass)
                continue
            c.rect(sx_, ground - 6.6 * unit, sw, 5.6 * unit, glass)
            for g in range(6):
                c.rect(sx_ + g * sw / 6, ground - 8.4 * unit, sw / 6, 2.2 * unit, k["sun"] if g % 2 == 0 else k["path"])
        coat = k["sun"] if glass == k["path"] else k["path"]
        for tx in (12, 24, 41, 60, 87):
            _person(c, tx, ground + (0.2 if k["near"] == k["ink"] else 1.8), coat, k["ink"], 5.4 * unit)
    elif kind == "energy":
        for tx, hh in ((14, 1.0), (33, 0.76), (86, 0.9)):
            _turbine(c, tx, ground + 0.5, hh * ground * 0.62, k["line"], turn=rng.uniform(0, 2))
        for q in range(3):
            x0 = 47 + q * 11
            c.poly([(x0 + 2, ground - 4.5), (x0 + 10.5, ground - 4.5), (x0 + 8.5, ground + 1.5), (x0, ground + 1.5)], k["ink"])
            for g in (1, 2):
                c.poly([(x0 + 2 - 2 * g / 3, ground - 4.5 + 2 * g), (x0 + 10.5 - 2 * g / 3, ground - 4.5 + 2 * g),
                        (x0 + 10.4 - 2 * g / 3, ground - 4.3 + 2 * g), (x0 + 1.9 - 2 * g / 3, ground - 4.3 + 2 * g)], k["path"])
    elif kind == "playground":
        sun = k["sun"]
        back_ = sky if isinstance(sky, str) else "lt1"
        ink = "lt1" if S.contrast("lt1", back_) > S.contrast("dk1", back_) else "dk1"      # frames stand against the sky
        apart = lambda *no: next((c_ for c_ in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "lt1", "dk2", "dk1")
                                  if all(S._dist(S.palette[c_], S.palette[n_]) > 85 for n_ in no)), ink)
        path = apart(back_, sun, ink)                                             # the slide and the seats
        bw, bh = 25, 12 * unit
        c.rect(4, ground - bh, bw, bh, k["face"][0])                              # the school behind
        win = "lt1" if _lum(S, k["face"][0]) < 140 else "dk1"
        for q in range(4):
            for row in (0.78, 0.4):
                c.rect(6.4 + q * 5.8, ground - bh * row, 3.4, bh * 0.24, win)
        c.rect(3, ground - bh - 0.9 * unit, bw + 2, 1.0 * unit, ink)
        for tx in (34, 91):
            _tree(c, tx, ground + 0.6, rng.uniform(14, 18) * unit, crown(), ink)
        g = ground + 0.4
        t_, a_ = 13 * unit, 0.55 * unit                                           # swings: an A-frame with two seats
        x0, x1 = 38, 58
        for x in (x0, x1):
            c.poly([(x - 0.35, g - t_), (x + 0.35, g - t_), (x + 2.6, g), (x + 1.8, g)], ink)
            c.poly([(x - 0.35, g - t_), (x + 0.35, g - t_), (x - 1.8, g), (x - 2.6, g)], ink)
        c.rect(x0 - 0.4, g - t_ - 0.4, x1 - x0 + 0.8, 0.8, ink)
        for x, lean, shirt in ((42.5, 2.0, sun), (52, -1.4, path)):
            for q in (0, 2.6):
                c.poly([(x + q, g - t_), (x + q + 0.3, g - t_), (x + q + lean + 0.3, g - 3.6 * unit), (x + q + lean, g - 3.6 * unit)], ink)
            c.rect(x + lean - 0.4, g - 3.7 * unit, 3.7, 0.6 * unit, path)
            c.poly([(x + lean + 0.5, g - 3.7 * unit), (x + lean + 0.8, g - 7 * unit), (x + lean + 2.4, g - 7 * unit), (x + lean + 2.6, g - 3.7 * unit)], shirt)
            c.disc(x + lean + 1.6, g - 7.9 * unit, 1.0 * unit, ink)
            c.poly([(x + lean + 0.5, g - 3.9 * unit), (x + lean + 2.6, g - 3.9 * unit), (x + lean + 2.6 + lean * 0.5, g - 1.4 * unit), (x + lean + 1.7 + lean * 0.5, g - 1.4 * unit)], ink)
        sx_ = 67                                                                  # the slide tower
        c.rect(sx_, g - 14.5 * unit, 0.7, 14.5 * unit, ink), c.rect(sx_ + 6, g - 14.5 * unit, 0.7, 14.5 * unit, ink)
        c.poly([(sx_ - 1.2, g - 14 * unit), (sx_ + 3.35, g - 18.5 * unit), (sx_ + 7.9, g - 14 * unit)], sun)
        c.rect(sx_, g - 9 * unit, 6.7, 0.9 * unit, ink)
        for q in range(1, 4):
            c.rect(sx_ + 0.3, g - q * 2.2 * unit, 6.2, 0.45 * unit, ink)
        c.poly([(sx_ + 6.7, g - 9 * unit), (sx_ + 8, g - 9.2 * unit), (sx_ + 16.5, g - 1.9 * unit), (sx_ + 20, g - 1.6 * unit), (sx_ + 20, g - 0.5 * unit), (sx_ + 15.8, g - 0.6 * unit), (sx_ + 6.7, g - 7.2 * unit)], path)
        _person(c, sx_ + 3.4, g - 9 * unit, path, ink, 4.6 * unit)
        for x, z in ((62.5, 7), (33.6, 9.5), (30.6, 6.4)):
            _person(c, x, ground + 0.3, path if z > 8 else sun, ink, z * unit)
    elif kind == "campus":
        bw, bh = 40, 11 * unit
        c.rect(30, ground - bh, bw, bh, k["face"][0])
        win = "lt1" if _lum(S, k["face"][0]) < 140 else "dk1"
        roof = k["ink"] if k["face"][0] != k["ink"] else k["back"]
        c.poly([(42, ground - bh), (50, ground - bh - 5 * unit), (58, ground - bh)], roof)
        for q in range(6):
            if q not in (2, 3):
                c.rect(33 + q * 6, ground - bh * 0.72, 3.4, bh * 0.38, win)
        c.rect(47, ground - bh * 0.62, 6, bh * 0.62, k["sun"])
        c.rect(49.75, ground - bh - 10 * unit, 0.4, 5.4 * unit, k["ink"])      # the flag
        c.rect(50.15, ground - bh - 10 * unit, 4.4, 2.4 * unit, k["sun"])
        for tx in (8, 18, 80, 91):
            _tree(c, tx, ground + 0.6, rng.uniform(11, 16) * unit, crown(), k["ink"])
        for tx in (24, 27.5, 74):
            _person(c, tx, ground + 0.4, k["path"], k["ink"], 5.4 * unit)
    elif kind == "road":
        for tx in (4, 20, 76, 90):
            _tower(c, tx, ground, 9, R * rng.uniform(0.28, 0.5), rng.choice(k["face"]), k["path"])
        for tx in (34, 70):
            _tree(c, tx, ground + 0.3, 10 * unit, crown(), k["ink"])
        c.rect(0, ground + (R - ground) * 0.25, 100, (R - ground) * 0.55, k["ink"])
        for q in range(9):
            c.rect(3 + q * 11.5, ground + (R - ground) * 0.5, 5, 0.45, "lt1" if _lum(S, k["ink"]) < 128 else "dk1")
        tall = R > 60
        q, base = unit * (1.9 if tall else 1.25), ground + (R - ground) * 0.6
        ink2 = "dk2" if k["ink"] != "dk2" else "dk1"
        c.rect(12, base - 11 * q, 21 * q, 9.4 * q, k["sun"], r=0.6)                        # a delivery truck
        c.rect(12, base - 4 * q, 21 * q, 1.1 * q, "lt1")
        c.poly([(12 + 21.8 * q, base - 8.4 * q), (12 + 26.4 * q, base - 8.4 * q), (12 + 29 * q, base - 5 * q), (12 + 29 * q, base - 1.6 * q), (12 + 21.8 * q, base - 1.6 * q)], "lt1")
        c.poly([(12 + 24 * q, base - 7.4 * q), (12 + 26 * q, base - 7.4 * q), (12 + 27.8 * q, base - 5 * q), (12 + 24 * q, base - 5 * q)], ink2)
        for w_ in (5, 15.5, 25.6):
            c.disc(12 + w_ * q, base - 1.5 * q, 1.7 * q, ink2), c.disc(12 + w_ * q, base - 1.5 * q, 0.7 * q, "lt1")
        if not tall:                                        # and a bus on the way past
            body = next((z for z in ("accent1", "accent2", "accent3", "lt2") if z != k["sun"] and S._dist(S.palette[z], S.palette[k["ink"]]) > 90
                         and S._dist(S.palette[z], S.palette[on if isinstance(on, str) else "lt1"]) > 70), "lt1")
            c.rect(63, base - 10.4 * q, 26 * q, 9 * q, body, r=0.9)
            for w_ in range(5):
                c.rect(64.2 + w_ * 4.9 * q, base - 9 * q, 4.2 * q, 3.4 * q, "lt1" if body != "lt1" else ink2, r=0.3)
            for w_ in (5.5, 20.5):
                c.disc(63 + w_ * q, base - 1.5 * q, 1.7 * q, ink2), c.disc(63 + w_ * q, base - 1.5 * q, 0.7 * q, "lt1")
    elif kind == "cycle":                                   # riders on a wide lane, bikes waiting in their docks
        for tx in (3, 17, 79, 92):
            _tower(c, tx, ground, 8.5, R * rng.uniform(0.26, 0.46), rng.choice(k["face"]), k["path"])
        for tx in (30, 47, 70):
            _tree(c, tx, ground + 0.4, rng.uniform(11, 15) * unit, crown(), k["ink"])
        c.rect(0, ground, 100, R - ground, k["ink"])
        mark, far = "lt1" if _lum(S, k["ink"]) < 128 else "dk1", lambda f, g: S._dist(S.palette[f], S.palette[g]) if f in S.palette and g in S.palette else 200
        for t in range(9):
            c.rect(3 + t * 11.5, R - (R - ground) * 0.16, 6, 0.5, mark)
        base, q = ground + (R - ground) * 0.72, unit * (1.7 if R > 60 else 1.25)
        coats = [z for z in ("accent2", "accent6", "accent1", "lt2", "accent3", "lt1") if far(z, k["ink"]) > 90 and far(z, sky) > 80] or ["lt1"]
        skins = [z for z in ("accent3", "lt2", "accent5", "lt1") if far(z, sky) > 60 and z not in k["face"]] * 2 or ["lt1"] * 2
        for i, (bx, size) in enumerate(((22, 1.0), (52, 1.12)) if R <= 60 else ((44, 1.0),)):
            _rider(c, bx, base, q * size, mark, coats[i % len(coats)], coats[(i + 1) % len(coats)], skins[i])
        for t in range(3 if R <= 60 else 0):                 # the docking station
            c.rect(75 + t * 7.5, base - 5 * q * 0.8, 1.3, 5 * q * 0.8, coats[0], r=0.3)
            _bike(c, 77.5 + t * 7.5, base, q * 0.72, mark, coats[(t + 1) % len(coats)])
    elif kind == "ambulance":                               # on its way past the last farmhouse
        tall = R > 60
        q = unit * (2.0 if tall else 1.35)
        for tx in ((8, 92) if tall else (5, 14, 71, 94)):
            _tree(c, tx, ground + 0.5, rng.uniform(11, 16) * unit, crown(), k["ink"])
        _house(c, 74 if tall else 78, ground + 0.5, 11 * unit, k["face"][0], k["ink"], k["path"])
        c.rect(0, ground + (R - ground) * 0.22, 100, (R - ground) * 0.78, k["ink"])
        mark = "lt1" if _lum(S, k["ink"]) < 128 else "dk1"
        for t in range(9):
            c.rect(3 + t * 11.5, ground + (R - ground) * 0.8, 6, 0.55, mark)
        x0, base = (14 if tall else 22), ground + (R - ground) * 0.6
        body, trim, glass = "lt1" if k["ink"] != "lt1" else "dk1", k["sun"], "dk2"
        c.rect(x0, base - 13 * q, 20 * q, 11.2 * q, body, r=0.7)                         # the box body and the cab
        c.poly([(x0 + 19.5 * q, base - 10.4 * q), (x0 + 25 * q, base - 10.4 * q), (x0 + 28.6 * q, base - 6.2 * q), (x0 + 32 * q, base - 5.4 * q),
                (x0 + 32 * q, base - 1.8 * q), (x0 + 19.5 * q, base - 1.8 * q)], body)
        c.poly([(x0 + 22 * q, base - 9.4 * q), (x0 + 24.6 * q, base - 9.4 * q), (x0 + 27.4 * q, base - 6 * q), (x0 + 22 * q, base - 6 * q)], glass)
        c.rect(x0, base - 4.6 * q, 32 * q, 1.3 * q, trim)
        for a, b in ((1.1, 3.6), (3.6, 1.1)):                                            # the cross
            c.rect(x0 + 10 * q - a * q, base - 9 * q - b * q, 2 * a * q, 2 * b * q, trim)
        c.rect(x0 + 15.2 * q, base - 14.6 * q, 3.4 * q, 1.7 * q, trim, r=0.4)            # the light, flashing
        for a in (-0.95, -0.32, 0.32, 0.95):
            cx, cy = x0 + 16.9 * q, base - 14.4 * q
            c.poly([(cx + 2.7 * q * math.sin(a) - 0.2, cy - 2.7 * q * math.cos(a)), (cx + 5 * q * math.sin(a), cy - 5 * q * math.cos(a)),
                    (cx + 2.7 * q * math.sin(a) + 0.3, cy - 2.7 * q * math.cos(a))], k["line"])
        for t in (5.5, 26):
            c.disc(x0 + t * q, base - 1.8 * q, 2.3 * q, glass), c.disc(x0 + t * q, base - 1.8 * q, 1 * q, mark)
        for t, ln in ((11.5, 7), (8.4, 11), (5.6, 5)):                                   # speed
            c.rect(x0 - (2 + ln) * q * 0.8, base - t * q, ln * q * 0.8, 0.5 * q, k["line"])
    elif kind == "museum":                                  # a classical front with banners, steps and visitors
        tall = R > 60
        c.rect(0, ground, 100, R - ground, k["near"])
        bw = 84 if tall else 58
        x0, bh_ = 50 - bw / 2, min(ground * 0.74, bw * 0.5)
        st = bh_ * 0.05
        wall = next((q for q in ("lt1", "lt2", k["back"]) if S._dist(S.palette[q], S.palette[sky]) > 80), "lt1")
        dark = next(q for q in ("dk1", "dk2", "accent1") if S._dist(S.palette[q], S.palette[wall]) > 150)
        glow = k["sun"] if night else dark
        top, base = ground - bh_, ground - 3 * st
        for tx in ((3, 97) if tall else (6, 14, 86, 94)):
            _tree(c, tx, ground + 0.5, rng.uniform(12, 17) * unit, crown(), k["ink"])
        for q in range(3):
            c.rect(x0 - (1 + q) * 1.5, base + q * st, bw + (1 + q) * 3, st * 0.86, wall)
        roof, beam = bh_ * 0.24, bh_ * 0.1
        c.poly([(x0 - 1.5, top + roof), (50, top), (x0 + bw + 1.5, top + roof)], wall)
        c.poly([(x0 + bw * 0.2, top + roof * 0.86), (50, top + roof * 0.3), (x0 + bw * 0.8, top + roof * 0.86)], dark if not night else ("dk1", None, None, 45))
        c.rect(x0 - 1, top + roof + 0.3, bw + 2, beam, wall)
        hall = top + roof + beam + 0.3
        c.rect(x0, hall, bw, base - hall, glow)
        n = 6
        pitch = bw / n
        for q in range(n + 1):                              # columns
            px = x0 + q * pitch
            cw = pitch * 0.24
            px = min(max(px - cw / 2, x0), x0 + bw - cw)
            c.rect(px, hall, cw, base - hall, wall)
            c.rect(px - cw * 0.2, hall, cw * 1.4, st * 0.6, wall), c.rect(px - cw * 0.2, base - st * 0.6, cw * 1.4, st * 0.6, wall)
        flags = [q for q in ("accent2", "accent1", "accent6", "accent3", "accent4") if S._dist(S.palette[q], S.palette[glow if isinstance(glow, str) else "dk1"]) > 90
                 and S._dist(S.palette[q], S.palette[wall]) > 60] or [dark]
        for q in (1, 4):                                    # exhibition banners
            c.rect(x0 + q * pitch + pitch * 0.24, hall, pitch * 0.52, (base - hall) * 0.72, flags[(q // 3) % len(flags)])
            c.disc(x0 + (q + 0.5) * pitch, hall + (base - hall) * 0.26, pitch * 0.13, wall)
        for q in (2, 3):                                    # the open doors
            c.rect(x0 + q * pitch + pitch * 0.24, base - (base - hall) * 0.6, pitch * 0.52, (base - hall) * 0.6, dark if night else k["sun"])
        shirts = [q for q in (k["sun"], "accent2", "accent1", "accent3", "lt1") if S._dist(S.palette[q], S.palette[k["near"]]) > 80] or ["lt1"]
        skin = "lt1" if _lum(S, k["near"]) < 128 else "dk1"
        sz = (R - ground) * 0.84
        for i, tx in enumerate((16, 31, 40, 63, 84) if tall else (12, 29, 33, 58, 71, 75, 90)):
            _figure(c, tx, R - (R - ground) * (0.06 + 0.05 * (i % 2)), sz, shirts[i % len(shirts)], skin)
    elif kind == "exam":                                    # an exam hall: a clock on the wall, rows of desks with laptops
        tall = R > 60
        wall = sky if isinstance(sky, str) else "lt1"
        far = lambda q, *o: all(S._dist(S.palette[q], S.palette[z]) > 85 for z in o)
        c.rect(0, ground, 100, R - ground, k["near"])
        n = 3 if tall else 6
        for q in range(n):                                  # tall windows behind
            ww = 100 / n
            c.rect(q * ww + ww * 0.16, R * (0.26 if tall else 0.05), ww * 0.68, ground * (0.44 if tall else 0.62), k["back"])
            c.rect(q * ww + ww * 0.48, R * (0.26 if tall else 0.05), ww * 0.04, ground * (0.44 if tall else 0.62), wall)
        cr = min(8.5, R * 0.16)
        cy0 = R * 0.13 if tall else cr * 1.15
        face = "lt1" if far("lt1", wall) or far("lt1", k["back"]) else "dk1"
        c.disc(50, cy0, cr, k["sun"])
        c.disc(50, cy0, cr * 0.8, face)
        hand = "dk1" if face == "lt1" else "lt1"
        c.rect(50 - cr * 0.05, cy0 - cr * 0.62, cr * 0.1, cr * 0.66, hand)
        c.rect(50, cy0 - cr * 0.05, cr * 0.45, cr * 0.1, hand)
        shirts = [q for q in ("accent2", "accent6", "accent3", "accent1", "lt1") if far(q, wall, k["back"])] or [k["sun"]]
        skin = "dk1" if _lum(S, wall) > 90 and _lum(S, k["back"]) > 60 else "lt1"
        top_f = next((q for q in ("lt1", "dk1", k["sun"]) if far(q, wall, k["near"])), "lt1")
        lid = next((q for q in ("dk2", "dk1", "lt1") if far(q, wall, k["back"]) and q != top_f), k["sun"])
        cols = 2 if tall else 4
        rows = ((0.0, 0.74), (0.62, 1.0)) if not tall else ((0.0, 0.7), (0.6, 1.0))
        cell = 100 / cols
        for r_, (down, z) in enumerate(rows):               # the back row is smaller, the front row stands lower
            v = cell * 0.036 * z
            base = ground + (R - ground) * (0.18 + 0.72 * down)
            for q in range(cols + (0 if r_ else 1)):
                cx = cell * (q + (0.5 if r_ else 0.0))
                shirt = shirts[(q + r_) % len(shirts)]
                dy = base - 5.4 * v
                c.disc(cx, dy - 6.3 * v, 1.7 * v, skin)
                c.poly([(cx - 3.1 * v, dy), (cx - 2.6 * v, dy - 3.7 * v), (cx - 1.4 * v, dy - 4.6 * v), (cx + 1.4 * v, dy - 4.6 * v),
                        (cx + 2.6 * v, dy - 3.7 * v), (cx + 3.1 * v, dy)], shirt)
                c.rect(cx - 2.7 * v, dy - 3.3 * v, 5.4 * v, 3.3 * v, lid, r=0.25)          # the laptop's lid, seen from behind
                c.disc(cx, dy - 1.7 * v, 0.42 * v, top_f if top_f != lid else k["sun"])
                c.rect(cx - 8.4 * v, dy, 16.8 * v, 0.95 * v, top_f)
                for m in (-7.6, 6.8):
                    c.rect(cx + m * v, dy + 0.95 * v, 0.8 * v, 4.5 * v, top_f)
    elif kind == "supermarket":                             # one long shelf of produce and boxes, a full trolley in front
        tall = R > 60
        far = lambda q, o: S._dist(S.palette[q], S.palette[o]) > 85
        wall = sky if isinstance(sky, str) else "lt1"
        frame = "dk1" if far("dk1", wall) else "lt1"
        back = next((q for q in (k["back"], "lt1", "dk2") if far(q, frame)), "lt1")
        goods = [q for q in ("accent2", "accent6", "accent3", "accent1", "accent4", "lt1", "dk2") if far(q, back) and q != frame] or [k["sun"]]
        c.rect(0, ground, 100, R - ground, k["near"])
        n = 2 if tall else 4
        rows = 5 if tall else 4
        top, bw = R * (0.24 if tall else 0.07), 96 / n
        rh_ = (ground - top) / rows
        for q in range(n):
            x0 = 2 + q * bw
            c.rect(x0, top, bw - 1.2, ground - top, back)
            c.rect(x0, top - rh_ * 0.26, bw - 1.2, rh_ * 0.32, frame)
            for r_ in range(rows):
                yb = top + (r_ + 1) * rh_
                c.rect(x0, yb - rh_ * 0.09, bw - 1.2, rh_ * 0.09, frame)
                fruit, col = (r_ + q) % 2 == 1, goods[(r_ * 2 + q) % len(goods)]
                bx, end = x0 + 1.0, x0 + bw - 2.0
                gap = 0.86 if rng.random() < 0.75 else 0.5   # some shelves are picked half empty
                if fruit:
                    d_ = rh_ * 0.36
                    while bx + d_ < x0 + (bw - 1.2) * gap:
                        c.disc(bx + d_ / 2, yb - rh_ * 0.09 - d_ / 2, d_ / 2, col)
                        if bx + d_ * 1.6 < x0 + (bw - 1.2) * gap:
                            c.disc(bx + d_, yb - rh_ * 0.09 - d_ * 1.28, d_ / 2, col)
                        bx += d_ * 1.04
                else:
                    while bx < end - rh_ * 0.4:
                        ww = rh_ * rng.uniform(0.3, 0.48)
                        hh = rh_ * rng.uniform(0.5, 0.74)
                        c.rect(bx, yb - rh_ * 0.09 - hh, ww, hh, col)
                        c.rect(bx, yb - rh_ * 0.09 - hh * 0.66, ww, hh * 0.28, frame if far(frame, col) else back)
                        bx += ww + rh_ * 0.1
        v = (1.25 if tall else 1.0) * min(1.5, (R - top) / 26)      # the trolley
        cx, base = (30 if tall else 58), R - (R - ground) * 0.12
        metal = "lt1" if _lum(S, back) < 128 or far("lt1", back) else frame
        basket = [(cx, base - 10 * v), (cx + 19 * v, base - 10 * v), (cx + 16.4 * v, base - 3.4 * v), (cx + 2.4 * v, base - 3.4 * v)]
        for q, (gx, gr) in enumerate(((4, 2.3), (8, 2.8), (12, 2.4), (15.4, 1.9))):
            c.disc(cx + gx * v, base - 10.4 * v, gr * v, goods[q % len(goods)] if goods[q % len(goods)] != frame else k["sun"])
        c.poly(basket, k["sun"])
        for q in (5, 9.5, 14):
            c.rect(cx + q * v, base - 9.2 * v, 0.5 * v, 5 * v, frame)
        c.poly([(cx, base - 10 * v), (cx - 3.4 * v, base - 12 * v), (cx - 3.4 * v, base - 12.8 * v), (cx + 0.6 * v, base - 10.8 * v)], frame)
        c.poly([(cx + 2.4 * v, base - 3.4 * v), (cx + 3.2 * v, base - 1.6 * v), (cx + 16.4 * v, base - 1.6 * v), (cx + 16.4 * v, base - 2.2 * v), (cx + 3.8 * v, base - 2.2 * v)], frame)
        for q in (4.4, 15.2):
            c.disc(cx + q * v, base - 0.9 * v, 0.95 * v, frame)
    elif kind == "ebus":                                    # a depot: the bus on its charger
        tall = R > 60
        far = lambda q, o: S._dist(S.palette[q], S.palette[o]) > 85
        wall = sky if isinstance(sky, str) else "lt1"
        q = (1.9 if tall else 2.0) * min(1.2, R / 34)
        for tx in ((2, 72) if tall else (2, 14, 27, 66, 79, 90)):
            _tower(c, tx, ground, 9 if not tall else 24, R * rng.uniform(0.24, 0.44), k["back"], k["near"])
        c.rect(0, ground, 100, R - ground, k["near"])
        body = next((z for z in ("lt1", "dk1") if far(z, wall) and far(z, k["back"])), k["sun"])
        glass = "dk1" if body != "dk1" else "lt1"
        base = ground + (R - ground) * 0.5
        L_ = 28 * q if not tall else 34 * q
        L_ = min(L_, 62 if not tall else 66)
        q = L_ / 28
        bx = 28 if not tall else 30
        c.rect(bx, base - 11.6 * q, L_, 10.2 * q, body, r=1.2)
        c.rect(bx + 4 * q, base - 12.7 * q, 15 * q, 1.3 * q, k["sun"], r=0.4)               # the battery pack on the roof
        c.rect(bx, base - 4.2 * q, L_, 1.0 * q, k["sun"])
        for w_ in range(4):
            c.rect(bx + 1.2 * q + w_ * 4.9 * q, base - 10.2 * q, 4.2 * q, 4.2 * q, glass, r=0.3)
        c.rect(bx + 21 * q, base - 10.2 * q, 3.1 * q, 8.4 * q, glass, r=0.3)                # door
        c.rect(bx + 25 * q, base - 10.2 * q, 3.0 * q, 4.8 * q, glass, r=0.3)                # windscreen
        for w_ in (5.2, 18):
            c.disc(bx + w_ * q, base - 1.6 * q, 2.1 * q, "dk2" if far("dk2", body) else "lt2")
            c.disc(bx + w_ * q, base - 1.6 * q, 0.9 * q, body)
        px = bx - 13 * q if not tall else bx - 11 * q                                       # the charger and its cable
        px = max(3, px)
        post = body
        c.rect(px, base - 12 * q, 5.4 * q, 12 * q, post, r=0.7)
        c.rect(px + 0.9 * q, base - 10.8 * q, 3.6 * q, 3.2 * q, k["sun"], r=0.3)
        bolt = [(2.9, 7), (1.5, 4.4), (2.6, 4.4), (2.2, 2.2), (4.0, 5.2), (2.9, 5.2), (3.5, 7)]
        c.poly([(px + a * q, base - b * q) for a, b in bolt], k["sun"])
        pts, x0_, y0_, x1_, y1_ = [], px + 5.2 * q, base - 6.4 * q, bx + 0.4 * q, base - 5.6 * q
        for t in range(13):
            u = t / 12
            pts.append((x0_ + (x1_ - x0_) * u, y0_ + (y1_ - y0_) * u + 4.4 * q * 4 * u * (1 - u) * 0.8))
        wd = 0.38 * q
        c.poly([(a, b - wd) for a, b in pts] + [(a, b + wd) for a, b in reversed(pts)], k["sun"] if far(k["sun"], k["back"]) else body)
        c.rect(bx - 0.5 * q, base - 6.5 * q, 1.5 * q, 1.8 * q, k["sun"], r=0.2)
        _person(c, 95 if not tall else 14, base - (0 if not tall else 0), k["sun"], body, 9 * unit)
    elif kind == "library":                                 # a glass front with the shelves behind it, a big open book above
        tall = R > 60
        x0, bw = (8, 84) if tall else (24, 52)
        bh_ = min(ground * 0.62, bw * 0.62)
        top = ground - bh_
        wall = next((q for q in ("lt1", "dk1", "lt2") if S._dist(S.palette[q], S.palette[sky]) > 120), "lt1")
        room = next((q for q in ("dk2", "dk1", "lt1") if S._dist(S.palette[q], S.palette[wall]) > 150), "dk1")
        for tx in ((3, 97) if tall else (6, 15, 83, 93)):
            _tree(c, tx, ground + 0.5, rng.uniform(12, 17) * unit, crown(), k["ink"])
        c.rect(x0, top, bw, bh_, wall)
        c.rect(x0 - 2, top - bh_ * 0.05, bw + 4, bh_ * 0.09, wall)
        gx, gw, gy, gh = x0 + 2, bw - 4, top + bh_ * 0.12, bh_ * 0.8
        c.rect(gx, gy, gw, gh, room)
        hues = [q for q in (k["sun"], "accent1", "accent2", "accent3", "accent5", "lt1") if S._dist(S.palette[q], S.palette[room]) > 100] or ["lt1"]
        rows = 4 if tall else 3
        sh_ = gh / rows
        door0, door1 = 50 - bw * 0.09, 50 + bw * 0.09
        for q in range(rows):
            yb = gy + (q + 1) * sh_
            c.rect(gx, yb - sh_ * 0.1, gw, sh_ * 0.1, wall)
            bx = gx + 0.8
            while bx < gx + gw - 1.6:
                bw_ = rng.uniform(0.9, 1.7) * (1.5 if tall else 1)
                low = q >= rows - 2 and door0 - 1.4 < bx + bw_ and bx < door1 + 1
                if rng.random() < 0.9 and not low:
                    hh = sh_ * rng.uniform(0.5, 0.78)
                    c.rect(bx, yb - sh_ * 0.1 - hh, bw_ * 0.86, hh, rng.choice(hues))
                bx += bw_
        for q in range(1, 4):                               # window posts
            c.rect(gx + gw * q / 4 - 0.35, gy, 0.7, gh, wall)
        dh = min(gh * 0.62, sh_ * 1.7)
        c.rect(door0 - 1, ground - dh - 0.8, door1 - door0 + 2, dh + 0.8, wall)
        c.rect(door0, ground - dh, door1 - door0, dh, k["sun"])
        c.rect(49.75, ground - dh, 0.5, dh, wall)
        bs, by_ = bw * 0.16, top - bh_ * 0.05               # the open book on the roof
        cover_ = next((q for q in ("accent2", "accent1", "accent3", "dk1", "lt1") if S._dist(S.palette[q], S.palette[sky]) > 110 and q != wall), "dk1")
        for m in (-1, 1):
            c.poly([(50, by_ - bs * 0.1), (50 + m * bs, by_ - bs * 0.3), (50 + m * bs, by_ - bs * 1.0), (50, by_ - bs * 0.78)], cover_)
            c.poly([(50 + m * 0.3, by_ - bs * 0.2), (50 + m * bs * 0.9, by_ - bs * 0.4), (50 + m * bs * 0.9, by_ - bs * 1.06), (50 + m * 0.3, by_ - bs * 0.86)], wall)
            for q in range(3):
                yy = by_ - bs * (0.42 + 0.16 * q)
                c.poly([(50 + m * bs * 0.14, yy), (50 + m * bs * 0.76, yy - bs * 0.13), (50 + m * bs * 0.76, yy - bs * 0.17), (50 + m * bs * 0.14, yy - bs * 0.04)], cover_)
        shirts = [q for q in (k["sun"], "accent2", "accent1", "accent3", "lt1") if S._dist(S.palette[q], S.palette[k["near"]]) > 80] or ["lt1"]
        skin = "lt1" if _lum(S, k["near"]) < 128 else "dk1"
        c.rect(0, ground, 100, R - ground, k["near"])
        for i, tx in enumerate((14, 34, 66, 86) if tall else (12, 30, 34, 62, 78, 90)):
            _figure(c, tx, R - (R - ground) * (0.06 + 0.05 * (i % 2)), (R - ground) * 0.84, shirts[i % len(shirts)], skin)
    elif kind == "pipes":                                   # a street, the ground cut open, a main that leaks
        tall = R > 60
        street = R * (0.46 if tall else 0.4)
        far = lambda a, b: S._dist(S.palette[a], S.palette[b])
        for tx, tw in (((4, 20), (30, 22), (74, 22)) if tall else ((3, 9), (15, 9), (28, 9), (73, 9), (86, 9))):
            _house(c, tx, street + 0.3, tw * 0.8, rng.choice(k["face"]), k["ink"], k["path"])
        for tx in ((25, 97) if tall else (13, 25.5, 40, 70, 97.5)):
            _tree(c, tx, street + 0.3, (22 if tall else 8) * (1 if tall else unit), crown(), k["ink"])
        soil = max(("dk2", "dk1", k["near"]), key=lambda q: (far(q, sky) > 60 and far(q, "lt1") > 200, q == "dk2"))
        c.rect(0, street, 100, R - street, soil)
        c.rect(0, street, 100, max(0.8, R * 0.025), k["ink"] if k["ink"] != soil else "lt1")
        blue = lambda q: int(S.palette[q][4:6], 16) - int(S.palette[q][0:2], 16)
        water = max((q for q in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6") if far(q, soil) > 110 and far(q, sky) > 90 and blue(q) > 40),
                    key=blue, default="lt1")
        pipe = next((q for q in ("lt1", "lt2", "accent3", "accent2", k["sun"]) if far(q, soil) > 90 and far(q, water) > 60), "lt2")
        joint = next((q for q in (k["sun"], "accent2", "accent1", "accent3", "dk1") if q != water and far(q, pipe) > 80 and far(q, soil) > 50), "dk1")
        ph = R * (0.12 if tall else 0.17)
        py = street + (R - street) * 0.5
        for _ in range(26):                                 # stones
            a, b = rng.uniform(1, 99), rng.uniform(street + 3, R - 1)
            if not py - 1.6 < b < py + ph + 1.6 and not 44 < a < 68:
                c.disc(a, b, rng.uniform(0.3, 0.75), ("lt1" if _lum(S, soil) < 128 else "dk1", None, None, 30))
        lx = 56
        spread = 9 if tall else 6
        c.poly([(lx - 0.8, py + 0.5), (lx + 0.8, py + 0.5), (lx + spread * 0.55, street + 0.4), (lx - spread * 0.55, street + 0.4)], water)
        up = street * (0.45 if tall else 0.62)
        for a in (-1.0, -0.6, -0.2, 0.2, 0.6, 1.0):         # the jet above the street, bending outwards
            pts = [(lx + a * spread * 1.7 * t, street - up * (1 - 0.35 * abs(a)) * 4 * t * (1 - t * 0.62) / 1.62) for t in [z / 10 for z in range(11)]]
            wd = 0.75 if not tall else 1.2
            c.poly([(p, q) for p, q in pts] + [(p + wd, q + 0.3) for p, q in reversed(pts)], water)
        for a, b, r_ in ((-1.9, 0.55, 0.6), (1.9, 0.6, 0.7), (-1.4, 0.9, 0.5), (1.3, 0.95, 0.55), (0.1, 1.12, 0.6)):
            c.disc(lx + a * spread, street - up * b, r_ * (1.6 if tall else 1), water)
        c.rect(lx - spread * 2.6, street - 0.5, spread * 5.2, max(1, R * 0.03), water, r=0.5)
        c.rect(0, py, 100, ph, pipe)
        c.rect(0, py + ph * 0.68, 100, ph * 0.32, ("dk1", None, None, 22))
        for tx in ((12, 40, 80) if tall else (10, 34, 78, 95)):
            c.rect(tx, py - ph * 0.12, 2.6, ph * 1.24, joint, r=0.3)
        crack = "dk1" if far("dk1", pipe) > 100 else "lt1"
        c.poly([(lx - 2.2, py), (lx - 0.7, py + ph * 0.3), (lx - 1.3, py + ph * 0.42), (lx + 0.4, py + ph * 0.74), (lx + 0.1, py + ph * 0.4),
                (lx + 0.9, py + ph * 0.28), (lx + 1.7, py)], crack)
    elif kind == "office":                                  # desks in front of a window wall over the skyline
        tall = R > 60
        v = unit * (2.2 if tall else 1.2)
        px = 1.0
        while px < 97:
            tw = rng.uniform(6, 10)
            c.rect(px, ground - (hh := R * rng.uniform(0.2, 0.46)), min(tw, 99 - px), hh, k["back"])
            px += tw + rng.uniform(0.5, 3)
        for q in range(6 if not tall else 4):
            c.rect((99.4 / (5 if not tall else 3)) * q, R * 0.02, 0.6, ground - R * 0.02, k["line"])
        c.rect(0, R * 0.02, 100, 0.6, k["line"])
        shirts = [q for q in ("accent2", "accent6", "accent1", "accent3", "lt1", "dk1") if S._dist(S.palette[q], S.palette[k["back"]]) > 70
                  and S._dist(S.palette[q], S.palette[on if isinstance(on, str) else "lt1"]) > 70] or [k["sun"]]
        top_f = k["ink"] if k["near"] != k["ink"] else "lt1"
        skin = "dk1" if S._dist(S.palette["dk1"], S.palette[k["back"]]) > 70 and S._dist(S.palette["dk1"], S.palette[on if isinstance(on, str) else "lt1"]) > 70 else "lt1"
        for i, tx in enumerate((4, 55) if tall else (7, 38, 69)):
            dw, dy = (38 if tall else 22), ground - 5.6 * v
            cx = tx + dw * 0.34
            c.disc(cx, dy - 5.6 * v, 1.25 * v, skin)                                    # someone at work
            c.poly([(cx - 2.3 * v, dy), (cx - 1.9 * v, dy - 3.4 * v), (cx - 1.1 * v, dy - 4.1 * v), (cx + 1.1 * v, dy - 4.1 * v),
                    (cx + 1.9 * v, dy - 3.4 * v), (cx + 2.3 * v, dy)], shirts[i % len(shirts)])
            lx = tx + dw * 0.56
            c.poly([(lx, dy), (lx + 1.6 * v, dy - 4 * v), (lx + 7.2 * v, dy - 4 * v), (lx + 5.6 * v, dy)], "dk2" if k["back"] != "dk2" else "lt1")
            c.rect(tx, dy, dw, 0.9 * v, top_f)
            for q in (tx + 1, tx + dw - 1.8):
                c.rect(q, dy + 0.9 * v, 0.8, 4.7 * v + 0.6, top_f)
            c.rect(tx + dw - 8.4, dy + 0.9 * v, 5.4, 3.6 * v, k["sun"])
        for tx in ((47.5,) if tall else (33.6, 64.8, 96)):                                # plants between the desks
            for a in (-0.7, -0.25, 0.25, 0.7):
                c.poly([(tx, ground - 2.2 * v), (tx + 5.4 * v * math.sin(a) - 0.7 * v, ground - 2.2 * v - 4.4 * v * math.cos(a)),
                        (tx + 6.4 * v * math.sin(a), ground - 2.2 * v - 6.2 * v * math.cos(a)), (tx + 5.4 * v * math.sin(a) + 0.7 * v, ground - 2.2 * v - 3.8 * v * math.cos(a))], crown())
            c.poly([(tx - 1.6 * v, ground - 2.6 * v), (tx + 1.6 * v, ground - 2.6 * v), (tx + 1.1 * v, ground + 0.6), (tx - 1.1 * v, ground + 0.6)], k["path"])
    elif kind == "servers":                                 # a row of racks with their lights on
        tall = R > 60
        n, rw = (4, 20.0) if tall else (8, 11.0)
        gap = (100 - n * rw) / (n + 1)
        rh, rows = ground - R * (0.2 if tall else 0.06), 9 if tall else 6
        shell = next((q for q in ("dk1", "dk2", "lt1") if S._dist(S.palette[q], S.palette[on if isinstance(on, str) else "lt1"]) > 60), "dk1")
        face = "dk2" if shell == "dk1" and _lum(S, "dk2") - _lum(S, "dk1") > 14 else (k["back"] if k["back"] != shell else k["near"])
        lights = [q for q in (k["sun"], "accent2", "accent1", "accent3", "lt1") if S._dist(S.palette[q], S.palette[face]) > 90][:3] or ["lt1"]
        for q in range(n):
            tx = gap + q * (rw + gap)
            c.rect(tx, ground - rh, rw, rh + 0.6, shell)
            for lv in range(rows):
                yy, uh = ground - rh + 1.2 + lv * (rh - 1.6) / rows, (rh - 1.6) / rows - 0.8
                c.rect(tx + 1, yy, rw - 2, uh, face)
                c.disc(tx + 2.4, yy + uh / 2, min(0.65, uh * 0.3), lights[(q + lv) % len(lights)])
                c.rect(tx + 4, yy + uh / 2 - 0.25, (rw - 6) * rng.uniform(0.35, 1), 0.5, lights[(q * 2 + lv) % len(lights)] if rng.random() < 0.3 else "lt1")
        for q in range(1, 4):                               # floor tiles run towards the viewer
            c.rect(0, ground + (R - ground) * q / 4, 100, 0.3, k["path"])
        body = next((q for q in ("lt1", "dk1") if S._dist(S.palette[q], S.palette[shell]) > 200), "lt1")
        for i, tx in enumerate((36,) if tall else (32, 68)):
            _figure(c, tx, ground + (R - ground) * 0.7, (24 if tall else 14) * unit, k["sun"], body, arm=1 - 2 * i)
    elif kind == "stage":                                   # curtains, a spotlight, the players, the first rows
        tall = R > 60
        for a, x0, x1 in (((50, 14, 86),) if tall else ((30, 26, 52), (70, 48, 74))):
            c.poly([(a - 1.6, 0), (a + 1.6, 0), (x1, ground + 1.5), (x0, ground + 1.5)], ("lt1", None, None, 30))
        cloth = [k["sun"], next((q for q in ("accent1", "accent2", "dk2", "dk1") if q != k["sun"]
                                 and S._dist(S.palette[q], S.palette[on if isinstance(on, str) else "lt1"]) > 60), "dk1")]
        for left in (True, False):
            for q in range(5):                              # hanging folds, longest at the side
                x0 = q * 3.8 if left else 96.2 - q * 3.8
                c.rect(x0, 0, 3.9, ground + 1 - q * R * 0.045, cloth[q % 2])
        for q in range(13):                                 # the valance
            c.disc(q * 100 / 12, 0.8, 4.6, cloth[q % 2])
        crew = [q for q in ("accent2", "accent1", "accent6", "accent3", "lt1", "dk1") if S._dist(S.palette[q], S.palette[on if isinstance(on, str) else "lt1"]) > 80] or ["dk1"]
        ink = "dk1" if S._dist(S.palette["dk1"], S.palette[on if isinstance(on, str) else "lt1"]) > 80 else "lt1"
        for i, tx in enumerate((38, 50, 62) if not tall else (31, 50, 69)):
            sz = (13 if i == 1 else 11) * unit * (1.9 if tall else 1)
            _figure(c, tx, ground + 0.6, sz, crew[i % len(crew)], ink, arm=1 if i % 2 else -1)
        seat = k["ink"] if k["near"] != k["ink"] else k["path"]
        for lv, n in enumerate((13, 11) if not tall else (7, 6)):   # heads of the audience
            for q in range(n):
                cx, rr = (q + 0.5 + 0.5 * (lv % 2)) * 100 / n, (1.9 if not tall else 3.4) * (1 + lv * 0.25)
                yy = R - (R - ground) * (0.52 - lv * 0.34)
                f = seat if lv else k["back"]
                c.disc(cx, yy, rr, f)
                c.poly([(cx - rr * 1.7, R), (cx - rr * 1.5, yy + rr * 1.5), (cx - rr * 0.7, yy + rr * 0.8), (cx + rr * 0.7, yy + rr * 0.8),
                        (cx + rr * 1.5, yy + rr * 1.5), (cx + rr * 1.7, R)], f)
    elif kind == "stadium":
        tall = R > 60
        st = ground - R * 0.3
        c.poly([(0, st - 3), (12, st), (88, st), (100, st - 3), (100, ground), (0, ground)], k["back"])
        crowd = [q for q in ("accent1", "accent2", "accent6", "lt1", "dk1", "accent3") if S._dist(S.palette[q], S.palette[k["back"]]) > 80] or ["lt1"]
        rows = 4
        for lv in range(rows):
            yy = st + 2 + lv * (ground - st - 3) / rows
            for q in range(26 if not tall else 16):
                if rng.random() < 0.86:
                    c.disc((q + 0.5 + 0.5 * (lv % 2)) * 100 / (26 if not tall else 16), yy + 0.8, 0.95 if not tall else 1.7, rng.choice(crowd))
        for tx in (9, 91):                                  # floodlights
            c.rect(tx - 0.4, R * 0.12, 0.8, st - R * 0.1, k["line"])
            c.rect(tx - 5, R * 0.04, 10, R * 0.11, k["line"])
            for a in range(3):
                for b in range(2):
                    c.disc(tx - 3 + a * 3, R * 0.068 + b * R * 0.052, min(1.0, R * 0.02), k["sun"])
        for q in range(0, 8, 2):                            # mown stripes
            c.poly([(50 + (q - 4) * 13, ground), (50 + (q - 3) * 13, ground), (50 + (q - 3) * 22, R), (50 + (q - 4) * 22, R)], k["crowns"][0])
        chalk = "lt1"
        c.rect(0, ground, 100, 0.5, chalk)
        gw, gh = 24 if not tall else 46, (10 if not tall else 17) * unit
        for q in range(1, 9):
            c.rect(50 - gw / 2 + q * gw / 9, ground - gh, 0.18, gh, chalk)
        for q in range(1, 5):
            c.rect(50 - gw / 2, ground - gh + q * gh / 5, gw, 0.18, chalk)
        for a in (50 - gw / 2 - 0.7, 50 + gw / 2):
            c.rect(a, ground - gh - 0.7, 0.8, gh + 1, chalk)
        c.rect(50 - gw / 2 - 0.7, ground - gh - 0.7, gw + 1.5, 0.8, chalk)
        body = "lt1" if _lum(S, k["back"]) < 150 and _lum(S, k["near"]) < 170 else "dk1"
        for tx, f in ((26, k["sun"]), (72, next((q for q in ("accent1", "accent2", "accent3", "lt1") if q not in (k["sun"], k["back"], k["near"])), "lt1"))):
            _figure(c, tx, ground + (R - ground) * 0.6, (22 if tall else 14) * unit, f, body, arm=1 if tx > 50 else 0)
        q = (2.2 if tall else 1.4) * unit
        c.disc(38, ground + (R - ground) * 0.62 - q, q, chalk)
        c.disc(38, ground + (R - ground) * 0.62 - q, q * 0.4, "dk1")
    elif kind == "beach":
        tall = R > 60
        sea = ground - R * 0.2
        unit *= 1.7 if tall else 1
        c.rect(0, sea, 100, ground - sea + 0.2, k["back"])
        for q in range(2):
            c.rect(18 + q * 41, sea + (ground - sea) * (0.35 + q * 0.3), 12, 0.4, k["path"])
        bx = 34 if tall else 40                                              # a sailing boat
        c.poly([(bx, sea + 0.6), (bx + 11 * unit, sea + 0.6), (bx + 9 * unit, sea + 2.8 * unit), (bx + 1.8 * unit, sea + 2.8 * unit)], k["ink"])
        c.poly([(bx + 5.2 * unit, sea - 11 * unit), (bx + 5.2 * unit, sea - 0.4), (bx + 0.6 * unit, sea - 0.4)], k["line"])
        c.poly([(bx + 6 * unit, sea - 9.4 * unit), (bx + 10.6 * unit, sea - 0.4), (bx + 6 * unit, sea - 0.4)], k["sun"])
        c.poly([(a, ground + 0.9 * math.sin(a / 9)) for a in range(0, 101, 4)] + [(100, R), (0, R)], k["near"])
        for tx, hh in (((9, 24), (19, 17), (93, 21)) if not tall else ((12, 24), (90, 19))):
            _palm(c, tx, ground + (R - ground) * 0.4, hh * unit, crown(), k["ink"])
        for tx in ((70,) if tall else (60, 77)):               # parasols and loungers
            v = 1.3 * unit
            yy = ground + (R - ground) * 0.62
            c.rect(tx + 0.2, yy - 9 * v, 0.5, 9 * v, k["path"])
            for q in range(4):
                a0, a1 = math.pi * (1 + q / 4), math.pi * (1 + (q + 1) / 4)
                c.poly([(tx + 0.45, yy - 8.2 * v)] + [(tx + 0.45 + 6.2 * v * math.cos(a0 + (a1 - a0) * t / 6), yy - 8.2 * v + 4.2 * v * math.sin(a0 + (a1 - a0) * t / 6))
                                                       for t in range(7)], k["sun"] if q % 2 else k["path"])
            c.poly([(tx + 2.4 * v, yy - 0.6 * v), (tx + 7.6 * v, yy - 0.6 * v), (tx + 9.8 * v, yy - 3.4 * v), (tx + 10.4 * v, yy - 3 * v), (tx + 8 * v, yy + 0.3 * v), (tx + 2.4 * v, yy + 0.3 * v)], k["ink"])
    elif kind == "airport":
        tall = R > 60
        glass = "lt1" if _lum(S, k["face"][0]) < 140 else "dk1"
        unit *= 1.6 if tall else 1
        th = 9 * unit
        c.poly([(0, ground - th), (58, ground - th * 1.25), (62, ground), (0, ground)], k["face"][0])      # the terminal
        for q in range(8):
            c.rect(3 + q * 6.6, ground - th * 0.78, 4.8, th * 0.46, glass)
        cx = 82                                              # the control tower
        c.poly([(cx - 1.6, ground), (cx - 1.1, ground - R * 0.42), (cx + 1.1, ground - R * 0.42), (cx + 1.6, ground)], k["line"])
        c.poly([(cx - 3.4, ground - R * 0.42), (cx - 5, ground - R * 0.42 - 5 * unit), (cx + 5, ground - R * 0.42 - 5 * unit), (cx + 3.4, ground - R * 0.42)], k["face"][0])
        c.poly([(cx - 4.1, ground - R * 0.42 - 2 * unit), (cx - 4.8, ground - R * 0.42 - 4.2 * unit), (cx + 4.8, ground - R * 0.42 - 4.2 * unit), (cx + 4.1, ground - R * 0.42 - 2 * unit)], glass)
        c.rect(cx - 5.4, ground - R * 0.42 - 6 * unit, 10.8, 1.1 * unit, k["line"])
        tar = k["ink"] if k["near"] != k["ink"] else k["back"]
        c.rect(0, ground + (R - ground) * 0.35, 100, (R - ground) * 0.65, tar)
        for q in range(9):
            c.rect(3 + q * 11.5, ground + (R - ground) * 0.78, 6, 0.5, "lt1" if _lum(S, tar) < 128 else "dk1")
        body = next((q for q in ("lt1", "accent2", "accent1", "accent6") if min(S._dist(S.palette[q], S.palette[z]) for z in (k["face"][0], tar, on if isinstance(on, str) else "lt1")) > 60), "lt1")
        _airliner(c, 10 if not tall else 4, ground + (R - ground) * 0.55, (56 if not tall else 90), body, k["sun"], "dk2" if _lum(S, body) > 110 else "lt1", k["back"] if k["back"] != body else k["near"])
    elif kind == "home":
        for q, tx in enumerate((10, 34, 58, 80)):
            _house(c, tx, ground + 0.6, 11 * unit, [k["path"], k["face"][0]][q % 2], [k["sun"], k["ink"]][q % 2], k["near"])
        for tx in (5, 28, 52, 76, 96):
            _tree(c, tx, ground + 0.8, rng.uniform(8, 13) * unit, crown(), k["ink"])
    return _done(c, kind, S)


def _done(c, kind, S):
    c.group.shapes._recalculate_extents()                  # freeforms do not grow the group by themselves
    c.group.name = f"Infographic_scenery_{kind}"
    h.describe_shape(c.group, f"Flat illustration: {kind}")
    return c.group


# ------------------------------------------------------------------ device screens
_SCREENS = {                                               # screen corners as fractions of the picture: tl, tr, br, bl
    "smartphone": ((0.055, 0.027), (0.945, 0.027), (0.945, 0.973), (0.055, 0.973)),
    "laptop": ((0.125, 0.045), (0.875, 0.045), (0.875, 0.845), (0.125, 0.845)),
}


def device(kind: str, out_dir: str) -> str:
    """Draw a blank phone or laptop, seen from the front, as a transparent PNG; screen() then fills its screen."""
    from PIL import Image, ImageDraw
    path = os.path.join(out_dir, f"drawn_{kind}.png")
    if os.path.isfile(path):
        return path
    os.makedirs(out_dir, exist_ok=True)
    k, wh = 3, (600, 1220) if kind == "smartphone" else (1600, 980)
    im = Image.new("RGBA", (wh[0] * k, wh[1] * k), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    box = lambda x0, y0, x1, y1, r, c: d.rounded_rectangle([x0 * k, y0 * k, x1 * k, y1 * k], r * k, fill=c)
    if kind == "smartphone":
        box(0, 250, 10, 330, 4, "#3A3F4A")                  # side keys
        box(590, 290, 600, 420, 4, "#3A3F4A")
        box(4, 0, 596, 1220, 84, "#4A505C")
        box(10, 6, 590, 1214, 78, "#101319")
        box(33, 33, 567, 1187, 54, "#F4F5F7")
    else:
        box(170, 0, 1430, 872, 34, "#2A2E37")
        box(200, 44, 1400, 828, 6, "#F4F5F7")
        d.ellipse([794 * k, 16 * k, 806 * k, 28 * k], fill="#4A505C")
        box(0, 868, 1600, 930, 28, "#C9CDD5")
        box(0, 868, 1600, 896, 6, "#E3E6EB")
        box(690, 868, 910, 888, 10, "#B4B9C3")
    im.resize(wh, Image.LANCZOS).save(path)
    return path


def device_of(path: Optional[str]) -> Optional[str]:
    """"smartphone" or "laptop" when the picture is a device drawn by device()."""
    name = os.path.splitext(os.path.basename(path or ""))[0]
    return name[6:] if name.startswith("drawn_") and name[6:] in _SCREENS else None


def screen(s, S, device: str, box: Sequence[float], lines: Sequence[str] = ()):
    """Fill a device's blank screen with a simple app view in the deck's colours. box = (x, y, w, h) of the
    placed cutout. lines: up to 3 short texts (small label, headline, status), shown on the phone; the
    laptop shows a drawn dashboard or, with lines, a document."""
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

    import shape_library as sl
    import style_dna as sd
    px, py, pw, ph = box
    tl, tr, br, bl = _SCREENS[device]

    def at(u, v):                                          # unit square -> the (skewed) screen
        a = (tl[0] + (tr[0] - tl[0]) * u, tl[1] + (tr[1] - tl[1]) * u)
        b = (bl[0] + (br[0] - bl[0]) * u, bl[1] + (br[1] - bl[1]) * u)
        return px + pw * (a[0] + (b[0] - a[0]) * v), py + ph * (a[1] + (b[1] - a[1]) * v)

    def block(u, v, w, hgt, f):
        return h.freeform(s, [at(u, v), at(u + w, v), at(u + w, v + hgt), at(u, v + hgt)], f=f)

    main, faint = sl.P(S), ("dk1", None, None, 14)
    out = []
    if device == "laptop" and any(lines):                   # a document being written, not a dashboard
        out.append(block(0, 0, 1, 1, "lt1"))
        out.append(block(0, 0, 1, 0.16, main))
        out.append(block(0.07, 0.08, 0.26, 0.035, "lt1"))
        out.append(block(0.72, 0.065, 0.2, 0.065, S.pop))   # the clock
        out.append(block(0.1, 0.25, 0.5, 0.06, "dk1"))
        for i, w_ in enumerate((0.78, 0.72, 0.8, 0.66, 0.42)):
            out.append(block(0.1, 0.38 + i * 0.08, w_, 0.028, faint))
        out.append(block(0.1, 0.82, 0.24, 0.075, main))
        return out
    if device == "laptop":
        out.append(block(0, 0, 1, 1, "lt1"))
        out.append(block(0, 0, 0.22, 1, main))
        for i in range(4):
            out.append(block(0.05, 0.16 + i * 0.13, 0.13, 0.035, "lt1"))
        for i, v in enumerate((0.22, 0.34, 0.29, 0.44, 0.52)):
            out.append(block(0.3 + i * 0.13, 0.84 - v, 0.085, v, S.pop if i == 4 else main))
        out.append(block(0.3, 0.12, 0.3, 0.06, "dk1"))
        out.append(block(0.3, 0.22, 0.2, 0.035, faint))
        return out
    lines, n0 = [str(t) for t in lines][:3], len(s.shapes)
    sw, sh = at(1, 0)[0] - at(0, 0)[0], at(0, 1)[1] - at(0, 0)[1]
    pt = max(8, min(20, sw * 9.5))
    L = _light(S)
    out.append(block(0.0, 0.10, 1.0, 0.30, main))          # the picture area, with a photo frame and a tick
    cx, cy = at(0.5, 0.25)
    r = min(sw * 0.17, sh * 0.09)
    out.append(h.shape(s, MSO_SHAPE.OVAL, cx - r, cy - r, 2 * r, 2 * r, f="lt1"))
    out.append(h.freeform(s, [(cx - r * 0.45, cy), (cx - r * 0.1, cy + r * 0.38), (cx + r * 0.5, cy - r * 0.38)],
                          ln="dk1", lw=max(2.0, r * 7), closed=False))
    out[-1].name = "Screen_tick"
    x0, _ = at(0.08, 0)
    if lines:
        y = at(0, 0.44)[1]
        sd.text(s, L, x0, y, sw * 0.86, 0.32, lines[0], size=max(9, pt * 0.7), color="dk2")
        if len(lines) > 1:
            sd.text(s, L, x0, y + 0.32, sw * 0.86, sh * 0.2, lines[1], size=min(pt * 1.25, sw * 0.8 * 72 / (0.6 * max(1, max(len(q) for q in lines[1].split()))) if lines[1] else pt), role="strong", color="dk1", line=1.0)
        if len(lines) > 2:
            pass                                            # the third text is the button's label, below
    else:
        for i, (w_, v_) in enumerate(((0.62, 0.47), (0.84, 0.55), (0.7, 0.61), (0.78, 0.67))):
            out.append(block(0.08, v_, w_, 0.045 if i == 0 else 0.022, "dk1" if i == 0 else faint))
    bx, by = at(0.08, 0.82)
    btn = h.shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, bx, by, sw * 0.84, sh * 0.075, f=main, radius=sh * 0.03)
    btn.name = "Screen_button"
    if len(lines) > 2:
        sd.text(s, L, bx, by, sw * 0.84, sh * 0.075, lines[2], size=max(8, min(pt * 0.68, sw * 0.8 * 72 / (0.55 * max(1, len(lines[2]))))),
                role="strong", color=S.on(main) if isinstance(main, str) else "lt1", align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line=1.0)
    elif lines:
        btn._element.getparent().remove(btn._element)       # an empty button looks unfinished
    for sp in list(s.shapes)[n0:]:
        if sp.has_text_frame and sp.text_frame.text.strip():
            sp.name = "Screen_text"
    for sp in out + [btn]:                                  # a mirrored slide moves the screen with its phone
        if not sp.name.startswith("Screen_"):
            sp.name = "Screen_part"
    return out + [btn]


def _light(S):
    """The style as it reads on a light app screen."""
    import copy
    L = copy.copy(S)
    L.palette = {**S.palette, "mode": "light"}
    L.muted = "dk2"
    return L
