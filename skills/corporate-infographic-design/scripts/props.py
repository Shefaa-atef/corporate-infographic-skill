"""Flat topic objects drawn as native PowerPoint shapes in the deck's own palette (theme colours, editable).

    import props
    props.draw(s, S, "bus", x, y, size)                  # one object, standing in a square box
    props.for_text("Arrange pickup by van")              # -> "truck" (or None when nothing fits)
    props.pick(["Flag surplus food", "Match a partner"]) # -> one different object per text, or None

The recipes use them by themselves: `process` illustrates its steps when every step has a fitting object,
`pictogram` counts them ("7 in 10 schools"), and poster columns stand one at the foot of each column.
"""
from __future__ import annotations

import math
import os
import re
import sys
from typing import List, Optional, Sequence

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import pptx_helpers as h  # noqa: E402
import scenery  # noqa: E402

# First match wins, so the concrete nouns come before the general verbs.
_WORDS = [
    ("tablet", r"\btablets?\b(?! press)|\bipads?\b|جهاز لوحي|أجهزة لوحية|الأجهزة اللوحية"),
    ("barcode", r"barcode|handheld|(hand|parcel|label) scanners?|scan(s|ned|ning)? (the |a |every |each |its )?(parcel|label|package|code|ticket|item|box)|باركود|رمز شريطي"),
    ("keyboard", r"keyboard|لوحة مفاتيح|لوحة المفاتيح"),
    ("mouse", r"\b(computer )?mouse\b|فأرة"),
    ("scanner", r"\bscanners?\b|ماسح"),
    ("camera", r"\b(web)?cameras?\b|كاميرا"),
    ("printer", r"\bprinters?\b|طابعة"),
    ("speakers", r"loudspeakers?|^speakers$|سماعات"),
    ("screen", r"(computer|touch) ?screens?|\bmonitors\b|^screens?$|^display$|شاشة"),
    ("memory", r"\bram\b|main memory|memory (module|chip)|الذاكرة الرئيسية"),
    ("disk", r"hard (disk|drive)|disk drive|\bssd\b|secondary storage|القرص الصلب|تخزين ثانوي"),
    ("cpu", r"\bcpu\b|processor|\bmicrochips?\b|\bchips?\b|semiconductor|المعالج\b|معالجة مركزية"),
    ("playground", r"playgrounds?|schoolyards?|\bswings\b|play (area|space|equipment)|ملعب أطفال|ملاعب الأطفال|أراجيح"),
    ("family", r"famil(y|ies)\b|\bchild(ren)?\b|\bkids\b|\bparents?\b|\bvisitors?\b|عائل|أطفال|طفل|زوار|أولياء الأمور"),
    ("conveyor", r"conveyor|sorting (cent|hub|line)|\bsort(s|ed|ing)?\b(?! (list|items|array|number|data))|\bhubs?\b|assembly line|سير ناقل|فرز"),
    ("van", r"\bvans?\b|courier|out for delivery"),
    ("door", r"\bdoors?\b|doorstep|doorbell|front gate|\bentrance|باب\b|مدخل"),
    ("ambulance", r"ambulance|emergency|إسعاف|طوارئ"),
    ("train", r"(?<!^)\btrains?\b(?! (the|staff|teach|team|local|people|all|new|every|our|your|volunteer|nurse|driver))|\brail(?!ing)|metro|tram|قطار|مترو"),
    ("bus", r"\bbus(es)?\b|shuttle|\bcoach\b(?! )|passenger|حافل"),
    ("bike", r"\bbikes?\b|bicycl|\bcycl(e|ing|ist)s?\b(?! time)|e-bike|دراج"),
    ("plane", r"plane|flight|airport|airline|travel|طائر|مطار|سفر"),
    ("ship", r"\bships?\b|vessel|seaport|harbou?r|\bexport|\bimports?\b|ferry|سفين|ميناء"),
    ("truck", r"truck|deliver|pick.?up|logistic|fleet|transport|haul|توصيل|نقل|شاحن"),
    ("car", r"\bcars?\b|vehicle|driv(e|er|ing)|parking|سيار"),
    ("solar", r"solar|panel|شمسي"),
    ("turbine", r"\bwind\b|turbine|رياح"),
    ("battery", r"batter|charg(e|er|ers|ing)\b(?! (more|less|a fee|for))|\bkwh?\b|storage capacity|بطاري"),
    ("snowflake", r"\bcold\b|chill|refriger|freez|temperature|frost|\bsnow|winter|تبريد|برودة|حرارة"),
    ("headset", r"dispatch|call cent|call handl|hotline|help ?desk|support line|operator|بلاغ|مركز اتصال|مشغل"),
    ("chip", r"\bai\b|artificial intel|machine learning|\bmodels?\b|algorithm|automat|robot|ذكاء|خوارزم|أتمت"),
    ("bulb", r"energy|electric|power|light(ing)?|idea|innovat|insight|طاق|كهرب|فكر|ابتكار"),
    ("drop", r"water|flood|leak|irrigat|\brain|مياه|ماء|ري\b"),
    ("bin", r"waste|compost|rubbish|garbage|recycl|scrap|landfill|bins?\b|نفاي|هدر"),
    ("plate", r"meal|kitchen|dish|menu|lunch|dinner|restaurant|cook|served? (food|hot|lunch|meals)|tray|plate|وجب|مطبخ|مطعم"),
    ("cup", r"coffee|caf[eé]|tea\b|drink|breakfast|قهو|شاي"),
    ("crate", r"food|produce|fruit|vegetable|grocer|harvest|crop|farm|surplus|donat|غذاء|طعام|محصول"),
    ("book", r"book|librar|read(ing|er)?\b|literacy|curricul|course|كتاب|كتب|مكتب|قراء"),
    ("school", r"school|class|student|pupil|teacher|train(ing|er)|learn|educat|مدرس|مدارس|طلب|معلم|تدريب|تعليم"),
    ("cross", r"health|hospital|clinic|patient|nurse|medic|care\b|treatment|صحي|مستشف|مريض|علاج"),
    ("factory", r"factor(y|ies)|plant\b|manufactur|production|industr|مصنع|مصانع|إنتاج"),
    ("house", r"hous(e|ing)|home|household|tenant|resident|rent|منزل|منازل|سكن|أسر"),
    ("suitcase", r"touris|guest|holiday|luggage|check.?in|سياح|ضيوف"),
    ("ball", r"football|soccer|\bsports?\b|player|\bclub\b|coach(es|ing)|match day|كرة|رياض|لاعب"),
    ("mic", r"podcast|music|concert|perform(er|ance art)|theat|speaker|speech|interview|radio|\bvoice|مسرح|موسيق|مقابل|صوت"),
    ("gavel", r"\blaws?\b|legal|court|regulat|licen[cs]e|tribunal|dispute|قانون|محكم|تشريع|ترخيص"),
    ("tower", r"office|building|city|cities|branch|headquarter|site\b|sites\b|hotel|مبنى|مدين|موقع|فرع"),
    ("bag", r"shop|store|retail|customer|buyer|purchas|sale|متجر|متاجر|عميل|عملاء|شراء"),
    ("tree", r"\btrees?\b|park|garden|green|nature|forest|climate|carbon|شجر|حديق|مناخ|كربون"),
    ("server", r"server|data cent|cloud|database|host(ing)?\b|خادم|بيانات"),
    ("phone", r"phone|mobile|photo|\bscan|\bchat|support line|\bapps?\b|message|sms|call|هاتف|تطبيق|اتصال"),
    ("laptop", r"laptop|online|website|digital|software|platform|system|portal|dashboard|رقمي|منصة|نظام|موقع إلكتروني"),
    ("parcel", r"parcel|package|\bbox|stock|inventor|warehouse|supply|equip|furnish|طرد|مخزون|مستودع|تجهيز|توريد"),
    ("shield", r"risk|secur|safe|protect|insur|complian|privacy|أمن|سلام|حماي|خطر|مخاطر|تأمين"),
    ("calendar", r"calendar|date|month|schedul|book(ing|ed)|deadline|week|موعد|شهر|جدول"),
    ("clock", r"time|hour|minute|wait|fast|speed|late|delay|وقت|ساع|دقيق|انتظار"),
    ("coins", r"money|cost|pay|budget|fund|price|sav(e|ing)|invest|financ|revenue|bid|تكلف|ميزاني|تمويل|سعر|توفير|استثمار"),
    ("magnifier", r"find|search|choose|select|priorit|\bgaps?\b|check|audit|inspect|review|survey|flag|assess|analy|identif|research|بحث|فحص|مراجع|تقييم|تحليل|اختيار"),
    ("handshake", r"partner|agree|contract|match|join|deal|supplier|collaborat|شريك|شراك|اتفاق|عقد"),
    ("clipboard", r"plan|design|record|\blog\b|\blist\b|\bclaim|policy|polici|rules?\b|report|form|approve|document|register|sign|track|خطة|تصميم|سجل|تقرير|موافق|اعتماد"),
    ("gauge", r"measure|weigh|monitor|perform|test|pilot|trial|kpi|score|قياس|أداء|تجرب|متابع"),
    ("megaphone", r"campaign|announce|promot|market|launch|communicat|tell|publish|حمل|إطلاق|إعلان|نشر|تسويق"),
    ("flag", r"goal|target|finish|open|complete|milestone|scale|expand|هدف|افتتاح|توسع|إنجاز"),
    ("heart", r"wellbeing|well-being|donor|charit|loyal|satisf|engage|love|thank|benefit|رفاه|ولاء|رضا|تبرع"),
    ("tools", r"build|install|repair|maint|construct|fix|fit.?out|engineer|بناء|تركيب|صيان|إصلاح"),
    ("pin", r"\bmap\b|location|station|\bdocks?\b|district|region|\barea|network|route|address|near|محط|منطق|مناطق|شبك|خريط"),
    ("person", r"people|staff|team|hire|employee|worker|volunteer|person|user|member|community|موظف|فريق|توظيف|متطوع|مجتمع|شخص|ناس"),
]


class _Pen(scenery._Canvas):
    """A square 0..100 drawing board; y runs down, objects stand on y = 100."""

    def __init__(self, s, x, y, size):
        super().__init__(s, x, y, size, size)

    def ring(self, cx, cy, r, w, f, a0=0.0, a1=360.0):
        n = max(8, int(abs(a1 - a0) / 7))
        arc = lambda rr, t: (cx + rr * math.cos(math.radians(t)), cy + rr * math.sin(math.radians(t)))
        ts = [a0 + (a1 - a0) * i / n for i in range(n + 1)]
        self.poly([arc(r, t) for t in ts] + [arc(r - w, t) for t in reversed(ts)], f)

    def bar(self, x0, y0, x1, y1, w, f):
        d = math.hypot(x1 - x0, y1 - y0) or 1
        nx, ny = -(y1 - y0) / d * w / 2, (x1 - x0) / d * w / 2
        self.poly([(x0 + nx, y0 + ny), (x1 + nx, y1 + ny), (x1 - nx, y1 - ny), (x0 - nx, y0 - ny)], f)


# Each object gets: c the pen, a main colour, b second colour, d dark line colour, l light, p pop.
def _wheels(c, xs, r, d, l, y=100):
    for x in xs:
        c.disc(x, y - r, r, d)
        c.disc(x, y - r, r * 0.42, l)


def _bus(c, a, b, d, l, p):
    c.rect(4, 34, 92, 54, a, r=7)
    for k in range(4):
        c.rect(10 + k * 17, 42, 14, 17, l, r=2)
    c.rect(79, 42, 11, 40, l, r=2)
    c.rect(4, 67, 73, 5, b)
    c.rect(90, 76, 6, 5, p)
    _wheels(c, (24, 68), 10, d, l)


def _ambulance(c, a, b, d, l, p):
    c.poly([(4, 30), (64, 30), (64, 44), (82, 44), (96, 64), (96, 88), (4, 88)], l)
    c.poly([(68, 49), (80, 49), (90, 64), (68, 64)], d)
    c.rect(4, 70, 92, 7, a)
    c.rect(30, 38, 8, 26, p), c.rect(21, 47, 26, 8, p)
    c.rect(48, 23, 12, 7, p, r=2)
    _wheels(c, (24, 76), 10, d, l)


def _train(c, a, b, d, l, p):
    c.rect(20, 10, 60, 72, a, r=12)
    c.rect(28, 22, 44, 26, l, r=4)
    c.rect(20, 56, 60, 5, b)
    c.disc(33, 70, 5, p), c.disc(67, 70, 5, p)
    c.poly([(30, 82), (38, 82), (24, 100), (14, 100)], d), c.poly([(62, 82), (70, 82), (86, 100), (76, 100)], d)
    c.rect(24, 90, 52, 4, d)


def _bike(c, a, b, d, l, p):
    for x in (22, 78):
        c.ring(x, 76, 22, 4.5, d)
        c.disc(x, 76, 3.5, d)
    for q in ((22, 76, 38, 46), (38, 46, 68, 46), (68, 46, 50, 76), (50, 76, 38, 46), (22, 76, 50, 76), (78, 76, 66, 34)):
        c.bar(*q, 5, a)
    c.rect(28, 40, 19, 5.5, d, r=2.5)
    c.bar(66, 34, 80, 31, 5, d)
    c.disc(50, 76, 6, p)


def _plane(c, a, b, d, l, p):
    c.poly([(40, 54), (62, 54), (40, 92), (30, 92)], b)
    c.poly([(42, 44), (60, 44), (42, 16), (33, 16)], b)
    c.poly([(8, 24), (18, 24), (30, 46), (14, 46)], a)
    c.poly([(8, 42), (78, 42), (90, 46), (96, 52), (90, 57), (22, 58), (12, 52)], a)
    for k in range(5):
        c.rect(34 + k * 9, 46.5, 4.5, 4, l, r=1)
    c.poly([(80, 45), (88, 47.5), (90, 50.5), (80, 50.5)], d)


def _ship(c, a, b, d, l, p):
    c.poly([(4, 66), (96, 66), (84, 92), (16, 92)], a)
    for k, f in enumerate((p, b, l, b)):
        c.rect(14 + k * 13, 52, 12, 13, f)
    for k, f in enumerate((l, p, b)):
        c.rect(14 + k * 13, 38, 12, 13, f)
    c.rect(70, 32, 14, 34, l)
    c.rect(72, 37, 10, 5, d)
    c.rect(75, 20, 5, 12, d)
    c.rect(4, 95, 92, 4, b)


def _truck(c, a, b, d, l, p):
    c.rect(3, 30, 58, 56, a, r=3)
    c.rect(3, 66, 58, 6, b)
    c.poly([(64, 44), (82, 44), (97, 64), (97, 86), (64, 86)], p)
    c.poly([(69, 50), (80, 50), (89, 64), (69, 64)], l)
    _wheels(c, (20, 80), 10.5, d, l)


def _car(c, a, b, d, l, p):
    c.poly([(3, 66), (20, 62), (34, 40), (68, 40), (83, 62), (97, 67), (97, 88), (3, 88)], a)
    c.poly([(28, 62), (38, 46), (49, 46), (49, 62)], l), c.poly([(54, 62), (54, 46), (65, 46), (75, 62)], l)
    c.rect(90, 69, 7, 6, p)
    _wheels(c, (25, 76), 11, d, l)


def _solar(c, a, b, d, l, p):
    c.disc(78, 20, 14, p)
    c.rect(47, 76, 6, 24, d), c.rect(32, 95, 36, 5, d)
    c.poly([(20, 38), (92, 38), (78, 80), (6, 80)], a)
    for k in (1, 2, 3):
        c.bar(20 + 18 * k, 38, 6 + 18 * k, 80, 1.8, l)
    for k in (1, 2):
        c.bar(20 - 14 * k / 3, 38 + 14 * k, 92 - 14 * k / 3, 38 + 14 * k, 1.8, l)


def _turbine(c, a, b, d, l, p):
    c.poly([(47.5, 36), (52.5, 36), (55, 100), (45, 100)], b)
    for t in (-90, 30, 150):
        r = math.radians(t)
        q = lambda m, off: (50 + m * math.cos(r) - off * math.sin(r), 36 + m * math.sin(r) + off * math.cos(r))
        c.poly([q(3, -2), q(14, -5), q(35, -1), q(35, 0.6), q(3, 2)], a)
    c.disc(50, 36, 5, p)


def _battery(c, a, b, d, l, p):
    c.rect(38, 8, 24, 10, d, r=2)
    c.rect(22, 16, 56, 84, d, r=8)
    c.rect(28, 22, 44, 72, l, r=4)
    for k in range(3):
        c.rect(32, 74 - k * 18, 36, 15, a if k < 2 else p, r=2)


def _bulb(c, a, b, d, l, p):
    c.disc(50, 38, 32, p)
    c.poly([(30, 60), (70, 60), (63, 77), (37, 77)], p)
    c.bar(42, 74, 42, 46, 3, d), c.bar(58, 74, 58, 46, 3, d), c.bar(42, 47, 58, 47, 3, d)
    for k in range(2):
        c.rect(36, 79 + k * 8, 28, 6, a, r=2)
    c.rect(42, 95, 16, 5, d, r=2)


def _drop(c, a, b, d, l, p):
    pts = [(50, 4)]
    pts += [(50 + 33 * math.cos(math.radians(t)), 65 + 33 * math.sin(math.radians(t))) for t in range(-28, 209, 8)]
    c.poly(pts, a)
    c.ring(50, 65, 23, 6, l, 100, 175)


def _bin(c, a, b, d, l, p):
    c.poly([(20, 32), (80, 32), (73, 100), (27, 100)], a)
    c.rect(14, 20, 72, 10, d, r=3), c.rect(40, 10, 20, 10, d, r=3)
    for x in (38, 50, 62):
        c.bar(x, 42, 50 + (x - 50) * 0.85, 90, 4.5, l)


def _plate(c, a, b, d, l, p):
    c.disc(50, 56, 34, l), c.ring(50, 56, 34, 4, a), c.ring(50, 56, 23, 2, b)
    c.disc(43, 53, 10, p), c.disc(59, 62, 8, a)
    c.poly([(48, 44), (66, 40), (63, 51)], b)
    for k in (-4, 0, 4):
        c.rect(7 + k, 24, 2.2, 18, d)
    c.rect(1.9, 40, 12.4, 5, d), c.rect(6, 40, 4, 50, d, r=2)
    c.poly([(92, 24), (98, 34), (97, 58), (91, 58)], d), c.rect(91, 56, 4.4, 34, d, r=2)


def _cup(c, a, b, d, l, p):
    c.ring(74, 58, 17, 6, a)
    c.poly([(18, 38), (74, 38), (68, 88), (24, 88)], a)
    c.rect(18, 38, 56, 7, d)
    c.rect(8, 92, 78, 7, b, r=3)
    for x in (34, 46, 58):
        c.bar(x, 30, x + 4, 14, 3.5, p)


def _crate(c, a, b, d, l, p):
    for x, y, r, f in ((22, 42, 13, p), (46, 34, 15, a), (72, 40, 14, p), (34, 26, 10, b), (60, 22, 11, a)):
        c.disc(x, y, r, f)
    c.bar(46, 21, 50, 12, 3, d), c.bar(60, 13, 64, 5, 3, d)
    for k in range(3):
        c.rect(6, 48 + k * 17.4, 88, 14.5, b if b != a else l)
    c.rect(6, 48, 8, 50, d), c.rect(86, 48, 8, 50, d)


def _book(c, a, b, d, l, p):
    c.poly([(4, 24), (48, 32), (48, 92), (4, 82)], d), c.poly([(96, 24), (52, 32), (52, 92), (96, 82)], d)
    c.poly([(9, 18), (48, 28), (48, 85), (9, 75)], l), c.poly([(91, 18), (52, 28), (52, 85), (91, 75)], a)
    for k in range(4):
        c.bar(16, 32 + k * 11, 41, 38 + k * 11, 3, b)
    c.poly([(72, 23), (81, 21), (81, 50), (76.5, 45), (72, 52)], p)


def _school(c, a, b, d, l, p):
    c.rect(48.8, 4, 2.4, 24, d), c.poly([(51, 5), (68, 10), (51, 16)], p)
    c.rect(4, 56, 92, 44, a)
    c.rect(30, 44, 40, 56, l), c.poly([(24, 46), (50, 24), (76, 46)], d)
    c.disc(50, 56, 6, p)
    c.rect(42, 74, 16, 26, d)
    for x in (9, 19, 74, 84):
        c.rect(x, 66, 7, 12, l)


def _cross(c, a, b, d, l, p):
    c.rect(12, 26, 76, 62, l, r=8)
    c.ring(50, 28, 17, 6, d, 180, 360)
    c.rect(12, 78, 76, 10, b)
    c.rect(43, 36, 14, 38, p), c.rect(31, 48, 38, 14, p)


def _factory(c, a, b, d, l, p):
    c.rect(70, 14, 10, 50, d), c.rect(84, 24, 9, 40, d), c.rect(70, 20, 10, 5, p)
    for k in range(2):
        c.poly([(4 + 31 * k, 58), (35 + 31 * k, 40), (35 + 31 * k, 60), (4 + 31 * k, 60)], b)
    c.rect(4, 58, 92, 42, a)
    for k in range(4):
        c.rect(11 + k * 16, 68, 10, 10, l)
    c.rect(76, 76, 14, 24, d)


def _house(c, a, b, d, l, p):
    c.rect(70, 16, 9, 24, d)
    c.poly([(3, 50), (50, 10), (97, 50)], a)
    c.rect(14, 50, 72, 50, l)
    c.rect(42, 66, 17, 34, p)
    c.rect(21, 60, 14, 14, b), c.rect(66, 60, 14, 14, b)


def _tower(c, a, b, d, l, p):
    c.rect(56, 34, 38, 66, b), c.rect(12, 6, 48, 94, a)
    for r in range(5):
        for k in range(3):
            c.rect(19 + k * 13, 15 + r * 14, 8, 8, p if (r, k) in ((1, 1), (3, 0)) else l)
    for r in range(4):
        c.rect(68, 43 + r * 13, 18, 6, l)
    c.rect(30, 86, 12, 14, d)


def _bag(c, a, b, d, l, p):
    c.ring(50, 32, 19, 5, d, 180, 360)
    c.poly([(16, 32), (84, 32), (92, 100), (8, 100)], a)
    c.disc(33, 42, 3.5, l), c.disc(67, 42, 3.5, l)
    c.poly([(9.7, 84), (90.3, 84), (92, 100), (8, 100)], b)
    c.disc(50, 64, 12, p)


def _tree(c, a, b, d, l, p):
    c.rect(46, 50, 8, 50, d)
    c.disc(50, 34, 30, a), c.disc(28, 52, 18, b), c.disc(72, 52, 18, a)
    c.bar(50, 74, 64, 60, 4, d)
    c.disc(60, 30, 5, p), c.disc(40, 24, 5, p)


def _server(c, a, b, d, l, p):
    for k in range(3):
        c.rect(12, 8 + k * 31, 76, 27, a if k != 1 else b, r=4)
        c.disc(24, 21.5 + k * 31, 4, p), c.disc(36, 21.5 + k * 31, 4, l)
        for q in range(3):
            c.rect(54, 14 + k * 31 + q * 6, 26, 2.8, l)


def _tablet(c, a, b, d, l, p):
    c.rect(10, 2, 80, 96, d, r=7)                           # a chart on a clipboard-sized screen: patient or client record
    c.rect(17, 10, 66, 80, l, r=2)
    c.rect(17, 10, 66, 15, a, r=2)
    c.disc(29, 38, 7, b), c.rect(41, 33, 34, 4, b), c.rect(41, 41, 24, 4, b)
    for u, v in zip([(23, 62), (36, 62), (43, 52), (52, 71), (59, 58), (64, 62)], [(36, 62), (43, 52), (52, 71), (59, 58), (64, 62), (77, 62)]):
        c.bar(*u, *v, 3.6, a)
    c.rect(23, 78, 26, 7, p, r=3), c.rect(53, 78, 24, 7, b, r=3)


def _phone(c, a, b, d, l, p):
    c.rect(24, 2, 52, 96, d, r=9)
    c.rect(29, 11, 42, 76, l, r=2)
    c.rect(33, 16, 34, 22, a, r=2)
    c.rect(33, 43, 24, 4, b), c.rect(33, 51, 34, 4, b), c.rect(33, 59, 28, 4, b)
    c.rect(33, 71, 34, 10, p, r=4)


def _laptop(c, a, b, d, l, p):
    c.rect(14, 20, 72, 54, d, r=4), c.rect(19, 25, 62, 44, l)
    c.rect(24, 31, 20, 32, a)
    for k, v in enumerate((12, 20, 28)):
        c.rect(50 + k * 9, 63 - v, 6, v, p if k == 2 else b)
    c.poly([(8, 76), (92, 76), (98, 86), (2, 86)], b)


def _parcel(c, a, b, d, l, p):
    c.rect(10, 26, 80, 72, a), c.rect(10, 26, 80, 14, b)
    c.rect(42, 26, 16, 34, p)
    c.rect(18, 78, 22, 4, l), c.rect(18, 86, 14, 4, l)


def _shield(c, a, b, d, l, p):
    c.poly([(50, 2), (90, 16), (88, 54), (74, 82), (50, 98), (26, 82), (12, 54), (10, 16)], a)
    c.poly([(50, 13), (79, 23.5), (78, 52), (67, 74), (50, 86)], b)
    c.bar(31, 50, 46, 64, 9, l), c.bar(43, 64, 71, 34, 9, l)


def _calendar(c, a, b, d, l, p):
    c.rect(8, 14, 84, 84, l, r=5), c.rect(8, 14, 84, 24, a, r=5), c.rect(8, 28, 84, 10, a)
    c.rect(26, 5, 7, 18, d, r=3), c.rect(67, 5, 7, 18, d, r=3)
    for r in range(3):
        for k in range(4):
            c.rect(17 + k * 18, 46 + r * 16, 12, 10, p if (r, k) == (1, 2) else b, r=1.5)


def _clock(c, a, b, d, l, p):
    c.disc(50, 50, 46, a), c.disc(50, 50, 36, l)
    for t in range(0, 360, 90):
        r = math.radians(t)
        c.bar(50 + 27 * math.cos(r), 50 + 27 * math.sin(r), 50 + 33 * math.cos(r), 50 + 33 * math.sin(r), 4, d)
    c.bar(50, 50, 50, 25, 5.5, d), c.bar(50, 50, 67, 60, 5.5, p), c.disc(50, 50, 5, d)


def _coins(c, a, b, d, l, p):
    for x, n in ((8, 3), (38, 5), (68, 7)):
        for k in range(n):
            c.rect(x, 90 - k * 12, 26, 10, (p if k == n - 1 and n == 7 else a) if k % 2 == 0 else b, r=4)


def _magnifier(c, a, b, d, l, p):
    c.bar(62, 62, 92, 92, 14, d)
    c.disc(42, 42, 38, a), c.disc(42, 42, 28, l)
    c.bar(29, 42, 39, 53, 7, p), c.bar(37, 53, 57, 32, 7, p)


def _handshake(c, a, b, d, l, p):
    for x, f in ((26, a), (74, b)):                      # two people, one shared piece
        c.disc(x, 22, 13, d)
        c.poly([(x - 21, 100), (x - 18, 48), (x - 8, 39), (x + 8, 39), (x + 18, 48), (x + 21, 100)], f)
    c.disc(50, 66, 14, p), c.bar(43, 66, 48, 72, 4.5, d), c.bar(47, 72, 58, 59, 4.5, d)


def _clipboard(c, a, b, d, l, p):
    c.rect(14, 10, 72, 88, a, r=5), c.rect(21, 20, 58, 71, l), c.rect(34, 3, 32, 15, d, r=4)
    for k in range(3):
        c.rect(27, 31 + k * 19, 11, 11, p if k < 2 else b, r=2), c.rect(44, 34 + k * 19, 28, 5, b)


def _gauge(c, a, b, d, l, p):
    for t0, t1, f in ((180, 236, b), (240, 296, a), (300, 360, p)):
        c.ring(50, 70, 46, 16, f, t0, t1)
    c.bar(50, 70, 77, 42, 5, d), c.disc(50, 70, 7.5, d)
    c.rect(18, 84, 64, 8, b, r=3)


def _megaphone(c, a, b, d, l, p):
    c.poly([(30, 38), (76, 12), (76, 82), (30, 58)], a)
    c.rect(10, 36, 22, 24, d, r=4), c.poly([(18, 60), (32, 60), (38, 90), (25, 90)], b)
    c.rect(75, 8, 6, 78, d, r=2)
    for y0, y1 in ((32, 25), (47, 47), (62, 69)):
        c.bar(86, y0, 98, y1, 4.5, p)


def _flag(c, a, b, d, l, p):
    c.rect(20, 4, 6, 96, d, r=2)
    c.poly([(26, 8), (90, 8), (76, 30), (90, 52), (26, 52)], p)
    c.rect(6, 94, 34, 6, a, r=2)


def _tools(c, a, b, d, l, p):
    c.bar(22, 90, 66, 34, 11, a)
    c.poly([(48, 22), (62, 10), (92, 36), (80, 50)], d)
    c.bar(78, 90, 40, 42, 9, p), c.ring(31, 31, 18, 9, b, 60, 350)


def _pin(c, a, b, d, l, p):
    c.poly([(4, 84), (30, 74), (70, 84), (96, 74), (96, 92), (70, 100), (30, 92), (4, 100)], b)
    pts = [(50 + 27 * math.cos(math.radians(t)), 32 + 27 * math.sin(math.radians(t))) for t in range(-205, 26, 8)]
    c.poly(pts + [(50, 88)], a)
    c.disc(50, 32, 12, l), c.disc(50, 32, 6, p)


def _person(c, a, b, d, l, p):
    c.disc(50, 14, 11, d)
    c.poly([(30, 34), (38, 28), (62, 28), (70, 34), (75, 62), (67, 64), (62, 46), (62, 66), (38, 66), (38, 46), (33, 64), (25, 62)], a)
    c.poly([(38, 65), (49, 65), (47, 100), (37, 100)], d), c.poly([(51, 65), (62, 65), (63, 100), (53, 100)], d)


def _chip(c, a, b, d, l, p):
    for k in (27, 44, 61):
        for x, y, w, h_ in ((k, 4, 7, 92), (4, k, 92, 7)):
            c.rect(x, y, w, h_, d)
    c.rect(16, 16, 68, 68, a, r=5), c.rect(28, 28, 44, 44, l, r=3)
    c.bar(36, 62, 45, 38, 5.5, d), c.bar(45, 38, 54, 62, 5.5, d), c.rect(39, 51, 12, 5, d), c.rect(59, 38, 6, 24, p)


def _cpu(c, a, b, d, l, p):
    for k in range(5):
        for x, y, w, h_ in ((18 + k * 14, 4, 8, 92), (4, 18 + k * 14, 92, 8)):
            c.rect(x, y, w, h_, d)
    c.rect(15, 15, 70, 70, a, r=5), c.rect(29, 29, 42, 42, l, r=3)
    c.rect(35, 35, 13, 30, d), c.rect(52, 35, 13, 13, d), c.rect(52, 52, 13, 13, p)


def _memory(c, a, b, d, l, p):
    c.rect(0, 40, 100, 44, a, r=2)
    for k in range(5):
        c.rect(5 + k * 18.6, 47, 15, 22, l)
    for k in range(16):
        c.rect(3 + k * 6, 84, 3.6, 9, d)


def _disk(c, a, b, d, l, p):
    c.rect(8, 6, 84, 92, b, r=6), c.disc(50, 46, 34, l), c.disc(50, 46, 10, d)
    c.bar(80, 86, 56, 52, 6, a), c.disc(80, 86, 7, d)


def _keyboard(c, a, b, d, l, p):
    c.rect(0, 46, 100, 50, a, r=5)
    for r in range(3):
        for k in range(8):
            c.rect(6 + k * 11.2, 53 + r * 11.5, 8.6, 8.6, p if (r, k) == (1, 7) else l, r=1.5)
    c.rect(26, 87.5, 48, 5, l, r=1.5)


def _mouse(c, a, b, d, l, p):
    c.rect(26, 20, 48, 78, a, r=24), c.rect(48.5, 20, 3, 30, d), c.rect(45, 29, 10, 17, l, r=4)
    c.bar(50, 2, 50, 20, 3.5, d)


def _scanner(c, a, b, d, l, p):
    c.poly([(10, 70), (22, 26), (98, 26), (90, 70)], b), c.rect(4, 70, 92, 27, a, r=4), c.rect(12, 75, 76, 5, l)
    c.disc(84, 89, 3.5, p)


def _barcode(c, a, b, d, l, p):
    c.poly([(8, 12), (62, 12), (72, 22), (72, 40), (62, 46), (47, 46), (55, 92), (31, 92), (22, 46), (8, 40)], a)
    c.rect(28, 86, 30, 11, d, r=4), c.rect(16, 20, 34, 9, l, r=3), c.rect(66, 18, 9, 26, d, r=2)
    c.poly([(47, 50), (56, 50), (58, 60), (49, 60)], p)
    c.poly([(77, 29), (99, 10), (99, 54), (77, 35)], p)


def _conveyor(c, a, b, d, l, p):
    c.rect(2, 62, 96, 20, d, r=10)
    for x in (12, 31, 50, 69, 88):
        c.disc(x, 72, 5.5, l)
    c.rect(12, 82, 6, 18, d), c.rect(82, 82, 6, 18, d)
    c.rect(8, 34, 32, 28, a, r=2), c.rect(20, 34, 8, 11, p), c.rect(50, 42, 24, 20, b, r=2), c.rect(59, 42, 6, 8, l)
    c.poly([(66, 14), (84, 14), (84, 6), (98, 20), (84, 34), (84, 26), (66, 26)], p)


def _van(c, a, b, d, l, p):
    c.poly([(3, 30), (8, 24), (66, 24), (82, 46), (95, 54), (97, 60), (97, 88), (3, 88)], a)
    c.poly([(61, 32), (64, 32), (76, 48), (61, 48)], l), c.rect(3, 72, 94, 5, b), c.rect(89, 62, 8, 6, p)
    c.rect(18, 38, 26, 24, l, r=2), c.rect(28, 38, 6, 10, p)
    _wheels(c, (24, 77), 11, d, l)


def _door(c, a, b, d, l, p):
    c.rect(16, 4, 68, 92, d), c.rect(23, 11, 54, 85, a), c.rect(31, 20, 38, 26, l), c.rect(48.5, 20, 3, 26, d)
    c.rect(31, 56, 38, 30, b), c.disc(70, 53, 3.6, p), c.rect(8, 95, 84, 5, d)


def _playground(c, a, b, d, l, p):
    c.bar(6, 97, 18, 20, 4, d), c.bar(30, 97, 18, 20, 4, d), c.bar(60, 20, 60, 97, 4, d), c.rect(16, 17, 46, 5, d)
    c.rect(34, 22, 1.8, 46, d), c.rect(48, 22, 1.8, 46, d), c.rect(31, 67, 22, 5, p, r=2)
    c.rect(60, 36, 20, 5, d), c.rect(76, 22, 4, 75, d)
    for y in (54, 68, 82):
        c.rect(60, y, 18, 3.4, d)
    c.poly([(79, 34), (84, 34), (92, 80), (99, 88), (99, 97), (90, 95), (79, 52)], a)


def _family(c, a, b, d, l, p):
    for x, z, f in ((25, 1.0, a), (76, 0.92, b), (51, 0.58, p)):
        y = lambda q: 98 - (98 - q) * z
        w = 14.5 * z
        c.poly([(x - w * .72, y(62)), (x - w * .08, y(62)), (x - w * .12, 98), (x - w * .66, 98)], d)
        c.poly([(x + w * .08, y(62)), (x + w * .72, y(62)), (x + w * .66, 98), (x + w * .12, 98)], d)
        c.poly([(x - w, y(32)), (x - w * .6, y(25)), (x + w * .6, y(25)), (x + w, y(32)), (x + w, y(64)), (x - w, y(64))], f)
        c.disc(x, y(13), 9.5 * (z if z > .8 else .74), d)


def _camera(c, a, b, d, l, p):
    c.rect(32, 24, 34, 16, d, r=3), c.rect(4, 34, 92, 62, a, r=7), c.rect(76, 41, 12, 7, l, r=2)
    c.disc(50, 66, 24, l), c.disc(50, 66, 17, d), c.disc(50, 66, 7, p)


def _printer(c, a, b, d, l, p):
    c.rect(24, 10, 52, 32, b), c.rect(5, 40, 90, 46, a, r=5), c.rect(16, 62, 68, 6, d), c.rect(22, 65, 56, 32, l)
    c.rect(30, 75, 40, 4, b), c.rect(30, 84, 28, 4, b), c.disc(85, 51, 3.5, p)


def _speakers(c, a, b, d, l, p):
    for x in (4, 54):
        c.rect(x, 10, 42, 88, a, r=5), c.disc(x + 21, 34, 9, l), c.disc(x + 21, 70, 16, l), c.disc(x + 21, 70, 7, d)


def _screen(c, a, b, d, l, p):
    c.rect(2, 10, 96, 68, d, r=4), c.rect(8, 16, 84, 54, l), c.rect(15, 24, 36, 7, a)
    for y, w in ((37, 62), (47, 48), (57, 56)):
        c.rect(15, y, w, 4.5, b)
    c.rect(43, 78, 14, 14, d), c.rect(26, 91, 48, 6, d, r=2)


def _snowflake(c, a, b, d, l, p):
    c.disc(50, 50, 47, a)
    for k in range(6):
        t = math.radians(k * 60)
        ux, uy = math.sin(t), -math.cos(t)
        c.bar(50, 50, 50 + 36 * ux, 50 + 36 * uy, 5, l)
        for g in (-0.8, 0.8):
            vx, vy = math.sin(t + g), -math.cos(t + g)
            c.bar(50 + 21 * ux, 50 + 21 * uy, 50 + 21 * ux + 11 * vx, 50 + 21 * uy + 11 * vy, 4, l)
    c.disc(50, 50, 6, p)


def _headset(c, a, b, d, l, p):
    c.ring(50, 50, 40, 9, d, 180, 360)
    c.rect(4, 46, 20, 36, a, r=7), c.rect(76, 46, 20, 36, a, r=7)
    c.rect(10, 52, 8, 24, b, r=3), c.rect(82, 52, 8, 24, b, r=3)
    c.bar(85, 82, 85, 93, 5, d), c.bar(87, 93, 62, 93, 5, d), c.rect(48, 87, 18, 11, p, r=5)


def _suitcase(c, a, b, d, l, p):
    c.rect(34, 6, 5, 26, d), c.rect(61, 6, 5, 26, d), c.rect(34, 4, 32, 6, d, r=2)
    c.rect(14, 28, 72, 64, a, r=7), c.rect(26, 28, 7, 64, b), c.rect(67, 28, 7, 64, b)
    c.disc(26, 95, 5, d), c.disc(74, 95, 5, d), c.rect(42, 44, 18, 13, p, r=2)


def _ball(c, a, b, d, l, p):
    c.disc(50, 52, 46, a), c.disc(50, 52, 40, l)
    star = lambda x, y, q, t: [(x + q * math.sin(math.radians(t + k * 72)), y - q * math.cos(math.radians(t + k * 72))) for k in range(5)]
    c.poly(star(50, 52, 14, 0), d)
    for k in range(5):
        t = math.radians(k * 72)
        c.bar(50 + 13 * math.sin(t), 52 - 13 * math.cos(t), 50 + 27 * math.sin(t), 52 - 27 * math.cos(t), 3.2, d)
        c.poly(star(50 + 32 * math.sin(t), 52 - 32 * math.cos(t), 8, k * 72 + 180), p if k == 1 else d)


def _mic(c, a, b, d, l, p):
    c.ring(50, 46, 31, 6, d, 0, 180)
    c.rect(35, 4, 30, 58, a, r=15)
    for k in range(3):
        c.rect(35, 20 + k * 11, 30, 4, b)
    c.rect(47, 74, 6, 18, d), c.rect(28, 90, 44, 8, p, r=3)


def _gavel(c, a, b, d, l, p):
    c.bar(46, 40, 90, 74, 10, b)
    c.poly([(16, 36), (44, 8), (62, 26), (34, 54)], a)
    c.bar(12, 34, 36, 58, 9, d), c.bar(42, 4, 66, 28, 9, d)
    c.rect(8, 86, 56, 11, p, r=3), c.rect(16, 78, 40, 9, d, r=2)


def _heart(c, a, b, d, l, p):
    pts = [(50 + 2.8 * 16 * math.sin(t) ** 3, 47 - 2.8 * (13 * math.cos(t) - 5 * math.cos(2 * t) - 2 * math.cos(3 * t) - math.cos(4 * t)))
           for t in [k * math.pi / 30 for k in range(60)]]
    c.poly(pts, a)
    c.disc(31, 32, 6.5, l)
    c.bar(30, 52, 43, 52, 5, p), c.bar(43, 52, 50, 36, 5, p), c.bar(50, 36, 57, 64, 5, p), c.bar(57, 64, 62, 52, 5, p), c.bar(62, 52, 72, 52, 5, p)


NAMES = tuple(n for n, _ in _WORDS)


_WORDS = [(n, rf"(?<![a-z])(?:{rx})") for n, rx in _WORDS]        # "current" is not "rent"


def for_text(text: str, taken: Sequence[str] = (), S=None) -> Optional[str]:
    """The first fitting object for a text that is not already taken. A deck with its own kit (kit.py) uses nothing else: flat
    drawings beside photographic cut-outs would be two styles."""
    if getattr(S, "kit", None):
        return S.kit.find(text, taken)
    t = (text or "").lower()
    for name, rx in _WORDS:
        if name not in taken and re.search(rx, t):
            return name
    return None


def first(text: str, S=None) -> Optional[str]:
    """The object whose word comes first in a text: "seven in ten schools have no library" counts schools. An object of the deck's
    own kit wins when nothing else is named before it."""
    hits = [(m.start(), i, n) for i, (n, rx) in enumerate(_WORDS) for m in [re.search(rx, (text or "").lower())] if m]
    own = getattr(S, "kit", None)
    if own:
        at, name = own.first(text)
        if name and (not hits or at <= min(hits)[0]):
            return name
    return min(hits)[2] if hits else None


def pick(texts: Sequence[str], S=None) -> Optional[List[str]]:
    """One different object per text, or None when a text has no fitting object (then draw no objects at all).
    Each text may be a (title, body) pair: the title decides first."""
    if getattr(S, "kit", None):
        return S.kit.pick(texts)
    out: List[str] = []
    for t in texts:
        head, body = (t[0], t[1]) if isinstance(t, (tuple, list)) else (t, "")
        name = for_text(head, out) or for_text(body, out)
        if not name and len(out) == len(texts) - 1 and "flag" not in out:
            name = "flag"                                  # an unnamed last step is the finish
        if not name:
            return None
        out.append(name)
    return out


def colours(S, on: str) -> dict:
    """a main, b second, d dark line, l light, p pop: all palette slots that stay visible on the slot `on`."""
    pal = S.palette
    far = lambda u, v: S._dist(pal[u], pal[v])
    lum = lambda c: scenery._lum(S, c)
    dark_on = lum(on) < 110
    neutral = ("lt1", "lt2") if dark_on else ("dk1", "dk2")
    d = neutral[0]
    light = next((c for c in (("dk2", "dk1", "lt2") if dark_on else ("lt1", "lt2")) if far(c, on) > 25 and far(c, d) > 120),
                 on)                                       # nothing suitable: the page itself shows through
    ok = [c for c in ("accent1", "accent2", "accent3", "accent6", "accent4", "accent5") if far(c, on) > 80 and far(c, d) > 60
          and far(c, light) > 60]
    vivid = lambda c: max(int(pal[c][i:i + 2], 16) for i in (0, 2, 4)) - min(int(pal[c][i:i + 2], 16) for i in (0, 2, 4))
    strong = sorted(ok, key=vivid, reverse=True) or [neutral[1]]
    a = next((c for c in ("accent1", "accent2") if c in strong and vivid(c) > 70), strong[0])
    p = next((c for c in ("accent6", *strong) if c in ok and far(c, a) > 90), d)
    b = next((c for c in ("accent3", "accent4", "accent5", "accent1", "accent2", neutral[1]) if far(c, a) > 60 and far(c, on) > 35
              and far(c, light) > 35 and c != p), neutral[1])
    return dict(a=a, b=b, d=d, l=light, p=p)


def known(name: str, S=None) -> bool:
    """A drawn object, one from the deck's kit, a picture asked for in words ("vector: hospital", "icon: signature", "3d: rocket")
    or a picture file."""
    import visuals
    own = getattr(S, "kit", None)
    return name in NAMES or bool(own and own.item(name)) or visuals.split(name)[0] != "auto" or os.path.isfile(name)


def draw(s, S, name: str, x: float, y: float, size: float, on: Optional[str] = None, one: Optional[str] = None):
    """Draw an object in the square (x, y, size), standing on the square's lower edge. on: the palette slot behind
    it. one: draw it as a silhouette in this single slot (for counting: filled versus faint).
    name can also be an object of the deck's kit or ask for a picture (see known): it is placed in the same square."""
    own = getattr(S, "kit", None)
    if one is None and own and own.item(name):
        return own.place(s, S, name, x, y, size, size, on=on)
    if one is not None and own and own.item(name):             # counted: the ones that do not count fade
        pic = own.place(s, S, name, x, y, size, size, on=on, shadow="")
        if on == "faded":
            blip = pic._element.find(".//" + h.qn("a:blip"))
            h.etree.SubElement(blip, h.qn("a:alphaModFix")).set("amt", "24000")
        return pic
    if one is None and name not in NAMES and known(name):
        import visuals
        kind, words = visuals.split(name)
        slot = on or (S.bg if isinstance(S.bg, str) else "lt1")
        try:
            path = name if kind == "auto" else visuals.get(words, S, kind, colour=max(("accent1", "accent2", "accent6"), key=lambda c: (min(3, S.contrast(c, slot)), S._dist(S.palette[c], S.palette["dk1"]) > 60)))["path"]
        except RuntimeError as e:
            own = for_text(words)
            print(f"props: {e}" + (f" Drew '{own}' instead." if own else ""))
            return draw(s, S, own, x, y, size, on) if own else None
        pic = visuals.place(s, S, path, x, y, size, size, alt=f"Picture: {words if kind != 'auto' else 'object'}")
        pic.name = "Infographic_prop_picture"
        return pic
    fn = globals().get(f"_{name}")
    if name not in NAMES or fn is None:
        raise ValueError(f"No object '{name}'. Use one of: " + ", ".join(NAMES))
    back = on or (S.bg if isinstance(S.bg, str) else "lt1")
    c = _Pen(s, x, y, size)
    k = colours(S, back)
    if one is not None:
        k = dict(a=one, b=one, d=one, l=back, p=one)
    fn(c, **k)
    c.group.shapes._recalculate_extents()                  # freeforms do not grow the group by themselves
    c.group.name = f"Infographic_prop_{name}"
    h.describe_shape(c.group, f"Flat illustration: {name}")
    return c.group
