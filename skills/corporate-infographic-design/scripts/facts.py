"""Facts stay facts: every text given to a recipe is on the slide, values are read with their operator and unit, and a
result is only called met or missed when the numbers really say so. Used by recipes.py, lessons.py and qa_check.py.

    facts.judge("≤10 days", "13 days")   -> "missed"        facts.judge("90-95%", "98%")  -> "missed"
    facts.judge("<10 days", "10 days")   -> "missed"        facts.judge("1 day", "12 h")  -> None (which way is good?)
    facts.judge("≤1 day", "12 hours")    -> "met"           facts.judge("95%", "N/A")     -> "unknown"
"""
from __future__ import annotations

import copy
import functools
import re
from dataclasses import dataclass
from typing import Iterable, List, Optional

_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩٫٪−", "0123456789.%-")


def plain(text) -> str:
    """Letters and digits only, one case: how two texts are compared whatever the line breaks, runs and capitals."""
    return re.sub(r"[\W_]+", "", str(text).translate(_DIGITS)).casefold()


# ------------------------------------------------------------------------------------------- nothing is dropped
# arguments that steer the drawing and are not meant to be read on the slide
_NOT_SHOWN = {"source", "notes", "picture", "credit", "objects", "layout", "scene", "side", "drawing", "focus", "lead", "item", "unit",
              "steps_shown", "words", "decimals",
              "kicker"}                                         # the section's name: some of the deck headers do without it


def _strings(value) -> Iterable[str]:
    if isinstance(value, str):
        if value.strip():
            yield value
    elif isinstance(value, dict):
        for v in value.values():
            yield from _strings(v)
    elif isinstance(value, (list, tuple)):
        for v in value:
            yield from _strings(v)


def on_slide(slide) -> str:
    """Everything a reader can see as text on a slide, as plain()."""
    out: List[str] = []

    def walk(shapes):
        for sp in shapes:
            if sp.shape_type == 6:
                walk(sp.shapes)
            elif getattr(sp, "has_table", False) and sp.has_table:
                out.extend(c.text_frame.text for r in sp.table.rows for c in r.cells)
            elif sp.has_text_frame:
                out.append(sp.text_frame.text)
            elif getattr(sp, "has_chart", False) and sp.has_chart:
                out.extend(re.findall(r"<c:v>([^<]*)</c:v>", sp.chart._chartSpace.xml))
    walk(slide.shapes)
    return "\n".join(plain(t) for t in out)


# (recipe, argument) -> which of its texts are keys or raw code instead of words on the slide
_KEYS = {("anatomy", "parts"), ("code", "lines"), ("states", "steps"), ("scale", "obj"), ("cover", "screen"),
         ("scorecard", "headers")}


def left_out(slide, arguments: dict, recipe: str = "") -> List[str]:
    """The texts given to a recipe that cannot be read on the slide it drew."""
    seen, lost = on_slide(slide), []
    for key, value in arguments.items():
        if key == "d" or key in _NOT_SHOWN or (recipe, key) in _KEYS:
            continue
        for t in _strings(value):
            if key in ("title", "emphasis"):                    # broken over lines and boxes: every word counts
                gone = any(plain(w) not in seen for w in t.split())
            elif recipe == "ask" and key == "figures" and not re.search(r"\d", t.translate(_DIGITS)):
                gone = False                                    # a bare unit is refused by the recipe itself, aloud
            else:
                gone = bool(plain(t)) and plain(t) not in seen and plain(t) not in seen.replace("\n", "")      # "Mar 2027": a large "Mar", a small "2027"
            if gone:
                lost.append(t)
    return lost


def _take_back(d, before: dict):
    """Remove the slide a recipe just drew and forget that it did."""
    ids = d.prs.slides._sldIdLst
    last = ids[-1]
    d.prs.part.drop_rel(last.rId)
    ids.remove(last)
    for k, v in before.items():
        setattr(d, k, v)


def keeps_all(recipe):
    """A recipe either shows every text it is given or says which ones do not fit. A layout with too little room makes way
    for one with enough; when none has, it raises and draws nothing."""
    import inspect
    signature = inspect.signature(recipe)

    @functools.wraps(recipe)
    def run(d, *a, **kw):
        given = signature.bind(d, *a, **kw).arguments
        count = len(d.prs.slides)
        before = {"page": d.page, "_charts": d._charts, "_strong": d._strong, "used": list(d.used), "photos": list(d.photos),
                  "_uses": dict(d._uses), "_shown": set(d._shown)}
        pinned, d.offered = dict(d.layouts), {}
        try:
            slide = recipe(d, *a, **kw)
        except Exception:
            if len(d.prs.slides) == count + 1:                  # a refused slide is not left half drawn
                _take_back(d, before)
            raise
        if len(d.prs.slides) != count + 1:
            return slide
        lost = left_out(d.prs.slides[count], given, recipe.__name__)
        if not lost:
            return slide
        tries = [(job, o) for job, options in d.offered.items() if job not in pinned for o in options][:12]
        try:
            for job, option in tries:
                _take_back(d, {k: copy.copy(v) for k, v in before.items()})
                d.layouts = {**pinned, job: option}
                slide = recipe(d, *a, **kw)
                if not left_out(d.prs.slides[count], given, recipe.__name__):
                    return slide
        finally:
            d.layouts = pinned
        _take_back(d, before)
        raise ValueError(f"{recipe.__name__}: too much for one slide, these would be missing: " + "; ".join(repr(t[:60]) for t in lost[:6])
                         + (f" and {len(lost) - 6} more" if len(lost) > 6 else "") + ". Split the content over two slides or shorten it yourself; "
                         "nothing is left out silently.")
    return run


def cli_text():
    """Windows consoles and pipes with an old code page (cp1252) cannot print "≤" or Arabic: print UTF-8 instead of stopping."""
    import sys
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure") and (stream.encoding or "").lower().replace("-", "") != "utf8":
            stream.reconfigure(encoding="utf-8", errors="replace")


def guard(module):
    """Put keeps_all around every public recipe of a module (its first parameter is the deck d)."""
    import inspect
    for name, f in list(vars(module).items()):
        if inspect.isfunction(f) and f.__module__ == module.__name__ and not name.startswith("_") and next(iter(inspect.signature(f).parameters), "") == "d":
            setattr(module, name, keeps_all(f))


# ------------------------------------------------------------------------------------------- values with a meaning
@dataclass
class Value:
    """lo..hi (equal for one number) in the base unit; op: "<" "<=" ">" ">=" "=" or "" when the text does not say."""
    lo: float
    hi: float
    unit: str = ""
    op: str = ""


_OPS = [  # longer phrases first
    (r"no more than|not more than|not exceed\w*|at most|up to|maximum( of)?|max\.?|≤|<=|لا يزيد عن|لا تزيد عن|لا يتجاوز|حد أقصى|بحد أقصى|كحد أقصى|على الأكثر", "<="),
    (r"no less than|not less than|no fewer than|at least|minimum( of)?|min\.(?!\w)|\bmin(?= \d)|≥|>=|لا يقل عن|لا تقل عن|حد أدنى|بحد أدنى|كحد أدنى|على الأقل|(?<=\d)\s*\+(?!\d)", ">="),
    (r"less than|fewer than|under|below|<|أقل من|دون", "<"),
    (r"more than|greater than|over|above|>|أكثر من|أعلى من", ">"),
    (r"exactly|equal to|=|بالضبط", "="),
]
_TIME = {"second": 1 / 60, "sec": 1 / 60, "s": 1 / 60, "minute": 1, "min": 1, "hour": 60, "hr": 60, "h": 60, "day": 1440, "d": 1440, "week": 10080, "wk": 10080,
         "ثانية": 1 / 60, "دقيقة": 1, "دقائق": 1, "ساعة": 60, "ساعات": 60, "يوم": 1440, "يوما": 1440, "أيام": 1440, "أسبوع": 10080, "أسبوعا": 10080,
         "أسابيع": 10080}
_MONTHS = {"month": 1, "mo": 1, "quarter": 3, "year": 12, "yr": 12, "شهر": 1, "شهرا": 1, "أشهر": 1, "شهور": 1, "سنة": 12, "سنوات": 12, "عام": 12}
_MASS, _LENGTH = {"g": 0.001, "gram": 0.001, "kg": 1, "tonne": 1000, "ton": 1000, "t": 1000}, {"mm": 0.001, "cm": 0.01, "metre": 1, "meter": 1, "km": 1000}
_TIMES = {"k": 1e3, "thousand": 1e3, "ألف": 1e3, "m": 1e6, "mn": 1e6, "million": 1e6, "مليون": 1e6, "bn": 1e9, "b": 1e9, "billion": 1e9, "مليار": 1e9}
_NONE = re.compile(r"^\W*(n\s*/?\s*a|not (available|measured|assessed|reported|applicable|yet)|tb[cda]|to be (confirmed|defined|decided)|unknown|none|pending|no data|غير متوفر|غير متاح|لم ي?قس|غير محدد|لا يوجد)?\W*$", re.I)
_NUMBER = r"-?\d[\d.,\u00a0\u202f']*"


def _number(text: str) -> Optional[float]:
    """1,500 and 1.234.567 and 1 500 are thousands; 1,5 and 0,125 and 1.5 are decimals. "1.500" stays 1.5 as in English."""
    t = re.sub(r"[\u00a0\u202f']", "", text).rstrip(".,")
    if "," in t and "." in t:                                   # the last separator is the decimal one
        dec = max(t.rfind(","), t.rfind("."))
        t = re.sub(r"[.,]", "", t[:dec]) + "." + t[dec + 1:]
    elif t.count(",") > 1 or re.fullmatch(r"-?[1-9]\d{0,2},\d{3}", t):
        t = t.replace(",", "")
    elif t.count(".") > 1:
        t = t.replace(".", "")
    else:
        t = t.replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return None


def missing(text) -> bool:
    """Is there no result (N/A, TBD, a dash, nothing)? That is not a missed target."""
    return bool(_NONE.match(str(text)))


def read(text) -> Optional[Value]:
    """A target or a result as numbers, or None when it cannot be read for certain."""
    t = " ".join(re.sub("[\u064b-\u0652]", "", str(text)).translate(_DIGITS).split()).replace("–", "-").replace("—", "-")
    if missing(t):
        return None
    low, op = t.casefold(), ""
    for rx, name in _OPS:
        if re.search(rf"(?<![^\W\d_])(?:{rx})" if rx[0].isalpha() else rx, low):
            op = name
            break
    if op:
        low = re.sub(rx, " ", low)
    span = re.search(rf"({_NUMBER})\s*([^\W\d_]+|%)?\s*(?:-|\bto\b|\band\b|إلى)\s*[$€£]?\s*({_NUMBER})", low)
    nums = re.findall(rf"(?<![\w.,]){_NUMBER}", low) if not span else [span.group(1), span.group(3).lstrip("-")]
    if len(nums) != (2 if span else 1):
        return None                                             # "3 of 5", two numbers without a relation: not ours to guess
    vals = [_number(n) for n in nums]
    if None in vals or (span and (op or vals[0] > vals[1])):
        return None
    rest = re.sub(rf"{_NUMBER}|\b(to|and|between|of|the|من|بين|إلى)\b|[-()]", " ", low)
    money = "".join(re.findall(r"[$€£¥]|\b(?:usd|eur|gbp|jod|sar|aed|jd)\b", rest))
    rest = re.sub(r"[$€£¥]|\b(usd|eur|gbp|jod|sar|aed|jd)\b", " ", rest)
    words = list(dict.fromkeys(re.findall(r"%|[^\W\d_]+", rest)))
    times, unit = 1.0, ""
    if words and words[0] in _TIMES and (words[0] not in ("m", "b") or money):
        times = _TIMES[words.pop(0)]
    name = " ".join(words)
    one = name[:-1] if len(name) > 2 and name.endswith("s") and name.isascii() else name
    for table, base in ((_TIME, "time"), (_MONTHS, "months"), (_MASS, "mass"), (_LENGTH, "length")):
        if not money and (one in table or name in table):
            times, unit = times * table.get(one, table.get(name)), base
            break
    else:
        unit = (money + " " + ("%" if one in ("percent", "per cent", "بالمئة", "بالمائة") else one)).strip()
    lo, hi = vals[0] * times, vals[-1] * times
    return Value(lo, hi, unit, op or ("range" if span else ""))


def comparable(target: Optional[Value], actual: Optional[Value]) -> bool:
    """The same unit, or one of the two leaves it out ("≤95%" and "86"). Never for a time: "≤1 day" against a bare "12" may be hours."""
    if not target or not actual:
        return False
    a, b = target.unit, actual.unit
    return a == b or (not a or not b) and not {a, b} & {"time", "months", "mass", "length"}


def judge(target, actual) -> Optional[str]:
    """"met", "missed", "unknown" (no result or no target yet), or None when the texts do not settle it: another unit, or a
    target that does not say whether more or less is good. Percentages up to 100 without a sign count as "at least"."""
    if missing(target) or missing(actual):
        return "unknown"
    t, a = read(target), read(actual)
    if not comparable(t, a) or a.lo != a.hi or a.op not in ("", "="):
        return None
    v, eps = a.lo, 1e-9 * max(1.0, abs(t.hi))
    if t.op == "range":
        ok = t.lo - eps <= v <= t.hi + eps
    elif t.op in ("<", "<=", ">", ">=", "="):
        ok = {"<": v < t.hi - eps, "<=": v <= t.hi + eps, ">": v > t.lo + eps, ">=": v >= t.lo - eps, "=": abs(v - t.lo) <= eps}[t.op]
    elif abs(v - t.lo) <= eps or t.unit == "%" and t.lo == 100:
        ok = v >= t.lo - eps
    else:
        return None
    return "met" if ok else "missed"


def ratio(target, actual) -> Optional[float]:
    """Actual as a share of a single-number target, for a bar; None when that would compare unlike things."""
    t, a = read(target), read(actual)
    if not comparable(t, a) or t.op == "range" or a.lo != a.hi or t.lo <= 0 or a.lo < 0:
        return None
    return a.lo / t.lo


_GOOD = re.compile(r"^\W*(met|achieved|reached|on (target|track)|pass(ed)?|done|within (target|limit)|exceeded|above target|yes|محقق|تحقق|متحقق|تم|ضمن الهدف|ناجح)\W*$", re.I)
_BAD = re.compile(r"^\W*(missed|not met|not achieved|below target|behind|off (target|track)|failed?|over (the )?limit|above limit|late|breached|no|لم يتحقق|غير محقق|غير متحقق|تحت الهدف|دون الهدف|متأخر|فات)\W*$", re.I)


def state(word: str, words=()) -> str:
    """What a status text means: met | missed | neutral ("At risk", "Partly", "Not measured" ...). words: the deck's own pair."""
    w = plain(word)
    if words and w == plain(words[0]):
        return "met"
    if len(words) > 1 and w == plain(words[1]):
        return "missed"
    return "met" if _GOOD.match(word) else "missed" if _BAD.match(word) else "neutral"
