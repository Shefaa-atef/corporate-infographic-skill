"""Design judgment: draw one slide several ways, look at them side by side, keep the one that explains it best.

The seed gives a deck its look. It must not decide how the important slides explain their point. For the two to four
slides that carry the decision, draw at least three concepts from different families and choose with your eyes:

    data       the figures themselves, drawn to scale (columns, bars, a payback line)
    subject    the thing the slide is about, with the message on or around it (photo, cut-out, scene, drawing)
    structure  how the parts belong together (steps, a route, a tree, inputs and outputs, a table)

    python scripts/concepts.py "Four in ten patients miss their appointment"      # which concepts to try

    import concepts as cc
    cc.compare(S, [
        cc.Concept("counted people", "data", lambda d: rc.pictogram(d, ...)),
        cc.Concept("empty waiting room", "subject", lambda d: rc.photo(d, ...)),
        cc.Concept("where the reminder fails", "structure", lambda d: rc.process(d, ...)),
    ], "work/concepts/slide03", topic="missed appointments")          # writes sheet.jpg and prints what to check
    cc.layouts(S, lambda d: rc.timeline(d, ...), "work/concepts/slide07")     # one recipe in each of its layouts
    d.layouts["timeline"] = "band"                                    # build the deck with the layout you chose
"""
from __future__ import annotations

import copy
import os
import re
import sys
from dataclasses import dataclass
from typing import Callable, Optional, Sequence

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

FAMILIES = ("data", "subject", "structure")

# what the sentence claims -> (words that give it away, three ways to show it: family, recipe, the picture it makes)
RELATIONS = {
    "results against targets": (r"\b(kpis?|scorecard|targets?(?! (operating|state|model))|sla|performance|on track|off track|objectives?|okrs?|baseline)\b|مؤشر|مؤشرات|المستهدف|بطاقة الأداء|الأهداف",
                                [("structure", "scorecard", "each measure with its gap to the target drawn to scale, the misses standing out"),
                                 ("data", "today_vs_target", "today and the goal on one line per measure"),
                                 ("subject", "numbers", "the one missed target that needs a decision, at poster size")]),
    "a model of roles": (r"\b(operating model|target model|governance|oversight|accountab\w+|three lines|lines of defen[cs]e|mandate|who (directs|decides|checks|approves|does|owns|runs))\b"
                         r"|حوكمة|نموذج التشغيل|النموذج التشغيلي|المساءلة|الإشراف|من (يقرر|ينفذ|يراجع|يعتمد)",
                         [("structure", "operating_model", "the work as the largest part; who directs it, checks it from outside and carries it"),
                          ("structure", "tree", "who answers to whom, the decider coloured (lessons.tree)"),
                          ("subject", "around", "the thing being run in the middle, each role at its place around it"),
                          ("structure", "table", "decisions down the side, roles across, one decider per row")]),
    "work that changes hands": (r"\b(life ?cycle|hand(s|ed|ing)?.?(over|off)s?|handovers?|end.to.end|workflow|stage.?gates?|pipeline|owner per|one owner|each stage)\b|دورة حياة|تسليم|سير العمل|من البداية إلى النهاية",
                                [("structure", "handovers", "one lane per owner, the work crossing from lane to lane"),
                                 ("structure", "process", "what each stage does to the thing itself"),
                                 ("data", "timeline", "the stages at their true length, with the gate at the end of each")]),
    "part of a whole": (r"\b(\d+ (in|of|out of) \d+|(one|two|three|four|five|six|seven|eight|nine) (in|out of) \w+|half|third|quarter|share|most|majority|percent)\b|\d\s?%|نسبة|نصف|ثلث|(?<!لل)(?<!ال)ربع|معظم|من كل",
                        [("data", "pictogram", "count the real things: ten people, four coloured"),
                         ("subject", "photo", "the one that is missing: an empty chair, a closed door"),
                         ("structure", "share", "one bar cut where the story is, the rest grey")]),
    "a change": (r"\b(from .+ to|double|triple|halve|cuts?|reduc\w+|increas\w+|rais\w+|grow\w*|faster|fewer|less|more|by 20\d\d)\b|من .+ إلى|خفض|تقليل|زيادة|مضاعفة",
                 [("data", "today_vs_target", "today and the goal on one line per measure"),
                  ("subject", "around", "the thing itself, with what changes on it"),
                  ("structure", "bridge", "what adds and what removes, step by step to the result")]),
    "a comparison": (r"\b(than|versus|vs|against|compared|option|cheaper|better|either)\b|مقارنة|أفضل من|أقل من|أكثر من|خيار",
                     [("data", "compare", "the options side by side, true to scale"),
                      ("subject", "compare", "the two real objects next to each other (objects=)"),
                      ("structure", "table", "options against the criteria that decide, the winner marked")]),
    "an order of steps": (r"\b(steps?|process|then|first|stages?|phases?|journey|how we|roll ?out|moves|onboard\w*)\b|خطوات|مراحل|رحلة|ثم",
                          [("structure", "process", "each step does a visible thing to the object"),
                           ("subject", "route", "the real path, with its stops"),
                           ("data", "timeline", "the steps at their true dates, long ones long")]),
    "a cause": (r"\b(because|causes?|caused|drives?|driven|due to|leads? to|why|depends|results? in)\b|بسبب|سبب|يؤدي|لأن",
                [("structure", "system", "what goes in, what works on it, what comes out"),
                 ("data", "equation", "the factors multiplied into the result"),
                 ("subject", "around", "the thing in the middle, the causes where they act on it")]),
    "who decides or does": (r"\b(owns?|owner|roles?|responsib\w+|decides?|approv\w+|governance|committee|team|reports? to|organi[sz]\w+|policy|escalat\w+)\b|حوكمة|مسؤول|لجنة|فريق|صلاحيات|سياسة|أدوار",
                            [("structure", "tree", "who answers to whom, the decider coloured (lessons.tree)"),
                             ("structure", "table", "decisions down the side, roles across, one decider per row"),
                             ("subject", "process", "one real case followed from desk to desk")]),
    "money coming back": (r"\b(pays? (back|for)|payback|return|saves?|savings?|break.?even|roi|invest\w*)\b|استرداد|توفير|عائد|استثمار",
                          [("data", "payback", "money out, money back, and the month they cross"),
                           ("structure", "bridge", "gains up, costs down, what is left"),
                           ("subject", "equation", "one unit's sum: a bike, its rides, its fare (objects=)")]),
    "a place": (r"\b(where|city|cities|district|region|site|station|route|map|across|countries|village\w*)\b|أين|مدينة|منطقة|محطة|قرية|مواقع",
                [("subject", "hand-built", "the place itself: its map or section, with the figures where they belong"),
                 ("structure", "route", "the line and its stops"),
                 ("data", "numbers", "the places as columns, sized by the measure")]),
    "how a thing works": (r"\b(works?|inside|parts?|made of|mechanism|anatomy|components?|architecture|platform)\b|كيف يعمل|أجزاء|مكونات|منصة",
                          [("subject", "product", "the real object with its parts named (lessons.anatomy for bodies and machines)"),
                           ("structure", "system", "inputs, the working parts, outputs"),
                           ("data", "scale", "its key measures on one line")]),
    "a danger": (r"\b(risks?|fail\w*|threat\w*|delay\w*|lose|loses|lost|danger|miss(es|ed)?)\b|خطر|مخاطر|فشل|تأخير|خسارة|هدر",
                 [("structure", "risks", "each risk joined to its answer"),
                  ("data", "equation", "what one failure costs, times how often"),
                  ("subject", "photo", "the moment it goes wrong")]),
}
_FALLBACK = ("one strong fact", [("data", "numbers", "the figure at poster size with the one thing that explains it"),
                                 ("subject", "around", "the subject large, the facts where they belong on it"),
                                 ("structure", "process", "what leads to it, in order")])

QUESTIONS = ("Cover the title: does the picture alone still say the claim?",
             "Swap the topic: would this slide fit any other company? Then it is a template, not an idea.",
             "Which is understood first at thumbnail size?",
             "Is every size, length and count true to its number?",
             "What can be taken away without losing the message?")


@dataclass
class Concept:
    name: str                                               # the idea in three or four words
    family: str                                             # data | subject | structure
    draw: Callable                                          # draws exactly one slide on the deck it is given


def suggest(claim: str, n: int = 2) -> list:
    """What the claim says -> [(relation, [(family, recipe, picture), ...]), ...], the closest relation first."""
    low = claim.lower()
    hits = [(len(re.findall(rx, low)), name) for name, (rx, _) in RELATIONS.items()]
    names = [name for k, name in sorted(hits, key=lambda q: -q[0]) if k][:n]
    return [(name, RELATIONS[name][1]) for name in names] or [_FALLBACK]


def _deck(S, topic, kind, footer):
    import recipes as rc
    return rc.Deck(copy.deepcopy(S), footer=footer or topic or "Concept", topic=topic, kind=kind)


def _facts(path: str) -> str:
    """What can be measured: errors and warnings of the QA script, the words, the smallest type."""
    from pptx import Presentation

    import qa_check
    skip = {"no_numbers", "no_business_case"}
    issues = [i for i in qa_check.run_qa(path)["issues"] if i["category"] not in skip]
    errors = sorted({i["category"] for i in issues if i["severity"] == "ERROR"})
    warns = sorted({i["category"] for i in issues if i["severity"] == "WARNING"})
    words, small = 0, 99.0
    for sp in qa_check._iter_shapes(Presentation(path).slides[0].shapes):
        if sp.has_text_frame:
            words += len(sp.text_frame.text.split())
            small = min([small] + [r.font.size.pt for p in sp.text_frame.paragraphs for r in p.runs if r.font.size and r.text.strip()])
    out = [f"{words} words", f"smallest type {small:g} pt"]
    if errors:
        out.append("ERRORS " + ", ".join(errors))
    if warns:
        out.append("warnings " + ", ".join(warns))
    return "; ".join(out)


def _sheet(shots: Sequence, out: str, w: int = 900) -> str:
    from PIL import Image, ImageDraw, ImageFont
    cols = 2 if len(shots) in (2, 4) else 3
    rows, hgt, gap, bar = -(-len(shots) // cols), w * 9 // 16, 16, 40
    im = Image.new("RGB", (cols * (w + gap) + gap, rows * (hgt + bar + gap) + gap), (232, 232, 236))
    d, font = ImageDraw.Draw(im), ImageFont.load_default(24)
    for i, (label, path) in enumerate(shots):
        x, y = gap + i % cols * (w + gap), gap + i // cols * (hgt + bar + gap)
        d.text((x, y + 6), label, fill=(20, 20, 30), font=font)
        with Image.open(path) as q:
            im.paste(q.convert("RGB").resize((w, hgt), Image.LANCZOS), (x, y + bar))
    im.save(out, quality=88)
    return out


def _render(items: Sequence, out_dir: str) -> list:
    """items: (label, deck) with one slide each -> [(label, png)]."""
    import contextlib
    import io

    import render_preview
    shots = []
    for i, (label, d) in enumerate(items, 1):
        if len(d.prs.slides) != 1:
            raise ValueError(f"concept '{label}' drew {len(d.prs.slides)} slides; draw exactly one")
        sub = os.path.join(out_dir, f"{i}")
        path = d.save(os.path.join(out_dir, f"{i}.pptx"))
        with contextlib.redirect_stdout(io.StringIO()):
            render_preview.main(path, sub, 1200)
        print(f"  {i}. {label}: {_facts(path)}")
        shots.append((f"{i}  {label}", os.path.join(sub, "slide01.png")))
    return shots


def compare(S, concepts: Sequence[Concept], out_dir: str, topic: str = "", kind: str = "business", footer: str = "") -> str:
    """Draw every concept as one slide in the deck's style and put them on one sheet (returned path). Two to six
    concepts that differ in idea: three charts of the same table are one concept, while a tree, a matrix and lanes are three, although
    all are structures. Roles and rules need no invented figure for a data concept. Then LOOK at the sheet and choose."""
    if len(concepts) < 2:
        raise ValueError("Give at least two concepts, better three. For example Concept('bars', 'data', lambda d: ...), "
                         "Concept('the ward at night', 'subject', ...), Concept('lanes', 'structure', ...)")
    for c in concepts:
        if c.family not in FAMILIES:
            raise ValueError(f"concept '{c.name}': family must be one of {FAMILIES}")
    os.makedirs(out_dir, exist_ok=True)
    print("concepts.compare:")
    decks = []
    for c in concepts:
        d = _deck(S, topic, kind, footer)
        c.draw(d)
        decks.append((f"{c.name} ({c.family})", d))
    ideas = {tuple(d.used) or tuple(sorted({sp.name for s in d.prs.slides for sp in s.shapes})) for _, d in decks}
    if len(ideas) < len(decks):
        raise ValueError(f"{len(decks)} concepts, but only {len(ideas)} different ideas: two of them are the same recipe. Styling and wording do not "
                         "count; show the point in another way (concepts.layouts compares the layouts of one recipe)")
    path = _sheet(_render(decks, out_dir), os.path.join(out_dir, "sheet.jpg"))
    print(f"Open {path} and answer:\n" + "\n".join(f"  - {q}" for q in QUESTIONS))
    print("Choose one, or join the best parts of two. Write the choice and the reason in design-plan.md; an ERROR above rules a concept out until it is fixed.")
    return path


def layouts(S, draw: Callable, out_dir: str, topic: str = "", kind: str = "business", footer: str = "", job: Optional[str] = None) -> dict:
    """One recipe with its real content in every layout it has, on one sheet. Returns {"sheet": path, "layouts": {n: {job: layout}}};
    put the chosen one in d.layouts. job: which choice to vary when a recipe makes several (default: each)."""
    os.makedirs(out_dir, exist_ok=True)
    probe = _deck(S, topic, kind, footer)
    draw(probe)
    todo = [{j: o} for j, opts in probe.offered.items() if job in (None, j) and len(opts) > 1 for o in opts]
    if not todo:
        raise ValueError(f"This recipe has one layout for this content (choices: {probe.offered}). Compare concepts instead.")
    decks, seen = [], {}
    for pick in todo:
        d = _deck(S, topic, kind, footer)
        d.layouts.update(pick)
        draw(d)
        key = tuple((sp.name, sp.left, sp.top, sp.width, sp.height) for sp in d.prs.slides[0].shapes)
        if key in seen:                                     # another choice led to the same slide
            continue
        seen[key] = pick
        decks.append((", ".join(f"{k} = {v}" for k, v in pick.items()), d))
    print("concepts.layouts:")
    path = _sheet(_render(decks, out_dir), os.path.join(out_dir, "sheet.jpg"))
    print(f"Open {path}, choose, then build with d.layouts.update(...)")
    return {"sheet": path, "layouts": {i: p for i, p in enumerate(seen.values(), 1)}}


def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("claim", help="the slide's takeaway sentence")
    a = ap.parse_args(argv)
    for name, ways in suggest(a.claim):
        print(f"This says: {name}")
        for fam, recipe, picture in ways:
            print(f"  {fam:<10} {recipe:<16} {picture}")
    print("Draw three that differ in idea, not in styling: concepts.compare(S, [Concept(name, family, lambda d: ...), ...], out_dir)")


if __name__ == "__main__":
    import facts
    facts.cli_text()
    main()
