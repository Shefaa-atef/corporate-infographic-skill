"""Correctness: nothing given to a recipe disappears, and no result is called met or missed by a guess."""
import re
import subprocess
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

import facts  # noqa: E402
import recipes as rc  # noqa: E402
import style_dna as sd  # noqa: E402


@pytest.mark.parametrize("target, actual, want", [
    ("<10 days", "10 days", "missed"), ("≤10 days", "10 days", "met"), ("≤10 days", "13 days", "missed"), ("max 10 days", "9 days", "met"),
    ("=10", "11", "missed"), ("=10", "10", "met"), ("90-95%", "98%", "missed"), ("90–95%", "95%", "met"), ("between 90% and 95%", "89%", "missed"),
    (">90%", "90%", "missed"), ("≥90%", "90%", "met"), ("at least 40", "41", "met"), ("100%", "86%", "missed"), ("100%", "100%", "met"),
    ("≤1 day", "12 hours", "met"), ("≤1 day", "30 hours", "missed"), ("1 day", "12 hours", None), ("≤1 year", "14 months", "missed"), ("≤3 months", "80 days", None),
    ("≤1,5%", "1.4%", "met"), ("≤1,5%", "1,6%", "missed"), ("≥1,500", "1,499", "missed"), ("≥1.5M", "1.6 million", "met"), ("≤$1.8M", "$1,900,000", "missed"),
    ("≤$1.8m", "€1.7m", None), ("10 days", "13 days", None), ("≤10 days", "13", None), ("≥95%", "96", "met"), ("3 of 5", "4 of 5", None),
    ("95%", "N/A", "unknown"), ("TBD", "80%", "unknown"), ("≥95%", "–", "unknown"), ("≥95%", "", "unknown"), ("95%", "not measured", "unknown"),
    ("≤١٠ أيام", "١٣ يوم", "missed"), ("لا يقل عن 90%", "٩٢٪", "met"), ("no more than 5", "5", "met"), ("less than 5 minutes", "5 min", "missed"), ("≥4.5", "4.4", "missed"),
])
def test_results_are_judged_by_operator_range_and_unit(target, actual, want):
    assert facts.judge(target, actual) == want, (facts.read(target), facts.read(actual))


def _deck(seed=12, kind="framework"):
    return rc.Deck(sd.roll_style(seed=seed), footer="Audit", topic="governance", kind=kind, material="none")


STEPS = [("Propose", "Business", "A use case"), ("Screen", "Risk", "A risk class"), ("Design", "Technology", "A design"), ("Test", "Technology", "A test report"),
         ("Approve", "Committee", "A decision"), ("Launch", "Business", "A live service"), ("Retire", "Operations", "A closing record")]
ROWS = [(f"Measure {c}", "≥90%", f"{80 + i}%") for i, c in enumerate("ABCDEFGHI")]


def test_nothing_is_left_out_silently():
    d = _deck()
    with pytest.raises(ValueError, match="Retire"):
        rc.handovers(d, "Lifecycle", "Seven stages", "one owner each", STEPS)
    with pytest.raises(ValueError, match="9 rows"):
        rc.scorecard(d, "Results", "Nine measures", "against target", ROWS)
    with pytest.raises(ValueError, match="Fifth"):
        rc.operating_model(d, "Model", "Who directs", "the work", ("Delivery", "Teams", "Build it"),
                           directs=[(n, f"{n} group", "Decides") for n in ("First", "Second", "Third", "Fourth", "Fifth")])
    assert len(d.prs.slides) == 0 and d.page == 0                 # a refused slide is not left half drawn
    rc.handovers(d, "Lifecycle", "Six stages", "one owner each", STEPS[:6])
    rc.scorecard(d, "Results", "Eight measures", "against target", ROWS[:8])
    assert len(d.prs.slides) == 2


@pytest.mark.parametrize("seed", [1, 2, 3, 4, 5, 6])
def test_a_layout_without_room_makes_way(seed, tmp_path):
    """Four dated steps do not fit the "motion" closing: another closing is drawn, with all four."""
    d = _deck(seed, "business")
    steps = [("January", "Sign the lease"), ("March", "Hire the team"), ("June", "Open the doors"), ("October", "Report the results")]
    for _ in range(5):
        s = rc.ask(d, "Approve $2M", "for the clinic", "Approve the plan.", [("$2M", "one-off"), ("38", "villages")], steps)
        assert all(facts.plain(q) in facts.on_slide(s) for st in steps for q in st)
    from pptx import Presentation
    assert len(Presentation(d.save(str(tmp_path / "a.pptx"))).slides) == 5


def test_scorecard_never_guesses():
    d = _deck()
    card = lambda *rows, **kw: rc.scorecard(d, "Results", "Results so far", "against target", rows, **kw)
    s = card(("Uptime", "≥99%", "99.5%"), ("Approval time", "<10 days", "10 days"), ("Coverage", "90-95%", "98%"), ("Training", "≥95%", "N/A"), ("Reuse", "TBD", "40%"))
    cells = [r.cells[len(r.cells) - 1].text_frame.text for r in next(sp for sp in s.shapes if sp.has_table).table.rows][1:]
    assert cells == ["✓  Met", "✕  Missed", "✕  Missed", "–  Not measured", "–  Not measured"]
    with pytest.raises(ValueError, match="does not settle"):
        card(("Approval time", "10 days", "13 days"))
    with pytest.raises(ValueError, match="says 'Met'"):
        card(("Approval time", "≤10 days", "13 days", "Met"))
    with pytest.raises(ValueError, match="no result"):
        card(("Training", "≥95%", "N/A", "Missed"))
    s = card(("Approval time", "10 days", "13 days", "Below target"), ("Reuse", "≥40%", "35%", "At risk"))
    cells = [r.cells[len(r.cells) - 1].text_frame.text for r in next(sp for sp in s.shapes if sp.has_table).table.rows][1:]
    assert cells == ["✕  Below target", "–  At risk"]


@pytest.mark.parametrize("arabic", [False, True])
def test_qa_finds_a_changed_figure(tmp_path, arabic):
    from pptx import Presentation

    from qa_check import run_qa
    d = _deck()
    t = (lambda e, a: a) if arabic else (lambda e, a: e)
    rc.scorecard(d, t("Results", "النتائج"), t("Two of three measures", "مؤشران من ثلاثة"), t("met the target", "حققا الهدف"),
                 [(t("Uptime", "التوفر"), "≥99%", "99.5%"), (t("Reviewed on time", "المراجعة في الموعد"), "100%", "86%"), (t("Approval time", "زمن الاعتماد"), t("≤10 days", "≤10 أيام"), t("9 days", "9 أيام"))],
                 words=t(("Met", "Missed"), ("تحقق", "لم يتحقق")))
    path = d.save(str(tmp_path / "s.pptx"))
    facts_file = tmp_path / "facts.txt"
    facts_file.write_text("1 | 99% | 99.5%\n100%\n86%\n10\n9\n", encoding="utf-8")
    kinds = lambda p, **kw: {i["category"] for i in run_qa(p, **kw)["issues"] if i["severity"] != "INFO"}
    assert not kinds(path, facts_path=str(facts_file)) & {"stale_bar", "status_conflict", "fact_missing", "fact_unknown"}
    prs = Presentation(path)
    cell = next(c for sp in prs.slides[0].shapes if sp.has_table for r in sp.table.rows for c in r.cells if c.text_frame.text == "86%")
    cell.text_frame.paragraphs[0].runs[0].text = "100%"
    prs.save(str(tmp_path / "bad.pptx"))
    assert {"stale_bar", "status_conflict"} <= kinds(str(tmp_path / "bad.pptx"))
    assert "fact_missing" in kinds(str(tmp_path / "bad.pptx"), facts_path=str(facts_file))


@pytest.mark.parametrize("script, args", [("api", ["scorecard"]), ("concepts", ["Uptime ≥95% من يقرر"]), ("qa_check", ["--help"]), ("web_photo", ["--help"]), ("visuals", ["--help"])])
def test_command_lines_print_on_an_old_windows_code_page(script, args):
    import os
    out = subprocess.run([sys.executable, str(SCRIPTS / f"{script}.py"), *args], capture_output=True, env={**os.environ, "PYTHONIOENCODING": "cp1252", "PYTHONUTF8": "0"})
    assert b"UnicodeEncodeError" not in out.stderr, out.stderr[-300:]
    if script == "api":
        assert out.returncode == 0 and "≤10 days" in out.stdout.decode("utf-8"), out.stderr[-300:]


@pytest.mark.parametrize("claim, first", [
    ("AI target operating model", "operating_model"), ("Accountability and oversight", "operating_model"), ("من يقرر ومن ينفذ ومن يراجع", "operating_model"),
    ("AI use-case lifecycle", "handovers"), ("دورة حياة حالة الاستخدام", "handovers"), ("AI governance scorecard", "scorecard"),
    ("Three of five KPIs missed their target", "scorecard"), ("Our market is growing", "today_vs_target"), ("Four in ten patients miss their appointment", "pictogram")])
def test_a_claim_finds_its_recipe(claim, first):
    import concepts
    assert concepts.suggest(claim)[0][1][0][1] == first


def test_three_structures_are_three_concepts_and_three_copies_are_not(tmp_path, monkeypatch):
    import concepts as cc
    import lessons as le
    from PIL import Image

    def fake(items, out):
        shots = []
        for i, (name, _) in enumerate(items):
            Image.new("RGB", (160, 90)).save(tmp_path / f"{i}.png")
            shots.append((name, str(tmp_path / f"{i}.png")))
        return shots
    monkeypatch.setattr(cc, "_render", fake)
    S = sd.roll_style(seed=4)
    lanes = lambda d: rc.handovers(d, "K", "Every stage", "has one owner", [("Idea", "Business", "Request"), ("Test", "Risk", "Score"), ("Run", "IT", "Report")])
    tree = lambda d: le.tree(d, "K", "The board", "decides", ("Board", [("Risk", []), ("IT", [])]))
    table = lambda d: rc.table(d, "K", "Who", "decides", ["Step", "Owner"], [["Idea", "Business"], ["Test", "Risk"]])
    three = [cc.Concept(n, "structure", f) for n, f in (("lanes", lanes), ("tree", tree), ("table", table))]
    assert Path(cc.compare(S, three, str(tmp_path / "a"), kind="framework")).is_file()
    with pytest.raises(ValueError, match="different ideas"):
        cc.compare(S, [cc.Concept("a", "structure", lanes), cc.Concept("b", "data", lanes)], str(tmp_path / "b"), kind="framework")


def test_arabic_slides_get_arabic_headings():
    d = _deck()
    rc.scorecard(d, "النتائج", "مؤشر واحد", "دون المستهدف", [("مدة المراجعة", "≤10 أيام", "13 يوماً"), ("التدريب", "≥80%", "غير متوفر")])
    rc.handovers(d, "المراحل", "لكل مرحلة", "مسؤول واحد", [("الفكرة", "الأعمال", "الطلب"), ("الفحص", "المخاطر", "التصنيف"), ("التشغيل", "العمليات", "التقرير")])
    text = "\n".join(facts.on_slide(s) for s in d.prs.slides)
    for word in ("المؤشر", "لم يُقَس", "لم يتحقق", "المسؤول", "ما يسلّمه"):
        assert facts.plain(word) in text, word
    assert not re.search("[a-z]{4}", text.replace("audit", ""))


def test_setup_check_believes_only_a_real_render(monkeypatch):
    import check_setup
    import render_preview

    def refused(*a, **k):
        raise PermissionError("PowerPoint may not start here")
    monkeypatch.setattr(render_preview, "find_powerpoint", lambda: "POWERPNT.EXE")
    monkeypatch.setattr(render_preview, "main", refused)
    assert check_setup.preview() == (None, "PowerPoint may not start here")
    monkeypatch.setattr(render_preview, "main", lambda *a, **k: "PowerPoint")
    assert check_setup.preview() == ("PowerPoint", None)


def test_fonts_are_found_without_fonttools(monkeypatch):
    import install_fonts
    import pptx_helpers as h
    monkeypatch.setattr(h, "font_families", lambda pattern="*": {})
    monkeypatch.setattr(install_fonts, "_known_to_system", lambda: "intertight-light(truetype) c:\\fonts\\intertight-light.ttf\nibmplexsansarabic-bold.ttf")
    assert install_fonts.installed_families() == {"Inter Tight", "IBM Plex Sans Arabic"}
