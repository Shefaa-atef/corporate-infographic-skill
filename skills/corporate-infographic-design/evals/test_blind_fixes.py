"""Regression tests for the problems a cold blind test found (Dec 2026)."""
import inspect
import re
import sys
import unittest
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

sys.path.insert(0, str(Path(__file__).resolve().parent))

import shape_library as sl  # noqa: E402
from pictures import photo_jpg  # noqa: E402
import style_dna as sd  # noqa: E402


class BlindTestFixes(unittest.TestCase):
    def test_emphasis_colour_differs_from_ink(self):
        # color_word must never resolve to an accent that is the ink colour (cocoa-blush, acid-mono, butter-ink)
        for name in sd.PALETTES:
            S = sd.roll_style(seed=3, palette=name)
            acc = S.accent_text()
            if acc != S.ink:
                self.assertGreaterEqual(S._dist(S.palette[acc], S.palette[S.ink]), 90, name)
            if S.title_move == "color_word":
                self.assertNotEqual(acc, S.ink, name)

    def test_manifest_names_the_real_pop(self):
        for name in sd.PALETTES:
            S = sd.roll_style(seed=5, palette=name)
            self.assertIn(f"#{S.palette[S.pop]}", S.manifest(), name)

    def test_header_kind_stable_when_other_slides_change(self):
        a = sd.roll_style(seed=11)
        b = sd.roll_style(seed=11)
        b.rng.random()                        # another slide used the shared rng
        pool = [k for k in sd.HEAD_KINDS if k != "index"]
        import random
        ka = random.Random(f"{a.seed}|Same title|None").choice(pool)
        kb = random.Random(f"{b.seed}|Same title|None").choice(pool)
        self.assertEqual(ka, kb)

    def test_muted_is_settable_and_darker(self):
        S = sd.roll_style(seed=2, dark=False)
        self.assertEqual(S.muted, ("dk1", 76, 18))
        S.muted = ("dk1", 80, 20)
        self.assertEqual(S.muted, ("dk1", 80, 20))

    def test_api_card_matches_code(self):
        card = (SCRIPTS.parent / "references" / "shape-catalogue.md").read_text(encoding="utf-8")
        for fname, params in re.findall(r"\| `SL-\d+` \| `sl\.(\w+)\(([^`]*)\)` \|", card):
            fn = getattr(sl, fname)
            real = list(inspect.signature(fn).parameters)
            documented = [p.split("=")[0].strip() for p in re.split(r",\s*(?![^()]*\))", params)]
            self.assertEqual(documented, real, fname)


if __name__ == "__main__":
    unittest.main()


def test_arabic_is_measured_as_joined_letters_without_raqm():
    """Windows Pillow has no raqm and adds up stand-alone Arabic letters, about 25% too wide: markers and titles came out wrong."""
    import pytest
    from PIL import ImageFont, features
    import qa_check
    entry = qa_check._font_index().get("ibm plex sans arabic")
    if not entry or not features.check("raqm"):
        pytest.skip("needs IBM Plex Sans Arabic and a Pillow with raqm to compare with")
    path = entry["regular"]
    basic = ImageFont.truetype(path, 400, layout_engine=ImageFont.Layout.BASIC)
    true = ImageFont.truetype(path, 400)
    joined = qa_check._JoinedFont(basic, path, 400)
    for text in ("بالمياه الرمادية المعالجة", "لشروط الجودة", "الأشجار والمسؤولية", "إلى 30٪ من مياه المنشأة"):
        assert basic.getlength(text) > true.getlength(text) * 1.1
        assert abs(joined.getlength(text) / true.getlength(text) - 1) < 0.03


def test_round_ten_findings(tmp_path, capsys):
    """Wrong night-street photo, park instead of playground, a unit as a figure, a doubled "Assumption", no picture of a valve."""
    import pytest
    import drawings
    import lessons as le
    import recipes as rc
    S = sd.roll_style(seed=423237)
    d = rc.Deck(S, footer="City Council", topic="school playground park")
    rc.cover(d, "Open school playgrounds", "to families after hours", scene="park")
    assert d.scene == "playground"
    s = rc.ask(d, "Approve a pilot", "at two schools", "Open both playgrounds.", [("15", "minutes per test"), ("m³", "unit of the meter")],
               [("May 2027", "Sign."), ("Jun 2027", "Open.")], source="Planning assumptions for two schools")
    words = " ".join(sh.text_frame.text for sh in s.shapes if sh.has_text_frame).replace("\u00a0", " ")
    assert "m³" not in words and "Assumption: For two schools" in words
    assert drawings.for_topic("How heart valves work") == "valve"
    le.anatomy(d, "Valves", "Valves keep blood", "moving forward", "valve", [("open valve", "Pushed apart."), ("closed valve", "Pressed shut.")])


def test_risks_and_sums_have_several_looks_and_readable_print(tmp_path):
    """Round ten: decks looked alike (same risk table, same sum tiles) and the risk table was set in 11.5 pt."""
    import recipes as rc
    from qa_check import run_qa
    items = [("Wrong chart", "A shared tablet may still show the previous patient.", "Nurses check two patient identifiers before each dose."),
             ("System outage", "An inaccessible chart can delay a dose.", "Use approved paper backup charts. Pharmacy reconciles entries after 1 hour."),
             ("Lost tablet", "A device could expose patient records.", "IT enforces individual sign-in, automatic locking and remote wipe."),
             ("Untrained staff", "Night and relief staff may miss training.", "Ward leads verify 100% of users pass a practice round.")]
    import qa_check
    for seed in (3, 13, 30):
        d = rc.Deck(sd.roll_style(seed=seed), footer="Wards", topic="hospital ward tablets")
        fonts = d.S.fonts["body"].lower() in qa_check._font_index()       # without the deck's font the sizes are only estimated
        slides = [rc.risks(d, "Launch", "Every shift must practise", "before launch", items) for _ in range(3)]
        sums = [rc.equation(d, "Costs", "Staffing drives", "the pilot budget", [("$7,200", "Staff"), ("$480", "Supplies")], ("$7,680", "Summer cost"),
                            signs=["+"], insight="Costs range from $6,480 to $8,880.", objects=False) for _ in range(2)]
        names = {sh.name.rsplit("_", 1)[0] for s in slides + sums for sh in s.shapes if sh.name.startswith("Infographic_")}
        assert {"Infographic_risk_cards", "Infographic_risk_panel", "Infographic_equation", "Infographic_equation_ledger"} <= names
        for s in slides:
            for sh in s.shapes:
                if fonts and sh.has_text_frame and "patient" in sh.text_frame.text:
                    assert sh.text_frame.paragraphs[0].runs[0].font.size.pt >= 12.5
        bad = [i for i in run_qa(d.save(str(tmp_path / f"{seed}.pptx")))["issues"] if i["severity"] in ("ERROR", "WARNING") and i["category"] != "no_numbers"]
        assert not [i for i in bad if i["severity"] == "ERROR"], bad


def test_photo_has_two_looks_and_busy_photos_keep_clear_of_words():
    import recipes as rc
    looks = set()
    for seed in (3, 7, 8, 13):
        d = rc.Deck(sd.roll_style(seed=seed), footer="Transport", topic="trams bikes")
        busy = rc.photo(d, "Your heart beats faster", "when you ride a bike", picture=photo_jpg("bikes", "none"), side="top")
        assert any(sh.name.startswith(("Infographic_photo_split", "Infographic_picture_frame")) for sh in busy.shapes)
        s = rc.photo(d, "Trams carry more people", "than cars", picture=photo_jpg("tram"), figure=("12 min", "between trams"))
        looks |= {sh.name.rsplit("_", 1)[0] for sh in s.shapes if sh.name.startswith(("Infographic_photo", "Infographic_picture_frame"))}
    assert len(looks) > 1, looks


def test_round_eleven_decks_do_not_share_one_skeleton(tmp_path):
    """Round eleven: all four decks put the key figure in a circle with texts around it, three closed on one layout."""
    import recipes as rc
    from qa_check import run_qa
    pts = [("Route", "Link homes to the hotels.", "2 lines"), ("Hours", "Run from 11 p.m. to 5 a.m.", "6 hours"), ("Fare", "Keep the standard fare.", "$2")]
    figs, steps = [("$270,000", "city spending"), ("90%", "on-time departures")], [("March 2027", "Agree the stops"), ("June 2027", "First night")]
    centres, asks, covers = set(), set(), set()
    kinds = lambda s: {sh.name.rsplit("_", 1)[0] for sh in s.shapes if sh.name.startswith("Infographic_")}
    for seed in range(1, 13):
        d = rc.Deck(sd.roll_style(seed=seed), footer="Night buses", topic="night bus")
        covers |= {q for q in kinds(rc.cover(d, "One bus could run", "through the night", scene="nightbus")) if "cover" in q}
        a = kinds(rc.around(d, "Service", "Run one bus", "every hour", None, pts, center=("6 hours", "of service")))
        assert not any(q.startswith("Infographic_around") for q in a), a
        centres |= a
        plain = rc.around(d, "Service", "Run one bus", "every hour", None, pts)      # no figure given: none invented
        assert not any(sh.has_text_frame and sh.text_frame.text.strip() == "3" for sh in plain.shapes)
        asks |= kinds(rc.ask(d, "Approve the pilot", "for 180 nights", "Fund it within the budget.", figs, steps, source="City survey, 2026"))
        assert not [i for i in run_qa(d.save(str(tmp_path / f"{seed}.pptx")))["issues"] if i["severity"] == "ERROR"], seed
    assert {"Infographic_figure_band", "Infographic_figure_tiles", "Infographic_core_figure"} <= centres
    assert {"Infographic_ask_slip", "Infographic_ask_path", "Infographic_ask_split", "Infographic_ask_motion"} <= asks
    assert {"Infographic_cover_inset", "Infographic_cover_poster"} <= covers


def test_table_is_native_themed_and_reads_from_the_right_in_arabic(tmp_path):
    import recipes as rc
    from qa_check import run_qa
    d = rc.Deck(sd.roll_style(seed=5), footer="Buses", topic="night bus")
    s = rc.table(d, "Timetable", "Every shift ends", "just before a bus", ["Stop", "First bus", "Wait"], [["Harbour", "11:10 p.m.", "10 minutes"], ["Hospital", "12:10 a.m.", "10 minutes"]])
    shp = next(x for x in s.shapes if x.has_table)
    assert abs(shp.left / 914400 - d.S.margin) < 0.01 and "srgbClr" not in shp._element.xml
    assert run_qa(d.save(str(tmp_path / "t.pptx")))["issues"] is not None
    d = rc.Deck(sd.roll_style(seed=5), footer="المدرسة", topic="school")
    s = rc.table(d, "الجدول", "تبدأ المدارس", "بالتدريج", ["المدرسة", "الطلاب"], [["الأولى", "60"], ["الثانية", "80"]])
    tb = next(x for x in s.shapes if x.has_table).table
    assert tb.cell(1, 1).text_frame.text == "الأولى" and tb.cell(1, 0).text_frame.text == "60"


def test_payback_scenario_with_its_own_cost():
    import recipes as rc
    d = rc.Deck(sd.roll_style(seed=5), footer="Hotel", topic="hotel")
    s = rc.payback(d, "Return", "At the benchmark rate", "it pays back in 14 months", 400, [("Benchmark", 350), ("Full limit, half the savings", 175, 600)], years=4, unit="$")
    words = " ".join(sh.text_frame.text for sh in s.shapes if sh.has_text_frame)
    assert "+$100" in words and "-$600" in words                    # 4 x 175 - 600, from its own start


def test_round_twelve_covers_show_their_subject(tmp_path):
    """Round twelve: a pool got a brick stack, a kitchen got market stalls, a four-day week got an office block and a loose number."""
    import recipes as rc
    import scenery
    from qa_check import run_qa
    for topic, kind in (("Renovate the public swimming pool", "pool"), ("Try a four-day work week", "week"), ("Cut water use in your restaurant kitchen", "kitchen"),
                        ("أسبوع العمل من أربعة أيام", "week"), ("تقليل المياه في مطبخ المطعم", "kitchen")):
        assert scenery.for_topic(topic) == kind, topic
    for seed in (3, 5, 8, 23):
        S = sd.roll_style(seed=seed)
        d = rc.Deck(S, footer="Plans", topic="payroll")
        for title in (("Fund the public pool", "for everyone"), ("Test a four-day week", "at full pay"), ("Cut water use in the", "restaurant kitchen")):
            s = rc.cover(d, *title, "A proposal", figure=("$5M", "limit"))
            assert any(sh.name.startswith("Infographic_scenery_") for sh in s.shapes), title
        for _ in range(2):
            s = rc.cover(d, "Give every team", "one clear budget", "A proposal", figure=("$5M", "limit"), scene="none")
            names = [sh.name for sh in s.shapes]
            assert any(n.startswith(("Infographic_cover_panel", "Infographic_cover_ground", "Infographic_cover_streaks")) for n in names), names
        assert not [i for i in run_qa(d.save(str(tmp_path / f"{seed}.pptx")))["issues"] if i["severity"] == "ERROR" and i["category"] != "no_numbers"]


def test_money_sources_and_phone_screens_read_right():
    import recipes as rc
    assert rc._money(-5000, "$k") == "-$5M" and rc._money(1002, "$k", sign=False) == "$1,002k"
    d = rc.Deck(sd.roll_style(seed=8), footer="الإدارة", topic="clinic")
    s = rc.around(d, "التجربة", "تتيح الرسالة للمريض", "تغيير موعده", "smartphone", [("قبل", "تصل الرسالة.", "1"), ("بعد", "يسجل الرد.", "2")], screen=["موعد", "بعد يومين", "تأكيد"])
    pic = next(sh for sh in s.shapes if sh.shape_type == 13)
    parts = [sh for sh in s.shapes if sh.name.startswith("Screen_")]
    assert parts and all(pic.left <= sh.left and sh.left + sh.width <= pic.left + pic.width for sh in parts)
    tick = next(sh for sh in parts if sh.name == "Screen_tick")
    assert 'flipH="1"' not in tick._element.xml
    d = rc.Deck(sd.roll_style(seed=5), footer="Kitchen", topic="kitchen")
    s = rc.compare(d, "Water", "New steamers", "use less", [("Old", 40, "40"), ("New", 3, "3")], source="U.S. EPA WaterSense • Operating days are assumptions")
    assert any(sh.has_text_frame and sh.text_frame.text.startswith("Source: U.S. EPA") for sh in s.shapes)
