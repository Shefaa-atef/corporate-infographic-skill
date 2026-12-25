"""Style DNA randomiser + shape library: determinism, variety, theme-only colours, every shape builds."""
import os
import re
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

sys.path.insert(0, str(Path(__file__).resolve().parent))

import shape_library as sl  # noqa: E402
from pictures import cutout_png, photo_jpg  # noqa: E402
import style_dna as sd  # noqa: E402
from qa_check import run_qa  # noqa: E402

STEPS = [("01", "Plan", "Agree goals"), ("02", "Build", "Ship the core"), ("03", "Pilot", "Two teams"),
         ("04", "Scale", "Everyone")]
PARTS = [(t, b) for _, t, b in STEPS]


class StyleDNATests(unittest.TestCase):
    def test_same_seed_same_style(self):
        self.assertEqual(sd.roll_style(seed=42).signature(), sd.roll_style(seed=42).signature())

    def test_seeds_give_varied_decks(self):
        sigs = {sd.roll_style(seed=i).signature() for i in range(30)}
        palettes = {sd.roll_style(seed=i).palette_name for i in range(30)}
        types = {sd.roll_style(seed=i).type_name for i in range(30)}
        self.assertEqual(len(sigs), 30)
        self.assertGreaterEqual(len(palettes), 8)
        self.assertGreaterEqual(len(types), 4)

    def test_manifest_reproduces_roll_with_mood(self):
        S = sd.roll_style(mood="warm")
        self.assertEqual(sd.roll_style(**S.roll_args).signature(), S.signature())
        self.assertIn("mood='warm'", S.manifest())

    def test_color_word_title_move_is_always_visible(self):
        for i in range(60):
            S = sd.roll_style(seed=i)
            if S.title_move == "color_word":
                self.assertNotEqual(S.accent_text(), S.ink, S.palette_name)

    def test_title_emphasis_visible_on_inverted_cards(self):
        for i in range(80):
            S = sd.roll_style(seed=i)
            if S.surface != "inverted":
                continue
            card_bg = "lt1" if S.card_ink == "dk1" else "dk1"
            k = S.accent_text(bg=card_bg)
            self.assertNotEqual(S.palette.get(k, k), S.palette[card_bg], (i, S.palette_name))

    def test_house_taste_weights_and_uniform_option(self):
        from collections import Counter
        c = Counter(sd.roll_style(seed=i).palette_name for i in range(200))
        self.assertGreater(c["royal-lime"], c["violet-lime"])
        S = sd.roll_style(seed=5, taste=None)
        self.assertEqual(sd.roll_style(**S.roll_args).signature(), S.signature())

    def test_brand_colours_override(self):
        S = sd.roll_style(seed=3, brand={"accent1": "0057FF"})
        self.assertEqual(S.palette["accent1"], "0057FF")

    def test_series_fills_are_visible_on_background(self):
        for i in range(40):
            S = sd.roll_style(seed=i)
            bg = "dk1" if S.dark else "lt1"
            for slot in sl.series(S, 6):
                self.assertGreaterEqual(S.contrast(slot, bg), 1.35, (S.palette_name, slot))

    def test_every_shape_builds_with_theme_colours_only(self):
        S = sd.roll_style(seed=11)
        prs = sd.new_deck(S)
        calls = [
            lambda s: sl.winding_road(s, S, 0.7, 2, 12, 4.5, STEPS),
            lambda s: sl.staircase(s, S, 0.7, 2, 12, 4.5, STEPS),
            lambda s: sl.spine_list(s, S, 0.7, 2, 12, 4.5, STEPS),
            lambda s: sl.numeral_rows(s, S, 0.7, 2, 8, 4.5, STEPS),
            lambda s: sl.fan_steps(s, S, 6.6, 6.8, 3.2, STEPS),
            lambda s: sl.orbit_hub(s, S, 6.6, 4.35, 1.45, "Hub", STEPS),
            lambda s: sl.honeycomb(s, S, 2, 2, 9, 4.5, PARTS),
            lambda s: sl.ring_cycle(s, S, 6.6, 4.6, 1.6, STEPS, center="Cycle"),
            lambda s: sl.layer_stack(s, S, 1, 2, 11, 4.2, PARTS, pyramid=True),
            lambda s: sl.half_dome(s, S, 1, 2, 11, 4.6, "Core", PARTS),
            lambda s: sl.venn_chain(s, S, 1, 2.2, 11, 4.4, PARTS),
            lambda s: sl.petal_quad(s, S, 6.6, 4.4, 3.4, [("S", "A", "a"), ("O", "B", "b"), ("W", "C", "c"), ("T", "D", "d")]),
            lambda s: sl.bubble_cluster(s, S, 1, 1.8, 11, 5, [("72%", "a", 72), ("3x", "b", 40), ("9", "c", 20)]),
            lambda s: sl.stat_columns(s, S, 1, 2.3, 11, 4.5, [("62%", "a", .6), ("28%", "b", .3)]),
            lambda s: sl.tube_bars(s, S, 1, 2, 11, 4.6, [("85%", .85, "a"), ("30%", .3, "b")]),
            lambda s: sl.gauge(s, S, 6.6, 5.5, 2.2, .6, "60%", "score"),
            lambda s: sl.harvey_row(s, S, 1, 3, 11, [(1, "a"), (.5, "b"), (0, "c")]),
            lambda s: sl.balance(s, S, 2, 2, 9, 4.8, ("$4M", "gain"), ("$1M", "cost")),
            lambda s: sl.heat_matrix(s, S, 1, 2, 11, 4.5, ["r1", "r2"], ["c1", "c2", "c3"], [[.1, .5, .9], [.3, .6, .8]]),
            lambda s: sl.target_rings(s, S, 3.5, 4.4, 2.2, PARTS),
            lambda s: sl.kpi_strip(s, S, 0.7, 3, 12, 2.4, [("$18M", "Revenue"), ("212", "Partners", "cafes")]),
            lambda s: sl.donut(s, S, 3.4, 4.5, 1.8, [("A", 42), ("B", 31), ("C", 27, "note")], center="$31M"),
        ]
        for fn in calls:
            s = sd.blank(prs, S)
            sd.title(s, S, "Exhibit title", "with emphasis", y=0.3, hgt=1.1, size=26)
            out = fn(s)
            self.assertTrue(out, fn)
            names = [sp.name for sp in s.shapes]
            self.assertTrue(any(n.startswith("Infographic_") for n in names), (calls.index(fn), names[:5]))
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "shapes.pptx"
            prs.save(path)
            with zipfile.ZipFile(path) as z:
                for n in z.namelist():
                    if n.startswith("ppt/slides/slide") and n.endswith(".xml"):
                        xml = z.read(n).decode("utf-8")
                        self.assertNotRegex(xml, r"<a:srgbClr", f"hard-coded RGB in {n}")
            report = run_qa(str(path), no_cover=True) if "no_cover" in run_qa.__code__.co_varnames else run_qa(str(path))
            errors = [i for i in report["issues"] if i["severity"] == "ERROR"]
            self.assertFalse(errors, errors[:3])

    def test_no_picture_is_stored_in_the_skill(self):
        """Every deck fetches or draws its own pictures: a stored one never fits the next topic."""
        root = Path(__file__).resolve().parents[1]
        found = [p.name for p in root.rglob("*") if p.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp", ".gif") and "work" not in p.parts]
        self.assertEqual(found, [])

    def test_cutout_find_fetches_cuts_and_credits(self):
        import cutout
        import web_photo
        from unittest import mock
        from PIL import Image, ImageDraw
        with tempfile.TemporaryDirectory() as td:
            hits = []
            for i, box in enumerate(((0, 0, 900, 260), (250, 200, 650, 700))):      # cropped by the frame / whole
                im = Image.new("RGB", (900, 900), "white")
                ImageDraw.Draw(im).ellipse(box, fill=(180, 60, 20))
                im.save(f"{td}/{i}.png")
                hits.append(dict(path=f"{td}/{i}.png", credit=f"Photo: P{i}, CC BY 4.0", licence="CC BY 4.0", page=f"https://x/{i}", title="cup"))
            real = cutout.prepare
            with mock.patch.object(web_photo, "find", return_value=hits) as net, \
                    mock.patch.object(cutout, "prepare", side_effect=lambda q, o: real(q, o, method="flood")):
                best = cutout.find("tea cup", td, n=2)
                self.assertEqual(best["credit"], "Photo: P1, CC BY 4.0")
                self.assertTrue(os.path.isfile(best["sheet"]))
                n = net.call_count
                self.assertEqual(cutout.find("tea cup", td, n=2)["path"], best["path"])       # a rebuild asks nobody
                self.assertEqual(net.call_count, n)
                self.assertEqual(cutout.find("tea cup", td, n=2, pick=1)["credit"], "Photo: P0, CC BY 4.0")
                best = cutout.find("tea cup", td, n=2, pick=2)
            self.assertEqual(Image.open(best["path"]).mode, "RGBA")
            self.assertIn("P1", cutout.credit(best["path"]))
            S = sd.roll_style(seed=4)
            s = sd.blank(sd.new_deck(S), S)
            pic, _ = sl._place_cutout(s, S, best["path"], 1, 1, 4, 4, td)
            self.assertIn("CC BY", pic._element.nvPicPr.cNvPr.get("descr"))
        self.assertEqual(cutout.credit("/somewhere/else/bicycle.png"), "")

    def test_visuals_every_kind(self):
        import visuals
        from unittest import mock
        from pptx import Presentation
        S = sd.roll_style(seed=12)
        self.assertEqual(visuals.split("vector: delivery van"), ("vector", "delivery van"))
        self.assertEqual(visuals.split("Phase 1: build"), ("auto", "Phase 1: build"))
        self.assertEqual(visuals._match("delivery truck", ["truck", "delivery-truck", "delivery-clock"])[0], "delivery-truck")
        self.assertEqual(visuals._match("contract", ["signature", "contact"]), ["signature"])
        for look in ("photo", "illustration", "3d", "paper"):
            p = visuals.ai_prompt("a nurse at a night desk", S, "cover", look)
            self.assertIn("#" + S.palette["accent1"], p)
            self.assertIn("no text", p)
        with self.assertRaises(ValueError):
            visuals.ai_prompt("x", look="chrome")
        body = '<path fill="#D33" d="M2 2h12v12H2z"/>'
        with tempfile.TemporaryDirectory() as td, mock.patch.object(visuals, "_icon_set", lambda name: dict(width=16, height=16, icons={
                "hospital": dict(body=body), "hospital-duotone": dict(body=body.replace("#D33", "currentColor"))})):
            v = visuals.get("hospital", S, "vector", out_dir=td)
            i = visuals.get("hospital", S, "icon", out_dir=td)
            self.assertIn(S.palette["accent1"], Path(i["path"]).read_text())
            self.assertIn("MIT", visuals.credit(v["path"]))
            self.assertIn("MIT", visuals.credit(visuals.as_png(v["path"], 300)))
            prs = sd.new_deck(S)
            s = sd.blank(prs, S)
            visuals.place(s, S, v["path"], 1, 1, 2, 3)
            visuals.place(s, S, i["path"], 4, 1, 2, 3)
            prs.save(f"{td}/v.pptx")
            parts = {str(p.partname) for p in Presentation(f"{td}/v.pptx").part.package.iter_parts()}
            self.assertEqual(sum(p.endswith(".svg") for p in parts), 2)
        with tempfile.TemporaryDirectory() as td:                    # generated: cut out, labelled, made once
            raw = Path(photo_jpg("made")).read_bytes()
            with mock.patch.object(visuals, "ai_tool", return_value="codex"), mock.patch.object(visuals, "_codex", return_value=raw) as made:
                got = visuals.get("a night bus", S, role="scene", out_dir=td)
                again = visuals.get("a night bus", S, role="scene", out_dir=td)
            self.assertEqual((made.call_count, got["kind"], again["path"]), (1, "ai", got["path"]))
            self.assertEqual(visuals.credit(got["path"]), visuals.AI_CREDIT)
        with mock.patch.dict(os.environ, {"SKILL_OFFLINE": "", "OPENAI_API_KEY": "k", "SKILL_IMAGE_AI": ""}), mock.patch.object(visuals, "find_codex", return_value=None):
            self.assertIsNone(visuals.ai_tool())                     # a paid key alone is not permission to spend
            with mock.patch.dict(os.environ, {"SKILL_IMAGE_AI": "openai"}):
                self.assertEqual(visuals.ai_tool(), "openai")
        with self.assertRaises(RuntimeError) as cm:
            visuals._generate("a night bus", S, "cover", "photo", "", "x")
        self.assertIn("own image tool", str(cm.exception))

    def _framework_deck(self, seed, path, arabic=False):
        import recipes as rc
        d = rc.Deck(sd.roll_style(seed=seed), footer="Harbour Trust", topic="data governance", kind="framework")
        t = (lambda en, ar: ar) if arabic else (lambda en, ar: en)
        rc.operating_model(d, t("Model", "النموذج"), t("Service teams carry", "فرق الخدمات تقود"), t("the data policy", "سياسة البيانات"),
                           work=(t("Daily work", "التشغيل"), t("Service teams", "فرق الخدمات"), t("collect and use data in every case", "تجمع البيانات كل يوم")),
                           directs=[(t("Direction", "التوجيه"), t("Board", "المجلس"), t("sets priorities and limits", "يحدد الأولويات")),
                                    (t("Standards", "الحوكمة"), t("Data office", "مكتب البيانات"), t("writes the rules and keeps the register", "يضع المعايير"))],
                           assesses=("", t("Internal audit", "التدقيق الداخلي"), t("checks independently", "يراجع باستقلالية")),
                           supports=(t("Support", "التمكين"), t("Training and platform", "التدريب والمنصة"), t("help the teams", "يدعمان الفرق")),
                           feedback=(t("Learning", "التحسين"), t("Quality team", "فريق الجودة"), t("reports incidents", "يجمع الدروس"), t("Board", "المجلس")), notes="n")
        rc.handovers(d, "Flow", t("A request crosses", "طلب واحد يمر"), t("three desks", "بثلاثة مسؤولين"),
                     [(t("Request", "الطلب"), t("Branch", "الفرع"), t("Complete form", "نموذج مكتمل")), (t("Check", "المراجعة"), t("Finance", "المالية"), t("Budget line", "ملاحظات")),
                      (t("Correct", "التصحيح"), t("Branch", "الفرع"), t("Final form", "نسخة معدلة")), (t("Approve", "الاعتماد"), t("Director", "المدير"), t("Signed order", "قرار موقع"))], notes="n")
        rc.scorecard(d, "Results", t("Two of four measures", "مؤشران من أربعة"), t("missed the target", "تحت الهدف"),
                     [(t("Cases registered", "نسبة التسجيل"), "100%", "86%"), (t("Approval time", "مدة الاعتماد"), "≤10", "13"), (t("Owners named", "التدريب"), "100%", "100%"),
                      (t("Audit", "التدقيق"), "A", "A", t("Met", "تحقق"))], words=(t("Met", "تحقق"), t("Missed", "تحت الهدف")), notes="n")
        return d, d.save(path)

    def test_governance_recipes(self):
        import recipes as rc
        with tempfile.TemporaryDirectory() as td:
            for seed, arabic in ((3, False), (7, False), (12, False), (44, False), (5, True), (23, True)):
                d, path = self._framework_deck(seed, f"{td}/g{seed}.pptx", arabic)
                bad = [i for i in run_qa(path)["issues"] if i["severity"] != "INFO"]
                self.assertFalse(bad, (seed, bad[:3]))
                model, flow, card = d.prs.slides
                area = {sh.name: sh.width * sh.height for sh in model.shapes}
                work = next(v for k, v in area.items() if k.startswith("Infographic_operating_model"))
                self.assertGreater(work, 1.5 * area["Infographic_direction"])        # the work is the largest part
                self.assertEqual(sum(sh.name == "Handover" for sh in flow.shapes), 3)
                self.assertEqual(sum(sh.name == "Past_target" for sh in card.shapes), 1)   # 13 days against 10
                self.assertEqual(sum(sh.name == "Missing" for sh in card.shapes), 1)
                table = next(sh.table for sh in card.shapes if sh.has_table)
                said = [("✕" in c.text) for r in list(table.rows)[1:] for c in r.cells if c.text[:1] in "✓✕" and c.text]
                self.assertEqual(said, [True, True, False, False])
        d = rc.Deck(sd.roll_style(seed=7), footer="x", topic="y")
        with self.assertRaises(ValueError):
            rc.operating_model(d, "k", "a", "b", work=("", "Teams", "work"), directs=[("", "Board", "leads")], feedback=("", "Audit", "reports", "Ministry"))

    def test_rectangles_test_and_table_cells(self):
        import pptx_helpers as h
        import qa_check
        qa_font = lambda n: n.lower() in qa_check._font_index()
        S = sd.roll_style(seed=7)
        with tempfile.TemporaryDirectory() as td:
            prs = sd.new_deck(S)
            s = sd.blank(prs, S, background="flat")
            for i in range(5):
                sd.card(s, S, 1, 1.2 + i, 8, 0.85, fill="accent1", shadow=False)
                sd.text(s, S, 1.2, 1.3 + i, 7, 0.5, f"Layer {i + 1}", size=16, color=S.on("accent1"))
            s = sd.blank(prs, S, background="flat")
            t = h.styled_table(s, 1, 1, 4, 1, ["Measure", "Target"], [["Approval", "≤10 days"]], col_widths=[3.3, 0.7], font_size=18, font="Inter")
            t.name = "T"
            prs.save(f"{td}/r.pptx")
            got = {(i["slide"], i["category"]) for i in run_qa(f"{td}/r.pptx", numbers=False)["issues"]}
            self.assertIn((1, "only_rectangles"), got)
            if qa_font("Inter"):
                self.assertIn((2, "table_cell_wrap"), got)

    def test_wrong_and_uncuttable_photos_are_not_taken(self):
        import cutout
        import web_photo
        from unittest import mock
        self.assertGreater(cutout.shows("bicycle", "Old bicycle in Amsterdam"), cutout.shows("bicycle", "Bicycle chain pliers"))
        self.assertEqual(cutout.shows("bicycle", "File:Bicycle logo.svg"), 0)
        self.assertFalse(cutout.plain_edges(photo_jpg("street", "none")))
        with tempfile.TemporaryDirectory() as td:
            hit = dict(path=photo_jpg("street", "none"), credit="c", licence="CC0", page="https://x/1", title="bicycle in a street")
            with mock.patch.object(web_photo, "find", return_value=[hit]), mock.patch.object(cutout, "rembg_available", return_value=False):
                with self.assertRaises(RuntimeError) as cm:
                    cutout.find("bicycle", td, n=1)
            self.assertIn("rembg", str(cm.exception))
        with mock.patch.object(web_photo, "_json", return_value={"error": {"info": "Search is currently too busy"}}):
            with self.assertRaises(RuntimeError) as cm:                 # a refusal is not "nothing found"
                web_photo._wikimedia("tram", 1, "any", False)
        self.assertIn("too busy", str(cm.exception))

    def test_wide_picture_fills_the_cover(self):
        import recipes as rc
        for seed, side in ((3, "left"), (12, "right"), (7, "left")):
            for title in (("Run night buses", "every 20 minutes"), ("باصات ليلية", "كل عشرين دقيقة")):
                d = rc.Deck(sd.roll_style(seed=seed), footer="City", topic="night buses")
                s = rc.cover(d, *title, "Transit board, March 2027", figure=("€3.1M", "a year"), picture=photo_jpg("cover", side))
                self.assertTrue(any(sh.name.startswith("Infographic_cover_picture") for sh in s.shapes))
                with tempfile.TemporaryDirectory() as td:
                    bad = [i for i in run_qa(d.save(f"{td}/c.pptx"), cover=True)["issues"] if i["severity"] == "ERROR"]
                self.assertFalse(bad, (seed, bad[:2]))

    def test_backdrop_never_swallows_the_object(self):
        from PIL import Image
        S = sd.roll_style(seed=535934)
        with tempfile.TemporaryDirectory() as td:
            Image.new("RGBA", (300, 600), (12, 12, 12, 255)).save(f"{td}/phone.png")
            self.assertNotEqual(sl._behind(S, f"{td}/phone.png", "accent1"), "accent1")
        self.assertEqual(sl._behind(S, None, "accent1"), "accent1")

    def test_pictures_as_step_objects(self):
        import recipes as rc
        d = rc.Deck(sd.roll_style(seed=7), footer="Clinic", topic="clinic")
        s = rc.process(d, "Plan", "Three steps", "to open", [("Sign", "Agree the lease"), ("Build", "Fit the rooms"), ("Open", "First patients")],
                       objects=[cutout_png("sign"), cutout_png("build"), "flag"])
        self.assertEqual(sum(sh.name == "Infographic_prop_picture" for sh in s.shapes), 2)

    def test_words_as_picture_fall_back_to_a_drawing_offline(self):
        import recipes as rc
        d = rc.Deck(sd.roll_style(seed=7), footer="City", topic="city transport")
        rc.cover(d, "Double cycle hire", "by summer 2028", figure=("120", "new docks"), picture="bicycle")
        self.assertFalse([sp for sp in d.prs.slides[0].shapes if sp.name.startswith("Infographic_object_cover")])
        with self.assertRaises(RuntimeError):
            rc.photo(d, "Trams carry more", "than cars", picture="tram at a crossing")
        with self.assertRaises(ValueError):
            rc.photo(d, "Trams carry more", "than cars")
        with self.assertRaises(ValueError):
            rc.cover(d, "A", "b", picture="missing.png")

    def test_photo_search_is_cached_and_calm_side_is_measured(self):
        import web_photo
        from unittest import mock
        with tempfile.TemporaryDirectory() as td:
            data = open(photo_jpg("street"), "rb").read()
            hit = dict(url="https://x/a.jpg", page="https://x/a", width=2000, height=1100, licence="CC0", credit="Photo: A / X, CC0", title="street", source="x")
            with mock.patch.dict(web_photo.SOURCES, {"openverse": lambda *a: [hit]}), mock.patch.object(web_photo, "_get", return_value=data), \
                    mock.patch.dict(os.environ, {"SKILL_OFFLINE": ""}):
                got = web_photo.find("wet street", td, n=1)[0]
            self.assertEqual(web_photo.find("wet street", td, n=1)[0]["path"], got["path"])        # offline again: from the cache
            self.assertEqual(web_photo.credit_of(got["path"]), "Photo: A / X, CC0")
        for side in ("left", "right", "top", "none"):
            self.assertEqual(web_photo.calm_side(photo_jpg("side", side)), side)

    def test_drawn_devices_and_light_art(self):
        import hero_art
        import scenery
        with tempfile.TemporaryDirectory() as td:
            for kind in ("smartphone", "laptop"):
                self.assertEqual(scenery.device_of(scenery.device(kind, td)), kind)
            self.assertIsNone(scenery.device_of("photos/laptop.png"))
            for kind in hero_art.KINDS:
                self.assertTrue(os.path.isfile(hero_art.render(kind, sd.roll_style(seed=3), 4, 3, f"{td}/{kind}.png")))

    def test_brand_beats_the_roll(self):
        from pptx import Presentation
        import recipes as rc
        with tempfile.TemporaryDirectory() as td:
            for seed in range(6):
                S = sd.roll_style(seed=seed, brand=["#0B6E4F", "#F2B134"])
                self.assertEqual((S.palette["accent1"], S.palette["accent2"], S.palette_name), ("0B6E4F", "F2B134", "brand"))
                self.assertGreaterEqual(S.contrast("dk1", "lt1"), 7)
            S = sd.roll_style(seed=2, brand=dict(colours=["#7A1E3A"], heading="Georgia", body="Arial", logo=cutout_png("logo")))
            self.assertEqual((S.fonts["title"], S.fonts["body"]), ("Georgia", "Arial"))
            d = rc.Deck(S, footer="Trust", topic="governance", kind="framework")
            for k in range(3):
                rc.process(d, "Rule", f"Rule {k} is simple", "to follow", [("Raise", "Write one page"), ("Meet", "Hear both sides"), ("Decide", "The owner signs")])
            path = d.save(f"{td}/brand.pptx")
            self.assertEqual(sum(sp.name == "Brand_logo" for s in Presentation(path).slides for sp in s.shapes), 3)
            bad = [i for i in run_qa(path)["issues"] if i["severity"] == "ERROR" or i["category"] in ("generic_system_font", "no_numbers")]
            self.assertFalse(bad, bad[:3])
            T = sd.roll_style(seed=5, brand=path)                       # the client's file is enough
            self.assertEqual((T.palette["accent1"], T.fonts["body"]), ("7A1E3A", "Arial"))
            self.assertEqual(len(sd.new_deck(T, path).slides), 0)
        with self.assertRaises(ValueError):
            sd.roll_style(seed=1, brand={"acent1": "0057FF"})

    def test_concepts_are_compared_before_one_is_kept(self):
        import concepts as cc
        import recipes as rc
        from unittest import mock
        self.assertEqual(cc.suggest("Four in ten patients miss their appointment")[0][0], "part of a whole")
        self.assertEqual(cc.suggest("The committee decides every new policy")[0][0], "who decides or does")
        for name, (_, ways) in cc.RELATIONS.items():
            self.assertGreaterEqual(len({w[0] for w in ways}), 2, name)
        S = sd.roll_style(seed=31)
        steps = [("Q1 2027", "Approve", "Board vote"), ("Q2 2027", "Build", "Fit out"), ("Q4 2027", "Open", "First patients")]
        draw = lambda d: rc.timeline(d, "Plan", "Open in", "nine months", steps)
        with self.assertRaises(ValueError):
            cc.compare(S, [cc.Concept(str(i), "data", draw) for i in range(3)], "x")
        with tempfile.TemporaryDirectory() as td, mock.patch.object(cc, "_render", side_effect=lambda items, out: [(n, photo_jpg()) for n, _ in items]):
            got = cc.layouts(S, draw, td)
            self.assertEqual({p["timeline"] for p in got["layouts"].values()}, {"steps", "band", "rows"})
            self.assertTrue(os.path.isfile(got["sheet"]))
        d = rc.Deck(S, footer="x")
        d.layouts["timeline"] = "band"
        draw(d), draw(d)
        self.assertEqual({d.variant("timeline", ["steps", "band", "rows"])}, {"band"})

    def test_no_banned_words_in_the_guidance(self):
        root = Path(__file__).resolve().parents[1]
        for f in [root / "SKILL.md", *(root / "references").glob("*.md"), *(root / "scripts").glob("*.py")]:
            txt = f.read_text(encoding="utf-8").lower()
            for word in ("sculpture", "midjourney", 'picture="clay"'):
                self.assertNotIn(word, txt, f.name)
        with self.assertRaises(ValueError):
            sd.roll_style(seed=4, picture="clay")

    def test_cutout_flood_removes_plain_background(self):
        import cutout
        from PIL import Image, ImageDraw
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "obj.png"
            im = Image.new("RGB", (300, 300), (255, 255, 255))
            ImageDraw.Draw(im).ellipse((80, 60, 220, 240), fill=(120, 70, 40))
            im.save(src)
            out = Image.open(cutout.prepare(str(src), td, method="flood"))
            self.assertEqual(out.mode, "RGBA")
            self.assertEqual(out.getpixel((0, 0))[3], 0)
            self.assertLess(out.width, 200)

    def test_cutout_shapes_build_and_pass_qa(self):
        import cutout
        S = sd.roll_style(seed=19)
        prs = sd.new_deck(S)
        lib = cutout_png
        with tempfile.TemporaryDirectory() as td:
            calls = [
                lambda s: sl.cutout_hero(s, S, 7, 1.5, 5, 5.2, lib("coffee_cup_takeaway"), out_dir=td),
                lambda s: sl.cutout_hero(s, S, 7, 1.5, 5, 5.2, lib("hard_hat"), backdrop="blob", out_dir=td),
                lambda s: sl.cutout_callouts(s, S, 0.7, 2.4, 11.9, 4.3, lib("espresso_cup"), PARTS, out_dir=td),
                lambda s: sl.cutout_row(s, S, 0.9, 2.4, 11.5, 4.3, [(lib("espresso_cup"), "42%", "a"),
                                        (lib("smartphone"), "27%", "b"), (lib("stethoscope"), "19%", "c")],
                                        out_dir=td),
                lambda s: sl.cutout_hero(s, S, 7, 1.5, 5, 5.2, "missing.png", icon_fallback="check", out_dir=td),
                lambda s: sl.cutout_hero(s, S, 7, 1.5, 5, 5.2, lib("coffee_beans"), backdrop=None, out_dir=td,
                                         badges=[("Tue", "roasted"), ("Sat", "sold")]),
                lambda s: sl.cutout_cards(s, S, 0.7, 2.3, 11.9, 4.4, [(lib("espresso_cup"), "42%", "a", .42),
                                          (lib("coffee_beans"), "19%", "b")], out_dir=td),
            ]
            for fn in calls:
                s = sd.blank(prs, S)
                sd.title(s, S, "Exhibit title", "with emphasis", y=0.3, hgt=1.1, size=26)
                self.assertTrue(fn(s))
                self.assertTrue(any(sp.name.startswith("Infographic_cutout") for sp in s.shapes))
            path = Path(td) / "cut.pptx"
            prs.save(path)
            with zipfile.ZipFile(path) as z:
                for n in z.namelist():
                    if n.startswith("ppt/slides/slide") and n.endswith(".xml"):
                        self.assertNotRegex(z.read(n).decode("utf-8"), r"<a:srgbClr", n)
            report = run_qa(str(path), no_cover=True) if "no_cover" in run_qa.__code__.co_varnames else run_qa(str(path))
            errors = [i for i in report["issues"] if i["severity"] == "ERROR"
                      and i["category"] not in ("reused_image", "no_numbers")]   # a shape gallery, not a deck
            self.assertFalse(errors, errors[:3])

    def test_new_card_kit_and_people_shapes(self):
        import cutout
        S = sd.roll_style(seed=46)
        prs = sd.new_deck(S)
        with tempfile.TemporaryDirectory() as td:
            s = sd.blank(prs, S)
            self.assertTrue(sl.team_cards(s, S, 0.6, 2.6, 12, 4, [(cutout_png("coffee_mug"), "A", "b"),
                                                                  ("missing.png", "C", "d")], out_dir=td))
            s = sd.blank(prs, S)
            self.assertTrue(sl.person_hub(s, S, 8, 6.7, 1.3, cutout_png("stethoscope"),
                                          [("a", "b"), ("c", "d"), ("e", "f")], out_dir=td))
            s = sd.blank(prs, S)
            sl.sticker(s, S, 2, 2, 1.7, 1.0, "-50%", "label")
            sl.hex_badge(s, S, 2, 4, 0.8, icon_name="bolt")
            sl.ghost_type(s, S, "Ghost", 0.5, 5, 6)
            names = [sp.name for sp in s.shapes]
            self.assertIn("Sticker_card", names)
            self.assertIn("Decor_giant_type", names)

    def test_objects_inside_diagrams(self):
        import cutout
        S = sd.roll_style(seed=28)
        prs = sd.new_deck(S)
        steps = [("01", "A", "a"), ("02", "B", "b"), ("03", "C", "c"), ("04", "D", "d")]
        with tempfile.TemporaryDirectory() as td:
            s = sd.blank(prs, S)
            sl.winding_road(s, S, 0.6, 2.4, 12, 4.3, steps, vehicle=cutout_png("city_bus"), out_dir=td)
            s2 = sd.blank(prs, S)
            sl.orbit_hub(s2, S, 8.6, 3.9, 1.8, "Hub", steps, label_w=1.9, center_src=cutout_png("tram"), out_dir=td)
            for sl_ in (s, s2):
                self.assertTrue(any(sp.shape_type == 13 for sp in sl_.shapes))
            path = Path(td) / "inside.pptx"
            prs.save(path)
            report = run_qa(str(path))
            self.assertFalse([i for i in report["issues"] if i["severity"] == "ERROR"])

    def test_one_picture_language_and_data_carrying_shapes(self):
        import cutout
        seen = {sd.roll_style(seed=k).picture for k in range(20)}
        self.assertEqual(seen, {"photo"})
        a, b = sd.roll_style(seed=4), sd.roll_style(seed=4, picture="photo")
        self.assertEqual((a.palette_name, a.type_name), (b.palette_name, b.type_name))  # own stream
        S = sd.roll_style(seed=4, picture="photo")
        prs = sd.new_deck(S)
        s = sd.blank(prs, S, background="flat")
        sl.scene(s, S, "hospital")
        self.assertTrue(any(sp.name == "Infographic_scenery_hospital" for sp in s.shapes))
        s = sd.blank(prs, S)
        sl.winding_road(s, S, 0.6, 2.4, 12, 4.3, [("1", "Book", "Online", "-6 min"), ("2", "Check in", "Phone", "-9 min"),
                                                  ("3", "See", "Nurse first", "-8 min")])
        self.assertTrue(any(sp.has_text_frame and sp.text_frame.text == "-9 min" for sp in s.shapes))
        s = sd.blank(prs, S)
        out = sl.staircase(s, S, 0.6, 2.4, 12, 4.3, [("2026", "Pilot", "4 clinics", 4), ("2027", "Roll out", "22", 22),
                                                     ("2028", "Scale", "22 + app", 22)])
        blocks = [sp for sp in out if sp.shape_type == 1]
        self.assertGreater(blocks[-1].height, blocks[0].height)
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "pic.pptx"
            prs.save(path)
            report = run_qa(str(path))
            self.assertFalse([i for i in report["issues"] if i["severity"] == "ERROR"])

    def test_data_charts_build_clean(self):
        S = sd.roll_style(seed=3)
        prs = sd.new_deck(S)
        sl.dumbbell(sd.blank(prs, S), S, 0.7, 2.6, 11.9, 3.8, [("Wait", 38, 15, 45, "38 min", "15 min"),
                                                            ("Online", 31, 60, 100, "31%", "60%")])
        sl.build_up(sd.blank(prs, S), S, 0.7, 2.3, 11.9, 4.4, ["2025", "2027", "2029"], ["Wind", "Solar"],
                    [[250, 160], [380, 330], [640, 560]], unit=" MW", target=1200)
        sl.branch_flow(sd.blank(prs, S), S, 0.7, 2.4, 11.9, 4.2, [("Book", "Online"), ("Triage", "Nurse")],
                       [("Normal", "App follow-up"), ("Doctor", "Same day")])
        sl.risk_rows(sd.blank(prs, S), S, 0.7, 2.4, 11.9, 4.2, [("Grid", "Delays", "Apply early", "High"),
                                                             ("Prices", "Capex", "Fixed terms")])
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "charts.pptx"
            prs.save(path)
            report = run_qa(str(path))
            self.assertFalse([i for i in report["issues"] if i["severity"] == "ERROR"])

    def test_web_photo_offline_safe_and_credit(self):
        import web_photo
        from unittest import mock
        with mock.patch.object(web_photo, "_get", side_effect=OSError("blocked")):
            with self.assertRaises(RuntimeError) as cm:
                web_photo.find("bakery counter", out_dir=tempfile.mkdtemp(), n=1)
        self.assertIn("all back", str(cm.exception))
        S = sd.roll_style(seed=2)
        prs = sd.new_deck(S)
        s = sd.blank(prs, S)
        import cutout
        sl.photo_or_art(s, S, 7, 0.5, 5.6, 6.5, photo=cutout_png("laptop"))
        sl.photo_credit(s, S, "Photo: A. Person / Wikimedia Commons, CC BY 4.0", 7, 7.05, 5.6)
        self.assertTrue(any(sp.has_text_frame and "CC BY" in sp.text_frame.text for sp in s.shapes))

    def test_muted_text_contrast(self):
        import colorsys
        def lum(hx):
            f = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
            r, g, b = [f(int(hx[i:i + 2], 16) / 255) for i in (0, 2, 4)]
            return 0.2126 * r + 0.7152 * g + 0.0722 * b
        for name, p in sd.PALETTES.items():
            if p.get("mode") == "dark":
                continue
            S = sd.roll_style(seed=1, palette=name)
            role, m, o = S.muted
            r, g, b = [int(p[role][i:i + 2], 16) / 255 for i in (0, 2, 4)]
            hh, l, ss = colorsys.rgb_to_hls(r, g, b)
            r, g, b = colorsys.hls_to_rgb(hh, min(1, l * m / 100 + o / 100), ss)
            c = "%02X%02X%02X" % (round(r * 255), round(g * 255), round(b * 255))
            a, bb = lum(p["lt1"]), lum(c)
            self.assertGreaterEqual((max(a, bb) + .05) / (min(a, bb) + .05), 4.5, name)

    def test_director_craft_rules(self):
        S = sd.roll_style(seed=21)
        prs = sd.new_deck(S)
        s = sd.blank(prs, S)
        a = sl.sticker(s, S, 1, 1, 2, 1, "6.5M", "budget")
        b = sl.sticker(s, S, 4, 1, 2, 1, "9.0", "score")
        self.assertNotEqual(a.rotation, 0)
        self.assertEqual(b.rotation, 0)                # only the first sticker tilts
        s = sd.blank(prs, S)
        sl.donut(s, S, 3, 4.2, 1.6, [("Check-in waits", 61), ("Other", 39)], center="61%")
        sl.tube_bars(s, S, 7, 2.4, 5.5, 4.2, [("8.1", .81, "Now"), ("9.0", .9, "2028"),
                                               ("22%", .22, "Now"), ("35%", .35, "2028")],
                     groups=["Guest score", "Repeat stays"])
        sl.gauge(sd.blank(prs, S), S, 6, 4.5, 2, .81, "8.1", scale=("0", "10"))
        s = sd.blank(prs, S)
        sl.team_cards(s, S, 0.7, 2.4, 11.9, 4.4, [(None, "Daniel Reyes", "CEO"), (None, "Dr Grace Owusu", "MD")])
        self.assertFalse([sp for sp in s.shapes if sp.shape_type == 13])   # no faces without headshots
        s = sd.blank(prs, S, background="flat")
        sl.scene(s, S, "city")
        sd.footer(s, S, "Footer", page=9)
        self.assertTrue(any(sp.name == "Badge_card" for sp in s.shapes))   # page chip over the picture
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "craft.pptx"
            prs.save(path)
            report = run_qa(str(path))
            self.assertFalse([i for i in report["issues"] if i["severity"] == "ERROR" and i["category"] != "no_visual_asset"])

    def test_headers_vary_and_risk_map_uses_pop(self):
        S = sd.roll_style(seed=16)
        prs = sd.new_deck(S)
        kinds = []
        for _ in range(8):
            s = sd.blank(prs, S)
            y = sd.head(s, S, "Kicker", "Two line", "title here", w=7)
            kinds.append(S._last_head)
            self.assertLess(y, 2.6)
        self.assertEqual(len(set(kinds)), 1)          # one label system per deck
        self.assertNotIn("index", kinds)              # index only when asked for, with a slide number
        decks = set()
        for seed in range(12):
            Sx = sd.roll_style(seed=seed)
            sd.head(sd.blank(sd.new_deck(Sx), Sx), Sx, "K", "T")
            decks.add(Sx._last_head)
        self.assertGreaterEqual(len(decks), 3)        # ...but different decks differ
        S3 = sd.roll_style(seed=6)
        prs3 = sd.new_deck(S3)
        names = set()
        for _ in range(5):
            names |= {sp.name for sp in sd.blank(prs3, S3).shapes if sp.name.startswith("Background_")}
        self.assertIn("Background_tint", names)
        self.assertFalse({"Background_band", "Background_spot", "Background_corner"} & names)
        S2 = sd.roll_style(seed=3, mood="green energy premium")
        self.assertIn("green", sd.PALETTES[S2.palette_name if hasattr(S2, "palette_name") else
                                           next(k for k, v in sd.PALETTES.items()
                                                if v["accent1"] == S2.palette["accent1"])]["tags"])
        for n in ("sun", "wind", "battery", "droplet", "home"):
            self.assertIn(n, sl.ICON_NAMES)
        s = sd.blank(prs, S)
        sl.risk_map(s, S, 0.6, 2.4, 12, 4.3, [("A", "High", "High", "Owner"), ("B", 0.2, 0.3), ("C", 2, 3)])
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "risk.pptx"
            prs.save(path)
            with zipfile.ZipFile(path) as z:
                xml = "".join(z.read(n).decode("utf-8") for n in z.namelist()
                              if n.startswith("ppt/slides/slide") and n.endswith(".xml"))
            self.assertIn(f'val="{S.pop}"', xml)
            report = run_qa(str(path), numbers=False)
            self.assertFalse([i for i in report["issues"] if i["severity"] == "ERROR"
                              and i["category"] != "no_visual_asset"])

    def test_arabic_text_is_rtl_and_bound_to_arabic_font(self):
        S = sd.roll_style(seed=24)
        prs = sd.new_deck(S)
        s = sd.blank(prs, S)
        sd.title(s, S, "رحلة المريض", "خمس خطوات", x=6, w=6.6)
        sl.winding_road(s, S, 0.6, 2.5, 12, 4.2, [("١", "احجز", "عبر الإنترنت"), ("٢", "زر", "العيادة")],
                        icons=["search", "check"])
        rtl_pars = [p for sp in s.shapes if sp.has_text_frame for p in sp.text_frame.paragraphs
                    if sd.is_arabic(p.text)]
        self.assertTrue(rtl_pars)
        for p in rtl_pars:
            self.assertEqual(p._p.pPr.get("rtl"), "1", p.text)
            cs = p._p.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}cs")
            self.assertEqual(cs.get("typeface"), S.fonts["arabic"])


class FrameAndNumbersTests(unittest.TestCase):
    def test_frames_vary_and_render_clean(self):
        frames = {sd.roll_style(seed=k).frame for k in range(40)}
        self.assertEqual(frames, set(sd.FRAMES))
        for f in sd.FRAMES:
            S = sd.roll_style(seed=5, frame=f)
            self.assertIn(f"Frame: {f}", S.manifest())
            prs = sd.new_deck(S)
            for n in (1, 2):
                s = sd.blank(prs, S)
                y0 = sd.head(s, S, "Kicker", "A title that", "fits", w=8)
                sl.kpi_strip(s, S, S.margin, y0 + 0.4, 11, 2.2, [("38%", "more trips"), ("12 min", "shorter commute")])
                sd.footer(s, S, "Deck name  ·  2026", page=n)
            with tempfile.TemporaryDirectory() as td:
                path = Path(td) / "f.pptx"
                prs.save(path)
                report = run_qa(str(path), cover=False)
                bad = [i for i in report["issues"] if i["severity"] == "ERROR" or i["category"] in
                       ("text_out_of_bounds", "text_overlap", "text_crosses_rule")]
                self.assertFalse(bad, (f, bad[:3]))

    def test_shape_set_differs_between_decks(self):
        a, b = sd.roll_style(seed=1), sd.roll_style(seed=2)
        self.assertNotEqual(a.shape_set, b.shape_set)
        self.assertEqual(sd.roll_style(seed=1).shape_set, a.shape_set)       # reproducible
        self.assertNotIn("branch_flow", a.shapes_for("process", used=["branch_flow"]))

    def test_reused_image_and_missing_numbers_fail_qa(self):
        import cutout
        S = sd.roll_style(seed=3)
        prs = sd.new_deck(S)
        for n in range(5):
            s = sd.blank(prs, S)
            sd.head(s, S, "Kicker", "Words only", "no figures")
            if n in (1, 2):
                sl.cutout_hero(s, S, 7, 1.5, 5, 5.2, cutout_png("tram"), backdrop=None)
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "r.pptx"
            prs.save(path)
            cats = {i["category"] for i in run_qa(str(path))["issues"] if i["severity"] == "ERROR"}
            self.assertIn("reused_image", cats)
            self.assertIn("no_numbers", cats)
            self.assertNotIn("no_numbers", {i["category"] for i in run_qa(str(path), numbers=False)["issues"]})


class RecipeTests(unittest.TestCase):
    def test_recipe_deck_passes_qa_on_several_seeds(self):
        import demo_recipes
        with tempfile.TemporaryDirectory() as td:
            for seed in (3, 7, 12, 31, 44):
                path = demo_recipes.build(td, seed)
                report = run_qa(path)
                bad = [i for i in report["issues"] if i["severity"] in ("ERROR", "WARNING")]
                self.assertFalse(bad, (seed, bad[:3]))

    def test_question_titles_and_missing_business_case_are_flagged(self):
        import recipes as rc
        S = sd.roll_style(seed=9)
        d = rc.Deck(S, footer="Test deck")
        rc.cover(d, "A plain cover", "for a test")
        for k in range(5):
            rc.numbers(d, "Kicker", f"Why does demand grow {k}?", "", [("40%", "share"), ("12", "sites")])
        with tempfile.TemporaryDirectory() as td:
            cats = [i["category"] for i in run_qa(d.save(str(Path(td) / "q.pptx")))["issues"]]
        self.assertIn("question_title", cats)
        self.assertIn("no_business_case", cats)

    def test_arabic_recipes_mirror_and_pass_qa(self):
        import recipes as rc
        for seed, material in ((12, "torn"), (44, None)):
            S = sd.roll_style(seed=seed)
            d = rc.Deck(S, footer="مدينة الميناء", material=material)
            rc.cover(d, "مضاعفة الدراجات", "بحلول 2028", "مقترح إلى اللجنة", figure=("120", "محطة"),
                     picture=cutout_png("bicycle"), layout="field")
            rc.numbers(d, "التكلفة", "كل محطة فارغة", "تخسر الركاب",
                       [("1.1M€", "أجرة ضائعة في 2026"), ("380k", "رحلة ملغاة")], insight="الخسارة تغطي الخطة.")
            rc.ask(d, "الموافقة على الخطة", "لمضاعفة الشبكة", "الموافقة على خطة العامين.",
                   [("4.2M€", "على عامين")], [("أبريل", "تصويت اللجنة")])
            with tempfile.TemporaryDirectory() as td:
                bad = [i for i in run_qa(d.save(str(Path(td) / "ar.pptx")))["issues"]
                       if i["severity"] in ("ERROR", "WARNING")]
            self.assertFalse(bad, (seed, bad[:3]))
            bg = [sp for sp in d.prs.slides[0].shapes if sp.name == "Background_texture"][0]
            self.assertIn('flipH="1"', bg._element.xml)

    def test_text_that_matches_its_backdrop_is_an_error(self):
        S = sd.roll_style(seed=12)
        prs = sd.new_deck(S)
        s = sd.blank(prs, S, background="flat")
        sd.card(s, S, 1, 1, 6, 3, fill="accent1", shadow=False)
        sd.text(s, S, 1.5, 1.5, 5, 1, "Nobody can read this line", size=20, color="accent1")
        with tempfile.TemporaryDirectory() as td:
            path = str(Path(td) / "c.pptx")
            prs.save(path)
            self.assertIn("low_contrast", [i["category"] for i in run_qa(path)["issues"]])

    def test_every_material_renders_and_topics_pick_different_ones(self):
        import materials
        from PIL import Image
        S = sd.roll_style(seed=7)
        with tempfile.TemporaryDirectory() as td:
            for kind in materials.MATERIALS:
                with Image.open(materials.render(kind, S, "accent1", "right", str(Path(td) / f"{kind}.jpg"))) as im:
                    self.assertGreater(im.width, 1200)
        picks = {materials.for_topic(t) for t in ("school history", "hotel", "housing", "bank", "bakery")}
        self.assertGreaterEqual(len(picks), 3)
        self.assertFalse(picks & {"plaster", "metal"})          # blurry at slide size: only when asked for by name

    def test_storyline_plan_with_recipe_names_is_read(self):
        import qa_check
        plan = ("| # | Takeaway title | Evidence | Job -> shape |\n|---|---|---|---|\n"
                "| 1 | Double the network | 120 | cover |\n| 2 | Four failures | 62% | around |\n"
                "| 3 | Four moves | 6 weeks | process -> winding_road |\n")
        self.assertEqual(len(list(qa_check._plan_rows(plan))), 3)

    def test_decks_differ_in_layout_and_seed_file_keeps_the_look(self):
        import demo_recipes
        from pptx import Presentation
        with tempfile.TemporaryDirectory() as td:
            looks = set()
            for seed in (3, 7, 12, 31, 44):
                prs = Presentation(demo_recipes.build(td, seed))
                looks.add(tuple(next((sp.name.rsplit("_", 1)[0] for sp in s.shapes if sp.name.startswith("Infographic")), "")
                                for s in prs.slides))
            self.assertGreaterEqual(len(looks), 4)
            keep = str(Path(td) / "style_seed.txt")
            self.assertEqual(sd.roll_style(keep=keep).seed, sd.roll_style(keep=keep).seed)

    def test_steps_and_counts_are_drawn_with_topic_objects(self):
        import props
        import recipes as rc
        self.assertEqual(props.pick([("Flag surplus food", ""), ("Match a partner", ""), ("Arrange pickup", "by van")]),
                         ["crate", "handshake", "truck"])
        self.assertIsNone(props.pick(["Zebra", "Match a partner"]))
        self.assertEqual(props.first("Seven in ten schools have no library"), "school")
        self.assertEqual(props.first("سبع مدارس من كل عشر بلا مكتبة"), "school")
        steps = [("Choose the schools", "Count books and loans today."), ("Install shelves", "Train the teachers."),
                 ("Measure loans", "Review every month.")]
        ar = [("اختيار المدارس", "حصر الكتب"), ("تركيب الرفوف", "تدريب المعلمين"), ("قياس النتائج", "كل شهر")]
        with tempfile.TemporaryDirectory() as td:
            for seed in (7, 12, 31, 44):
                for lang, st, title in (("en", steps, "Ten libraries open"), ("ar", ar, "نفتح عشر مكتبات")):
                    d = rc.Deck(sd.roll_style(seed=seed), footer="Libraries", topic="school library", out_dir=td)
                    for _ in range(6):
                        rc.process(d, "Plan", title, "", st)
                        rc.timeline(d, "Plan", title, "", [(f"{q} 2027", *t) for q, t in zip(("Q1", "Q2", "Q3"), st)])
                    rc.pictogram(d, "Need", "Seven in ten schools", "have no library", [("of primary schools", 7, 10)])
                    rc.pictogram(d, "Need", "Rural schools wait", "longest", [("Rural", 8, 10), ("Town", 5, 10), ("City", 2, 10)])
                    for _ in range(2):
                        rc.numbers(d, "Where", "Rural schools", "need it most", [("60%", "Rural schools", 60), ("45%", "Homes", 45),
                                                                                  ("30%", "Offices", 30)], insight="Start there.")
                    path = d.save(f"{td}/{lang}{seed}.pptx")
                    names = " ".join(sp.name for s in d.prs.slides for sp in s.shapes)
                    for part in ("prop_school", "process_panels", "process_belt", "process_spine", "process_popout", "process_checker",
                                 "process_podium", "pictogram", "poster_columns"):
                        self.assertIn(part, names)
                    bad = [i for i in run_qa(path, numbers=False)["issues"] if i["severity"] == "ERROR"]
                    self.assertEqual(bad, [], f"{lang} seed {seed}")

    def test_same_message_bar_on_every_slide_is_flagged(self):
        S = sd.roll_style(seed=5)
        with tempfile.TemporaryDirectory() as td:
            for bars, expected in ((6, True), (1, False)):
                prs = sd.new_deck(S)
                for i in range(6):
                    s = sd.blank(prs, S, background="flat")
                    if i < bars:
                        sd.card(s, S, 0.8, 5.7, 11.7, 0.76, fill="accent2", radius=0, shadow=False)
                        sd.text(s, S, 1.0, 5.7, 11.3, 0.76, f"Message {i}: a full sentence that repeats at the foot", size=16)
                path = f"{td}/bars{bars}.pptx"
                prs.save(path)
                found = "repeated_banner" in {i["category"] for i in run_qa(path, numbers=False)["issues"]}
                self.assertEqual(found, expected)

    def test_scene_covers_screens_payback_and_every_layout_pass_qa(self):
        import recipes as rc
        import scenery
        self.assertEqual(scenery.for_topic("turn an old railway line into a public park"), "railpark")
        self.assertIsNone(scenery.for_topic("a furniture maker"))
        for topic, kind in (("museum membership", "museum"), ("football club sponsorship", "stadium"), ("law firm hiring", "office"),
                            ("recycling plant", None), ("AI governance", "office"), ("theatre renovation", "stage"),
                            ("island tourism", "beach"), ("airline lounge", "airport"), ("electric vans for grocery delivery", "road")):
            self.assertEqual(scenery.for_topic(topic), kind, topic)            # "ship" inside "membership" is not a ship
        self.assertEqual(scenery.for_topic("fund a night shuttle bus for hospital staff"), "nightbus")
        self.assertEqual(scenery.for_topic("a mobile claims app"), "cars")
        self.assertEqual(scenery.for_topic("how cities can cut food waste"), "supermarket")
        self.assertEqual(scenery.for_topic("solar energy seek bids for mall rooftop solar"), "rooftop")
        self.assertEqual(scenery.for_topic("wind power for the region"), "energy")
        self.assertEqual(scenery.for_topic("تمويل المكتبات المدرسية"), "library")
        for seed in (5, 9, 13, 21, 28, 33):
            S = sd.roll_style(seed=seed)
            d = rc.Deck(S, footer="City", topic=("claims app" if seed % 2 else "old railway park"), material="none")
            pic = "smartphone" if seed % 2 else None
            rc.cover(d, "Turn the old line", "into a public park", "Proposal, March 2027", figure=("$3.4M", "cost"),
                     facts=[("62%", "support"), ("41k", "homes nearby")], picture=pic, screen=("Claim 2041", "Received"))
            for k in range(3):
                rc.numbers(d, "Need", f"Case {k} costs", "money", [("$1.9M", "lost a year"), ("23%", "leave"),
                           ("14 min", "per call"), ("$2.90", "per trip")], insight="Every day adds calls.")
                rc.timeline(d, "Plan", f"Phase {k}", "opens", [("Q2 2027", "Design", "Survey"), ("Q3 2027", "Build", "Works"),
                            ("Q4 2027", "Open", "First section")])
                rc.ask(d, "Approve $3.4M", f"for step {k}", "Release $1.2M now.", [("$3.4M", "two years"), ("2027", "start")],
                       [("April", "Vote"), ("June", "Design")])
            for k in range(2):
                rc.share(d, "Split", f"Half goes {k}", "to building", [("Build", 55, "works"), ("Design", 30, "team"),
                         ("Reserve", 15, "risk")], insight="Costs are front-loaded.")
                rc.risks(d, "Risks", f"Risks {k}", "have owners", [("Delay", "Permits", "Two rounds", "High"),
                         ("Cost", "Prices rise", "Fixed bids", "Low")])
            for k in range(2):
                rc.around(d, "Precedent", f"One trail {k}", "links the streets", None, [("Entrances", "Along its length", "12"),
                          ("Spacing", "Between gates", "400 m"), ("Ramps", "Step-free", "17")], center=("2.7 mi", "of trail"))
            rc.bridge(d, "Model", "Fewer calls save", "$100k a year", [("Avoided calls", 160), ("Support", -60), ("Net", None)],
                      factors=[("100,000", "claims"), ("50%", "in the app"), ("$8", "per call")], insight="Finance checks it.")
            self.assertTrue(any(sp.has_text_frame and sp.text_frame.text == "$100k" for sp in d.prs.slides[-1].shapes))
            rc.route(d, "Route", "One line links", "the wards", [("Gate", "Lit stop", "10:00 pm"), ("Car park", "On request",
                     "10:08"), ("Homes", "120 staff", "10:17"), ("Station", "Last train", "10:30 pm")])
            rc.numbers(d, "Contact", "Only 36% get", "updates", [("36%", "Auto", 36), ("12%", "Home", 12)])
            bars = [sp.height for sp in d.prs.slides[-1].shapes if sp.shape_type == 1 and 914400 < sp.width < 8 * 914400 and sp.height > 914400]
            self.assertAlmostEqual(min(bars) / max(bars), 12 / 36, delta=0.02)      # columns are drawn to scale
            rc.payback(d, "Return", "The plan repays", "in three years", 3.4, [("Expected", 1.3), ("Cautious", 0.5)], unit="$M")
            with tempfile.TemporaryDirectory() as td:
                bad = [i for i in run_qa(d.save(str(Path(td) / "v.pptx")))["issues"]
                       if i["severity"] == "ERROR" or i["category"] in ("text_overlap", "text_overflow", "low_contrast")]
            self.assertFalse(bad, (seed, bad[:3]))

    def test_object_covers_and_number_recipes_pass_qa(self):
        import recipes as rc, style_dna as sd
        from qa_check import run_qa
        for seed in (5, 7, 12, 28, 31, 44):
            S = sd.roll_style(seed=seed)
            d = rc.Deck(S, footer="City fleet", topic="delivery van")
            for pic, a, b in (("delivery_van", "Switch grocery deliveries", "to electric vans"),
                              ("bicycle", "Double the shared bikes", "by summer 2028"),
                              ("coffee_cup_takeaway", "Open six coffee kiosks", "at commuter stations")):
                rc.cover(d, a, b, "A proposal to the board", figure=("$1.1M", "to open all six"), picture=cutout_png(pic))
                s = d.prs.slides[-1]
                names = [sp.name for sp in s.shapes]
                self.assertTrue(any(n.startswith(("Infographic_object_cover", "Infographic_cover_giant")) for n in names))
                art = max((sp for sp in s.shapes if sp.shape_type == 13), key=lambda sp: sp.height)
                self.assertGreater(max(art.width, art.height) / 914400, 4.2)     # the object is the picture, not a sticker
            for _ in range(2):
                rc.compare(d, "Cost", "Ten vans could save", "$29,000 a year", [("Gasoline", 50, "$50,000", "14 mpg"),
                           ("Electric", 21, "$21,000")], delta=("$29,000", "saved a year"), insight="Same miles for both.")
            rc.compare(d, "Response", "Rural callers wait", "twice as long", [("City", 6, "6 min"), ("Suburb", 8, "8 min"),
                       ("Town", 10, "10 min"), ("Rural", 13, "13 min")], objects=False)
            bars = sorted(sp.width for sp in d.prs.slides[-1].shapes if sp.shape_type == 1 and sp.width > 2 * 914400
                          and sp.height > 0.3 * 914400 and sp.width < 12 * 914400)
            self.assertAlmostEqual(bars[0] / bars[-1], 6 / 13, delta=0.02)       # true to scale
            rc.equation(d, "Demand", "We aim for", "72,000 rides", [("100", "bikes"), ("2", "rides a day"), ("360", "days")],
                        ("72,000", "rides a year"), insight="That is 200 rides a day.")
            rc.equation(d, "Depot", "Charging fits", "one night", [("56 kWh", "used a day"), ("7 kW", "charger")], ("8 hours", "a van"), signs=["÷"])
            rc.scale(d, "Range", "Start with routes", "under 80 miles", [(80, "80 mi", "our limit"), (74, "74 mi", "average route"),
                     (159, "159 mi", "range of the van")], obj="truck", insight="Test each route with a full load.", source="Ford 2024")
            rc.scale(d, "Target", "We aim", "above the average", [(9, "9%", "today"), (12, "12%", "peers"), (15, "15%", "our target")], limit=15)
            with tempfile.TemporaryDirectory() as td:
                bad = [i for i in run_qa(d.save(str(Path(td) / "v.pptx")))["issues"]
                       if i["severity"] == "ERROR" or i["category"] in ("text_overlap", "text_overflow", "low_contrast")]
            self.assertFalse(bad, (seed, bad[:3]))

    def test_colour_moments_and_new_scenes_pass_qa(self):
        import recipes as rc, scenery, style_dna as sd
        from qa_check import run_qa
        self.assertEqual(scenery.for_topic("cut water leaks in the pipe network"), "pipes")
        self.assertEqual(scenery.for_topic("open museums late"), "museum")
        self.assertEqual(scenery.for_topic("تقليل تسرب المياه"), "pipes")
        for seed in (5, 7, 12, 28, 31, 44):
            S = sd.roll_style(seed=seed)
            d = rc.Deck(S, footer="City", topic="museum")
            for t in (("Open public museums", "until 10 pm on Thursdays"), ("Cut water leaks", "across the pipe network")):
                for _ in range(3):
                    rc.cover(d, *t, "A proposal", figure=("$600", "a night"), scene="city")
                    grp = [sp.name for sp in d.prs.slides[-1].shapes if "scene" in sp.name.lower()]
                    self.assertFalse(any("city" in g for g in grp), grp)       # the general scene gives way to the topic's own
            charts = len(d.prs.slides)
            rc.share(d, "Access", "Time keeps people", "from seeing art", [("said time or work", 55), ("another reason", 45)], insight="Adults who missed a show.")
            marks = next(sp for sp in d.prs.slides[-1].shapes if sp.name.startswith("Infographic_share_field"))
            self.assertEqual(len(marks.shapes), 200)
            rc.equation(d, "Cost", "One evening", "could cost $600", [("5", "staff"), ("4", "extra hours"), ("$25", "per hour"), ("$100", "utilities")],
                        ("$600", "per museum"), signs=["×", "×", "+"], insight="That is $31,200 a year.")
            rc.process(d, "How", "Three steps", "to a night", [("Staff the doors", "Paid shifts"), ("Light the rooms", "Check"), ("Close at ten", "Count")])
            rc.numbers(d, "Review", "Count visits", "all week", [("60", "more visits"), ("$10", "per visit"), ("100%", "of shifts staffed")])
            rc.scale(d, "Target", "We aim", "higher", [(9, "9%", "today"), (12, "12%", "peers"), (15, "15%", "our target")], limit=15)
            page = lambda i: str(d.prs.slides[i].background.fill.fore_color.theme_color)
            grounds = [page(i) for i in range(charts, len(d.prs.slides))]
            self.assertGreater(len(set(grounds)), 1, grounds)                 # not one page colour all the way
            self.assertIs(d.S, S)                                              # the deck's own style is back afterwards
            with tempfile.TemporaryDirectory() as td:
                bad = [i for i in run_qa(d.save(str(Path(td) / "v.pptx")))["issues"]
                       if i["severity"] == "ERROR" or i["category"] in ("text_overlap", "text_overflow", "low_contrast")]
            self.assertFalse(bad, (seed, bad[:3]))

    def test_arabic_decks_use_one_face_and_no_loose_signs(self):
        import recipes as rc, style_dna as sd
        from qa_check import run_qa
        for seed in (5, 7, 12, 28, 31, 44):
            S = sd.roll_style(seed=seed)
            d = rc.Deck(S, footer="مكتبة الحي", topic="library")
            for _ in range(3):
                rc.cover(d, "مكتبة عامة", "في قلب الحي", "مقترح للمجلس البلدي", figure=("2027", "عام الافتتاح"), scene="city")
                self.assertTrue(any("library" in sp.name for sp in d.prs.slides[-1].shapes))   # not city towers
            rc.payback(d, "العائد", "نستعيد التكلفة", "خلال 6 سنوات", 600, [("30 ألف زيارة", 100), ("20 ألف زيارة", 40)], years=8,
                       insight="كل زيارة توفر 6 دولارات.")
            texts = [sp.text_frame.text for sp in d.prs.slides[-1].shapes if sp.has_text_frame]
            self.assertTrue(any("فائض" in t for t in texts) and any("عجز" in t for t in texts), texts)
            self.assertFalse(any(ch in t for t in texts for ch in "+−"), texts)
            self.assertEqual(d.S.fonts["numeral"], d.S.fonts["arabic"])
            with tempfile.TemporaryDirectory() as td:
                bad = [i for i in run_qa(d.save(str(Path(td) / "v.pptx")))["issues"]
                       if i["severity"] == "ERROR" and i["category"] != "no_numbers" or i["category"] in ("text_overlap", "text_overflow", "low_contrast")]
            self.assertFalse(bad, (seed, bad[:3]))

    def test_pictures_stay_with_concrete_things_and_app_buttons_have_words(self):
        import recipes as rc, style_dna as sd
        d = rc.Deck(sd.roll_style(seed=5), footer="Hospital", topic="emergency care")
        rc.compare(d, "Evidence", "A triage team cut the wait", "by 26 minutes", [("Usual nurse triage", 81, "81 min"), ("Extra physician", 55, "55 min")])
        self.assertFalse(any("_prop_" in sp.name for sp in d.prs.slides[-1].shapes))
        rc.cover(d, "Bench", "& Brew", "Repair cafes", picture="smartphone", screen=["Bench & Brew", "Repair complete", "Ready for pickup"])
        def walk(shapes):
            for sp in shapes:
                yield sp
                if sp.shape_type == 6:
                    yield from walk(sp.shapes)
        shapes = list(walk(d.prs.slides[-1].shapes))
        btn = next(sp for sp in shapes if sp.name == "Screen_button")
        lab = next(sp for sp in shapes if sp.has_text_frame and sp.text_frame.text == "Ready for pickup")
        self.assertLess(abs((btn.top + btn.height / 2) - (lab.top + lab.height / 2)) / 914400, 0.05)

    def test_new_scenes_chargers_and_honest_sources(self):
        import recipes as rc, scenery, style_dna as sd
        from qa_check import run_qa
        for topic, scene in (("university exams on laptops", "exam"), ("halve supermarket food waste", "supermarket"),
                             ("electric bus fleet", "ebus"), ("تحويل الحافلات إلى الكهرباء", "ebus")):
            self.assertEqual(scenery.for_topic(topic), scene)
        self.assertEqual(rc._money(0, "$k"), "$0")
        self.assertEqual(rc._money(20, "US$k"), "+US$20k")
        self.assertEqual(sd._glue("Each store saves USD 4,000 a year on purchases across the chain this year."),
                         "Each store saves USD\u00a04,000 a year on purchases across the chain this\u00a0year.")
        for seed in (5, 7, 12, 28, 31, 44):
            d = rc.Deck(sd.roll_style(seed=seed), footer="Board", topic="electric bus")
            for t in (("Replace printed exams", "with laptops"), ("Halve food waste", "in every supermarket"), ("Switch the electric bus", "fleet by 2030")):
                for _ in range(3):
                    rc.cover(d, *t, "A proposal", figure=("50%", "less by 2030"))
            for _ in range(2):
                rc.cover(d, "Switch the fleet", "to electric", "A proposal", figure=("50%", "less fuel"), picture=cutout_png("city_bus"))
                self.assertTrue(any(sp.name == "Object_charger" for sp in d.prs.slides[-1].shapes))
            rc.equation(d, "Budget", "The pilot could cost", "US$30,000", [("30", "laptops"), ("US$1,000", "per laptop")], ("US$30,000", "ceiling"),
                        source="Pilot budget assumptions.")
            texts = {sp.text_frame.text: max(r.font.size.pt for p in sp.text_frame.paragraphs for r in p.runs)
                     for sp in d.prs.slides[-1].shapes if sp.has_text_frame and sp.text_frame.text}
            self.assertGreater(texts["US$30,000"], texts["US$1,000"])            # the answer is the largest figure
            self.assertTrue(any(t.startswith("Assumption:") for t in texts), list(texts))
            with tempfile.TemporaryDirectory() as td:
                bad = [i for i in run_qa(d.save(str(Path(td) / "v.pptx")))["issues"]
                       if i["severity"] == "ERROR" and i["category"] not in ("no_numbers", "reused_image") or i["category"] in ("text_overlap", "text_overflow", "low_contrast")]
            self.assertFalse(bad, (seed, bad[:3]))

    def test_lessons_draw_how_things_work_in_both_directions(self):
        import demo_lessons, lessons as le, props, recipes as rc, style_dna as sd
        from qa_check import run_qa
        self.assertEqual([props.for_text(t) for t in ("Processor (CPU)", "Hard drive", "AI model", "Main memory (RAM)")], ["cpu", "disk", "chip", "memory"])
        with tempfile.TemporaryDirectory() as td:
            for seed in (5, 12, 28, 31, 46, 100):
                p = str(Path(td) / f"{seed}.pptx")
                demo_lessons.build(sd.roll_style(seed=seed), p)
                issues = run_qa(p)["issues"]
                self.assertFalse({i["category"] for i in issues} & {"no_business_case", "no_numbers"})     # a lesson sells nothing
                bad = [i for i in issues if i["severity"] == "ERROR" or i["category"] == "low_contrast"]
                self.assertFalse(bad, (seed, bad[:3]))
        d = rc.Deck(sd.roll_style(seed=7), footer="مبادئ البرمجة", topic="computer programming", kind="lesson")
        le.code(d, "الدوال", "الدالة تعيد", "مربع العدد", "int square(int n) {\n    return n * n;\n}", [(2, "القيمة المعادة", "حاصل الضرب.")], output="49")
        rows = [sp for sp in d.prs.slides[-1].shapes if sp.name == "Code_line"]
        num, line = (next(sp for sp in rows if sp.text_frame.text.startswith(t)) for t in ("1", "int"))
        self.assertLess(num.left, line.left)                                   # code still reads left to right
        self.assertEqual(line.text_frame.paragraphs[0]._p.pPr.get("algn"), "l")
        le.tree(d, "الشجرة", "القيم الأصغر", "على اليسار", (50, [30, 70]))
        x = {sp.text_frame.text: sp.left for sp in d.prs.slides[-1].shapes if sp.has_text_frame}
        self.assertLess(x["30"], x["70"])
        with self.assertRaises(ValueError):
            le.code(d, "x", "Too long", "for a slide", "a\n" * 17, [(1, "a")])

    def test_a_lesson_draws_its_subject_and_lights_up_parts(self):
        import demo_lessons, drawings, lessons as le, props, recipes as rc, scenery, style_dna as sd, web_photo
        from qa_check import run_qa
        self.assertEqual([drawings.for_topic(t) for t in ("How the heart works", "At the heart of the city", "Photosynthesis")], ["heart", None, "plant"])
        self.assertEqual([props.for_text(t) for t in ("Scan the parcel", "Sort at the hub", "Hand over at the door", "Visitors")], ["barcode", "conveyor", "door", "family"])
        self.assertEqual(scenery.for_topic("Open school playgrounds after hours"), "playground")
        with tempfile.TemporaryDirectory() as td:
            for seed in (5, 7, 12, 28, 44, 61):
                p = str(Path(td) / f"{seed}.pptx")
                demo_lessons.build_heart(sd.roll_style(seed=seed), p)
                bad = [i for i in run_qa(p)["issues"] if i["severity"] == "ERROR" or i["category"] == "low_contrast"]
                self.assertFalse(bad, (seed, bad[:3]))
        d = rc.Deck(sd.roll_style(seed=7), footer="Biology", topic="cells", kind="lesson")
        own = {"name": "a cell", "parts": [("wall", ("blob", [(8, 30), (50, 8), (92, 30), (88, 80), (50, 94), (10, 78)]), "c"), ("nucleus", ("disc", 55, 48, 15), "p")]}
        le.anatomy(d, "Cells", "The nucleus", "holds the plan", own, [("nucleus", "Stores DNA"), ("wall", "Keeps the shape")])
        with self.assertRaises(ValueError):
            le.anatomy(d, "Cells", "a", "b", own, [("tail", "no such part")])

    def test_api_lookup_covers_every_name_the_short_path_uses(self):
        import re, subprocess, api
        root = Path(api.__file__).parents[1]
        page = (root / "references" / "one-slide.md").read_text(encoding="utf-8")
        for name in sorted(set(re.findall(r"\b(?:rc|le|sd|sl|props|h)\.[a-z_]+", page)) - {"props.py"}):
            self.assertFalse(api.lookup(name).startswith("No function"), name)
        self.assertIn("steps", api.lookup("process"))
        self.assertIn("Close:", api.lookup("proces"))
        self.assertLess(len(page) + len(api.lookup("process")) + len(api.lookup("head")), 9000)        # one slide stays cheap to read
        self.assertLess(len(api.index()), 7000)
        for ref in re.findall(r"`(references/[\w-]+\.md)`", (root / "SKILL.md").read_text(encoding="utf-8")):
            self.assertTrue((root / ref).exists(), ref)
        out = subprocess.run([sys.executable, str(root / "scripts" / "api.py"), "S", "le.flows"], capture_output=True, text=True, encoding="utf-8")
        self.assertIn("S.on(slot)", out.stdout)

    def test_steps_with_several_outputs_and_text_on_drawn_shapes(self):
        import recipes as rc, style_dna as sd
        from qa_check import run_qa
        steps = [("Collect the crates", ["Count every crate at the gate", "Log the weight", "Reject anything above 8 degrees"], "2 hours"),
                 ("Cool the load", ["Bring it down to 4 degrees", "Print the label"], "3 hours"), ("Deliver by van", "Scan each drop", "5 hours")]
        with tempfile.TemporaryDirectory() as td:
            for seed in (5, 12, 28, 31):
                d = rc.Deck(sd.roll_style(seed=seed), footer="Cold chain", topic="farm")
                for obj in (None, None, False, False):
                    rc.process(d, "How", "Three steps keep the crop", "below 4 degrees", steps, objects=obj)
                    words = " ".join(sp.text_frame.text for sp in d.prs.slides[-1].shapes if sp.has_text_frame).replace("\u00a0", " ")
                    self.assertTrue(all(o in words for o in steps[0][1]))
                bad = [i for i in run_qa(d.save(str(Path(td) / "p.pptx")), numbers=False)["issues"] if i["severity"] == "ERROR"]
                self.assertFalse(bad, (seed, bad[:3]))
            S = sd.roll_style(seed=28)                                           # light page, white words on a dark drawn group
            d = rc.Deck(S, footer="x", topic="farm")
            s = d.slide(title="Dark drawing")
            for k, dark in enumerate((True, False)):
                g = s.shapes.add_group_shape()
                r = g.shapes.add_shape(1, 914400 * (1 + 5 * k), 914400 * 3, 914400 * 4, 914400 * 2)
                r.fill.solid()
                r.fill.fore_color.theme_color = 1 if dark else 2                # dk1 | lt1
                sd.text(s, S, 1.2 + 5 * k, 3.6, 3.5, 0.6, "White words " + "ab"[k], size=20, color="lt1")
            hits = [i["message"] for i in run_qa(d.save(str(Path(td) / "g.pptx")), numbers=False)["issues"] if i["category"] == "low_contrast"]
            self.assertTrue(len(hits) == 1 and "words b" in hits[0], hits)

    def test_words_find_the_right_object_and_scene(self):
        import props, recipes as rc, scenery
        self.assertEqual(scenery.for_topic("rural ambulance response"), "ambulance")
        self.assertNotEqual(props.for_text("7 kW charging port"), "ship")
        self.assertEqual(props.for_text("container ship"), "ship")
        self.assertIn("ألف", rc._money(-978, "$k", arabic=True))
        self.assertNotIn("$", rc._money(-978, "$k", arabic=True))

    def test_photo_slides_carry_a_statement(self):
        import recipes as rc, style_dna as sd
        from qa_check import run_qa
        for seed in (7, 12, 44):
            d = rc.Deck(sd.roll_style(seed=seed), footer="City", topic="museum membership", material="none")
            rc.photo(d, "Members stay", "when evenings open", photo_jpg("museum"), text="After three months of late openings, renewals rose by a third.")
            d.topic = "wind power"
            rc.photo(d, "One turbine powers", "1,400 homes", photo_jpg("turbine", "right"), figure=("3.2 MW", "installed on the coast"), source="City data 2026")
            self.assertEqual(len(set(d.photos)), 2)
            with tempfile.TemporaryDirectory() as td:
                bad = [i for i in run_qa(d.save(str(Path(td) / "v.pptx")))["issues"]
                       if i["severity"] == "ERROR" or i["category"] in ("text_overlap", "text_overflow", "low_contrast")]
            self.assertFalse(bad, (seed, bad[:3]))

    def test_long_titles_and_long_labels_stay_inside_their_lines(self):
        import recipes as rc, style_dna as sd
        from qa_check import run_qa
        steps = [("Kitchen staff are too busy", "Weighing adds ten minutes to every shift in the week.", "Fund one extra hour a week.", "High"),
                 ("Waste moves to homes", "Smaller plates may simply move the leftovers.", "Offer free refills.", "Medium"),
                 ("Costs grow", "Scales need repair.", "Cap the budget at $10,000.", "Low"),
                 ("Trading hours", "A shutdown could interrupt sales.", "Schedule the work outside trading hours.", "Low")]
        for seed in (5, 7, 12, 31, 44, 113):
            S = sd.roll_style(seed=seed)
            d = rc.Deck(S, footer="City", topic="food waste", material="none")
            rc.today_vs_target(d, "Owner economics / illustrative USD case", "Track prevention separately from all of the",
                               "donations and composting we do", [("Edible waste", 100, 85, 120), ("Meals served", 100, 100, 120)],
                               insight="Use the first two weeks as the baseline.")
            for k in range(2):
                rc.risks(d, "Risks", f"Four risks {k},", "each with a fix", steps)
                rc.around(d, "Kitchens", f"Kitchens can measure {k}", "at every meal", None, [(a, b) for a, b, *_ in steps],
                          center=("36%", "average drop in waste"))
            with tempfile.TemporaryDirectory() as td:
                bad = [i for i in run_qa(d.save(str(Path(td) / "v.pptx")))["issues"]
                       if i["severity"] == "ERROR" or i["category"] in ("text_overlap", "text_overflow", "low_contrast")]
            self.assertFalse(bad, (seed, bad[:3]))

    def test_step_names_of_two_lines_push_their_text_down(self):
        import recipes as rc
        phases = [("Months 1-2", "Measure current charting practice", "Nurses time their charting on sample shifts."), ("Month 3", "Test the tablets", "IT tests access."),
                  ("Months 4-8", "Run the trial", "Nurses use tablets on rounds."), ("Month 9", "Review results", "The board decides.")]
        for look in ("band", "steps"):
            for seed in (3, 11, 28, 46):
                d = rc.Deck(sd.roll_style(seed=seed), footer="Hospital", topic="tablets", material="none")
                d.layouts["timeline"] = look
                s = rc.timeline(d, "Pilot", "The pilot runs", "for nine months", phases, source="Source: JAMIA Open (2021)")
                box = {sp.text_frame.text: sp for sp in s.shapes if sp.has_text_frame}
                head, body = box[phases[0][1]], box[phases[0][2]]
                need = rc._tall(d.S, phases[0][1], head.width / 914400, head.text_frame.paragraphs[0].runs[0].font.size.pt, "strong", 1.1)
                self.assertLessEqual(head.top / 914400 + need, body.top / 914400 + 0.12, (look, seed))
                self.assertFalse([t for t in box if "Source: Source" in t])

    def test_pictures_show_the_subject_named(self):
        import props
        import scenery
        self.assertEqual(props.for_text("Approve a tablet pilot for night nurses"), "tablet")
        self.assertEqual(props.for_text("Measure current practice"), "gauge")
        self.assertEqual(scenery.for_topic("Who approves AI use at a bank"), "office")
        self.assertEqual(scenery.for_topic("A new data centre"), "servers")

    def test_cover_without_a_picture_hands_over_the_prompt_once(self):
        import contextlib
        import io
        import recipes as rc
        d = rc.Deck(sd.roll_style(seed=5), footer="Hospital", topic="tablets")
        rc.cover(d, "Approve a tablet pilot", "for night nurses", figure=("$310,000", "limit"))
        out = io.StringIO()
        with tempfile.TemporaryDirectory() as td, contextlib.redirect_stdout(out):
            d.save(str(Path(td) / "a.pptx"))
            d.save(str(Path(td) / "a.pptx"))
        self.assertEqual(out.getvalue().count("If you have an image tool"), 1)

    def test_round_16_faults_stay_fixed(self):
        import recipes as rc
        rows = [("Markets on diesel", 40, 0, 40), ("Markets on shared power", 0, 40, 40)]
        steps = [("Jan 2027", "Begin the baseline."), ("Sep 2027", "Review the target."), ("Expansion", "Ask the board again.")]
        for seed in (7, 28, 60):
            d = rc.Deck(sd.roll_style(seed=seed), footer="Council", topic="street markets", material="none")
            names = [sp.name for sp in rc.today_vs_target(d, "Now", "40 markets rely on", "diesel", rows).shapes]
            self.assertTrue(any(n.startswith("Infographic_switch") for n in names))      # all-or-nothing is not two equal bars
            self.assertFalse(any("dumbbell" in n for n in names))
            s = rc.compare(d, "Study", "Less charting", "with an app", [("Before the app", 12.35, "12.35 min"), ("With the app", 8.25, "8.25 min")])
            self.assertFalse([sp.name for sp in s.shapes if "prop_phone" in sp.name])       # the same object twice explains nothing
            d.layouts["ask"] = "slip"
            s = rc.ask(d, "Approve the pilot", "for night nurses", "One ward for nine months.", [("$310,000", "limit"), ("10%", "less charting")], steps)
            sheet = next(sp for sp in s.shapes if "ask_slip" in sp.name)
            self.assertLess((sheet.top + sheet.height) / 914400, 7.3)
            with tempfile.TemporaryDirectory() as td:
                bad = [i for i in run_qa(d.save(str(Path(td) / "r.pptx")))["issues"] if i["severity"] == "ERROR"]
            self.assertFalse(bad, (seed, bad[:3]))


if __name__ == "__main__":
    unittest.main()
