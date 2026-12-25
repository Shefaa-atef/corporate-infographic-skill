import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))

import image_craft as ic
from pptx_helpers import (
    CARD_STYLES,
    _svg_to_png,
    describe_shape,
    designed_components,
    designed_layers,
    designed_matrix,
    designed_steps,
    designed_table,
    designed_timeline,
    gantt_pills,
    glass_bubbles,
    harvey_ball,
    leaf_swot,
    particle_funnel,
    pick_card_style,
    set_theme_colours,
    sine_wave_journey,
    styled_container,
    tornado_bars,
)
from qa_check import run_qa
from release_gate import evaluate_release


class QAGateTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.output = Path(directory.name)
        self.prs = Presentation()
        self.plan = self.output / "design-plan.md"

    def add_text_slide(self):
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        textbox = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(7), Inches(1))
        run = textbox.text_frame.paragraphs[0].add_run()
        run.text = "Approve the proposed operating budget"
        run.font.size = Pt(24)
        return slide

    def evaluate(self, plan=None, *, accessibility=False):
        deck = self.output / "deck.pptx"
        self.prs.save(deck)
        if plan is not None:
            self.plan.write_text(
                "| Slide | Mechanic ID | Text-led reason | Reuse reason |\n|---|---|---|---|\n" + plan,
                encoding="utf-8",
            )
        report = run_qa(str(deck), numbers=False, plan_path=str(self.plan) if plan is not None else None,
                        accessibility=accessibility)
        return report["passed"], {issue["category"] for issue in report["issues"]}

    def test_text_and_card_only_slides_require_a_reason(self):
        slide = self.add_text_slide()
        self.assertFalse(self.evaluate()[0])
        slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(3), Inches(3), Inches(1))
        passed, issues = self.evaluate("| 01 | DV-08 | | |\n")
        self.assertFalse(passed)
        self.assertIn("no_visual_asset", issues)
        self.assertTrue(self.evaluate("| 01 | TX-01 | The decision is one clear sentence | |\n")[0])

    def test_unknown_mechanics_use_the_current_catalog(self):
        self.add_text_slide()
        reason = "The decision is one clear sentence"
        self.assertNotIn("unknown_mechanic_id", self.evaluate(f"| 01 | TX-01 | {reason} | |\n")[1])
        self.assertIn("unknown_mechanic_id", self.evaluate(f"| 01 | ZZ-99 | {reason} | |\n")[1])

    def test_reuse_requires_a_reason_on_the_repeated_row(self):
        self.add_text_slide()
        self.add_text_slide()
        plan = "| 01 | TX-01 | One decision sentence | |\n| 02 | TX-01 | One decision sentence | {} |\n"
        self.assertIn("duplicate_mechanic_id", self.evaluate(plan.format(""))[1])
        self.assertTrue(self.evaluate(plan.format("Compare aligned decisions"))[0])

    def test_accessibility_gate_recognizes_description_and_decorative_marking(self):
        slide = self.add_text_slide()
        image = self.output / "fixture.png"
        Image.new("RGB", (8, 8), "white").save(image)
        shape = slide.shapes.add_picture(str(image), Inches(1), Inches(3), Inches(2))
        self.assertIn("missing_visual_description", self.evaluate(accessibility=True)[1])
        describe_shape(shape, "Operating budget increased by five percent.")
        self.assertTrue(self.evaluate(accessibility=True)[0])
        describe_shape(shape)
        self.assertTrue(self.evaluate(accessibility=True)[0])

    def test_foreground_picture_overlapping_body_text_fails(self):
        slide = self.add_text_slide()
        image = self.output / "fg_cutout.png"
        Image.new("RGB", (120, 120), "navy").save(image)
        # Placed AFTER text (higher z-order) directly over the text box
        slide.shapes.add_picture(str(image), Inches(1.5), Inches(0.8), Inches(3.0), Inches(1.5))
        passed, issues = self.evaluate()
        self.assertFalse(passed)
        self.assertIn("picture_overlaps_text", issues)

    def test_native_gantt_and_designed_table_pass_visual_anchor_without_gridline_false_warnings(self):
        slide = self.add_text_slide()
        gantt_pills(
            slide, 1.0, 2.2, 6.0, 2.2,
            ["Q1", "Q2", "Q3", "Q4"],
            [("Phase 1", 0.0, 0.42, "#00D68F"), ("Phase 2", 0.28, 0.72, "#10B981"), ("Phase 3", 0.58, 1.0, "#065F46")],
            dark=False,
        )
        passed, issues = self.evaluate("| 01 | TL-01 | | |\n")
        self.assertTrue(passed)
        self.assertNotIn("no_visual_asset", issues)
        self.assertNotIn("text_crosses_rule", issues)

    def test_reusable_infographic_helpers_pass_qa_and_accessibility(self):
        set_theme_colours(self.prs, {
            "dk1": "0A0E14", "lt1": "FFFFFF", "dk2": "243040", "lt2": "F4F6F8",
            "accent1": "D94E1F", "accent2": "0F766E", "accent3": "D97706",
            "accent4": "065F46", "accent5": "64748B", "accent6": "38BDF8",
        })
        s1 = self.add_text_slide()
        cols = particle_funnel(s1, 0.8, 2.2, 8.2, 2.2, [120, 42, 14, 4, 1])
        self.assertEqual(len(cols), 5)

        s2 = self.add_text_slide()
        anchors = leaf_swot(s2, 5.0, 4.2, 3.0)
        self.assertEqual(set(anchors.keys()), {"tl", "tr", "bl", "br"})

        s3 = self.add_text_slide()
        harvey_ball(s3, 1.0, 2.4, 0.32, 0.75)
        tornado_bars(s3, 1.8, 2.2, 7.0, 2.8, [("Speed", 90, 60, "90%", "60%"), ("Cost", 40, 85, "$40", "$85")])

        s4 = self.add_text_slide()
        pts = sine_wave_journey(s4, 0.8, 2.5, 8.2, 1.8, n_nodes=4)
        self.assertEqual(len(pts), 4)
        glass_bubbles(s4, [(2.0, 5.4, 0.7, "94%", "Accuracy", True)])

        plan = (
            "| 01 | DV-04 | | |\n"
            "| 02 | CT-05 | | |\n"
            "| 03 | CP-01 | | |\n"
            "| 04 | SQ-02 | | |\n"
        )
        passed, issues = self.evaluate(plan, accessibility=True)
        self.assertTrue(passed, f"Expected pass, got issues: {issues}")

    def test_all_six_designed_table_styles_pass_qa(self):
        self.prs.slide_width = Inches(13.333)
        self.prs.slide_height = Inches(7.5)
        set_theme_colours(self.prs, {
            "dk1": "0A0E14", "lt1": "FFFFFF", "dk2": "243040", "lt2": "F4F6F8",
            "accent1": "0E7490", "accent2": "10B981", "accent3": "D97706",
            "accent4": "065F46", "accent5": "64748B", "accent6": "38BDF8",
        })
        headers = ["Track", "Owner", "Impact", "Status"]
        rows = [
            ["Grid Telemetry", "Ops Team", "+28% speed", "On Track"],
            ["Cloud Lakehouse", "Data Eng", "3.4x faster", "Accelerated"],
            ["ESG Ledger", "Finance", "100% trace", "Pilot Live"],
            ["Field Copilot", "Digital", "+19% close", "Live"],
        ]
        styles = [
            ("floating_rows", {"status_col": 3, "highlight_col": 2}),
            ("spotlight_col", {"highlight_col": 2, "spotlight_badge": "TARGET"}),
            ("pill_matrix", {"highlight_col": 3, "dark": True}),
            ("verdict_dark", {"highlight_col": 0}),
            ("scorecard", {"highlight_col": 2}),
            ("split_band", {"highlight_col": 2}),
        ]
        plan_lines = []
        for idx, (st, kwargs) in enumerate(styles, 1):
            slide = self.add_text_slide()
            designed_table(slide, 0.8, 2.1, 11.4, 4.4, headers, rows, style=st, **kwargs)
            reuse = "Compare table styles" if idx > 1 else ""
            plan_lines.append(f"| {idx:02d} | DV-08 | | {reuse} |\n")
        passed, issues = self.evaluate("".join(plan_lines))
        self.assertTrue(passed, f"All 6 designed_table styles must pass QA; got: {issues}")

    def test_image_craft_pipeline_primitives(self):
        raw = self.output / "obj.png"
        im = Image.new("RGB", (320, 240), (255, 255, 255))
        draw = ImageDraw.Draw(im)
        draw.ellipse((80, 40, 240, 200), fill=(16, 120, 95))
        im.save(raw)

        cut = self.output / "cut.png"
        ic.remove_bg(str(raw), str(cut), mode="flood", tol=24, feather=1.0)
        with Image.open(cut) as cut_im:
            self.assertEqual(cut_im.mode, "RGBA")
            self.assertEqual(cut_im.getpixel((0, 0))[3], 0)

        shad = self.output / "shad.png"
        ic.add_ground_shadow(str(cut), str(shad), blur=12, opacity=0.25)
        self.assertTrue(shad.exists())

        cropped = self.output / "crop.png"
        ic.cover_crop(str(raw), str(cropped), 16, 9)
        with Image.open(cropped) as crop_im:
            cw, ch = crop_im.size
        self.assertAlmostEqual(cw / ch, 16 / 9, places=1)

        masked = self.output / "mask.png"
        ic.mask_image(str(raw), str(masked), shape="pill", aspect=(4, 3), px=320)
        with Image.open(masked) as mask_im:
            self.assertEqual(mask_im.mode, "RGBA")

        for fn, args in [
            (ic.bw_contrast, ()),
            (ic.duotone, ("0A0E14", "10B981")),
            (ic.directional_fade, ("left", "0A0E14", 0.8)),
        ]:
            dst = self.output / f"{fn.__name__}.png"
            fn(str(raw), str(dst), *args)
            self.assertTrue(dst.exists() and dst.stat().st_size > 0)

    def test_wide_svg_aspect_ratio_preserved(self):
        svg = (
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1200 240">'
            '<rect x="0" y="0" width="1200" height="240" rx="16" fill="#0E7490"/>'
            '</svg>'
        )
        out = self.output / "wide_svg.png"
        _svg_to_png(svg, str(out), px=600)
        with Image.open(out) as wide_im:
            self.assertEqual(wide_im.size, (600, 120))

    def test_all_five_multi_style_infographic_systems_pass_qa(self):
        self.prs.slide_width = Inches(13.333)
        self.prs.slide_height = Inches(7.5)
        set_theme_colours(self.prs, {
            "dk1": "0A0E14", "lt1": "FFFFFF", "dk2": "243040", "lt2": "F4F6F8",
            "accent1": "D94E1F", "accent2": "0E7490", "accent3": "D97706",
            "accent4": "10B981", "accent5": "64748B", "accent6": "38BDF8",
        })
        tl_items = [("Q1", "Design", "Lock specs."), ("Q2", "Build", "Ship core."), ("Q3", "Pilot", "Run live."), ("Q4", "Scale", "Full rollout.")]
        layer_items = [("Experience", "Web & mobile UI"), ("API Gateway", "Auth & routing"), ("Core Engine", "Event stream"), ("Data Mesh", "Lakehouse")]
        step_items = [("Ingest", "Collect feeds."), ("Validate", "Check schemas."), ("Transform", "Normalize records."), ("Publish", "Serve APIs.")]
        quad_items = [("Quick Wins", "High value fast."), ("Core Bets", "Strategic scale."), ("Fill-Ins", "Low priority."), ("Defer", "Avoid now.")]
        comp_items = [("Auth", "SSO & RBAC"), ("Billing", "Usage meter"), ("Search", "Vector index"), ("Audit", "Immutable log"), ("Alerts", "SLA monitor"), ("SDK", "Typed client")]

        plan_rows = []
        s_idx = 0
        for st in ("editorial_spine", "gantt_tracks", "sine_wave", "milestone_ribbon"):
            s_idx += 1
            designed_timeline(self.add_text_slide(), 0.7, 2.1, 11.9, 4.7, tl_items, style=st)
            plan_rows.append(f"| {s_idx:02d} | SQ-02 | | Test timeline {st} |\n")
        for st in ("porter_chain",):
            s_idx += 1
            designed_layers(self.add_text_slide(), 0.7, 2.1, 11.9, 4.7, layer_items + [("Infra", "K8s cluster")], style=st)
            plan_rows.append(f"| {s_idx:02d} | GA-03 | | Test layers {st} |\n")
        for st in ("chevron_track", "staircase", "u_wave", "serpentine"):
            s_idx += 1
            designed_steps(self.add_text_slide(), 0.7, 2.1, 11.9, 4.7, step_items + ([("Monitor", "Track SLAs."), ("Optimize", "Tune cost.")] if st == "serpentine" else []), style=st)
            plan_rows.append(f"| {s_idx:02d} | SQ-01 | | Test steps {st} |\n")
        for st in ("crosshair_quad", "leaf_pinwheel", "bubble_grid", "heatmap"):
            s_idx += 1
            designed_matrix(self.add_text_slide(), 0.7, 2.1, 11.9, 4.7, quad_items, style=st)
            plan_rows.append(f"| {s_idx:02d} | CT-05 | | Test matrix {st} |\n")
        for st in ("hex_cluster", "radial_hub", "ecosystem_rings"):
            s_idx += 1
            designed_components(self.add_text_slide(), 0.7, 2.1, 11.9, 4.7, ("Core", "v4"), comp_items, style=st)
            plan_rows.append(f"| {s_idx:02d} | CT-06 | | Test components {st} |\n")

        passed, issues = self.evaluate("".join(plan_rows), accessibility=True)
        self.assertTrue(passed, f"All 18 multi-style infographic styles must pass QA+accessibility; got: {issues}")

    def test_ten_card_container_styles_and_70_30_picker(self):
        self.prs.slide_width = Inches(13.333)
        self.prs.slide_height = Inches(7.5)
        set_theme_colours(self.prs, {
            "dk1": "0A0E14", "lt1": "FFFFFF", "dk2": "243040", "lt2": "F4F6F8",
            "accent1": "E04F26", "accent2": "0F766E", "accent3": "D97706",
            "accent4": "10B981", "accent5": "64748B", "accent6": "38BDF8",
        })
        # Verify 70/30 anti-repetition never picks excluded styles and stays varied across seeds
        used = []
        for idx in range(6):
            st = pick_card_style(subject="AI cloud platform", dark=(idx % 2 == 0), exclude=used, seed=f"s{idx}")
            self.assertIn(st, CARD_STYLES)
            self.assertNotIn(st, used)
            used.append(st)

        # Render all 10 card archetypes across 2 slides (5 per slide) and verify zero QA errors
        for group_idx, group in enumerate((CARD_STYLES[:5], CARD_STYLES[5:])):
            slide = self.add_text_slide()
            for i, st in enumerate(group):
                col = i % 3
                row = i // 3
                chosen, shapes = styled_container(
                    slide, 0.7 + col * 4.05, 2.2 + row * 2.45, 3.80, 2.15,
                    title=st.replace("_", " ").title(),
                    body="Clean architectural container proving varied geometry.",
                    badge=f"0{group_idx*5 + i + 1}",
                    style=st, dark=False, spotlight=(i == 1),
                )
                self.assertEqual(chosen, st)
                self.assertTrue(len(shapes) >= 1)
        # Pass text-led reason since these 2 test slides isolate card shapes without an infographic diagram
        plan = (
            "| 01 | TX-01 | Container geometry catalog part 1 | |\n"
            "| 02 | TX-01 | Container geometry catalog part 2 | Compare container archetypes |\n"
        )
        passed, issues = self.evaluate(plan)
        self.assertTrue(passed, f"All 10 styled_container archetypes must pass QA; got: {issues}")

    def test_release_gate_blocks_missing_evidence_and_approves_valid_release(self):
        self.prs.slide_width = Inches(13.333)
        self.prs.slide_height = Inches(7.5)
        set_theme_colours(self.prs, {
            "dk1": "0A0E14", "lt1": "FFFFFF", "dk2": "243040", "lt2": "F4F6F8",
            "accent1": "E04F26", "accent2": "0F766E", "accent3": "D97706",
            "accent4": "10B981", "accent5": "64748B", "accent6": "38BDF8",
        })
        slide = self.add_text_slide()
        designed_steps(slide, 0.7, 2.2, 11.9, 4.4, [("A", "One."), ("B", "Two."), ("C", "Three.")], style="chevron_track")
        deck = self.output / "final.pptx"
        self.prs.save(deck)
        self.plan.write_text(
            "| Slide | Mechanic ID | Text-led reason | Reuse reason |\n|---|---|---|---|\n| 01 | SQ-01 | | |\n",
            encoding="utf-8",
        )
        prev = self.output / "preview"
        prev.mkdir()
        sc_path = self.output / "scorecard.json"

        # 1. Must BLOCK when preview PNGs and scorecard are missing
        blocked = evaluate_release(str(deck), str(self.plan), str(prev), str(sc_path))
        self.assertFalse(blocked["passed"])
        self.assertTrue(any("contact sheet" in f.lower() or "rendered slide" in f.lower() for f in blocked["failures"]))

        # Write real-sized dummy renders
        Image.new("RGB", (1280, 720), (245, 245, 245)).save(prev / "_contact.jpg")
        Image.new("RGB", (1280, 720), (245, 245, 245)).save(prev / "slide01.png")

        # 2. Must BLOCK when slide score < 75 or unresolved_major_issues non-empty
        bad_sc = {
            "deck": "final.pptx",
            "critic_mode": "independent_critic",
            "slides": [{
                "slide": 1,
                "scores": {
                    "infographic_intelligence": 15, "art_direction_originality": 12,
                    "visual_craftsmanship": 10, "composition_hierarchy": 10,
                    "typography": 8, "content_clarity": 8, "technical_execution": 5,
                },
                "verdict": "Too generic, needs stronger infographic depth.",
            }],
            "unresolved_major_issues": ["Slide 1 below 75 floor"],
        }
        sc_path.write_text(json.dumps(bad_sc), encoding="utf-8")
        low_res = evaluate_release(str(deck), str(self.plan), str(prev), str(sc_path), check_freshness=False)
        self.assertFalse(low_res["passed"])
        self.assertEqual(low_res["overall_score"], 68.0)

        # 3. Must APPROVE when QA passes, renders exist, overall >= 85, slide >= 75, 0 unresolved issues
        good_sc = {
            "deck": "final.pptx",
            "critic_mode": "independent_critic",
            "slides": [{
                "slide": 1,
                "scores": {
                    "infographic_intelligence": 23, "art_direction_originality": 18,
                    "visual_craftsmanship": 14, "composition_hierarchy": 14,
                    "typography": 9, "content_clarity": 9, "technical_execution": 5,
                },
                "verdict": "Crisp chevron workflow with clear hierarchy and clean typography.",
            }],
            "unresolved_major_issues": [],
        }
        sc_path.write_text(json.dumps(good_sc), encoding="utf-8")
        ok_res = evaluate_release(str(deck), str(self.plan), str(prev), str(sc_path), check_freshness=False)
        self.assertTrue(ok_res["passed"], f"Expected release approval, got: {ok_res['failures']}")
        self.assertEqual(ok_res["overall_score"], 92.0)
        good_sc["slides"] = [[1, 23, 18, 14, 14, 9, 9, 5, "The same scores in the short form."]]
        sc_path.write_text(json.dumps(good_sc), encoding="utf-8")
        short = evaluate_release(str(deck), str(self.plan), str(prev), str(sc_path), check_freshness=False)
        self.assertEqual((short["passed"], short["overall_score"]), (True, 92.0))


if __name__ == "__main__":
    unittest.main()
