#!/usr/bin/env python3
"""Executable Release Gate for Corporate Infographic PPTX Decks.

Refuses release (exit code 1) unless ALL observable evidence & quality gates pass:
  1. Valid `design-plan.md` + `qa_check.py` passes with 0 ERRORs.
  2. Fresh rendered PNG evidence exists in `preview/` (`_contact.jpg` + `slide01..NN.png`),
     non-empty and rendered from the final `.pptx` (not stale Pass-1 renders).
  3. Valid `scorecard.json` covering every slide across all 7 weighted rubric criteria (100 pts):
       - Overall average >= 85 / 100
       - Every individual slide >= 75 / 100
       - Zero unresolved major design weaknesses

Usage:
    python scripts/release_gate.py deck_v2.pptx --plan design-plan.md --preview preview/ --scorecard scorecard.json [--accessibility]
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Dict, List, Optional

from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parent))
from qa_check import run_qa  # noqa: E402

RUBRIC_WEIGHTS: Dict[str, float] = {
    "infographic_intelligence": 25.0,
    "art_direction_originality": 20.0,
    "visual_craftsmanship": 15.0,
    "composition_hierarchy": 15.0,
    "typography": 10.0,
    "content_clarity": 10.0,
    "technical_execution": 5.0,
}

MIN_OVERALL_SCORE = 85.0
MIN_SLIDE_SCORE = 75.0


def evaluate_release(
    pptx_path: str,
    plan_path: str,
    preview_dir: str,
    scorecard_path: str,
    *,
    accessibility: bool = False,
    min_overall: float = MIN_OVERALL_SCORE,
    min_slide: float = MIN_SLIDE_SCORE,
    check_freshness: bool = True,
) -> dict:
    failures: List[str] = []
    warnings: List[str] = []

    pptx_p = Path(pptx_path)
    plan_p = Path(plan_path)
    prev_p = Path(preview_dir)
    card_p = Path(scorecard_path)

    if not pptx_p.is_file():
        return {"passed": False, "failures": [f"Missing PPTX file: {pptx_p}"], "warnings": []}
    if not plan_p.is_file():
        failures.append(f"Missing required design plan: {plan_p}")

    # 1. Automated QA Gate (OOXML, overflow, overlaps, broken words, visual anchor, plan anti-repetition)
    qa_report = run_qa(str(pptx_p), plan_path=str(plan_p) if plan_p.is_file() else None, accessibility=accessibility)
    slide_count = int(qa_report.get("slides", 0))
    if not qa_report.get("passed"):
        err_cats = sorted({i["category"] for i in qa_report.get("issues", []) if i["severity"] == "ERROR"})
        failures.append(f"qa_check failed with {qa_report['summary']['errors']} ERROR(s): {', '.join(err_cats)}")

    # 2. Rendered Visual Evidence Gate (every slide PNG + _contact.jpg must exist & be fresh)
    if not prev_p.is_dir():
        failures.append(f"Missing preview render directory: {prev_p}")
    else:
        pptx_mtime = pptx_p.stat().st_mtime
        contact = prev_p / "_contact.jpg"
        if not contact.is_file() or contact.stat().st_size < 2048:
            failures.append(f"Missing or empty contact sheet: {contact}")
        for idx in range(1, slide_count + 1):
            png = prev_p / f"slide{idx:02d}.png"
            if not png.is_file() or png.stat().st_size < 4096:
                failures.append(f"Missing or empty rendered slide PNG: {png.name}")
            elif check_freshness and (png.stat().st_mtime + 2.0) < pptx_mtime:
                failures.append(
                    f"Stale render detected: {png.name} is older than {pptx_p.name}. Re-run render_preview.py after final edits."
                )

    # 3. Weighted 100-Point Visual Scorecard Gate
    overall_avg: Optional[float] = None
    slide_totals: Dict[int, float] = {}
    if not card_p.is_file():
        failures.append(f"Missing visual evaluation scorecard: {card_p}")
    else:
        try:
            sc = json.loads(card_p.read_text(encoding="utf-8"))
        except Exception as e:
            failures.append(f"Invalid JSON in {card_p}: {e}")
            sc = None

        if isinstance(sc, dict):
            mode = sc.get("critic_mode")
            if mode not in ("independent_critic", "blind_self_rubric"):
                failures.append(f"scorecard.json critic_mode must be 'independent_critic' or 'blind_self_rubric' (got {mode!r}).")

            unresolved = sc.get("unresolved_major_issues")
            if not isinstance(unresolved, list):
                failures.append("scorecard.json must include 'unresolved_major_issues' list.")
            elif len(unresolved) > 0:
                failures.append(f"{len(unresolved)} unresolved major design issue(s) remain: {unresolved[0]!r}")

            entries = sc.get("slides")
            if not isinstance(entries, list) or not entries:
                failures.append("scorecard.json must contain a non-empty 'slides' array.")
            else:
                seen = set()
                keys = list(RUBRIC_WEIGHTS)                    # the short form: [slide, seven scores, verdict]
                entries = [e if isinstance(e, dict) else
                           {"slide": e[0], "scores": dict(zip(keys, e[1:8])), "verdict": str(e[8]) if len(e) > 8 else ""}
                           for e in entries if isinstance(e, dict) or isinstance(e, list) and e]
                for entry in entries:
                    s_num = entry.get("slide")
                    scores = entry.get("scores") or {}
                    verdict = (entry.get("verdict") or "").strip()
                    if not isinstance(s_num, int) or s_num < 1 or s_num > slide_count:
                        failures.append(f"Invalid slide number in scorecard.json: {s_num!r}")
                        continue
                    seen.add(s_num)
                    if len(verdict) < 5:
                        failures.append(f"Slide {s_num} in scorecard.json needs a concise visual verdict.")
                    total = 0.0
                    valid_slide = True
                    for key, max_pts in RUBRIC_WEIGHTS.items():
                        val = scores.get(key)
                        if not isinstance(val, (int, float)) or val < 0 or val > max_pts:
                            failures.append(f"Slide {s_num} score '{key}' must be 0..{max_pts} (got {val!r}).")
                            valid_slide = False
                        else:
                            total += float(val)
                    if valid_slide:
                        slide_totals[s_num] = round(total, 1)
                        if total < min_slide:
                            failures.append(f"Slide {s_num} scored {total:.1f}/100 (below floor {min_slide:.0f}/100) — redesign required.")

                missing_s = [i for i in range(1, slide_count + 1) if i not in seen]
                if missing_s:
                    failures.append(f"scorecard.json is missing evaluations for slide(s): {missing_s}")
                if slide_totals and len(slide_totals) == slide_count:
                    overall_avg = round(sum(slide_totals.values()) / len(slide_totals), 1)
                    if overall_avg < min_overall:
                        failures.append(
                            f"Overall deck score {overall_avg:.1f}/100 is below release threshold {min_overall:.0f}/100."
                        )

    return {
        "passed": len(failures) == 0,
        "pptx": str(pptx_p),
        "slides": slide_count,
        "qa_summary": qa_report.get("summary", {}),
        "overall_score": overall_avg,
        "slide_scores": slide_totals,
        "failures": failures,
        "warnings": warnings,
    }


def main():
    ap = argparse.ArgumentParser(description="Enforce evidence, QA, render freshness, and 100-pt visual scorecard before release.")
    ap.add_argument("pptx", help="Path to final .pptx file")
    ap.add_argument("--plan", required=True, help="Path to design-plan.md")
    ap.add_argument("--preview", required=True, help="Path to rendered preview/ directory")
    ap.add_argument("--scorecard", required=True, help="Path to visual scorecard.json")
    ap.add_argument("--accessibility", action="store_true", help="Require alt text / decorative marking on all visuals")
    ap.add_argument("--out", help="Optional JSON report output path")
    args = ap.parse_args()

    res = evaluate_release(
        args.pptx, args.plan, args.preview, args.scorecard,
        accessibility=args.accessibility,
    )
    if args.out:
        Path(args.out).write_text(json.dumps(res, indent=2), encoding="utf-8")

    status = "RELEASE APPROVED" if res["passed"] else "RELEASE BLOCKED"
    score_txt = f"score={res['overall_score']}/100" if res["overall_score"] is not None else "score=N/A"
    try:
        mode = json.loads(Path(args.scorecard).read_text(encoding="utf-8")).get("critic_mode")
    except Exception:
        mode = None
    if mode == "blind_self_rubric":
        score_txt += " (SELF-SCORED by the designing agent; not an independent rating)"
    print(f"{status}: {Path(args.pptx).name} ({res['slides']} slides) | {score_txt} | failures={len(res['failures'])}")
    for f in res["failures"]:
        print(f"  [BLOCK] {f}")
    sys.exit(0 if res["passed"] else 1)


if __name__ == "__main__":
    import facts
    facts.cli_text()
    main()
