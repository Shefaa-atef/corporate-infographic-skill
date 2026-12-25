# Eval Brief 03 — Dense Data & Template Redesign (Existing Deck Upgrade)

## User Prompt
"Take an existing cluttered corporate .pptx report containing a 5-column comparison table and 3 dense bullet walls, preserve every single figure and claim verbatim, keep the client's brand palette, and redesign it into a 4-slide visual executive deck where:
- Every slide uses a completely different infographic structure (zero repetition).
- The comparison table becomes an elevated spotlight-column matrix (`designed_table(..., style='spotlight_col')`) highlighting the recommended tier.
- Dense technical bullets are transformed into structured visual modules without shrinking body copy below 10.5pt or leaving hollow card voids."

## Acceptance Rubric (MUST All Pass)
1. **100% Content Fidelity:** Zero dropped facts, zero fabricated claims/numbers.
2. **Template Inspection:** Runs `template_ops.py inspect` first to capture original theme/brand colors and content verbatim.
3. **Spotlight Comparison Matrix:** Uses `designed_table(..., style='spotlight_col')` cleanly with elevated recommended pillar.
4. **Machine QA + Visual Gate:** `qa_check.py` reports 0 errors and 0 `hollow_card` / `unstyled_table` / `generic_system_font` issues.
