# Eval Brief 01 — English Growth Plan: a Bakery Chain (6 Slides)

## User Prompt
"Create a 6-slide PowerPoint deck (`bakery_plan.pptx`) for the owners of Morning Loaf, a made-up chain of 12 bakeries, about opening earlier and wasting less bread. All figures are invented for this test. Content:
- Cover: Fresh by seven, less in the bin. Plan for 2027.
- 4 moves: (1) bake in two rounds; (2) order flour by forecast; (3) sell day-old bread at half price; (4) train 48 bakers.
- Proof: a 3-month trial in 2 shops cut unsold loaves from 18% to 11%.
- Trend and mix: unsold loaves 2022–2026 (21%, 20%, 19%, 18%, 18%) and sales by product (bread 46%, pastry 31%, coffee 23%).
- Table: the 4 moves with owner, cost, share complete and status.
- Close: 3 decisions for the owners (approve $90,000, pick the next 4 shops, start in March)."

## Acceptance Rubric (MUST All Pass)
1. **Zero Generic OS Fonts:** Uses installed typography from the Style DNA, never `Segoe UI`/`Tahoma`/`Arial`/`Calibri`.
2. **Strong Cover:** One large subject drawing or photo that belongs to the topic, with a large title.
3. **Zero Hollow Cards:** No `hollow_card` QA errors or warnings.
4. **Designed Table:** The table slide uses a designed table, never a plain Office table.
5. **Zero Repeated Mechanics:** All 6 slides declare different shapes in `design-plan.md` (`qa_check.py --plan` passes with 0 errors).
6. **Verified Visual Render:** Rendered with `render_preview.py` and every PNG looked at.
