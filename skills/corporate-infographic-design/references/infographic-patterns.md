# Creative Infographic Patterns: Geometry, Build & Text Budgets

Read when building **structured infographic diagrams** (journeys, flows, cycles, funnels, pyramids, SWOT, comparisons, Harvey balls, value chains, Venns, decision trees, targets/curves) instead of plain boxed cards.

> **Mandatory Pro-Craft Re-Skin Rule:** Steal ONLY the **structural geometry** below—**never** rainbow clipart palettes, thick default shadows, or dated template fonts. Render every diagram inside your locked Visual World (`visual-system.md`) using neutral base tones (`lt1`/`lt2`/`dk1`/`dk2`), **1 surgical accent** (+ at most 1 tonal tint/shade), `pick_fonts()`, and generous breathing room.

## Global Diagram Text-Capacity Rules
1. **Short inside shapes, details outside:** Put **1–3 words, a figure, or an icon** *inside* arrows, rings, pyramids, or bubbles; anchor `8–16 word` explanations *outside* on clean baselines or leader lines (`radial_pin`, hairline connectors).
2. **Respect node caps:** Most diagrams collapse above **5–6 nodes** (only bilateral trees and compact scoring grids go higher). For 8+ items, group into 2 tiers or use `designed_table()`.
3. **One shape family per slide + zero deck repetition:** Never repeat the same diagram family twice in one deck.
4. **Precision geometry:** Use `svg_asset()` for razor-sharp arcs, 90° rounded elbows, Gaussian curves, Harvey-ball wedges, teardrop pinwheels, and particle funnels—layering all text as native editable `h.textbox()` shapes outside/over the graphic.

---

## The 12 Creative Infographic Families (55+ Shape Variants)

### 1. Linear & Winding Journeys *(Timelines / Roadmaps — 4–6 nodes | Inside: date/badge `≤10 ch`; Outside: `2–4 w` title + `8–16 w`)*
- **S-Curve / Sine-Wave:** Call **`h.sine_wave_journey(slide, x, y, w, h, n_nodes=4, ...)`** (returns `[(nx, ny, is_top)]` so crest/trough callouts align automatically!).
- **Winding Corner Road:** Thick dark rounded-corner `freeform` (`lw=20 pt`) + thin dashed white centerline + drop-pin badges.
- **Folded Ribbon:** Overlapping horizontal `RECTANGLE` bands linked by darker angled `freeform` fold creases.
- **Zig-Zag Bevel Track:** Staggered upper/lower `rounded_rect` blocks joined by 45° diagonal bridges.
- **Vertical Spine + Anchor:** Center vertical hairline alternating left/right milestones + bold corner summary (`5 Phases · 36 Mo`).
- **Rising Milestone Columns:** Flat architectural columns increasing in height (`h_i = base + i*step`) along one baseline.

### 2. Directional Processes & Flow Bundles *(3–6 stages | Inside: `01` + `1–2 w` or icon; Outside: `2–4 w` + `10–16 w`)*
- **Continuous U-Wave Loop:** Thick ribbon curving alternately *over* and *under* centered `OVAL` icon nodes (`svg_asset`).
- **Figure-8 Vertical Serpentine:** Vertical snaking track weaving around nodes with alternating horizontal `pill_badge` banners.
- **Interlocking Chevrons / Puzzle:** Flush `CHEVRON` / `PENTAGON` or custom notched blocks (`0.06"` seam) locking left-to-right.
- **Multi-Lane 90° L-Turn Elbows:** Nested parallel vertical stems bending 90° outward into stacked horizontal arrowheads (`svg_asset`).
- **Converging Ribbon Bundle:** 3–5 angled ribbons (`freeform`/`svg_asset`) merging into 1 focal target or output shaft (`≤22 ch` on ribbon).
- **Diverging Fan Arrows:** Single root trunk splitting symmetrically into 3–5 directional arrows ending in icon badges.

### 3. Closed Loops & Orbital Cycles *(3–6 nodes | Inside arc: `1–2 w`/num; Flanking cols: `2–3 w` + `10–16 w`, 2 lines max)*
- **Segmented Arrow-Ring:** `h.layered_ring_segment()` (4–6 arcs with `5°` gaps) orbiting a central metric/title core.
- **Teardrop / Blade Pinwheel:** 4–6 pointed asymmetric petals wrapping a center hub (`svg_asset`) + flanking left/right text.
- **Alternating Arc-Wave Chain:** Row of `OVAL` rings joined by alternating top/bottom 180° arc bridges.
- **Entry → Core Loop → Exit Bridge:** Left input pill → 4-arc central cycle → right output pill (ideal for recurring workflows).
- **Ascending Meshed Rings:** 3–5 tangent concentric rings climbing diagonally to express compounding momentum.

### 4. Funnels & Conversion Pipes *(4–5 stages | Inside: `1–3 w` + metric; Side callout: `10–16 w`)*
- **Horizontal Dot-Density Particle Funnel:** Call **`h.particle_funnel(slide, x, y, w, h, counts, ...)`** (returns `[(col_cx, col_w)]` so stage headers & bottom copy align cleanly!).
- **Tapered Trapezoid Funnel:** Stacked `freeform` trapezoids (`top_w > bot_w`) + right-side numbered leader callouts.
- **Dual Split Funnel:** Two mirrored half-funnels flanking a central stage column (comparing 2 channels stage by stage).
- **Horizontal Spotlight Cone:** Narrowing horizontal cone with numbered elliptical cross-sections + top/bottom callouts.

### 5. Pyramids & Ascending Stacks *(3–5 tiers | Apex: `01`/icon ONLY; Lower: `1–3 w`; Always place `10–16 w` on side leaders)*
- **Centered Pill-Tier Pyramid:** Widening centered `pill_badge` rows (`w_i = 1.4 + i*0.85"`) with alternating left/right callouts.
- **Ascending Staircase:** 4–5 flat blocks rising left to right for maturity or growth (`sl.staircase`).
- **Honeycomb Hex Pyramid / Inverted Funnel:** `1-2-3-4` tiled `HEXAGON` stack, or an inverted 4-tier funnel distilling to 1 core.

### 6. Matrices, SWOT & 4-Quadrant Systems *(4 quadrants or 5×5 grid | Inside: `1 w` + letter/icon; Flank: `15–26 w`)*
- **45° Rotated Diamond Cluster:** 4 angled rounded squares framing a center diamond + outer letter medallions + horizontal flanks.
- **4-Petal Leaf Pinwheel:** Call **`h.leaf_swot(slide, cx, cy, size, labels, ...)`** (returns `{'tl','tr','bl','br'}` anchor coords for crisp flanking callouts!).
- **Nested Concentric U-Swirl:** 4 concentric 270° rounded tracks (`svg_asset`) opening rightward into 4 stacked descriptions.
- **Winged Quadrant Ring:** 4-slice `layered_ring_segment()` extending 2 horizontal wing bars left & 2 right.
- **Interlocking 4-Ring Chain:** Horizontal `S–W–O–T` linked thick rings with alternating top/bottom callouts.
- **5×5 Likelihood × Impact Heatmap:** Tight semantic-tinted `rounded_rect` grid (`1 w` per cell) + right-side mitigation cards.

### 7. Head-to-Head Comparisons *(2 subjects × 3–5 criteria | Label: `2–3 w` + value; Optional `8–12 w` takeaway)*
- **Mirror Tornado Bars:** Call **`h.tornado_bars(slide, x, y, w, h, items, ...)`** (native center criteria + diverging left/right bars).
- **Dual Hemisphere Bridge:** Two large opposing `OVAL` anchors joined across the center by 4–5 hairline metric bridges + `%` dots.
- **Central Hinge / Magnifier Split:** Shared center hub splitting 3 mirrored horizontal pill bars left vs. right.
- **Forked Signpost Arrows:** Diverging left/right top chevrons over mirrored icon-and-copy rows (Pros vs. Cons / As-Is vs. To-Be).
- **Dual Ring + Synced Mini-Bars:** Two big `%` rings sitting directly above matched multi-year mini column charts.

### 8. Harvey Balls & Visual Scoring *(4–5 cols × 4–6 rows or 4–5 steps | Row label `≤32 ch`, Col header `1–2 w`)*
- **5-Step Maturity Strip / Capability Matrix:** Call **`h.harvey_ball(slide, x, y, size=0.28, fraction=0.75, ...)`** (cached crisp `0.0..1.0` pie wedges — combine with `designed_table` or custom grid + 1-line footer key).
- **Proportional Bubble Harvey-Balls:** Circle *diameter* encodes scale/volume while *filled wedge* encodes score/share.
- **Pill-Bar + Terminal Harvey Badge:** Horizontal feature bars ending in a right-anchored fractional pie circle + `%`.

### 9. Value Chains & Operating Models *(3–4 support + 4–5 primary | Support bar: `3–6 w`; Primary col: `2 w` + `8–12 w`)*
- **Classic Porter Chain:** 3–4 full-width horizontal support bands over 4–5 vertical primary blocks, capped by a full-height right `CHEVRON` margin arrow.
- **Dual-Arch Sandwich Chain:** Top & bottom wide tapered `freeform` enabler bars framing 5 central chevron stages.
- **Cascading Staggered Stepper:** 5–6 horizontal `pill_badge` bars shifting right down the slide (`x_i = x0 + i*0.45"`).

### 10. Venn Overlaps *(3–5 sets | Inside: `1–2 w` ONLY; Outside leaders: `10–18 w`)*
- **Translucent 3/4-Circle Venn:** Overlapping `OVAL`s (`alpha=68–76%`) with crisp thin rims + center sweet-spot label.
- **Linear Overlapping Chain:** 4–5 horizontal circles spaced `0.78 * d` apart showing progressive handoff/blending.
- **Bottom-Anchored Nested Concentric:** 3–4 circles sharing a bottom tangent (TAM/SAM/SOM or nested impact scopes) + side leaders.

### 11. Decision Trees & Branching Logic *(Depth ≤3, ≤8 leaves or ≤12 bilateral | Node `≤24 ch`)*
- **Left-to-Right Decision Tree:** Root circle/pill branching rightward via orthogonal `freeform` elbows into aligned leaf outcomes.
- **Diamond Gate Flow:** `DIAMOND` yes/no condition gates routing cleanly to labeled outcome pills.
- **Bilateral Center-Root Tree:** Center root branching left & right simultaneously (uses full 16:9 width cleanly).
- **Rising 90° Circuit-Trace Tree:** Orthogonal circuit stems rising from 1 base point into 4–6 staggered `OVAL` badges.

### 12. Targets & Sculptural Data Curves *(3–6 items | Inside curve/ring: `%` or `1 w` ONLY; Outside: `8–14 w`)*
- **Bullseye + Converging Pillars:** Concentric `OVAL` target rings hit by 3–5 angled `freeform` strategic ribbons.
- **Gaussian / Mountain Peak Curves:** Overlapping cubic-Bezier bell curves or translucent triangles (`svg_asset`, `alpha=78%`) with circular `%` peak badges—far more editorial than boxy bar charts.
- **Nested 90° L-Turn Progress Tracks:** 4–5 concentric thick rounded tracks bending vertical-to-horizontal (`svg_asset`) with bottom `%` ticks + right labels.
- **Variable-Radius Coxcomb / Polar Rose:** Radial wedges (`svg_asset`) whose *radius* encodes metric size around a central hub + flanking callouts.
