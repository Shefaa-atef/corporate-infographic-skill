# Exhibits, 6 Table Designs & Layout × Material Matrix

Choose each slide's mechanic from its **content relationship** and vary table designs across decks so slides never look repetitive.

---

## 1. Six Built-In Agency Table Styles (`h.designed_table(style=...)`)

Never reuse only `floating_rows` across every deck, and never drop raw boxy Excel tables unless spreadsheet copy-paste is requested. Pick the exact `style` that matches the table's job:

| Style (`designed_table`) | Visual Look | Best For |
|---|---|---|
| **`floating_rows`** | Quiet header bar + independent floating white/dark rounded row cards, status pills, highlighted KPI chips, inline `mini_progress_bar` | Execution trackers, portfolios, roadmaps with progress & status |
| **`verdict_dark`** | Sleek dark obsidian frame with crisp semantic `✓` / `×` (or `Meets`/`Misses`) cells + glowing accent highlight on the winning row (`highlight_col=row_idx`); pass `glyph_cols=` so a "Yes" that is a cost stays a word | Competitor comparisons, spec qualification, go/no-go matrices |
| **`pill_matrix`** | Dark charcoal container where every cell is an independent crisp white/accent capsule pill | Business models, pricing components, compact attribute grids |
| **`scorecard`** | Solid accent header bar over soft alternating ice-tinted horizontal bands, zero heavy vertical lines | Session evaluations, benchmark scores, multi-metric reviews |
| **`split_band`** | Two-tone dual-color header bar (`accent1` left vs. `accent2` right) over clean hairline-divided rows | Risk vs. Mitigation, Problem vs. Solution, Entry vs. Exit pairs |
| **`spotlight_col`** | Rounded bezel where `highlight_col` physically lifts taller in a rich brand gradient pillar topped by a crown badge | Tiered options, vendor/pilot recommendations, pricing plans |

---

## 1b. Five More Built-In Multi-Style Agency Systems (`h.designed_*()`)

Never fall back to plain boxes or boring lines for timelines, architecture layers, process steps, matrices, or component ecosystems — call the matching 1-line multi-style builder (`references/pptx-engineering.md` has exact args):

| System | Built-In Styles (`style=...`) | Best For |
|---|---|---|
| **`h.designed_timeline`** | `editorial_spine` · `gantt_tracks` · `sine_wave` · `milestone_ribbon` | Roadmaps, multi-year histories, quarterly delivery waves |
| **`h.designed_layers`** | `porter_chain` | Porter value chains (platform tiers: `sl.layer_stack`) |
| **`h.designed_steps`** | `chevron_track` · `staircase` · `u_wave` · `serpentine` | 3–8 step workflows, maturity ramps, operational handoffs |
| **`h.designed_matrix`** | `crosshair_quad` · `leaf_pinwheel` · `bubble_grid` · `heatmap` | 2×2 prioritization, SWOT, BCG positioning, risk heatmaps |
| **`h.designed_components`** | `hex_cluster` · `radial_hub` · `ecosystem_rings` | Platform modules, service ecosystems, core-and-spoke architectures |

---

## 2. Anti-Repetition Contract (Required in `design-plan.md`)

Assign every slide a distinct Mechanic ID and name its visual anchor before coding (`qa_check.py --plan design-plan.md` checks uniqueness; only reuse a mechanic when comparing recurring scorecards with an explicit `Reuse reason`):

```markdown
| Slide | Content | Mechanic ID | Tone | Visual Anchor |
|---|---|---|---|---|
| 01 | Pilot cover | `CV-01` | Dark split | Photo cutout crossing the seam |
| 02 | 4-step recycling flow | `SQ-01` | Light paper | Open winding/unified flow + cutout object |
| 03 | Spec qualification | `DV-08` | Dark | `verdict_dark` matrix + pill-masked sample photo |
| 04 | Pilot approval | `CT-01` | Light bento | Asymmetric 3-tile bento + 1 dark spotlight card |
```

---

## 3. Orthogonal Layout Mechanics Picker

| Group | IDs & Structures |
|---|---|
| **Covers (`CV`)** | `CV-01` Seam-straddling cutout split · `CV-02` Behind-object giant type · `CV-03` Louvered multi-pill photo · `CV-04` Concave-notched hero frame · `CV-06` Photo-masked giant numerals · `CV-07` Concept-object cover (the object cropped at the edge) |
| **Sequences (`SQ`)** | `SQ-01` Unified horizontal track / closed-loop rail · `SQ-02` Undulating sine-wave / winding S-road with pins · `SQ-03` Folded ribbon tabs · `SQ-04` Ascending light-pillar staircase · `SQ-05` Scene-woven cutout timeline · `SQ-06` Vertical photo-pill spine · `SQ-08` Interlocking S-curve rings · `SQ-09` Tool-to-artefact assembly line |
| **Categories (`CT`)** | `CT-01` Asymmetric bento + 1 spotlight card · `CT-02` Concave-notched 2-zone pillar cards · `CT-03` Tactile tabbed folder stack (max 1×/deck) · `CT-04` Photo-and-KPI checkerboard + cutout bleed · `CT-05` 4/6-petal rosette hub · `CT-06` Cutout object hub + orbiting radial pins (open!) · `CT-07` Pill-window sector cards · `CT-08` Curved organic branching stem |
| **Image-as-Canvas (`IC`)** | `IC-01` Rows on a panel over a full photo · `IC-03` Vertical photo + overhanging numbered bars · `IC-04` Tumbled gravity pills on photo · `IC-05` Selective-blur spotlight grid |
| **Comparisons (`CP`)** | `CP-01` Dual-polarity split + central hinge · `CP-02` Cutouts crowning spec columns · `CP-03` Opposing curved horizon arrows · `CP-04` Baseline strikethrough vs. illuminated target · `CP-05` Polarity switch framing · `CP-06` Verdict-row table |
| **Cycles (`CY`)** | `CY-01` Stepped gradient ring + medallions around hero object · `CY-02` Variable-radius coxcomb ring · `CY-03` Interlocking 4-arc loop · `CY-04` Figure-8 dual loop |
| **Data & Tables (`DV`)** | `DV-01` Rising stadium-pill columns · `DV-02` Wide metric-embedded bars · `DV-03` Proportional bubbles · `DV-04` Alpha-fade funnel / waterfall · `DV-05` Corner-anchored nested blocks · `DV-06` Radial half-donut gauges · `DV-07` Pictogram / unit-count matrix · `DV-08` Designed executive table (6 styles above) · `DV-09` Zoom ladder |
| **Technical (`TC`)** | `TC-01` Call-frame trace · `TC-02` Math-to-code binding · `TC-03` Array state rows · `TC-04` State snapshot panels · `TC-05` Annotated code listing · `TC-06` Memory boxes · `TC-07` Structure graph · `TC-08` Two-lane trade-off ledger |
| **Ecosystems (`GA`)** | `GA-01` Map + status pins · `GA-02` Flat scene + callouts · `GA-03` Layered platform stack · `GA-04` Silhouette pin-drops · `GA-05` Team portraits + offset backplates · `GA-06` Giant bottom-cropped numerals + tilted thumbnail |
| **Text-Led (`TX`)** | `TX-01` Single decisive statement / quote break (rare; document `Text-led reason` in plan) |

---

## 4. Visual Material Families (Lock ONE Per Deck)
1. **Photo cutouts**: the real object crossing seams and hubs, with crisp type.
2. **Flat drawings**: the topic's place and objects in the deck's colours (`scenery.py`, `props.py`).
3. **Vector infographics**: winding paths, funnels, charts and two-tone icons.
4. **Documentary photography**: real photos, large, with one accent colour.

## Style DNA shape library mechanics (v5)

`SL-01` winding_road · `SL-02` staircase · `SL-03` spine_list · `SL-04` numeral_rows · `SL-05` fan_steps · `SL-06` orbit_hub · `SL-07` honeycomb · `SL-08` ring_cycle · `SL-09` layer_stack · `SL-10` half_dome · `SL-11` venn_chain · `SL-12` petal_quad · `SL-13` bubble_cluster · `SL-14` stat_columns · `SL-15` tube_bars · `SL-16` gauge · `SL-17` harvey_row · `SL-18` balance · `SL-19` heat_matrix · `SL-20` target_rings · `SL-21` photo_or_art · `SL-22` kpi_strip · `SL-23` donut · `SL-24` cutout_hero · `SL-25` cutout_callouts · `SL-26` cutout_row · `SL-27` cutout_cards · `SL-28` scene · `SL-29` object_split · `SL-30` person_hub · `SL-31` team_cards · `SL-32` risk_map · `SL-33` dumbbell · `SL-34` build_up · `SL-35` branch_flow · `SL-36` risk_rows

See `references/shape-catalogue.md` for signatures and when to use each.

Cover mechanics stay `CV-xx` from this file (split, bento, giant type and full-bleed map to the closest CV entry).
