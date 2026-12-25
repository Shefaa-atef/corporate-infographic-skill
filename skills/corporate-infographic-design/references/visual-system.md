# Visual System: 4 Pro Worlds, Hero Integration & Reading Order

> **v5 note:** when a Style DNA is rolled, read v4 helper names here as their v5 equivalents:
> `designed_steps` → `sl.winding_road` / `staircase` / `fan_steps`; `designed_layers` → `sl.layer_stack`;
> `designed_components` → `sl.orbit_hub` / `honeycomb`; `designed_matrix` → `sl.petal_quad` / `heat_matrix`;
> `glass_bubbles` → `sl.bubble_cluster`; `styled_container` / spotlight card → `sd.card` (fill=`sl.P(S)` for
> an inverted tile, used sparingly); `designed_table` stays the tool for tables.


---

## 1. Choose ONE of the 4 Agency Visual Worlds (Lock Per Deck)

Pick the visual world that best matches the subject and write a 4-line Manifesto in `design-plan.md`:

| Visual World | Signature Look | Best Subjects |
|---|---|---|
| **1. Dark field, one bright accent** | A deep colour field (never flat `#000000`) + one large photo or figure + a single bright accent on about 5% of the slide | Finance, technology, executive keynotes |
| **2. Light tiles** | Crisp off-white/alabaster canvas + smooth rounded or chamfered/notched cards + optional dark/gradient spotlight card (not in every bento) + **1–2 photo or chart tiles** + luxury breathing space inside cards | Corporate strategy, annual reports, SaaS, pilot approvals |
| **3. Cutout-Driven Physical Storytelling** | Real photographed objects, cut out/products/machinery (`remove_bg` + `add_ground_shadow`) acting as the slide's physical skeleton—overlapping giant type, straddling curved seams, or sitting dead-center as a radial hub (`radial_pin`) | Industrial, construction, logistics, hardware, physical products |
| **4. Swiss Editorial & B&W Architectural** | High-contrast B&W or duotone edge-bleeding photography + 1 razor-sharp pop accent (crimson, acid-yellow, terracotta, cobalt) + giant `70–130 pt` numerals + hairline grids + 55–68% calm negative space | Consulting reports, milestones, leadership, architecture, brand books |

---

## 2. Integrate, Don't Park Beside (The Core Agency Move)

What separates an agency slide from a generic AI slide is **how text and visual fuse into one object**:

- **40–60% Hero Rule:** Squint at the slide—you should see ONE big crafted graphic or monumental display headline, not polite medium text blocks with a tiny side diagram.
- **Replace the 4 Lazy Code-Brain Defaults:**
  1. Instead of a **stiff 50/50 vertical split with empty corners** → use **Behind-Object Giant Poster Type** (90–120 pt display headline partially overlapped by a transparent cutout) OR a clean framed editorial cover with tight alignment.
  2. Instead of a **vertical `01–04` list beside a floating image joined by a thin stick arrow** → seat the **hero object dead-center** and orbit the 4 stages around it (2 left right-aligned, 2 right left-aligned) via `h.radial_pin()`, OR weave a curved S-path/unified strip.
  3. Instead of **4–5 scattered floating islands** (e.g., separate paragraph + floating photo + stat card + dark table) → enforce **Max 2 Macro Zones** with one crystal-clear entry point (e.g. Clean Light Left `35%` for the claim & hero stat → Solid Dark Right `65%` with pill-masked photo crowning a compact `verdict_dark` table).
  4. Instead of **all-text bento boxes** → put **real visual craft inside the bento**: at least 1 cropped material/photo tile with overlaid stat + graphical data widgets (`h.gantt_pills()` for schedules, `h.threshold_bars()` for target-vs-actual specs) instead of bulleted text.

---

## 3. Reading Order & 5-Second Hierarchy

Every slide must pass the 5-second test:
1. **What is `#1`?** One unmistakable focal point (giant `54–110 pt` figure/headline OR 40–60% hero visual). Two hierarchy levels never share the same size and weight.
2. **What is `#1 → #2 → #3`?** Keep to **2 macro zones** (e.g., Claim Left → Evidence Right, or Hero Center → Orbiting Callouts). Use proximity, alignment, and scale *before* adding borders or boxes.
3. **Luxury Negative Space:** Calm breathing room inside tall cards and around hero visuals makes slides look expensive. Never stuff filler progress bars or extra corner stats just to fill whitespace.

---

## 4. Pictures and cutouts

- **Pictures belong to the deck, not to the skill.** None are stored; `scripts/visuals.py` makes or fetches each one. Pick the kind by the slide's job:

| The slide needs | First choice | Then |
|---|---|---|
| A cover or one memorable image | generated image (`ai`, role `cover`) | photo, drawn scene |
| Proof: a place, a product, people at work | the user's photo, stock photo (`photo`) | cut-out |
| An object that breaks out of the layout | generated or stock cut-out (`ai`, `object`) | vector |
| Steps, categories, lists | vector or icon, one style | drawn objects (`props`) |
| An idea nobody can photograph (a hidden leak, a merger) | generated illustration or paper look | drawing from shapes |
| A playful product or training slide | 3D object, small | vector |
| Numbers | the chart itself | a cut-out of the thing counted |

- **Judge it like an art director:** would this picture still make sense on another company's slide? Then it is too general. Say the moment, the place and the detail that matters.
- **Clean cutouts:** a whole object on a simple background, sharp edges, no hands, no other company's logo. Look at the cut before you place it.
- **Photo discipline:** never an unmasked small rectangle. Use the photo large, or crop it with `ic.mask_image()`; `ic.directional_fade()` makes a calm side for text.
- **At most one slide in three** is carried by a picture; charts and drawings carry the rest.

---

## 5. Icons as a Calm Visual Language (When to Use vs. Skip)

- **Hero/pitch slides:** Let **ONE big visual subject** (cutout, photo, chart) carry 2-second recognition—keep small UI icons minimal (`0–2`).
- **Dense multi-point consulting slides** (lifecycles, 6+ principles, comparison lists): Use `h.svg_icon(..., tier=...)` so icons never shout simultaneously:
  - `tier="primary"` (`0.38"`, duotone fill) — section/hero anchors (optional subtle disc).
  - `tier="secondary"` (`0.25"`, single color light tint) — unified process steps (no box).
  - `tier="supporting"` (`0.18"`, pure muted outline, zero fill) — inline with heading baseline (**never inside a box**).
  - **No duplicate encoding:** Don't stack icon + number + arrow + box when one already carries the meaning.
