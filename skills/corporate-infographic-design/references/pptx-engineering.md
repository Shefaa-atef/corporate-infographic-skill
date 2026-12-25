# PowerPoint & OOXML Engineering Reference (Black-Box API Card)

**Contents:** 00. Slide recipes (start here, v6) · 0. Style DNA + Shape Library (v5, for slides no recipe covers) · 1. Setup & Boilerplate (`13.333" × 7.5"`, 16:9) · 2. Exact Verified Signatures (`import pptx_helpers as h`) · 3. QA, Render, Release Gate & Template CLI (Exact Flags) · 4. Key OOXML & Cross-Platform Gotchas

> **Usually you do not need this page:** `python scripts/api.py <name>` prints one function's signature and notes.
> **Token-Efficiency Rule (Black-Box Scripts):** Every signature you need is listed verbatim below. **Do NOT `read_file` on `scripts/pptx_helpers.py`, `scripts/infographic_helpers.py`, `scripts/qa_check.py`, `scripts/release_gate.py`, `scripts/render_preview.py`, `scripts/image_craft.py`, or `scripts/iso_art.py`** unless you hit an explicit Python traceback. Execute or import them directly.

---

## 00. Slide recipes (start here, v6)

```python
import style_dna as sd, recipes as rc                 # scripts/
S = sd.roll_style(seed=None, brand=None, mood=None, frame=None, keep="style_seed.txt")   # keep: same look on rebuilds
d = rc.Deck(S, footer="Client  ·  Deck name", template=None, out_dir=None, topic="", material=None, moments=True)
#   moments: every third chart slide stands on the deck's strong colour, by itself; False keeps all pages calm
#   topic: a few words on the subject; picks the texture (paper|torn|kintsugi|fabric; plaster and metal only by name). material= names one, "none" = flat
rc.cover(d, title, emphasis="", subtitle="", figure=None, picture=None, credit="", facts=(), notes="", layout=None, screen=(), scene=None)   # layout "field" (colour field) | "calm"; rolled. facts: up to 2 more (value, label)
rc.numbers(d, kicker, title, emphasis, stats, insight="", points=(), source="", notes="")      # stats: (value, label[, weight]); weights only for the same measure; without weights the first figure becomes the hero panel
rc.around(d, kicker, title, emphasis, picture, points, source="", notes="", credit="", center=None, screen=())   # 4-6 points (head, body[, short figure]) around one subject; picture=None + center=("11 days", "payout") puts the figure in the middle
rc.share(d, kicker, title, emphasis, parts, center="", center_sub="", insight="", source="", notes="")   # parts: (label, share[, note]), story part first
rc.process(d, kicker, title, emphasis, steps, source="", notes="", icons=None, objects=None)                 # steps: (title, body[, metric]); body may be a list of 2-4 outputs per step
rc.today_vs_target(d, kicker, title, emphasis, rows, insight="", labels=None, source="", notes="")   # rows: (label, today, target, scale_max[, today_text, target_text])
rc.compare(d, kicker, title, emphasis, items, delta=None, insight="", lead=-1, objects=None, source="", notes="")   # one measure, 2-5 options, true to scale; items: (label, value, value_text[, note]); delta: (gap, label); lead: the option the title is about
rc.equation(d, kicker, title, emphasis, factors, result, signs=(), insight="", objects=None, source="", notes="")   # a sum as tiles or as a bill; factors: 2-4 (value, label); result: (value, label); signs: "×" default, "÷", "+", "−"
rc.scale(d, kicker, title, emphasis, points, limit=None, end=None, obj=None, insight="", source="", notes="")   # 2-5 values of one measure on a line from zero; points: (value, value_text, label), the title's point first; obj: props.NAMES
rc.growth(d, kicker, title, emphasis, periods, series_names, values, unit="", target=None, target_label="", forecast_from=None, source="", notes="")
rc.timeline(d, kicker, title, emphasis, phases, source="", notes="")                          # phases: (when, title, body)
rc.pictogram(d, kicker, title, emphasis, rows, item="", insight="", source="", notes="")   # rows (1-4): (label, count, total 3-20[, value text]); item: props.NAMES, found from the title by default
rc.photo(d, title, emphasis="", picture=None, figure=None, text="", kicker="", credit="", side="", source="", notes="")   # a photo, full slide or beside the words (rolled; busy photos always beside); side: its calm side (left | right); figure: (value, label)
props.draw(s, S, name, x, y, size, on=None, one=None); props.pick(texts); props.NAMES   # 67 flat topic objects; on: slot behind; one: silhouette slot
rc.bridge(d, kicker, title, emphasis, steps, factors=(), unit="$k", insight="", source="", notes="")   # waterfall; steps: (label, signed amount), last (label, None) = computed result; factors: (value, label) that multiply into step 1
rc.route(d, kicker, title, emphasis, stops, insight="", source="", notes="")   # transit-map line; stops: (name, detail[, time or distance]), 3-7 real places in order
rc.payback(d, kicker, title, emphasis, cost, scenarios, years=5, unit="$k", insight="", source="", notes="")   # cost: upfront amount in unit; scenarios: (label, net saving a year), expected case first
rc.operating_model(d, kicker, title, emphasis, work, directs=(), assesses=None, supports=None, feedback=None, insight="", picture="", source="", notes="")   # every part: (layer, who, what); feedback takes a 4th item, the directing part it returns to; only links the source states
rc.handovers(d, kicker, title, emphasis, steps, labels=None, insight="", source="", notes="")   # 3-6 (step, owner, deliverable): one lane per owner
rc.scorecard(d, kicker, title, emphasis, rows, headers=None, words=None, source="", notes="")   # rows: (measure, target, actual[, status]); the target with its sign or range ("≤10 days", "90-95%"), N/A stays unmeasured; all gaps on one target line; at most 8
rc.risks(d, kicker, title, emphasis, items, source="", notes="")                              # items: (risk, why, action[, "High"|"Medium"|"Low"])
rc.product(d, kicker, title, emphasis, picture, callouts, source="", notes="")                # callouts: (head, body)
rc.ask(d, title, emphasis, decision, figures, steps, kicker="", source="", notes="")   # figures: (value, label); steps: (when, what)
d.save("deck.pptx")
# Lessons (scripts/lessons.py, deck made with kind="lesson"); every recipe also takes source= and notes=
le.anatomy(d, kicker, title, emphasis, drawing, parts, focus=(), steps=False, key=(), insight="")   # drawing: heart, valve, plant, earth, volcano or {"parts": [(name, shape, tone)]}; parts: (part, text) or (part, label, text); key: (part, meaning)
le.system(d, kicker, title, emphasis, inputs, core, outputs, store=None, labels=("Input", "Output"), flow=None)   # inputs/outputs (1-4): "Printer" or ("Printer", "printer"); core (1-3): (part, what it does[, object]); store: (name, text[, object])
le.pipeline(d, kicker, title, emphasis, items, insight="")   # 3, 5 or 7 in turn: thing (name, body[, lines or object]), tool (name, body), thing ...
le.narrowing(d, kicker, title, emphasis, values, lead, facts=(), legend=("Still in play", "Ruled out"), axis="", insight="")   # values: falling amounts or (label, amount); lead, facts: (value, label)
le.flows(d, kicker, title, emphasis, charts, lead=-1, exit_label="")   # 1-3 dicts: name, steps ("...?" = test), back, exit, figure, figure_label, note, code=True for a code name
le.states(d, kicker, title, emphasis, steps, capacity=0, phases=(), lead=None)   # steps: (operation, contents bottom up, state line); phases: (first, last, text)
le.tree(d, kicker, title, emphasis, root, orders=(), lead="", empty=False, insight="")   # root: (label, [children]), None = empty branch; orders: (name, rule, [labels])
le.code(d, kicker, title, emphasis, lines, marks, output="", name="")   # marks: (line or (first, last), heading, explanation)
# Arabic: pass Arabic strings; recipes mirror the layout and use Arabic chrome labels automatically (rc.LABELS).
# picture= takes a file path, words ("delivery van": the best picture this computer can make or fetch; "ai: ", "object: ", "vector: ", "3d: " choose the kind), "phone" or "laptop" (drawn), or None.

import materials                                       # the same textures on a hand-built slide, right after sd.blank
materials.background(s, S, kind, field="accent1", side="right", out_dir="assets")

import scenery                                         # flat native illustrations in the palette, grouped
scenery.draw(s, S, kind, x, y, w, hgt, on=None, night=False)        # rooftop|nightbus|cars|hospital|market|park|railpark|city|coast|farm|industry|energy|campus|road|home|office|servers|stage|stadium|beach|airport|ambulance|museum|pipes|library|exam|supermarket|ebus; on = palette slot behind it
scenery.for_topic(text) -> kind or None; scenery.screen(s, S, "smartphone"|"laptop", (x, y, w, h), lines)

import web_photo
web_photo.find(query, out_dir="work/photos", n=3, source="auto", orientation="landscape", min_width=1200, any_licence=False)
#   -> [{path, credit, licence, page, source, title}]; raises RuntimeError when every source fails
sl.photo_credit(s, S, credit, x, y, w, on_photo=False)
```

The older v4 builders in §1 onwards are for tables and exhibits the recipes and the shape library lack.

---

## 0. Style DNA + Shape Library (v5, for slides no recipe covers)

```python
import style_dna as sd, shape_library as sl          # scripts/
S = sd.roll_style(seed=None, brand=None, mood=None, palette=None, type_system=None, dark=None)
prs = sd.new_deck(S, template=None)                   # 16:9, theme colours + theme fonts from S
s = sd.blank(prs, S, background=None, fill_role=None) # paints the style's background (decorative); background="flat" turns motifs off on a busy slide
sd.title(s, S, head, emphasis="", x=None, y=0.62, w=8.6, hgt=1.6, size=None, color=None, align=None, move=None)
sd.text(s, S, x, y, w, hgt, txt, size=12, role="body"|"strong"|"title"|"label"|"numeral", color=None, align=None, anchor=MSO_ANCHOR.TOP, line=1.15)
sd.label(s, S, x, y, w, txt, color=None, size=9.5, align=None)
sd.card(s, S, x, y, w, hgt, fill=None, outline=None, radius=None, shadow=None, kind=None)
sd.pill(s, S, x, y, txt, fill="accent2", color=None, size=9) -> (shape, width)
sd.arrow_button(s, S, x, y, d=0.46, fill="accent2")
sd.ornament(s, S, x, y, size=0.5, color=None, kind=None)   # (x,y) = centre; size ≈ 0.3–0.6 in; "ribbon" spans ~7.5×size wide, keep it in empty space
sd.big_numeral(s, S, x, y, txt, size=120, color=None, kind=None, w=None, align=None)   # "outlined" shows as an outline in PowerPoint; LibreOffice previews render it solid
sd.head(s, S, kicker, title, emphasis="", w=8.6, x=None, kind=None, size=None, no=None) -> y0   # REQUIRED header on content slides; one kind per deck (stack|rule|tab|kicker_line rolled; kind="index", no=n opt-in); returns where content may start
sd.footer(s, S, left, right="", page=None)   # on a scene slide the page number sits on a chip automatically
# Style roles: S.ink S.muted S.faint S.bg S.card_fill S.card_ink S.card_muted; S.on(slot) = readable text colour on a fill;
# S.accent_text() = accent that passes 3:1 on the background; sl.P(S) / sl.Q(S) = visible primary / pop fills; S.fonts[role]
# Shapes: see references/shape-catalogue.md (SL-01…SL-36, all (s, S, box..., items)).
sl.photo_or_art(s, S, x, y, w, hgt, photo, mask=None, alt="", out_dir="assets")
```

CLI: `python scripts/install_fonts.py [--check] [--only "Inter Tight"] [--dest DIR]` ·
`python scripts/demo_recipes.py out/ --seed N`

## 1. Setup & Boilerplate (`13.333" × 7.5"`, 16:9)

```python
import sys
from pathlib import Path
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches

sys.path.insert(0, str(Path(".../skills/corporate-infographic-design/scripts")))
import pptx_helpers as h
import image_craft as ic

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
h.set_theme_colours(prs, {
    "dk1": "0A0E14", "lt1": "FFFFFF", "dk2": "243040", "lt2": "F4F6F8",
    "accent1": "0E7490", "accent2": "10B981", "accent3": "D97706",
    "accent4": "065F46", "accent5": "64748B", "accent6": "38BDF8",
})
F = h.pick_fonts(style="modern")  # keys: display, body, mono, serif_accent, condensed, arabic_display, arabic_body
h.set_theme_fonts(prs, latin=F["body"], arabic=F["arabic_body"])
blank = prs.slide_layouts[6]
```

- **Color specs accepted by every helper:** theme name (`"accent1"`, `"dk1"`, `"lt1"`, `"dk2"`, `"lt2"`, `"tx1"`, `"bg1"`), modifier tuple `(name, lumMod, lumOff, alpha)` in `%` (`None` to skip, e.g. `("lt1", None, None, 72)` or `("accent1", 15, 85)`), or explicit hex `"#F4F7F5"` (with optional alpha `("#080C10", None, None, 80)`).
- **Font weights:** Call `h.font_weights(F["display"])` once (e.g., returns `['Effra', 'Effra Heavy', 'Effra Light', 'Effra Medium']`). Pass `font="Effra Heavy"` for heavy display titles (`bold=True` only selects Bold).
- **CRITICAL RETURN TYPES:**
  - `h.textbox(...)` returns a **`TextFrame` directly** (use `tf.paragraphs[0]`, NOT `tf.text_frame`!).
  - `h.fit_picture(...)` returns `(placed_x, placed_y, placed_w, placed_h)` in inches.

---

## 2. Exact Verified Signatures (`import pptx_helpers as h`)

### Core Text, Shapes & Cards
- `h.textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP) -> TextFrame`
- `h.run(par, text, c, bold=False, size=11, italic=False, spc=None, font=None, cs_font=None, lang=None, highlight=None)`
- `h.rich_text(slide, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, align=None, line=1.12, after=0, rtl_mode=False)`
- `h.line_spacing(par, mult=1.25)` · `h.para_spacing(par, before_pt=0, after_pt=0)` · `h.rtl(par, align='r')` · `h.bullet(par, c, indent=0.14, char='•', rtl_mode=False)`
- `h.footer(slide, left, right='', font=None, dark=False, y=7.0, size=10, x=0.75, w=11.83)`
- `h.editorial_headline(slide, x, y, w, h, segments, size=34.0, default_color='dk1', display_font=None, serif_font=None, cs_font=None, rtl_mode=False, lang=None, line_mult=1.06, align=None)`
- `h.shape(slide, kind, x, y, w, h, f=None, ln=None, lw=0.75, dash=None, radius=None)`
- `h.freeform(slide, pts, f=None, ln=None, lw=0.75, closed=True, dash=None, arrow=False)`
- `h.path_arrow(slide, pts, c=('tx1', 30, 70), w=1.25, dash=None, head=True, ...)` (line width is `w=`, in points)
- **`h.pick_card_style(subject='', dark=False, exclude=(), seed=None) -> str`** *(70% variety / 30% subject+color fit across all 10 `h.CARD_STYLES`: `open_text`, `title_pill`, `clean_card`, `glass_card`, `dark_card`, `notched_card`, `chamfer_card`, `leaf_card`, `folder_tab`, `underline_strip`)*
- **`h.styled_container(slide, x, y, w, h, title, body='', badge=None, style='auto', subject='', dark=False, spotlight=False, accent_c='accent1', font=None, font_heavy=None, mono_font=None, align=PP_ALIGN.LEFT, exclude=(), seed=None) -> (style, shapes)`**
- `h.layered_card(slide, x, y, w, h, f='bg1', grad_stops=None, grad_ang=135, radius=0.16, rim=('tx1',15,85,45), rim_w=0.75, shadow_cfg=True, glow_cfg=None, backplate=None)`
- `h.notched_card(slide, x, y, w, h, notch_corner='tr', notch_r=0.44, radius=0.18, f='bg1', grad_stops=None, grad_ang=135, rim=('tx1',15,85,42), rim_w=0.75, shadow_cfg=True, badge_fill='accent1', badge_text=None, badge_color='lt1', badge_font=None, badge_size=13)`
- `h.chamfered_card(slide, x, y, w, h, cut=0.24, corners=('tr',), f='bg1', grad_stops=None, grad_ang=135, rim=('tx1',15,85,45), rim_w=0.75, shadow_cfg=True)`
- `h.leaf_card(slide, x, y, w, h, r_big=0.48, r_small=0.06, flip=False, f='bg1', grad_stops=None, grad_ang=135, rim=('tx1',15,85,42), rim_w=0.75, shadow_cfg=True)`
- `h.frosted_panel(slide, x, y, w, h, dark=False, alpha=None, radius=0.16, rim_alpha=36, shadow_cfg=True)`
- `h.folder_card(slide, x, y, w, h, tab_label='01', f='accent1', back_f=None, sheet_colors=('lt1',('lt2',95,5)), tab_text_color='lt1', font=None)`
- `h.pill_badge(slide, x, y, w, h, text, bg='accent3', fg='dk1', size=10.0, font=None, cs_font=None, rtl_mode=False, lang=None, rim=None, rim_w=0.75, bold=True)`
- `h.mini_progress_bar(slide, x, y, w, h, frac, track_c=('tx1',12,88), fill_c='accent2', rtl_mode=False)`
- `h.describe_shape(shape, description=None)` *(pass `None` to mark decorative; pass a sentence for `--accessibility`)*

### Tables, Charts & 1-Line Creative Infographic Builders
- `h.designed_table(slide, x, y, w, h, headers, rows, col_widths=None, style='floating_rows'|'spotlight_col'|'pill_matrix'|'verdict_dark'|'scorecard'|'split_band', highlight_col=None, status_col=None, status_styles=None, progress_col=None, progress_values=None, dark=False, font=None, cs_font=None, rtl_mode=False, lang=None, spotlight_badge='RECOMMENDED', col_fonts=None, body_size=12.0, header_caps=False, row_dots=None, glyph_cols=None)` *(`verdict_dark`: Yes/No become ✓/× only in `glyph_cols`; leave out columns where "Yes" is a cost)*
- `h.styled_table(slide, x, y, w, h, headers, rows, col_widths=None, header_fill='accent1', header_text='lt1', ...)` *(native `<a:tbl>` only when spreadsheet copy-paste is requested)*
- `h.native_chart(slide, kind='bar'|'column'|'line'|'donut', x, y, w, h, categories, series, colors=None, title=None, show_labels=True, show_legend=False, dark=False, font_name=F['body'])`
- `h.stadium_bars(slide, x, y, w, h, items, colors=None, dark=False, font=None, cs_font=None, rtl_mode=False)` *(`items=[(lbl, val, val_txt), ...]`)*
- `h.gantt_pills(slide, x, y, w, h, columns, tasks, font=None, mono_font=None, dark=False)` *(`tasks=[(label, start_0_to_1, end_0_to_1, color), ...]`; a label too long for its pill goes beside it; columns are free text, e.g. `["Wk 1", ..., "Wk 13"]`)*
- `h.threshold_bars(slide, x, y, w, h, items, font=None, mono_font=None, dark=False)` *(`items=[(lbl, val_txt, actual_0_to_1, target_0_to_1, color), ...]`)*
- `h.radial_pin(slide, x_anchor, y_anchor, x_end, y_end, color='accent2', dot_r=0.065, halo_r=0.14, lw=1.0)`
- `h.layered_ring_segment(slide, cx, cy, r_outer, r_inner, start_deg, end_deg, f='accent1', shadow_cfg=True)` *(`0° = 12 o'clock`, clockwise)*
- **`h.designed_timeline(slide, x, y, w, h, items, style='editorial_spine'|'gantt_tracks'|'sine_wave'|'milestone_ribbon', dark=False, font=None, font_heavy=None, mono_font=None, highlight_idx=None, columns=None, card_style=None, subject='', seed=None)`** *(`items=[(date, title, body), ...]`; pass `card_style='auto'` for varied sculpted milestone panels!)*
- **`h.designed_layers(slide, x, y, w, h, layers, style='porter_chain', dark=False, font=None, font_heavy=None, mono_font=None, highlight_idx=0, margin_label='VALUE')`** *(`layers=[(title, desc), ...]`; Porter value chain; platform layers: `sl.layer_stack`)*
- **`h.designed_steps(slide, x, y, w, h, steps, style='chevron_track'|'staircase'|'u_wave'|'serpentine', dark=False, font=None, font_heavy=None, mono_font=None, highlight_idx=None)`** *(`steps=[(title, body)]` or `[(badge, title, body)]`; 4 creative process styles)*
- **`h.designed_matrix(slide, x, y, w, h, quadrants, style='crosshair_quad'|'leaf_pinwheel'|'bubble_grid'|'heatmap', x_axis=('Low','High'), y_axis=('Low','High'), bubbles=None, grid_size=4, dark=False, font=None, font_heavy=None, mono_font=None, highlight_idx=1, card_style=None, subject='', seed=None)`** *(`quadrants=[(title, body), ...]`; 4 strategic matrix styles)*
- **`h.designed_components(slide, x, y, w, h, center, components, style='hex_cluster'|'radial_hub'|'ecosystem_rings', dark=False, font=None, font_heavy=None, mono_font=None, card_style=None, subject='', seed=None)`** *(`center=(title, sub)`, `components=[(title, body), ...]`; pass `card_style='auto'` for sculpted flanked cards!)*
- **`h.particle_funnel(slide, x, y, w, height, counts, colors=None, dark=False, max_dots=120, px=1800) -> [(col_cx, col_w), ...]`** *(Horizontal dot-density funnel; layer editable headers/captions using returned column centers!)*
- **`h.leaf_swot(slide, cx, cy, size=3.70, labels=(('S','STRENGTHS'),...), colors=('accent2','accent1','dk2','dk1'), hub_title='SWOT', hub_sub='', dark=False, font_heavy=None, font_mono=None) -> {'tl','tr','bl','br'}`** *(4-petal leaf pinwheel; attach outer callouts to returned anchor coords!)*
- **`h.harvey_ball(slide, x, y, size=0.28, fraction=0.75, fill_c='accent1', ring_c='dk2', bg_c=None, stroke_w=2.2)`** *(Crisp fractional scoring wedge `0.0..1.0`)*
- **`h.sine_wave_journey(slide, x, y, w, height, n_nodes=4, start_c='accent2', end_c='accent1', dark=True, px=1800) -> [(nx, ny, is_top), ...]`** *(Luminous S-curve journey; place editable phase labels above crests & below troughs!)*
- **`h.tornado_bars(slide, x, y, w, height, items, left_label='Option A', right_label='Option B', left_c='accent2', right_c='accent1', dark=False, font=None, mono_font=None)`** *(`items=[(crit, lv, rv, ltxt, rtxt), ...]`)*
- **`h.glass_bubbles(slide, bubbles, dark=True, accent_c='accent1', font_heavy=None, font_reg=None)`** *(`bubbles=[(cx, cy, r, val, lbl, is_accent), ...]`)*

### Images, Icons & SVGs
- `h.fit_picture(slide, path, x, y, w, h, ax=0.5, ay=0.5, alt_text=None) -> (px, py, pw, ph)`
- `h.breakout_image(slide, path, x, y, w=None, h=None, shadow_cfg=True)` *(supply `w` OR `h`; auto aspect ratio)*
- `h.masked_picture(slide, path, x, y, w, h, kind=MSO_SHAPE.ROUNDED_RECTANGLE, adj=None, auto_crop=True)`
- `h.svg_asset(slide, svg_path, x, y, w=None, h=None, recolor=None, px=512)` *(preserves exact wide/tall `viewBox` aspect ratios automatically!)*
- `h.svg_icon(slide, name, x, y, size=None, primary='accent1', accent=None, tier='primary'|'secondary'|'supporting', px=256)` *(32 built-in icons: `target`, `design`, `validate`, `dashboard`, `deploy`, `operate`, `shield`, `chart`, `trending`, `filter`, `layers`, `users`, `clock`, `flag`, `compass`, `rocket`, `lock`, `database`, `cloud`, `cpu`, `gear`, `check`, `alert`, `search`, `lightbulb`, `briefcase`, `scale`, `cycle`, `link`, `globe`, `bolt`, `spark`)*
- **`image_craft as ic`:** `ic.remove_bg(src, dst, mode='auto', tol=30.0, feather=1.2, trim=True)` · `ic.cover_crop(src, dst, aspect_w, aspect_h, focus=(0.5,0.5))` · `ic.mask_image(src, dst, shape='concave_notch'|'pill'|'arch'|'leaf'|'chamfer'|'hexagon'|'diamond'|'circle'|'louver_strips', aspect=(4,3), px=1200)` · `ic.add_ground_shadow(src, dst, blur=24, opacity=0.28)` · `ic.bw_contrast(src, dst)` · `ic.duotone(src, dst, dark_hex, light_hex)` · `ic.directional_fade(src, dst, direction='left', color_hex='0E121B', strength=0.85)`

---

## 3. QA, Render, Release Gate & Template CLI (Exact Flags)

```bash
python scripts/qa_check.py deck_v1.pptx --plan design-plan.md --out qa_report.json
# Add --accessibility when alt-text compliance is required; add --no-cover for single-slide decks
python scripts/render_preview.py deck_v1.pptx preview/
# Mandatory final release check (must exit 0 -> RELEASE APPROVED):
python scripts/release_gate.py deck_v2.pptx --plan design-plan.md --preview preview/ --scorecard scorecard.json
# Template round-trip:
python scripts/template_ops.py inspect template.pptx
python scripts/template_ops.py duplicate template.pptx 2 -o out.pptx
python scripts/template_ops.py keep template.pptx 1,2,4 -o out.pptx
```

**`scorecard.json` schema (`schemas/scorecard.json` — overall >= 85, every slide >= 75, 0 unresolved issues):**
```json
{
  "deck": "deck_v2.pptx",
  "critic_mode": "independent_critic",
  "slides": [
    {"slide": 1, "scores": {"infographic_intelligence": 23, "art_direction_originality": 18, "visual_craftsmanship": 14, "composition_hierarchy": 14, "typography": 9, "content_clarity": 9, "technical_execution": 5}, "verdict": "Strong hero composition and clear hierarchy."}
  ],
  "unresolved_major_issues": []
}
```

**`design-plan.md` table schema parsed by `qa_check.py`:**
```markdown
| Slide | Content | Mechanic ID | Tone | Visual Anchor | Text-led reason | Reuse reason |
|---|---|---|---|---|---|---|
| 01 | Cover | `CV-01` | Dark | Photo cutout | | |
```

## 4. Key OOXML & Cross-Platform Gotchas
- **OOXML order** (`<p:spPr>`, `<a:effectLst>`, `<a:rPr>`) is enforced automatically by `pptx_helpers.py`; never manually inject raw XML out of order.
- **Google Slides:** Pick a Google-hosted font from `pick_fonts()` (`Inter Tight`, `Manrope`, `IBM Plex Sans`, `Archivo`, `Alexandria`, `Cairo`) if Google Slides parity is requested; bake photo fades/masks into PNGs via `image_craft.py`.
- **Windows UTF-8:** Always pass `encoding="utf-8"` when reading/writing text files in Python.
