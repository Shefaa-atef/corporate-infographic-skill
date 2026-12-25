# Shape catalogue: shapes that hold information

**Contents:** Exact API card (generated from the code; IDs go in the design-plan Mechanic column) · Choosing a shape · Scenes, people and the card kit (SL-28 to SL-31) · Cutout objects (SL-24 to SL-26)

From a 63-pin infographic reference board, where every pin was viewed. The board is used **only for its
shapes**; the colours and type always come from the Style DNA. Every function is in
`scripts/shape_library.py`, draws native editable PowerPoint shapes in theme colours, names its first
shape `Infographic_<kind>_…` (so `qa_check` counts it as an exhibit), and returns the created shapes.

```python
import shape_library as sl
sl.winding_road(s, S, x, y, w, h, [("01", "Listen", "Ride-along studies"), ...])
```

Item formats: **steps** = `(tag, title, body)`; **parts** = `(title, body)`;
**stats** = `(value, label, weight)`.

| Content shape | Function | Items | Best for | Board source |
|---|---|---|---|---|
| Journey with stops | `winding_road(s,S,x,y,w,h,steps,turns=1.5)` | 4–6 steps | roadmaps, customer journeys | S-road and curved-road pins |
| Rising progression | `staircase(s,S,x,y,w,h,steps)` | 3–5 | maturity levels, growth stages (the heights rise evenly and mean "next level", not a quantity; give it ≥ 3.2 in of height or short steps lose their body text) | flat blocks (3D only with iso=True, when asked) |
| Central spine | `spine_list(s,S,x,y,w,h,steps,band_w)` | 3–5 | audiences, numbered principles | 01–05 spine band |
| Big-number list | `numeral_rows(s,S,x,y,w,h,steps,side)` | 3–5 | agendas, priorities | outlined 01–04 rows |
| Growing fan | `fan_steps(s,S,cx,base_y,r,steps)` | 3–7 | phased growth, escalation | semicircle sunburst |
| Hub and satellites | `orbit_hub(s,S,cx,cy,r,center,steps)` | 4–8 | operating model, ecosystem | hub-and-spoke, orbit |
| Cluster of parts | `honeycomb(s,S,x,y,w,h,parts)` | 4–8 | capabilities, modules | hex cluster |
| Cycle | `ring_cycle(s,S,cx,cy,r,steps,center)` | 3–6 | continuous loops, PDCA | donut segments |
| Stack / pyramid | `layer_stack(s,S,x,y,w,h,parts,pyramid)` | 3–5 | architecture layers, hierarchy | flat bars |
| Dome with satellites | `half_dome(s,S,x,y,w,h,center,parts)` | 3–6 | a function and what it serves | half-dome arc |
| Linked overlap | `venn_chain(s,S,x,y,w,h,parts)` | 3–5 | overlapping capabilities | linear venn |
| Four quadrants | `petal_quad(s,S,cx,cy,size,items,hub)` | 4 | SWOT, 4 pillars | leaf / petal quad |
| Stat bubbles | `bubble_cluster(s,S,x,y,w,h,stats)` | 3–6 | headline KPIs sized by weight | glass bubble stats |
| Editorial columns | `stat_columns(s,S,x,y,w,h,stats)` | 3–5 | % comparisons with big numbers | full-height colour bars |
| Fill levels | `tube_bars(s,S,x,y,w,h,[(val,frac,label)])` | 3–7 | completion, capacity | test tubes, thermometers |
| Dial | `gauge(s,S,cx,cy,r,frac,value,label,target=)` | 1 | a single score against a limit (`target=` marks the limit; ends are labelled by `scale=`) | gauge dial |
| Harvey balls | `harvey_row(s,S,x,y,w,[(frac,label)])` | 3–6 | qualitative ratings | Harvey balls |
| Trade-off | `balance(s,S,x,y,w,h,left,right,tilt)` | 2 | cost vs benefit | seesaw |
| Risk grid | `heat_matrix(s,S,x,y,w,h,rows,cols,values)` | grid | risk, priority | heat map |
| Focus levels | `target_rings(s,S,cx,cy,r,parts)` | 3–5 | scope from broad to core | concentric target |
| Headline KPIs (not comparable) | `kpi_strip(s,S,x,y,w,h,stats)` | 2–5 | revenue + counts + % side by side | editorial number rows |
| Today vs target | `dumbbell(s,S,x,y,w,h,rows)` | 2–5 | targets, before/after, gaps to close | dumbbell / range bars |
| Growth over time | `build_up(s,S,x,y,w,h,periods,series,values)` | 3–7 periods | capacity, revenue by year, roll-out | stacked columns |
| Flow that splits | `branch_flow(s,S,x,y,w,h,stem,branches)` | 2–4 + 2–3 | patient/customer paths, approvals | decision flow |
| Risks without ratings | `risk_rows(s,S,x,y,w,h,risks)` | 2–5 | risk, why it matters, mitigation | designed risk table |
| Share of a whole | `donut(s,S,cx,cy,r,parts,center)` | 2–6 | budget split, revenue mix, use of funds | ring / donut cycle |
| Photo tile | `photo_or_art(s,S,x,y,w,h,photo,mask=None)` | — | hero tiles, covers; real web photos via `scripts/web_photo.py` | masked photos |
| Object breaking out | `cutout_hero(s,S,x,y,w,h,src,backdrop="circle")` | 1 object | covers, section openers, a single big fact | product-on-circle pins, frame-breaking heroes |
| Product with callouts | `cutout_callouts(s,S,x,y,w,h,src,parts)` | 2–6 | anatomy of a product, "what goes into", feature tours | product-with-callouts favourites |
| Object tiles | `cutout_cards(s,S,x,y,w,h,[(src,value,label,frac),...])` | 2–5 | revenue mix, product range with shares | bento product pins |
| Object line-up | `cutout_row(s,S,x,y,w,h,[(src,value,label),...])` | 2–5 | product ranges, revenue mix, kits | product-row pins |
| The topic's place, drawn flat | `scene(s,S,"hospital")` across the foot of the slide, title and cards above | — | covers, section openers, "the ask" | city-scene favourites |
| Object on the split line | `object_split(s,S,src,head,emph,parts,split_x,giant)` | 3–5 | promises, product pillars, "what you get" | product crossing a colour split with callouts |
| A person at the hub | `person_hub(s,S,cx,base_y,r,src,parts)` | 3–6 | one owner / one desk / one contact for many services | portrait with orbiting services |
| Team | `team_cards(s,S,x,y,w,h,[(src,name,role),...])` | 2–5 | leadership, owners of a plan, contacts | portrait arches |
| Risk exposure | `risk_map(s,S,x,y,w,h,[(name,likelihood,impact,owner,action),...])` | 3–6 | risks, issues, threats (never a plain table) | likelihood × impact grids |

## Exact API card (generated from the code; IDs go in the design-plan Mechanic column)

Item formats: **steps** = `(tag, title, body)`; **parts** = `(title, body)`. Coordinates are inches on the
13.333 × 7.5 slide. Box-based shapes (`x, y, w, hgt`) stay inside their box, labels included; centre-based shapes
(`cx, cy, r`) put labels up to `r + label_w` from the centre, so leave that room and keep the bottom label
above the footer (y < 6.9). Text inside shapes is at least 10 pt; keep titles to 1–3 words and bodies to 12 words.

| ID | Signature | Items |
|---|---|---|
| `SL-01` | `sl.winding_road(s, S, x, y, w, hgt, items, turns=1.5, road_w=0.34, icons=None, vehicle=None, out_dir="work/cutouts")` | steps; `vehicle=` a cutout that drives on the road; items (tag, title, body[, metric]): metric chip on the road |
| `SL-02` | `sl.staircase(s, S, x, y, w, hgt, items)` | steps; items (number, title, body[, value]): heights proportional to values |
| `SL-03` | `sl.spine_list(s, S, x, y, w, hgt, items, band_w=1.25)` | steps |
| `SL-04` | `sl.numeral_rows(s, S, x, y, w, hgt, items, side="right")` | steps |
| `SL-05` | `sl.fan_steps(s, S, cx, base_y, r_max, items, label_w=2.3)` | steps |
| `SL-06` | `sl.orbit_hub(s, S, cx, cy, r, center, items, center_sub="", node_d=0.62, label_w=2.2, start_deg=90, icons=None, center_src=None, out_dir="work/cutouts")` | steps; `center_src=` an object standing in the hub |
| `SL-07` | `sl.honeycomb(s, S, x, y, w, hgt, items, cols=None, icons=None)` | parts |
| `SL-08` | `sl.ring_cycle(s, S, cx, cy, r, items, center="", thickness=0.55, label_w=2.3, gap_deg=6.0, arrows=True)` | steps |
| `SL-09` | `sl.layer_stack(s, S, x, y, w, hgt, items, pyramid=False, label_w=3.4)` | parts (top→bottom) |
| `SL-10` | `sl.half_dome(s, S, x, y, w, hgt, center, items, center_sub="")` | parts |
| `SL-11` | `sl.venn_chain(s, S, x, y, w, hgt, items, overlap=0.18)` | parts |
| `SL-12` | `sl.petal_quad(s, S, cx, cy, size, items, hub="", label_w=2.75)` | 4 × (letter, title, body) |
| `SL-13` | `sl.bubble_cluster(s, S, x, y, w, hgt, stats, glass=False)` | (value, label[, weight]); weight only if the values are comparable |
| `SL-14` | `sl.stat_columns(s, S, x, y, w, hgt, stats, gap=0.12, label_pt=12)` | stats (value, label, height 0–1) |
| `SL-15` | `sl.tube_bars(s, S, x, y, w, hgt, items, tube_w=0.55, label_pt=11.5, groups=None)` | (value_text, fraction, label); groups=[names] splits equal runs into labelled pairs (two measures never one even row) |
| `SL-16` | `sl.gauge(s, S, cx, cy, r, frac, value, label="", ticks=5, thickness=0.38, needle=None, target=None, scale=('0', '100%'))` | one value |
| `SL-17` | `sl.harvey_row(s, S, x, y, w, items, d=0.95)` | (fraction, label) |
| `SL-18` | `sl.balance(s, S, x, y, w, hgt, left, right, tilt=7.0)` | left/right = (value, label) |
| `SL-19` | `sl.heat_matrix(s, S, x, y, w, hgt, rows, cols, values, row_head_w=1.6, cell_text=None, cell_pt=12.0, head_pt=10.5)` | rows, cols, values[r][c] 0–1, optional cell_text[r][c] |
| `SL-20` | `sl.target_rings(s, S, cx, cy, r, items, label_x=None, label_w=3.6)` | parts (outer→inner) |
| `SL-21` | `sl.photo_or_art(s, S, x, y, w, hgt, photo=None, mask=None, alt="", out_dir="work/art", art=None)` | photo = your photo or `web_photo.find("<scene>")[0]["path"]`; `art="light_streaks"` draws soft light in the palette instead; add sl.photo_credit under a web photo |
| `SL-22` | `sl.kpi_strip(s, S, x, y, w, hgt, stats, rule=True, lead=0)` | (value, label[, note]); for numbers that cannot be compared |
| `SL-24` | `sl.cutout_hero(s, S, x, y, w, hgt, src=None, backdrop="circle", fill=None, pop=0.22, out_dir="work/cutouts", shadow=True, ground=True, alt="", icon_fallback="spark", badges=None)` | one cutout; backdrop circle/arch/pill/rounded/blob/slab/none |
| `SL-25` | `sl.cutout_callouts(s, S, x, y, w, hgt, src, items, backdrop="circle", fill=None, obj_frac=0.42, out_dir="work/cutouts", numbered=True, icon_fallback="spark")` | parts, optionally (title, body, (fx, fy)) anchor on the object |
| `SL-26` | `sl.cutout_row(s, S, x, y, w, hgt, items, backdrop="circle", out_dir="work/cutouts", label_h=1.05, gap=0.35)` | (src, value, label[, icon_fallback]) |
| `SL-27` | `sl.cutout_cards(s, S, x, y, w, hgt, items, gap=0.3, pop=0.42, out_dir="work/cutouts", fill_lead=True)` | (src, value, label[, frac]); bento tiles, object breaks out of each |
| `SL-28` | `sl.scene(s, S, name=None, x=0, y=None, w=None, hgt=None, on=None)` | flat drawing of a place, native shapes; names: `scenery.KINDS`, or the topic in words |
| `SL-29` | `sl.object_split(s, S, src, head, emphasis, items, split_x=6.0, out_dir="work/cutouts", fill=None, giant=None, icon_fallback="spark", foot=None, page=None)` | parts (3–5); foot/page draw the footer (no sd.footer on this slide) |
| `SL-30` | `sl.person_hub(s, S, cx, base_y, r, src, items, out_dir="work/cutouts", fill=None, label_w=2.6)` | parts (3–6) |
| `SL-31` | `sl.team_cards(s, S, x, y, w, hgt, people, gap=0.25, out_dir="work/cutouts", lead=0)` | (src, name, role); src=None gives a monogram tile (never stand-in faces on named people) |
| `SL-32` | `sl.risk_map(s, S, x, y, w, hgt, risks, grid_frac=0.52, axis=('Likelihood', 'Impact'))` | (name, likelihood, impact[, owner[, action]]); 0..1, 1..3 or Low/Medium/High |
| `SL-33` | `sl.dumbbell(s, S, x, y, w, hgt, rows, labels=('Today', 'Target'))` | [(label, today, target, scale_max[, today_text, target_text])]; today -> target per measure, each on its own scale |
| `SL-34` | `sl.build_up(s, S, x, y, w, hgt, periods, series_names, values, unit="", target=None, target_label="Target", forecast_from=None, fills=None, decimals=None, plan_label='Plan')` | periods, series_names, values[i][k]; stacked columns over time with totals and a target line; forecast_from=i draws plan columns as a dashed lighter tint |
| `SL-35` | `sl.branch_flow(s, S, x, y, w, hgt, stem, branches, main=None)` | stem [(title, body)], branches [(title, body)]; a flow that splits into outcomes |
| `SL-36` | `sl.risk_rows(s, S, x, y, w, hgt, risks, headers=('Risk', 'Why it matters', 'What we do'))` | [(risk, why, mitigation[, level])]; risks when the brief gives no ratings |
| `SL-23` | `sl.donut(s, S, cx, cy, r, parts, center="", center_sub="", thickness=None, legend_x=None, legend_w=3.6, gap_deg=1.5, emphasis_first=True, hero=None, legend_y=None, row=None)` | (label, share[, note]); shares of a whole; put the story's part first: brightest colour, the rest grey |

**Icons:** `winding_road`, `orbit_hub` and `honeycomb` take `icons=[...]` (one name per item, `None` to skip)
from the 46 built-in line icons: `sl.ICON_NAMES` (including sun, wind, battery, plug, home, droplet, leaf, car, factory, plane, cart, cap, heart, money). `sl.icon(s, S, name, cx, cy, size, on=fill_slot)` places one anywhere.

**Arabic / RTL:** write the items in Arabic and the library handles it: every run binds the Arabic face
as its complex-script font, Arabic paragraphs become right-to-left and right-aligned, and the journey
shapes (`winding_road`, `staircase`) run right to left. Put Arabic titles on the right (`sd.title(..., x=W - w - S.margin)`).
Worked example: `examples/arabic-shapes/build_deck.py`.

All return the list of created shapes. Gauge `needle` defaults to ink. Heat matrix `cell_pt`/`head_pt` set its
text sizes. `photo_or_art` returns the picture. Put text on its calm side or on a card
(`sd.card`), never across the subject.

Older helpers still available in `infographic_helpers.py` / `pptx_helpers.py`: `particle_funnel`,
`sine_wave_journey`, `tornado_bars`, `glass_bubbles`, `harvey_ball`, `designed_*` systems.

## Choosing a shape

1. Name the relationship first: sequence, part-whole, hierarchy, comparison, magnitude, cycle or focus.
2. Pick from the matching rows above. If two fit, use the one the deck has not used yet.
3. No shape twice in a row; at most twice per deck.
4. Text stays short: titles of 1–3 words, bodies of at most 12 words. Longer content goes in a card
   beside the shape, not inside it.
5. Pair each shape with a title that states the takeaway (for example "Benefits outweigh cost four to
   one"), not just the topic.

## Scenes, people and the card kit (SL-28 to SL-31)

`sl.scene(s, S, "port")` draws the topic's place in the deck's colours from native, editable shapes. By default it
runs across the foot of the slide; give `x, y, w, hgt` to frame it. `scenery.KINDS` lists the places; a topic in words
works too ("rural ambulance response"). No scene fits? It says so: use a photo or a cutout, never a near miss. Scenes
count toward the image budget (at most one slide in three).

People come from the user: pass headshots (the background is removed automatically). `team_cards` puts each person in
an arch card, or a monogram tile when there is no photo; `person_hub` stands one person at the centre with services
arcing around them. Never put a stranger's face on a named person.

`object_split` stands the object on the edge of a colour panel, half on each side, with a giant faint
word behind it and numbered callouts on an arc. Use it only when the callouts are about the object itself
(its parts, what it gives you); for anything else the arc encodes nothing, so pick another shape.

**Objects inside the diagram, not beside it:** `winding_road(..., vehicle=cutout.find("city bus")["path"])` puts
the object on the road at its start; `orbit_hub(..., center_src=cutout.find("tram")["path"])` stands the object in
the hub, breaking out of its top, with the centre label on a pill.

Small cards to vary the kit: `sl.sticker(s, S, x, y, w, h, value, label, angle=-6)` (a tilted stat card
that overlaps an image edge), `sl.hex_badge(s, S, cx, cy, d, icon_name=...)` (hexagon number or icon
badge for list rows), `sl.ghost_type(s, S, word, x, y, w)` (a giant faint word behind content; QA treats
it as decoration).

## Cutout objects (SL-24 to SL-26)

The topic's own object, cut out and breaking out of a theme shape, is the strongest single move in the
reference boards (cups, phones, helmets, products with callouts). `scripts/cutout.py` makes it easy:

| Need | Call |
|---|---|
| Any other kind (generated, vector, icon, 3D) | `visuals.get("night bus", S, kind="ai")["path"]`; kinds and when: `references/visual-system.md` § 4 |
| Any object or person | `cutout.find("ceramic teapot")["path"]`, or `python scripts/cutout.py find "ceramic teapot"`: searches free stock photos (Openverse, Wikimedia; Pexels and Unsplash with a key), removes the background, keeps the cleanest and writes a numbered sheet of all of them (`pick=3` takes the third) |
| A user's own photo | pass its path as `src`; the background is removed automatically |

Background removal is automatic and cached: `rembg` (neural, `pip install rembg`) if installed, else a border
flood-fill that is exact for studio shots on plain white. If `src` is missing the shape still builds with a large icon
and prints how to find a photo. The photographer's credit goes into the picture's alt
text and, with `rc.Deck`, the speaker notes; keep it. `cutout_hero(..., badges=[("5 days", "roast to cup")])` floats up to 3 stat cards on the object. Rules: one cutout hero per slide, within the image budget (SKILL.md Step 0.4; an object inside a diagram does not count); the object must be
the topic's own thing (never a generic laptop or handshake); check the render for text and logos.
