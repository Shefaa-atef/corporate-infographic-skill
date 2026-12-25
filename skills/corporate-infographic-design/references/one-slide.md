# One to three slides: the short path

For a single slide, a redesign or a small insert, this page and `scripts/api.py` are all you read. Open nothing else
unless a step below sends you there.

## 1 · Decide before you code (three lines in your notes)
- **The point:** one takeaway sentence for the title (a statement, 6-12 words). Two lines: `title` + `emphasis`.
- **The thing:** what is this slide about in the real world (a van, a loop, a queue, a kitchen)? Draw that, not boxes.
- **The shape:** what do the facts do? Pick the row. Keep every fact, name and number of the source; side remarks go to
  the speaker notes. A figure you add is researched and cited.

| The facts ... | Use |
|---|---|
| are steps; each step has several outputs | `rc.process` (`body` may be a list of 2-4 texts) |
| surround one subject | `rc.around` |
| are 3-5 key figures / A against B / now and goal | `rc.numbers` / `rc.compare` / `rc.today_vs_target` |
| add up to a whole / are counted things / lie on one line | `rc.share` / `rc.pictogram` / `rc.scale` |
| give a sum / build up a result / pay back over time | `rc.equation` / `rc.bridge` / `rc.payback` |
| have dates / places / risks | `rc.timeline` / `rc.route` / `rc.risks` |
| say who directs, does, checks and supports (operating model, governance) | `rc.operating_model`, or `le.tree` when it is about who answers to whom |
| are stages that change owner (lifecycle, approval path) | `rc.handovers` |
| are targets and results (KPIs, SLAs) | `rc.scorecard` |
| name the parts of a real thing (heart, plant, engine) or a way through it | `le.anatomy` (bundled or your own outline) |
| explain inputs, core and outputs / a thing changing through tools | `le.system` / `le.pipeline` |
| are decisions and loops / a container's states / a hierarchy / code | `le.flows` / `le.states` / `le.tree` / `le.code` |
| shrink step by step (search, shortlist) | `le.narrowing` |
| need a form no recipe has (Venn, matrix, layers, gauge, hub ...) | `python scripts/api.py` lists 36 more `sl.*` shapes; or draw it |

`python scripts/api.py process head` prints how to call exactly those functions. Do not open the scripts.
- **Governance, roles, policy:** `rc.Deck(..., kind="framework")`: no invented figure, only links the source states.
- **An order the source fixes** (layers from top to bottom, stages, ranks) stays that order: `sl.layer_stack`, a table or a tree, not a freer recipe.
- **Two shapes seem possible?** Draw both and look, also for one slide: `python scripts/concepts.py "<the claim>"` names them,
  `concepts.compare` puts them side by side. Skip it when the facts leave one shape.
- **Too much for one slide?** A recipe refuses what does not fit and names it. Split the slide; never shorten a fact to make it pass.

## 2 · Build

```python
import sys; sys.path.insert(0, "<skill>/scripts")
import style_dna as sd, recipes as rc, lessons as le, props, pptx_helpers as h
S = sd.roll_style(keep="style_seed.txt")            # brand=["#0B3D91", ...] or "client.potx" when the company has a look
d = rc.Deck(S, footer="Deck name", topic="the subject")   # kind="lesson" teaches, "framework" governs; template="their.pptx" to follow a file
rc.process(d, "How it works", "Four steps keep the crop", "below 4 degrees", [("Collect the crates", ["Count", "Weigh"], "2 hours"), ...])
d.save("slide.pptx")
```

**Drawing it yourself** (worth it when the topic has its own form: a section, a map, a machine, a stack):

```python
s = d.slide(title="...")
y0 = sd.head(s, S, "Kicker", "Title line one", "line two", w=11.9)      # content starts at y0; the slide is 13.333 x 7.5
c = sd.card(s, S, x, y, w, hgt, fill="accent1"); c.name = "Infographic_main"   # name the exhibit's first shape like this
sd.text(s, S, x, y, w, hgt, "Words", size=16, role="strong", color=S.on("accent1"))
props.draw(s, S, "truck", x, y, 1.2, on="accent1")                      # 67 flat objects: props.NAMES
h.freeform(s, [(x1, y1), (x2, y2), (x3, y3)], f="accent2")              # any outline; ln=, lw=, closed=False, arrow=True for a path
d.finish(s, notes="...", source="...")                                  # source line, footer, Arabic mirroring
```

Colours are theme slots only (`accent1`-`accent6`, `dk1`, `lt1`), never RGB. `api.py S` lists the style object.

## 3 · What makes it look designed
- One big visual takes 40-60% of the slide and carries the facts; the labels sit on it or tied to it with a line.
- One strong colour field, one accent, the rest quiet. The accent marks the thing the title is about and nothing else.
- Sizes: title 26-38 pt, figures 40 pt and up, labels 14-20, body 12-16, nothing under 11.
- Fill the slide to its margins without crowding: no empty lower half, no lonely corner. Dense content goes on two slides.
- Never: a row of identical cards with icons, a landing-page cover, emoji in text, clip art, decorative pictures, a chart device
  (gauge, road) without real values, "TBC" on the slide.
- Topic photo wanted? `python scripts/web_photo.py "<concrete scene>"`; objects cut out: `api.py cutout_callouts`.

## 4 · Check
Write the figures and names of the brief into `facts.txt`, one per line (`86%`, or `2 | Model uptime | 99%` for slide 2). Then
`python scripts/qa_check.py slide.pptx --facts facts.txt` must show 0 errors, and `python scripts/render_preview.py slide.pptx preview/`
gives the PNG. Look at it: is the point clear in three seconds, is anything small, empty, touching or cut? Cover the words: does the
drawing still say something? Would the meaning change without a strip, icon or big number? If not, delete it. Fix, render once more, done.
No design plan, scorecard or release gate for one to three slides.
