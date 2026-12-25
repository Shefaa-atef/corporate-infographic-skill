---
name: corporate-infographic-design
description: >-
  Design agency-grade, editable PowerPoint (.pptx) corporate infographic slides
  and executive decks from briefs, source documents, screenshots, or templates —
  including English, Arabic, and bilingual RTL decks. Use whenever the user asks
  to create, design, redesign, or beautify PowerPoint slides, pitch decks,
  strategy exhibits, processes, tables, or visual reports.
license: MIT
compatibility: Needs Python 3.10+ with python-pptx, pillow, lxml, numpy, fonttools and pymupdf, and LibreOffice or PowerPoint to preview slides. Internet is optional (pictures, fonts).
metadata:
  version: "10.0"
---

# Corporate Infographic PPTX Design (v9.6 · Style DNA + slide recipes)

You build **editable 16:9 PowerPoint decks (`13.333" × 7.5"`)** that look designed, not templated: a real
argument with real figures, one clear visual per slide, and a look that changes from deck to deck.

**One to three slides, or a redesign of one?** Read `references/one-slide.md` and nothing else.
**A full deck?** Read this page, sections 1 and your deck type in `references/deck-recipes.md`, then
`python scripts/api.py cover numbers around ...` with the recipes in your storyline (one call), and `references/failure-gallery.md` when the first
render is ready. That is enough for a finished deck; open another page only when the routing table names your case.
**Need a function?** `python scripts/api.py <name> [<name> ...]` prints how to call it (no name: the list of every recipe
and shape). Never open the scripts to look something up.

**First use on this computer:** `pip install -r requirements.txt`, then `python scripts/check_setup.py` says what is still missing (`"rembg[cpu]"` is optional: it cuts objects out of photos).
Previews need LibreOffice or PowerPoint; without either, render with a tool you have, never deliver unseen slides.

## Quick start (every deck)

0. **Ask or research first.** If you can talk to the user and the brief lacks them, ask in ONE short message
   for: the audience, its three hardest questions (each gets a slide with evidence) and the decision wanted, the 3–5 key figures, the company's brand (colours, fonts, logo or template file). If you cannot ask
   (one-line brief, batch run), research real public figures with web search, cite them on the slides, and list
   in your reply what still needs the client's own numbers. Never invent a client figure.
   **Teaching, training or explaining how something works?** Same steps, with `rc.Deck(..., kind="lesson")` and the
   recipes of `scripts/lessons.py` (`anatomy` draws the subject itself with its parts named, `system`, `pipeline`, `narrowing`, `flows`, `states`, `tree`, `code`); read
   "Lesson" in `references/deck-recipes.md`. A lesson needs no budget or ask.
1. **Storyline before design.** Pick the recipe in `references/deck-recipes.md` (proposal, board update, pitch,
   strategy) and write its storyline table into `design-plan.md`: one takeaway title per slide (a statement,
   never a question), one figure with its source where the claim can be measured (evidence, never a count of the points on the slide or of your own steps: "2 walks", "1 tap"; slide 2 is the audience's own problem in one figure, or the closest benchmark, labelled), and the job or recipe name per slide (`cover`, `numbers`,
   `process -> winding_road` …). End on the ask the brief
   names, not a smaller one: decision, budget with currency, dates, success targets. A funding deck shows the
   expected benefit to the people it serves, a cost range (a cited benchmark if the client has none) and the payback (`payback`), and says which inputs are assumptions.
2. **Fonts and style.** `python scripts/install_fonts.py --check` (install if missing). Then
   `S = sd.roll_style(keep="style_seed.txt", mood=...)` (a fresh look per project, kept while you rebuild; delete the file
   for another version; never copy a seed from an example) and paste `S.manifest()` into `design-plan.md`: it fixes the
   palette, type, frame, header and the deck's own shape order per job.
   **The company has a brand? It beats the roll:** `brand="client-template.potx"` (its colours and fonts are read),
   `brand=["#0B6E4F", "#F2B134"]`, or `brand=dict(colours=[...], heading="Font", body="Font", logo="logo.png")`. Colours,
   fonts and logo are then theirs on every slide; only the layouts vary.
2b. **Judge the ideas, do not roll them.** For the two to four slides that carry the decision, draw at least three concepts
   that differ in idea (a tree, a matrix and lanes are three), look at them side by side and keep the one a stranger would retell. `python scripts/concepts.py
   "<the slide's claim>"` names ways to show that kind of claim; `concepts.compare(S, [cc.Concept(name, "data"|"subject"|
   "structure", lambda d: rc....), ...], out_dir)` draws them on one sheet; `concepts.layouts(S, lambda d: rc.timeline(d, ...),
   out_dir)` shows one recipe in every layout it has, and `d.layouts["timeline"] = "band"` builds the one you chose. Write
   the choice and the reason in `design-plan.md`. The seed decides the look, never how an important slide explains itself.
2c. **Make the cover picture now, before you build.** If you have any image tool (image generation built into Codex, ChatGPT or Gemini, an MCP
   tool, a signed-in CLI), use it: this is a build step, not an extra. `visuals.ai_prompt("<who does what with which thing, where>", S, role="cover")`
   writes the prompt in the deck's colours; copy the result into the project (`work/visuals/cover.png`; Codex saves it under
   `~/.codex/generated_images`), look at it, pass `picture=` to `rc.cover`. In a deck of 7+ slides make a second one for the slide that carries
   the main idea. The deck's subject has to be IN the picture: tablets for a tablet pilot, not a hospital sign. No image tool: photo, cut-out,
   vector, then the drawing (section 4). Write into `design-plan.md` which one it was, and why if it was not a generated one.
   The deck's colours are then taken from the cover picture (`rc.cover` says which palette it chose); `roll_style(palette=...)` or `brand=` keeps yours.
2d. **Make the deck's kit: one picture, six objects.** The thing the deck is about, the tool, the place, the person, all in one
   style: `python scripts/kit.py "bus = an electric city bus; charger = a charging post with its cable; driver = a bus driver, waist up; ..." --seed <seed>`
   prints the prompt (and makes the picture where it can); a picture you made: `--image <file>` cuts it. Look at `work/kit/kit.png`, then
   `rc.Deck(S, ..., kit="work/kit")`. Put the main thing first. With a kit the recipes build the slide around these objects by themselves:
   they stand on the bars, carry the steps, the dates, the sum and the share, and break the frame. Write concrete words (the step
   "Charge at the depot" finds the charger). Cover picture + kit + one large cut-out for the key slide = three image calls for a deck.
   Every object is a real thing of THIS brief, seen whole (a rooftop solar canopy, not a car park; never a blank card, clipboard,
   notebook or screen as a stand-in); redo the kit when `kit.png` shows a wrong, cropped or blank one.
3. **Build with the slide recipes** (`scripts/recipes.py`):
   `d = rc.Deck(S, footer=..., topic="<the subject>")` (the topic picks the deck's texture), then `rc.cover`,
   `numbers`, `around` (one big subject, 4–6 points around it; without a picture the key figure leads), `share`, `process`, `today_vs_target` (now → goal),
   `compare` (A against B, to scale), `equation` (how a figure is worked out), `scale` (values on one line), `growth`,
   `timeline`, `route` (real stops on a line), `pictogram` (7 in 10 schools, counted as drawn
   objects), `photo` (one real photo over the whole slide), `payback`, `bridge` (a result built up as a
   waterfall), `risks`, `table` (timetable, prices, options: never build a raw table), `product`, `ask`,
   `operating_model` (who directs, does, checks, supports, learns), `handovers` (a process as owner lanes), `scorecard` (targets and results, gaps to
   scale), and `d.save(path)`. Most have several layouts and the deck's
   seed picks one. Each draws the header, the visual, the takeaway, a source line and the footer.

   ```python
   import sys; sys.path.insert(0, "<skill>/scripts")
   import style_dna as sd, recipes as rc
   S = sd.roll_style(keep="style_seed.txt")
   d = rc.Deck(S, footer="Harbour City cycle hire", topic="cycle hire")
   rc.cover(d, "Double cycle hire", "by summer 2028", "Transport committee, March 2027", figure=("€4.2M", "two years"))
   rc.process(d, "The plan", "Four moves", "add 120 docks", [("Map the gaps", "Trip data shows where docks run empty", "6 weeks"), ...],
              source="Programme plan", notes="...")
   rc.ask(d, "Approve €4.2M", "to double the network", "Approve the two-year plan.", [("€4.2M", "two years"), ...], [("Q2 2027", "Sign the order"), ...])
   d.save("deck.pptx")
   ```
   Hand-build with `sd.head` + `sl.*` (`api.py` lists the shapes)
   for the one or two slides that only this topic could have (its map, section, product view or before/after):
   a deck made of recipes alone reads as a template. Arabic decks use the same recipes (they mirror themselves);
   never hand-code a whole deck, and never put the same message bar on every slide (`repeated_banner`).
4. **Pictures:** `process`, `timeline` and weighted `numbers` draw a flat topic object per step or column by
   themselves when the words name things (truck, kitchen, contract, school ...): write concrete steps, or name them with
   `objects=[...]` (`props.NAMES`). `photo` puts a real photo behind one strong sentence; a deck of 7+ slides usually has one.
   **Choose the best visual for each slide; nothing is stored in the skill, `visuals.py` makes or fetches it for this deck.**
   - **Generated image (`ai`), the strongest choice** for the cover, the key visual and anything too specific for a stock site: use your own
     image tool with `visuals.ai_prompt(subject, S, role="cover", look="photo"|"illustration"|"paper"|"3d")`, save the file, pass its path: a wide
     picture with a calm left or right side fills the whole cover (without one: `picture="ai: a night bus at an empty stop"` uses the image generator on this computer, if there is one).
   - **Photo** (`photo`) or **cut-out** (`object`): real places, products, people at work, anything that is evidence.
   - **Vector** (`vector`) or **icon** (`icon`): steps, lists, friendly topics; they stay sharp and editable. In rows: `objects=["vector: hospital", "icon: signature", ...]`.
   - **3D object** (`3d`): playful product, app or training decks; small, or a generated one when large.
   - **Drawn** (`scenery.py`, `props.py`, `drawings.py`): free, offline, in the deck's colours; what `rc.cover` does with `picture=None`. `"phone"`, `"laptop"`: drawn with a live `screen=`.
   - **No picture:** a slide whose chart or big figure already is the visual.

   `picture="delivery van"` without a kind takes the best this computer can do. Mix kinds through the deck when each slide has a reason,
   but keep one look (one `look=`, one icon style). LOOK at every picture (`pick=2` takes the next match): the right thing, whole, sharp, no logo, true
   to the claim, country and period. A generated picture never stands in for evidence, a real place, product or named person, and your reply says
   which ones are generated. Never the same picture twice; people without headshots get monograms (`team_cards` with `None`).
5. **Check and look:** write the brief's figures and names into `facts.txt`, one per line (`86%`, or `3 | Model uptime | 99%` for slide 3), then
   `python scripts/qa_check.py deck.pptx --plan design-plan.md --facts facts.txt` (0 errors: nothing lost, no figure from nowhere) and
   `python scripts/render_preview.py deck.pptx preview/`; open every PNG and fix what a strict design director
   would flag; then the release gate below.

## Hard rules

1. Editable PowerPoint only: theme colours (`a:schemeClr`) and theme fonts, no text baked into images.
2. Keep every fact, figure, unit and attribution from the source, and an order it fixes (layers, stages, ranks); figures you add are researched and
   cited. A recipe refuses content that does not fit and names it: split the slide, never cut a fact.
3. A claim that can be measured shows its number: business cases, pitches and updates need a figure on most slides (`no_numbers`).
   Governance, policy, organisation and operating-model decks do not: `rc.Deck(..., kind="framework")`; show who decides, the order and the rule
   (`operating_model`, `handovers`, `scorecard`, `lessons.tree`, `table`), use only links the source states, and never invent a number to fill a slide.
4. Takeaway titles; reading the titles alone tells the story (`question_title` warns).
5. Data charts before metaphors: today → target `dumbbell`, growth `build_up`, shares `donut`, risks
   `risk_rows`; metaphor devices (road, gauge, orbit) on at most two slides and only carrying real values.
5b. The rectangles test: hide the words. If only boxes of one size are left, redraw: the part that matters largest, the relation between
   the parts drawn (`only_rectangles` warns). Then delete in thought every strip, icon and big number: what does not change the meaning goes.
6. One look per deck (light, finish, icon style), whatever mix of generated, photo, vector and 3D it uses; never one picture twice (`reused_image` fails); no decorative art tile that
   says nothing about the topic.
7. One header style and one frame per deck (rolled); `S.pop` on at most one element per slide.
8. No placeholders on slides ("TBC", "(to confirm)"): open items go in the speaker notes and your reply.
9. Money always carries its currency; secondary text uses `S.muted` (4.5:1 contrast).
10. Covers: never the landing-page stack (logo → title → tagline → stat row down one edge); use `rc.cover`
    or a cover layout from `references/design-dna.md`.
11. Fonts from the Style DNA or the client's brand only; otherwise never Calibri, Arial, Segoe UI, Tahoma, Aptos or emoji icons.
12. If the user names the output file, deliver under that exact name.

## Reference routing (read only what you need)

| Task | Read |
|---|---|
| Storyline, takeaway titles, slide list per deck type | `references/deck-recipes.md` |
| Long-form build steps, pictures, craft rules per shape | `references/build-detail.md` |
| Which shape fits which content when the `api.py` list is not enough (SL-01…SL-36) | `references/shape-catalogue.md` |
| Style DNA: palettes, type, frames, cover layouts | `references/design-dna.md` |
| How to call a function | `python scripts/api.py <name>` |
| Whole API card in one file (6k tokens; mostly for the v4 table builders) | `references/pptx-engineering.md` |
| Tables and the older v4 exhibit builders | `references/exhibits-and-tables.md` |
| Visual worlds, hero integration, icons | `references/visual-system.md` |
| Diagram patterns (flows, cycles, funnels, SWOT …) | `references/infographic-patterns.md` |
| Critique, failure floor, scorecard format | `references/failure-gallery.md` |
| Arabic or bilingual RTL | `references/arabic-rtl.md` |

**Do not read the scripts.** `python scripts/api.py process around sd.head` gives the signatures and notes of the functions
you picked, `api.py S` the style object. Not the index files, the demo scripts, the tests or the
example decks either: they repeat what `api.py` prints. Open a script only to debug a traceback.

## Text size floors (`13.333" × 7.5"`)

| Deck type | Display | Title | Header | Body | Body floor | Captions |
|---|---|---|---|---|---|---|
| Executive / pitch | 54–110 pt | 26–38 pt | 13–18 pt | 11.5–13.5 pt | 10.5 pt | 9.5–10 pt |
| Dense consulting | 40–64 pt | 22–30 pt | 11–15 pt | 9.5–11.5 pt | 9.5 pt | 9–9.5 pt |
| Arabic / RTL | 54–96 pt | 32–42 pt | 15–20 pt | 13–15 pt | 11.5 pt | 10 pt |

## Release gate

```bash
python scripts/qa_check.py deck_v1.pptx --plan design-plan.md --out qa_report.json
python scripts/render_preview.py deck_v1.pptx preview/
python scripts/release_gate.py deck_v2.pptx --plan design-plan.md --preview preview/ --scorecard scorecard.json
```

1. **Objective checks first:** `qa_check.py` must show 0 errors (overlaps, overflow, unreadable text, reused images,
   missing figures, plan rows). Fix every warning you can.
2. **One critique round:** score the rendered PNGs against `references/failure-gallery.md` (Infographic
   intelligence 25 · Art direction 20 · Craft 15 · Composition 15 · Typography 10 · Content 10 · Technical 5).
   Use a fresh critic that sees only the PNGs when you can (`"critic_mode": "independent_critic"`); otherwise
   label it a self-score (`"blind_self_rubric"`) and tell the user. Fix every flagged item with small edits to
   the build script, re-render, and stop after at most two rounds: the goal is fixing what was flagged, not a
   number. Write `scorecard.json` in the short form the gallery shows.
3. `release_gate.py` checks QA, fresh renders and the scorecard (`overall >= 85`, every slide `>= 75`). Deliver
   only after `RELEASE APPROVED`, and say in your reply which figures are researched benchmarks.
