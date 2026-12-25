# Deck recipes and the storyline step

**Contents:** 1 · Storyline table (write it into `design-plan.md` before coding) · 2 · Recipes (pick the one that matches the brief; adapt the count)

Write the storyline before any design. A cold reviewer judges the argument first and the look second:
the most common low score is "nice slides, but no business case".

## 1 · Storyline table (write it into `design-plan.md` before coding)

| # | Takeaway title (a full sentence, 6–12 words, states the point) | Evidence (number + source) | Job → shape |
|---|---|---|---|
| 1 | Cover: what is being asked, in one line | the headline figure | object / photo |
| 2 | … | … | numbers → `S.shapes_for("numbers")[0]` |

The last column takes a recipe or shape name (`numbers`, `anatomy`, `donut`) or your own word for a hand-built slide; two
neighbours with the same one need a `Reuse reason` column. This table is all `qa_check.py --plan` reads.

Rules:
- **Takeaway titles, never topics or questions.** "Library visits fell 18% since 2019" beats
  "Community demand" and "How many libraries offer maker equipment?". `qa_check.py` warns on a title that
  ends in "?" (`question_title`).
- **Every content slide has one figure** with its source (the brief, the user, or researched and cited).
- **Read the titles alone, top to bottom:** they must tell the whole story. If two titles say the same
  thing, merge the slides.
- **The last content slide is the ask:** what is approved, the cost, the date, and how success is
  measured. `qa_check.py` warns when a deck of 6+ slides names no money or no date (`no_business_case`).
  If the brief gives no budget or dates, ask the user, or show a clearly labelled estimate range with
  its basis and list it as an open question in the reply.

**Make it memorable, not only correct:** give every deck of 6+ slides one `around` slide (the topic's real
object in the middle, 4–6 points with figures around it), put the number that carries the argument first in
`numbers` (it becomes a full-height colour panel), and pass `topic=` so cover and ask share a texture.

**Match the picture to the content.** Places or legs in order: `route`. A budget: `share`, never a road or
`process`. A savings or cost calculation: `bridge` (volume x rate x unit cost, then minus running costs). A percentage as the lead of `numbers` is drawn as 100 dots by itself. Weighted `numbers` are drawn to
scale, so all of them must be the same measure. `around` with `center=` at most once a deck, for one figure the
points explain. Leave `scene=` out on the cover: the title and topic pick the drawing.
**Show the thing being counted.** "7 in 10 schools" is a `pictogram`; one measure across 3-5 groups is weighted `numbers`.
Write steps with things in them ("Collect the crates by van", not "Execute logistics"): the recipes draw them.
**One photo moment.** Decks of 7+ slides pause once on `photo`: a real, relevant photo with the human stake or the key
figure in one sentence. Not next to the cover, and never a photo that only decorates. Say what it shows in concrete
words (`picture="tram at a wet crossing"`) and it is fetched online; look at it, and drop the slide if nothing true fits.
**Prove that it works.** Next to the need and the cost, one slide shows evidence that the solution gets results (a
cited case, trial or benchmark), and the ask is as big as the problem the deck describes. Percentages and totals must
agree between slides: recompute them before you deliver. A sample size is never a headline figure.
**Close the loop.** The ask must act on the biggest cause the deck names. If it starts smaller (households cause 60%
of the waste, the pilot runs in kitchens), one line says why that comes first.
**Everything rests on one assumption** (jobs a day, visits, a price): say where it comes from, or show a downside case.
**One budget, one meaning.** The cap in the ask includes the same things as the cost slide.
**Investors** also look for the market, rivals, the team, and what they get back and when.
**Answer what they will ask.** A university senate asks about cheating, fairness and marking time; a fleet owner about range,
downtime and who already did it; a board about the money and the risk. Write the three questions down first, each gets a slide.
**Gain before price.** One slide of benefits with a real operator's result comes before the slide where the cost is high.
**A photo shows the claim.** The reader must see in the picture what the title says: dirty pans for "scrape before rinsing", not a finished dish;
an empty desk for a day off, not a busy one. When no such photo exists, use a chart, `table` or `process`; no photo beats a near miss.

**Decide it for them.** A proposal needs the audience's own starting point (or a labelled estimate of it and who will measure it), what
waiting costs, and what the plan saves in money. Leave out a slide whose own figures argue against the ask.

**One test.** The condition for going on (20% less waste, two-year payback) is the same on the trial slide and in the ask.
**A figure carries its unit** ("8 hours", not "8") and is never a filler ("1" for "Confirm receipt").
**Size the problem on slide 2.** One local number (or a clearly labelled benchmark) for what is lost today, before any method.
**The big figure is the one the decision turns on:** the cap, the total, the payback. Never a unit rate, an interval or a time.
**One set of assumptions.** Hours, prices and counts are the same on every slide; the base case beats the limit in the ask
with room to spare. Never let the base case sit exactly on it.
**Pick the number slide by what the numbers do.** A timetable, a price list or options against criteria: `table`. A against B (gasoline or electric, city or rural): `compare` with the gap
as `delta`. Now against a goal: `today_vs_target`, never for two options. How a figure is worked out: `equation`, not a
table. A value inside a range or under a limit: `scale`. Counted things: `pictogram`. Parts of a whole: `share`
(two parts are drawn as 100 people or marks).
**Dates and sums agree.** The dates in `timeline` and in `ask` are the same ones, written the same way.
In the ask too: a baseline in months 1-2 on the timeline is not "Month 1" in the ask.
**A pilot is judged as a pilot.** Under a year, show what it has to prove (measure, today, threshold to go on) and what a full rollout would
cost and save; a five-year payback line belongs to the rollout decision, not here. The success threshold comes from the evidence slide ("the study
saved 4 minutes an hour; we go on at 3"), in the same unit.
**A heading is true for every row under it.** "Independent checks" lists only people who do not run or approve the work.
**One measure per chart.** Bars and the big figure beside them show the same measure. `today_vs_target` needs a
measured baseline; with none, write "measured in weeks 1-2" as a step, never an invented 100.
**Leave headroom.** A cost ceiling or a payback limit sits above the base case, not equal to it. Show money in the
audience's own currency, and convert foreign benchmarks.
**Say a figure once.** If the title holds the number, the big figure shows another one, or the title says what it means.
**A product slide shows the product:** `around` with the phone or laptop and `screen=`, not a circle with a number.
**Never fill a slot with filler.** `source=` names a real study, dataset or document; for your own plan or
estimate leave it out and put the assumption in the notes (`filler_source` warns). `center=` in `around` is the
figure the slide is about. If two slides would repeat a layout, merge them or draw something only this topic has.

## 2 · Recipes (pick the one that matches the brief; adapt the count)

### Proposal / business case (8–10 slides)
1. Cover: the ask in one line + the headline figure
2. The problem, sized (numbers job): who is affected, how many, the cost of doing nothing
3. Evidence it works elsewhere (compare job): benchmark peers, cited
4. The proposal (object or structure job): what exactly we build or change
5. How it works (process job): 3–5 steps with owners and durations
6. Cost and funding (numbers job): one-off vs running cost, funding sources, totals with currency
7. Timeline (process job): phases with dates (quarters or months)
8. The return (a pilot under a year: what it must prove, see above; otherwise `rc.payback`: expected case, cautious case, each with its own cost if it differs), then risks and mitigations (risks job)
9. Success measures (compare job): baseline → target per measure (`sl.dumbbell`)
10. The ask: decision, budget, date, next three steps

### Board / progress update (8–9 slides)
1. Cover: the period and the one-line verdict ("On track, 2 risks")
2. Scorecard (numbers job): 4–6 KPIs vs target, red/amber/green in words
3. What we delivered (process job): milestones done, with dates
4. Results in numbers (numbers job): adoption, money, quality vs plan (`sl.build_up` for growth)
5. What is behind and why (compare job)
6. Risks and issues (risks job) with owners
7. Money: spend vs budget (numbers job)
8. Next quarter: milestones with dates
9. Decisions needed from the board

### Pitch / investor (10 slides)
1. Cover: company + one-line promise + traction figure
2. Problem, sized
3. Solution (object job): the product as hero with callouts
4. Market size (numbers job): TAM / SAM / SOM with sources
5. Traction (numbers job): growth chart
6. Business model and unit economics
7. Competition (compare job)
8. Go-to-market plan with dates
9. Team (people job): real headshots or monograms, never stock faces
10. The ask: amount, use of funds split, milestones it buys

### Strategy / plan (8–10 slides)
1. Cover · 2. Where we are (numbers) · 3. Where we want to be (compare: today → target) ·
4. The choices (structure) · 5–7. One slide per move (process / object) with owner, cost and date ·
8. Roadmap (process, dated) · 9. Risks · 10. Decisions and next steps

### Governance / operating model / policy (3–8 slides, `kind="framework"`)
How it works today and what goes wrong → `rc.operating_model` (who directs, does, checks, supports and learns) → `rc.handovers` when every step
has another owner (`rc.process` when it does not) → `rc.table` for decision rights or rules → `rc.scorecard` for targets and results → `rc.timeline` →
`rc.ask`. Numbers only where something is measured. Draw a link (who reports to whom, what feeds back) only when the source states it; say in your
reply which link you assumed. Worked example: `scripts/demo_framework.py`.

### Lesson / lecture / manual (any length; one idea per slide)
`d = rc.Deck(S, footer=..., topic=..., kind="lesson")`, then `import lessons as le` (`api.py anatomy system flows ...` prints how to call them).
Keep every fact, name and number of the source material, and move side remarks to the speaker notes. The title is what the
learner should remember ("Only the loop that tests last always runs at least once"), not the chapter heading ("5.9 Loops").

| The slide explains | Recipe |
|---|---|
| The parts of a real thing (an organ, a plant, a machine, a volcano) or the way through it | `le.anatomy` |
| What goes in, what works on it, what comes out | `le.system` |
| How a thing changes on its way through tools (compiler, paper mill, kitchen) | `le.pipeline` |
| What is left after each step (search, sieve, shortlist) | `le.narrowing` |
| A decision or a loop; two or three variants compared | `le.flows` (a step ending in "?" is a test) |
| The same container after each operation (stack, queue, tank, shelf) | `le.states` |
| A hierarchy, a family, a search tree, the order it is read in | `le.tree` |
| Real code or a query | `le.code` (up to 16 lines, mark the 1-4 that matter) |
| Definitions, steps, values, parts of a whole | `rc.around`, `rc.process`, `rc.compare`, `rc.scale`, `rc.share` |

1. Cover with the question the lesson answers · 2. One everyday example or picture · 3-n. The idea in steps, a worked
example with real values after every rule · the usual mistake and why it fails · last: what to remember, and one exercise.
**Draw the subject itself and keep it.** A lesson about the heart shows a heart: `le.anatomy` draws it with named parts,
and the same drawing returns on the next slides with another part lit up (`focus=`), so every colour keeps one meaning.
Heart, valve, plant, earth and volcano are bundled; for anything else write 8-15 outlines on a 100 x 100 board, wide shapes first:
`{"name": "a cell", "parts": [("wall", ("blob", [(8, 30), (50, 8), (92, 30), (88, 80), (50, 94), (10, 78)]), "c"),
("nucleus", ("disc", 55, 48, 15), "p"), ("channel", ("tube", [(20, 40), (32, 55), (28, 72)], 4), "a")]}` (`api.py draw` lists the shapes).
Render it once alone and compare it with a reference picture before you build the slides. The cover shows a bundled drawing by itself.
Turn a bullet list into the thing it describes: draw the loop, the stack, the tree. Never shrink a dense page onto one
slide: split it, one idea each. Check every worked example by running or recomputing it.
