# The critique: what fails, and what it becomes

Look at the rendered PNGs, not at the code. A slide that matches a row below scores under 75 and is redesigned before
release. Read this once, when the first render is on disk.

| # | Fails | Why | Becomes |
|---|---|---|---|
| 1 | 3-4 equal boxes with icon, title and paragraph | no hierarchy, no relation between the parts | the relation itself: `rc.process`, `rc.around`, `le.system`, or a `sl.*` shape; one element clearly larger |
| 1b | A stack or row of equal coloured bars, one per layer, with a sentence beside each | hide the words and it could be any slide; infographic intelligence is 12 of 25 at most | what the parts do to each other: `rc.operating_model` (direct, do, check, support, learn), `rc.handovers`; the layer where the work happens is the largest |
| 2 | An icon beside a paragraph | delete the icon and nothing is lost | the thing doing its work: an object in the step it belongs to, a chart, a drawing with labels tied to its parts |
| 3 | A numbered list, a floating photo and a thin arrow | words and picture never meet | the subject large in the middle with the points on it (`rc.around`, `cutout_callouts`), or the photo over the whole slide |
| 4 | A grid of cards full of sentences | a grey wall, no first thing to see | one figure or picture takes 40-60%; the rest shrinks to labels or goes to the notes |
| 5 | The same card on every slide | reads as a template | another recipe or layout; open text, one full colour panel, a ruled list; `sd.card` in the deck's own style |
| 6 | Five competing colours | cheap, and colour stops meaning anything | neutrals, one strong colour, one accent for what the title is about; a colour keeps its meaning across the deck |
| 7 | Four or five loose islands | the eye has no path | two zones at most, shared edges: claim, then evidence |
| 8 | Thin lines, small circles, 10-12 pt text in empty space | looks like a default diagram | mass: large objects, figures of 40 pt and more, filled shapes, text at 14 pt and up |
| 9 | The same small figure box in a corner of every slide | sticker, not design | the figure inside the diagram, at the place it belongs to |
| 10 | A drawing or photo of the neighbouring subject | the audience notices first | the real thing, or no picture |
| 11 | An empty lower half, a label far from its part, a rule running on below its text | unfinished | larger text and objects, labels tied by a line, blocks that end where their words end |

**Check the argument too:** does slide 2 size the audience's own problem, does each of its three hardest questions have a slide
with evidence, do all sums and dates agree, and does the ask name money, date and success test?

## Scoring

`scorecard.json`, one row a slide: slide number, seven scores, one line of verdict. In this order: infographic intelligence (25), art
direction (20), craft (15), composition (15), typography (10), content (10), technical (5).

```json
{"deck": "deck.pptx", "critic_mode": "blind_self_rubric", "unresolved_major_issues": [],
 "slides": [[1, 22, 17, 13, 13, 9, 9, 5, "Bus fills the field, ask reads in two seconds"], [2, 21, 16, 12, 12, 8, 9, 5, "..."]]}
```

Be strict: clean but basic is 70-78. 88 and more is for a slide an agency would show: one strong image, real contrast in size
(a 60 pt figure over 14 pt text), nothing generic.
