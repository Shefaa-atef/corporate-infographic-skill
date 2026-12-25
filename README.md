# Corporate Infographic Design

A skill for AI agents that turns a brief into an **editable PowerPoint deck that looks designed**: a clear argument,
one strong visual per slide, and a different look for every project. English, Arabic and bilingual.

![Twelve covers for twelve invented briefs](docs/previews/covers-12-seeds.jpg)

- **Editable.** Real PowerPoint shapes, tables and theme colours. Change a colour in the Design tab and the whole deck follows.
- **Different every time.** Colours, type, page frame and layouts are drawn per project. The same seed gives the same deck again, and your brand always wins: give it colours, fonts, a logo or your template file.
- **The topic's own objects carry the slides.** One generated picture becomes a matching set of cut-out objects for the deck (the bus, its charger, the driver ...). They stand on the bars, carry the steps and the dates, hold the answer of a sum and break out of the frame.
- **The best visual for each slide.** AI-generated images, stock photos, cut-out objects, vector illustrations, icons, 3D objects or drawings of the topic: made or found for your deck, never pulled from a fixed picture folder.
- **Judged, not rolled.** For the slides that carry the decision, the agent draws at least three ideas, compares them and keeps the best one.
- **Arabic is native.** Slides mirror right to left, with Arabic fonts, figures and reading order.
- **Checked before delivery.** Overlaps, cut-off text, weak contrast, repeated pictures and missing sources are caught by a script.

## Install

**Claude Code**, in the chat:

```
/plugin marketplace add Shefaa-atef/corporate-infographic-skill
/plugin install corporate-infographic-design@corporate-infographic-skill
```

or by hand:

```bash
git clone https://github.com/Shefaa-atef/corporate-infographic-skill
mkdir -p ~/.claude/skills
cp -r corporate-infographic-skill/skills/corporate-infographic-design ~/.claude/skills/
```

**Other agents (Codex, Gemini CLI, Cursor ...)**: clone the repo and tell the agent to follow
`skills/corporate-infographic-design/SKILL.md`.

**Tools it needs**

```bash
pip install -r skills/corporate-infographic-design/requirements.txt "rembg[cpu]"
python skills/corporate-infographic-design/scripts/check_setup.py       # says what is still missing
python skills/corporate-infographic-design/scripts/install_fonts.py     # free fonts, once per computer
```

Previews also need [LibreOffice](https://www.libreoffice.org). `rembg` removes photo backgrounds; without it only objects on a plain background can be cut out.

## Use

Ask in your own words:

> Make a 10-slide proposal to the city council: double cycle hire by 2028, budget €4.2M.

> Redesign this slide. Keep every number.

> اعمل عرضًا من 8 شرائح لمجلس الإدارة عن تقليل هدر المياه

The agent plans the story, builds the deck, looks at every slide, fixes what is weak and hands over a `.pptx`.

## Objects that carry the information

![Slides built around the deck's own objects](docs/previews/object-slides.jpg)

## The same brief, two looks

![One deck in teal and coral](docs/previews/recipes-seed-12.jpg)
![The same deck in blue and orange](docs/previews/recipes-seed-44.jpg)

## More of what it draws

| Flat scenes of the topic | Drawings for lessons |
|---|---|
| ![Flat scenes](docs/previews/topic-scenes.jpg) | ![Lesson drawings](docs/previews/drawings.jpg) |
| **Lesson and technical slides** | **Vectors, icons and 3D objects** |
| ![Lesson slides](docs/previews/lesson-slides.jpg) | ![Vectors, icons and 3D objects](docs/previews/visual-kinds.jpg) |

**Governance and operating models**: who directs, does, checks and learns; who hands over to whom; which targets were missed, and by how much.

![Governance slides](docs/previews/governance-slides.jpg)

**Covers around one generated image**: the same two pictures, each in four styles.

![Covers with AI-generated images](docs/previews/ai-covers.jpg)

## Where the pictures come from

The repo stores no pictures. While it builds a deck, the agent picks the kind each slide needs:

| Kind | Source |
|---|---|
| AI-generated image | your agent's own image tool; or the Codex CLI signed in with ChatGPT; or the OpenAI or Gemini API if you choose it (`SKILL_IMAGE_AI=openai` or `gemini`, with your key; this costs money) |
| Photo, cut-out object | Openverse and Wikimedia Commons without a key; Pexels and Unsplash with one |
| Vector, icon, 3D object | Fluent Emoji, Noto Emoji, Phosphor, Tabler and Health Icons (open licences) |
| Drawing | built in, works offline |

Credits are saved with each picture and written into the deck. Try it yourself:

```bash
cd skills/corporate-infographic-design
python scripts/visuals.py "delivery truck" --kind vector
python scripts/visuals.py "a night bus at an empty stop" --kind ai --as cover
```

## What is inside

| Path (in `skills/corporate-infographic-design/`) | What it is |
|---|---|
| `SKILL.md` | The instructions an agent reads first |
| `references/` | Detail pages, opened only when needed |
| `scripts/recipes.py`, `lessons.py` | Finished slide types: cover, process, comparison, payback, risks, table, operating model, owner lanes, scorecard, lesson drawings ... |
| `scripts/style_dna.py` | Colours, type and frame for each project |
| `scripts/shape_library.py`, `scenery.py`, `drawings.py`, `props.py` | Infographic shapes and flat drawings |
| `scripts/visuals.py`, `web_photo.py`, `cutout.py` | The picture for each slide: generated, photo, cut-out, vector, icon or 3D |
| `scripts/concepts.py` | Several ideas for one slide, side by side |
| `scripts/facts.py` | Keeps every fact of the brief on the slides and reads targets, units and results |
| `scripts/qa_check.py`, `render_preview.py`, `release_gate.py` | Checks, previews and the final gate |
| `scripts/api.py` | Prints how to call any function, so agents do not read whole files |

## Tests

```bash
python -m pytest skills/corporate-infographic-design/evals -q
python skills/corporate-infographic-design/scripts/build_previews.py      # rebuilds the main pictures on this page
```

## Licence

Code: MIT, see [LICENSE](LICENSE). Fonts are downloaded from their free (OFL) sources.

Photos seen in the previews: bicycle by Sidhe Unseelie, city bus by Matt Davis, delivery van by Graham Richardson, stethoscope by
Medisave UK (Flickr, CC BY 2.0, backgrounds removed). The coffee cup, the night bus and the nurse are AI-generated.
3D objects and colour vectors: Fluent Emoji by Microsoft (MIT). Icons: Phosphor (MIT).
