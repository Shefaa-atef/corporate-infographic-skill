# Design DNA: the look this skill aims for

**Contents:** 1. Palettes (27). Every colour is a theme slot, so the deck recolours in PowerPoint's Design tab · 2. Type systems (6). All free OFL fonts; run `scripts/install_fonts.py` · 3. Surfaces and motifs · 4. Cover layouts (rotate them; the hero stack is banned) · 5. What the board avoids (so should you) · House taste · Frame (deck chrome) and shape set

Distilled from a 231-pin reference board of modern corporate slide design, where every pin was viewed.
The board's shared look: **few bold colours, very large calm titles, one emphasised keyword, generous
space, rounded cards, giant numerals, and real photos in shaped masks.**
`scripts/style_dna.py` encodes everything below. Roll it; don't hand-pick from memory.

```python
import style_dna as sd
S = sd.roll_style(seed=None)                   # new look every run
S = sd.roll_style(keep="style_seed.txt")        # new look per project, same look on every rebuild
S = sd.roll_style(mood="calm health", dark=False)
S = sd.roll_style(brand=["#0057FF", "#FFC400"])   # or "client.potx", or dict(colours=, heading=, body=, logo=): the brand beats the roll
print(S.manifest())                            # paste into design-plan.md
prs = sd.new_deck(S); s = sd.blank(prs, S)     # theme colours + theme fonts set for you
```

## 1. Palettes (27). Every colour is a theme slot, so the deck recolours in PowerPoint's Design tab

| Name | Mode | dk1 · lt1 · accent1 · accent2 · accent3 | Mood tags |
|---|---|---|---|
| acid-mono | light | #0E0E0E · #F3F3EF · #0E0E0E · #C8F542 · #D6D6CF | bold, minimal, tech |
| royal-lime | light | #0B1033 · #F4F6FF · #2E4BFF · #D4FF3A · #B3C2FF | bold, finance, tech |
| royal-night | dark | #070B24 · #F2F5FF · #2F6BFF · #8FB4FF · #1B2C80 | tech, finance, premium |
| emerald-forest | dark | #0A2A20 · #F0F6F1 · #23A26B · #C6F25A · #2E6B57 | green, premium, energy |
| mint-paper | light | #0F2A22 · #F1F6F2 · #1E7A56 · #B8F04A · #A5D8BD | health, green, calm |
| noir-neon | dark | #0A0B0A · #F2F4EE · #C6FF3D · #7DFFB2 · #2C2F2A | bold, premium, tech |
| cream-signal | light | #161311 · #F3EEE4 · #FF4A1C · #161311 · #F6B9A4 | warm, editorial, bold |
| ice-glass | light | #0C1B3A · #F3F7FD · #1F5BFF · #7CC8FF · #B8D2FF | health, tech, calm |
| violet-lime | light | #1B1440 · #F5F3FC · #6A4DFF · #D2F54A · #C9BEFF | bold, creative, tech |
| deep-teal | dark | #0C3236 · #F1F6F4 · #3FB6A8 · #F2C879 · #1F6B6B | health, calm, premium |
| redline-editorial | light | #111111 · #EDEDEA · #E3242B · #111111 · #F4B1B3 | editorial, bold, minimal |
| cocoa-blush | light | #3A1F15 · #F7EFE6 · #3A1F15 · #F59BC0 · #E7D3BF | warm, editorial, creative |
| aurora-ink | dark | #0B0C14 · #F2F1FA · #7B5CFF · #3FD6FF · #2A2D4A | tech, creative, premium |
| butter-ink | light | #141414 · #FAF3D2 · #141414 · #FF5A1F · #EBDD9A | warm, bold, creative |
| teal-coral | light | #06262B · #F0F7F5 · #00737A · #FF8B66 · #9FD3CC | calm, energy, health |
| crimson-cream | light | #2A0E10 · #FBF4E9 · #A3171F · #F2B8A8 · #E8CDB0 | editorial, finance, warm |
| plum-peach | light | #2A0E2E · #FBF3EF · #7A1F6B · #FFB38A · #E3BFD6 | creative, health, premium |
| leaf-navy | light | #0E1C36 · #F5F8F0 · #2F8A3B · #8FD0F5 · #BFE0A8 | energy, finance, green |
| sun-ink | light | #16150F · #FFFBEF · #FFC21A · #16150F · #FFE59A | bold, energy, warm |
| wine-apricot | dark | #2B0A16 · #FBF1EC · #FF7A59 · #FFC79A · #6E2238 | creative, finance, premium, warm |
| azure-sand | light | #0A2239 · #FAF7F0 · #1273B8 · #F6C56B · #A9D2EE | calm, editorial, energy, finance |
| sky-graphite | light | #1A1F25 · #F1F4F6 · #1583BF · #9BE4FF · #BFD3DF | health, minimal, tech |
| steel-night | dark | #0A1D2B · #F1F6F9 · #2E9FD8 · #FFD166 · #1D5170 | energy, premium, tech |
| olive-linen | light | #23260F · #F8F6EB · #66732B · #F2BC4E · #CCD49E | calm, editorial, green, warm |
| moss-night | dark | #161C10 · #F4F5E9 · #A9C23F · #F3E0A6 · #475629 | energy, green, premium |
| terracotta-petrol | light | #2B1A12 · #FBF5EC · #B5532B · #8CC7C4 · #EBC2A6 | calm, editorial, warm |
| lilac-ink | light | #1F1433 · #F8F5FC · #7D43C4 · #FFB7CF · #D2BBEE | calm, creative, health |

Rules: one primary plus one pop colour carry the deck; everything else is ink, muted ink and tints.
Lime or neon is one option among several, not a default. Never use flat #000000 or flat #FFFFFF
backgrounds.

## 2. Type systems (6). All free OFL fonts; run `scripts/install_fonts.py`

| Name | Titles | Body | Labels | Feel |
|---|---|---|---|---|
| grotesk-light | Inter Tight Light, very large | Inter Tight | Inter Tight Medium | quiet luxury, most common on the board |
| geometric-heavy | Manrope ExtraBold | Manrope | Manrope SemiBold | confident product / SaaS |
| condensed-caps | Oswald SemiBold, UPPER | Inter Tight | Oswald Medium | sports, energy, campaign |
| editorial-serif | Fraunces Light | Inter Tight | Inter Tight Medium | report, culture, premium |
| tech-mono | Space Grotesk Medium | Space Grotesk | JetBrains Mono | engineering, data |
| wide-display | Unbounded Medium | Manrope | JetBrains Mono | bold tech launch |

Title moves (one per deck): `color_word` (keyword in the primary colour), `highlight_word` (keyword on
a pop-colour marker), `muted_tail` (second half in muted ink), `plain`. Use `sd.title(s, S, head,
emphasis)`; emphasis is a word inside the title or a second line.

## 3. Surfaces and motifs

- **Cards:** radius sharp / soft / round × surface filled / hairline / inverted / frosted (frosted
  only on dark). Use `sd.card()`. Optional soft shadow.
- **Backgrounds:** flat, grid paper, dot grid, soft light (dark only), corner shape.
- **Ornaments:** asterisk, four-point sparkle, concentric rings, ribbon stroke, none. Use at most 1–2 per
  slide.
- **Numerals:** giant outlined, giant solid, or small index chip (`sd.big_numeral`).
- **Photo masks:** pill, arch, circle, rounded, tab (`sl.photo_or_art`). B/W photo plus one accent colour is a strong board move.
- **Small motifs:** pill tags, round arrow buttons (`sd.arrow_button`), thin hairline dividers.

## 4. Cover layouts (rotate them; the hero stack is banned)

1. **Split:** title block left of centre, a full-height photo or colour panel on the right.
2. **Bento:** a big title tile, a tall photo tile, one KPI tile in the pop colour, one text tile with
   an arrow button.
3. **Full-bleed:** the photo fills the slide, with the title on its calm side.
4. **Giant type:** a two-line title at 74–88 pt across the slide, with a circular photo crop bleeding off
   the bottom-right corner.

**Banned:** logo → title → tagline → stat row stacked down one left edge (the landing-page hero
stack).

## 5. What the board avoids (so should you)

Template-kit clip art, default 3D blocks, glossy balls, ribbons and glowing waves, the generic AI look (plastic skin, chrome blobs, purple glow), gradients across every card, four identical boxes, rainbow palettes, emoji,
drop shadows on text, centred everything, stock "handshake" photos, and a highlight on every slide.

## House taste

`sd.HOUSE_TASTE` weights the roll toward reviewed picks: tiled covers, colour splits, cocoa + blush serif with a
marker, lime on dark green or navy. Less often: butter-ink, violet serif. `taste=None` gives a uniform roll.

## Frame (deck chrome) and shape set

`S.frame` is rolled per deck on its own stream and drawn by `sd.footer`:

| frame | deck name | page number |
|---|---|---|
| classic | bottom-left | bottom-right |
| topline | top-right, with the page | top-right |
| ledger | bottom-left under a full-width hairline | bottom-right, numeral in the accent |
| rail | vertical up the left edge (margin widens to 0.9 in) | foot of the rail |
| corner | bottom-left | large faint numeral, bottom-right |

`S.shape_set` holds the deck's own order of shapes for each job (process, numbers, compare, structure,
risks, people, object); `S.shapes_for(role, used)` returns it minus the shapes already used. Two decks on
similar briefs therefore reach for different diagrams.
