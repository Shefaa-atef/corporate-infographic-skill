# Arabic & Bilingual RTL PowerPoint Slides

Read this reference whenever the presentation contains Arabic text (fully Arabic, bilingual Arabic/English, or Arabic terms embedded inside an English deck).

---

## 1. Fonts (Matched Arabic + Latin Voice)

Pick **one unified family** that covers both Arabic and Latin seamlessly (all free OFL & native in Google Slides):
- **IBM Plex Sans Arabic** — Engineered, neutral, multi-weight. Gold standard for corporate, technical, consulting, and data-dense decks.
- **Alexandria** — Wide, geometric, contemporary. Excellent for bold corporate titles, covers, and giant KPIs.
- **Cairo** — Compact Kufi-geometric voice. Strong for modern business and dashboard-style slides.
- **Tajawal** — Light, open, low-contrast. Very comfortable for dense Arabic body copy.
- **Readex Pro** — Specifically engineered for crystal legibility at small slide sizes.
- **Noto Sans Arabic / Noto Kufi Arabic** — Broadest glyph fallback.
- **Amiri / Noto Naskh Arabic** — Classic Naskh book voice; reserve strictly for formal pull quotes, never UI/data tables.

Check local installation first via `pptx_helpers.find_font('IBMPlexSansArabic*')` or `pptx_helpers.font_families('Cairo*')` (note: Windows static weights often register under separate family names like `'Cairo SemiBold'`).

---

## 2. Sizing, Spacing & Styling Rules

- **10–15% Larger Than Latin:** Arabic glyphs visually read smaller at identical point sizes. Set Arabic titles **32–42 pt**, card headers **15–20 pt**, body **13–15 pt** (absolute floor **11.5 pt** on dense technical slides), captions **10 pt**.
- **Generous Line Height (`1.3–1.5×`):** Arabic ascenders, descenders, and dots collide at tight 1.0–1.1× spacing. Always call `pptx_helpers.line_spacing(par, 1.35)` on multi-line Arabic paragraphs!
- **NEVER set letter-spacing (`spc`) on Arabic:** Tracking disconnects cursive Arabic ligatures and breaks words into isolated letters.
- **NEVER apply synthetic italics (`italic=True`) to Arabic:** Arabic has no oblique italic tradition; emphasize using **Bold weight**, **brand accent color**, or an **inline pill highlighter** behind the key phrase.
- **NEVER use justified alignment (`algn='just'`) on slide body copy:** Always right-align (`rtl(par, 'r')`) or center display titles (`rtl(par, 'ctr')`).
- **No ALL-CAPS hierarchy:** Hierarchy relies strictly on size, weight, color, and spatial contrast.

---

## 3. RTL Spatial Mirroring

- **Mirror the Entire Reading Flow:** Reading starts **top-right -> bottom-left**.
  - Slide titles sit right-aligned on the top-right; logos/slide numbers mirror accordingly.
  - Step 1 of processes, timelines, roadmaps, and numbered card rows starts on the **RIGHT** and flows leftward (`01` right -> `05` left).
  - On cycles, Step 1 sits top or top-right, flowing counter-clockwise or clearly directed by an elongated arrowhead.
  - On bento grids, the primary spotlight card anchors on the right.
- **Do NOT Mirror Universal Real-World Directions:** Numeric X-axis time charts (usually remain LTR in corporate decks—state choice in notes), clocks, maps, Latin brand marks, phone numbers, and code snippets.
- **Numerals:** Use Western digits (`0–9`) for international/corporate/technical decks, or Eastern Arabic (`٠–٩`) for traditional/government local decks—pick **one** consistently across every slide and chart.
- **Bilingual Slides:** Keep Arabic and English in **separate text boxes** (or mirrored columns: Arabic right, English left). Mixing RTL and LTR runs inside one paragraph causes punctuation (`؟`, `.`, `%`, parentheses) to jump unpredictably, especially in Google Slides.
- **Re-fit After Translation:** Arabic strings can run 20–25% shorter or longer than English equivalents. Re-measure and adjust containers—never shrink below text floors.

---

## 4. Mandatory OOXML Settings (`scripts/pptx_helpers.py`)

`python-pptx` does not expose RTL or complex-script XML natively—always use the bundled helpers (and verify via `scripts/qa_check.py`, which automatically flags Arabic RTL bugs!):

1. **Theme font:** Call `set_theme_fonts(prs, latin='IBM Plex Sans Arabic', arabic='IBM Plex Sans Arabic')` so `<a:cs>` and `<a:font script="Arab">` match.
2. **Every Arabic paragraph:** Call `rtl(par, align='r')` (or `'ctr'`) to write `<a:pPr rtl="1" algn="r">`. Without explicit `algn`, PowerPoint keeps text left-aligned!
3. **Every Arabic run:** Call `run(par, text, c, font=..., cs_font=..., lang='ar-SA')` (or `'ar-JO'`, `'ar-AE'`, `'ar-EG'`) with `spc=None` and `italic=False`. Without `<a:cs>`, PowerPoint silently falls back to ugly Arial/Times for Arabic.
4. **Windows encoding:** Always open Python build scripts and source files with `encoding='utf-8'`; Windows `cp1252` silently mangles Arabic strings.
5. **Render Verification:** Always render Arabic decks via **PowerPoint on Windows** (`render_preview.py` -> `render_pptx.ps1`) when available; LibreOffice has known Arabic shaping and bidi alignment bugs (if forced to deliver from LibreOffice, note this explicitly to the user). Inspect rendered PNGs closely for disconnected letters, flipped punctuation, or mis-ordered Latin words.
