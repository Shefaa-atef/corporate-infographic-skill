# Contributing to Corporate Infographic Design

Thank you for helping make AI-built PowerPoint decks look designed. Issues and pull requests are welcome.

## Ground rules

1. **Keep `SKILL.md` lean.** It is read on every run. Put details in `skills/corporate-infographic-design/references/`.
2. **Document what you change.** Public functions carry their usage in the docstring: `python scripts/api.py <name>` prints it,
   so agents never have to open a whole script. Keep docstrings short and exact.
3. **Theme colours only.** Every fill and text colour is a theme slot (`a:schemeClr`), never a hard-coded RGB value, so a deck
   recolours from PowerPoint's Design tab. Test new layouts on light and dark palettes.
4. **Never break Arabic.** New recipes must mirror right to left, use the Arabic font, and pass the Arabic tests.
5. **No pictures in the repository** apart from `docs/previews`. Visuals are generated or found per deck at build time.
6. **No private material.** Never commit client decks, company templates, real client names or rendered `.pptx` files.

## Run the tests

```bash
pip install -r skills/corporate-infographic-design/requirements.txt pytest
python skills/corporate-infographic-design/scripts/install_fonts.py
python -m pytest skills/corporate-infographic-design/evals -q
```

Every test must pass, with and without the fonts installed (the online checks run without them). For a new or changed layout,
build a few decks on different seeds, look at the rendered slides (`scripts/render_preview.py`) and run `scripts/qa_check.py`
on them before you open a pull request.

## License

By contributing you agree that your contribution is released under the [MIT License](LICENSE).
