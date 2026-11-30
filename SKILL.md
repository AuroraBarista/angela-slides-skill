---
name: angela-slides
description: Use when Patrick asks to help Angela's group (another McIntire team) with their slide deck — set up their slide template, build or rebuild deck slides as .pptx, move their content slides onto a clean consistent template, check fonts/sizes/endnotes against Professor Pentz's deck rules, or render the deck for review. Triggers include "Angela slides", "Angela's group deck", "help the other group with slides", "/angela-slides". Not for Patrick's own CarMax D3 deck (that uses outputs/carmax-d3-deck-design).
argument-hint: "[template | build <slides> | port <pptx> | check <pptx>]"
---

# Angela Slides

A copy of Patrick's own slide workflow (CarMax × WeatherTech D3 deck), made general so Angela's group can use it with **their own** look.
The original files in `outputs/carmax-d3-deck-design/` and `outputs/carmax-d3-deck-test-20261118/` are not changed by this skill. Never edit them from here.

## Ground rules

- **Separate groups.** Do not reuse Patrick's group's content, numbers, logo, palette, product names, survey data or slides. Those are their competitive work. Use only what Angela's group supplies.
- **Their content stays theirs.** Do not rewrite their argument unless asked. When porting slides, change only the allowed items (see `references/content-to-final.md`), and log every change.
- **Never send or submit anything** (Canvas, email, shared Drive) without Patrick's explicit OK. Their original files are copied, never edited.
- Output language: English (deck deliverables). Talk to Patrick in Chinese-led mixed English.

## Read first

1. [references/course-rules.md](references/course-rules.md): Professor Pentz's deck rules plus the 2026-11-17 feedback. These win over style preferences.
2. [references/design-system.md](references/design-system.md): what the template draws, `brand.json` keys, and which choices the group must make.
3. Porting existing group slides: [references/content-to-final.md](references/content-to-final.md).

## Workflow

| Step | Do | Proof |
|---|---|---|
| 1. Brand | Copy `templates/brand.json` into a working folder `outputs/angela-slides-<date>/` and fill in the group's colours, font, section names and logo. Ask Patrick only for what is missing (one question at a time). | — |
| 2. Sample | `python3 .claude/skills/angela-slides/templates/build_example.py <brand.json> <out.pptx>` builds 4 sample slides. Show the render to Patrick before building the full deck. | rendered PNGs |
| 3. Build | Write `build.py` in the working folder: `import deck_kit as K; K.load_brand(...)`, then one `K.content_slide(...)` per slide. One argument per slide; SAS title starts with an assertive verb. | — |
| 3b. Or port | For slides the group already made: copy their pptx into `src/`, use `scripts/port.py` to move content onto a clean deck, apply only the allowed fixes. | pixel check vs. original |
| 4. Check | `python3 .claude/skills/angela-slides/scripts/audit.py <deck.pptx> <brand.json>` and `K.check(prs)`; only known exceptions may remain. | audit output |
| 5. Render | `zsh .claude/skills/angela-slides/scripts/render.sh <deck.pptx>`: real PowerPoint export to PDF and `render/s*.png`, no file-access prompt. Look at every page: overflow, overlap, text touching the tracker. | screenshots |
| 6. Deliver | The pptx, the PDF, an overview PNG, and `CHANGES.md` when porting. Say what was not checked. | — |

## deck_kit quick reference (`scripts/deck_kit.py`)

- `load_brand(path)`, `new_deck()`, `content_slide(prs, title, n, section, notes)`.
- Shapes, all rounded: `rbox`, `pill`, `dot`, `rpic` (rounded picture), `shadow(shape)` (Offset: Center; outer objects only).
- Text: `text(slide, content, x, y, w, h)`. Marks: `**bold**`, `##accent##`, `^1^` endnote superscript, `[28]` size prefix for a paragraph.
- Blocks: `block(...)` (panel with full-sentence text), `big_num(...)`.
- End of deck: `works_cited(prs, ["Slide 4", "1  ...", "2  ...", "Slide 7", "3  ..."], n)`.
- Content area: `K.TOP` to `K.BOTTOM` (inches); the tracker sits below `BOTTOM`.

## Environment notes

- python-pptx, lxml, Pillow and pypdf are installed; Microsoft PowerPoint is installed for real renders. `pdftoppm` and LibreOffice are not.
- Fonts: Avenir Next LT Pro must be installed on the machine that opens the deck. If the group uses another font, set it in `brand.json`.
- Keep renders light: render on demand, not after every small edit.
