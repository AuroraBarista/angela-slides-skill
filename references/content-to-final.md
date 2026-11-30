# Content to final: moving a group's slides onto the clean template

Copied from Patrick's CarMax workflow (tested 2026-11-18; his verdict: "great i like these slides"). Goal: **the content stays the same; only consistency changes.**

> "We don't want the AI CHANGING the slides much. We want all the content to stay the same. We just want CONSISTENCY throughout the deck."

## Steps

| Step | Do | Proof |
|---|---|---|
| 1 | **Copy the originals** into `outputs/angela-slides-<date>/src/`. Never touch the group's files. | — |
| 2 | **Clean base**: a new deck (`deck_kit.new_deck()`) or a clean file with a Blank layout. Do not reuse the group's master/layouts if they carry old bars or lines. | — |
| 3 | **Port** each slide with `scripts/port.py`: `port(src_slide, dst_prs, skip=[old title, old bar, old page number], bg=BG, font=FONT)`. It copies every shape and bakes in theme colours, theme fonts and inherited sizes. | Render ported slides and compare with the originals pixel by pixel; only anti-aliasing differences allowed. |
| 4 | **Allowed fixes only** (one function per slide, every change logged to `CHANGES.md`). | `CHANGES.md` |
| 5 | **Frame**: SAS bar + title (original wording), logo if any, tracker, page number (`deck_kit`). | — |
| 6 | **Audit**: `scripts/audit.py deck.pptx brand.json`. | Only known exceptions |
| 7 | **Render** with `scripts/render.sh` and look at every page. | Screenshots |
| 8 | **Deliver**: pptx, `Before-After.png` (left original, right new), `CHANGES.md`. | Patrick reviews |

Worked example (Patrick's own deck, read-only reference): `outputs/carmax-d3-deck-test-20261118/` (`build_test.py`, `fixes.py`). Copy its patterns, not its content.

## Allowed changes (only these)

- SAS bar and title: brand bar colour, title bold 36 pt (≥32), wording unchanged.
- Font: everything to the brand font. Sizes: raise anything under 20 pt (18 pt in charts/tables), except agreed small items (page number, tracker, source lines, cover date, text inside screenshots).
- Square corners → rounded (boxes, pictures, data bars; stacked bars round only the top of the whole bar).
- Colours snapped to the brand palette (photos, logos and screenshots excepted).
- Shadows: Offset: Center on outer objects only.
- Text boxes: no outline.
- Alignment and spacing: same row = same height, same column = same edge, equal gaps; nothing past box edges or slide margins (0.4–0.5 in). Keep the group's own left/centre alignment.
- Make room for the tracker: content inside `TOP`–`BOTTOM`; move up and tighten first, then shrink pictures slightly. Never shrink text.
- Clean-up: delete empty/invisible text boxes and stray blank lines.

## Never change

Text (wording, spelling, punctuation: report typos to Patrick instead), numbers, chart data, images (crop/scale only), slide layout idea, emphasis (bold, highlight words), the group's text alignment, screenshot content.
