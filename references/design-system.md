# Design system (what the template draws)

The structure comes from Patrick's CarMax D3 deck, which his group and Professor Pentz liked. The **identity** (colours, font, logo, section names, tracker look) is set per group in `brand.json`. Do not copy Patrick's group's palette, logo or car tracker; those belong to his team.

## Every content slide

| Element | How | Why |
|---|---|---|
| SAS bar | Full-width rounded bar at the top (`BAR` colour), bold white SAS title, 36 pt (≥32). | One clear claim per slide; Pentz's SAS size rule. |
| Logo | Optional, top right inside the bar on a white tile (`logo` in brand.json). | Pentz: logo/catchphrase top right. |
| Body | Rounded panels (`block`) holding full sentences with **bold lead-ins**; big numbers (`big_num`) for key figures. | Decks are read alone; sentences carry the argument. |
| Corners | Everything rounded: boxes, pictures, data bars. | Consistent soft look; the audit flags square corners. |
| Shadow | Outer "Offset: Center" (blur 5 pt, 102%, black 40%) on **outer objects only**: photos, cards, panels. Not on the bar, labels, small dots or text. | 4–7 shadowed objects per slide make the blocks readable; shadows on everything look blurry. |
| Text boxes | No outline. | Clean. |
| Tracker | Discreet stops on a line under the content (`tracker: "stops"`), or `"none"`. Done = filled + check, current = highlight dot + bold label. 16 pt labels. | Pentz allows a discreet tracker. |
| Page number | Bottom right, bold, 18 pt, live slide-number field (follows slide order). | Pentz rule. |
| Speaker notes | Sources used on the slide. | Easy fact-checking. |

Content area: `TOP` ≈ 1.55 in to `BOTTOM` = 6.45 in (6.85 without tracker). Margins 0.5 in.

## brand.json keys

| Key | Meaning |
|---|---|
| `font` | Font name written on every run (must be installed where the deck opens). |
| `colors.BG` | Slide background. |
| `colors.BAR` | SAS bar fill. |
| `colors.INK` | Body text. |
| `colors.ACC` | Accent: `##accent##` text, big numbers, endnote numbers, tracker done. |
| `colors.HI` | Highlight: tracker current stop. |
| `colors.SOFT` | Light fill: tracker line, secondary panels. |
| `colors.PANEL` | Default panel fill. |
| `sections` | Tracker section names, in order. |
| `logo` | Path relative to brand.json, or null. |
| `tracker` | `"stops"` or `"none"`. |
| `sizes` | `title` 36, `body_min` 20, `chart_min` 18, `page_number` 18, `tracker` 16. |

## Choices the group must make (ask Patrick, one at a time, only if missing)

1. Colour palette (hex) and font.
2. Section names for the tracker (match the table of contents).
3. Logo or catchphrase for the top right, or none.
4. Background: white or a light tint.
5. Small-text exceptions the group accepts (e.g. on-slide source lines, cover date). Pentz's floor is 18 pt for anything except these.

## Patrick's own group, for reference only

What his team decided after trying many versions (2026-11-16 to 11-19). Useful as lessons, not as a look to copy:
- Too much text was their main problem; full sentences with bold lead-ins worked better than bullet fragments.
- They rejected "AI-looking" themed concepts (night showroom photos, road signs, glowing dashboards, serif magazine type). Clean, investor-presentation style won (e.g. Kohl's 2024 Investor Presentation, slides 5 and 26).
- They limited the whole deck to a fixed six-colour palette, with no black or grey, to keep it consistent.
