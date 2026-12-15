# BizFlow PPT style spec (measured from the two source decks)

Sources: `2025 PPT Template - Innovation & QM New.pptx` (template) and `Claude 업무 활용 가이드_Final.pptx`
(look & feel). Both are 16:9, 12192000 × 6858000 EMU (13.333in × 7.5in).

## Template (master/layouts) — unchanged from the template file
- Theme: Office default colours (dk2 0E2841, accent1 156082 …) — the guide does **not** use theme colours for content;
  it hard-codes the palette below.
- Master: logo picture bottom-right (11582400, 6289992, 497839×497839).
- Layout "Title Slide": white→`C3E2FF` diagonal gradient background, left-aligned title (Segoe UI Semibold 40 bold).
  Guide places title at x=1088573 (48pt bold, ea font 맑은 고딕) and subtitle lines (18pt) under it.
- Layout "Title and Content": full-width bar `0,1 → 12192000×617838`, gradient (accent1 lum 95% → `C3E2FF`), soft shadow;
  title placeholder at (202096, 9939) 11895308×617839, Segoe UI 30 bold (guide overrides: 28pt, `1A1A1A`, 맑은 고딕 bold).
  Footer: "Proprietary and Confidential – All Rights Reserved – BizFlow Corp." centred; slide number right; logo bottom-right.
- Layout "Section Header" also has the gradient background.

## Palette (hard-coded in guide slides; frequency in guide)
| role | hex |
|---|---|
| body text | `1A1A1A` |
| headings, step names, "#" column in tables | `1B2A4A` |
| footnote / source / secondary | `595F6B` |
| step numbers, links, emphasis | `2E5A9C` |
| card / callout fill (no outline) | `F4F6F9` |
| block arrows | `C3CAD5` |
| table thin rules | `BFBFBF` |
| table frame / header rule | `000000` |
| warning only | `C0392B` |
| bullet colour (layouts) | `0082FF` |

## Fonts
- All runs: latin = ea = cs = **맑은 고딕** (guide also has some NanumGothic in tables — converter standardises to 맑은 고딕).
- Sizes (pt): title 28 bold · section heading 20 bold navy · body 15–16 · sub-bullet 14–15 · card title 17 bold navy ·
  card number 24 bold `2E5A9C` · card body 13 · table 14–16 (dense 12–10.5) · footnote 12–12.5 grey.
- Line spacing in text boxes: 125%. Heading bullets: marL 360000 / indent −360000; sub-bullets: marL 640000 / indent −228600, bullet •.

## Tables (guide slides 3, 6, 10, 14, 17, 18, 21, 29)
- Table style id `{2D5ABB26-0587-4C30-8999-92F81FD0307C}` ("No Style, No Grid"), `firstRow="1"`, **no fills at all**.
- Borders per cell: left/right 1pt `000000` on every column; top of row 0 and bottom of row 0 (header underline) 1pt black;
  rules between body rows 0.5pt `BFBFBF`; bottom of last row 1pt black.
- Cell margins 137160 (L/R) × 73152 (T/B) (dense: 91440 × 36576), anchor centre.
- Header centred, not bold. Body: short text centred, long text left. Bold only where meaning needs it
  (e.g. first "#" column bold navy).
- Width: ≈11521440 (full content width) at x≈335279; narrow tables (half slide, next to a picture) at x=6355080 width 5486400.
- Row heights 457200 (0.5in) typical; 621792 for 7-row skill tables.

## Cards, flows, callouts
- Card: `roundRect` adj 6000, fill `F4F6F9`, no line, no shadow (`effectLst` empty), insets 137160/73152.
- 5-step flow (slide 8): cards 1965960×1737360 at y=914400, x = 320040 + n×(1965960+365760); number 24pt bold `2E5A9C`,
  name 17pt bold navy, description 13pt; arrows `rightArrow` 320040×274320 `C3CAD5` centred in the gaps.
- Callout bar under a table (slide 14): same card style, full content width, 15pt bold `1A1A1A`, height ≈617839.
- Footnote / source under a table: textbox, 12pt `595F6B`.
- Pictures: scaled to fit, centred; annotation arrows/boxes drawn on top in `C0392B`.

## Conversion defaults (restyle.py)
- Content area (EMU): L 320040, R 11871960, T 822960, B 6217920. Content is uniformly scaled (≤1.0 for 16:9 sources, ≤1.2 for
  other sizes) so its bounding box fits, centred horizontally, top-aligned.
- Dark/saturated fill → card if area > 2.2 % of the slide, else navy/blue chip with white text.
