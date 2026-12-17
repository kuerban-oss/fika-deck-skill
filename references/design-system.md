# FIKA deck design system

Where the look comes from (read these when you need the originals):

- Logo: the FIKA logo guideline (2018-05) and the logo master data, kept in the company's
  brand folder.
- Deck style: measured from the company profile deck and recent internal project decks.
  The palette and page anatomy below are measured from those files. They are a house
  convention observed in existing decks, not a written FIKA brand rule.

## What the logo guideline actually says

- 基本色は黒（K=100%）. It shows the wordmark and the symbol mark on 白背景 and 黒背景.
- Clear space: wordmark = height of the "a" on all sides; symbol = 1/4 of its height.
- Minimum size: wordmark 25 mm / 150 px wide; symbol 20 mm / 120 px wide.
- Not allowed: changing the proportions, trimming, placing material on top of the logo,
  moving its elements.
- Use the master data. Cases the guideline does not cover are to be agreed with the maker.

Nothing else is in the guideline. Do not present other logo preferences as "official".

## How this system uses the logo (our choice)

- Light slides: black symbol mark (TYPE B), top right, 0.6 in. At 0.8 in it was the heaviest
  thing on the page and competed with the title (internal feedback, 2026-12). 0.6 in is about
  115 px on a 1920 px screen; for a printed handout enlarge it to the 20 mm minimum.
- Dark slides (cover, section, closing): white **wordmark**, top right, 1.5 in wide. The user
  chose the wordmark over the white disc for dark pages (2026-12-17); the company profile cover
  does the same.
- The logo lives in the layouts. Never add a second logo on a slide, never put it on a photo.

## Colors (never invent new ones)

| Name | Hex | Theme slot | Use |
|---|---|---|---|
| INK チャコール | `1C1C1C` | dk1 | dark slide background, all body text |
| ORANGE オレンジ | `B8602A` | accent1 | emphasis only: section number, the conclusion label, the chosen option, one key number |
| NAVY ネイビー | `18213F` | dk2 / accent2 | table headers, second category, chart default |
| GREEN グリーン | `2F5240` | accent3 | third category only |
| GREY | `8C8C8C` | accent4 | source lines, captions, footer |
| SAND | `D9C3B0` | accent5 | sub-text on dark slides, table borders |
| TINT サンド | `F6EAE1` | accent6 | conclusion band, highlighted column/step |
| MIST ライトグレー | `F3F3F1` | lt2 | card and tile fills |
| PAPER | `FFFFFF` | lt1 | light slide background |

Orange is scarce: if a slide has more than three orange elements, remove some. Need more
categories: navy → green → grey, in that order.

In code use `B.C.*` (theme colors). Use `B.HEX.*` only where pptxgenjs needs hex: chart
colors, grid lines, table borders, shadows.

## Type

One face: **Meiryo** (メイリオ). Google スライド has no Meiryo and substitutes its own font.

| Element | Size |
|---|---|
| Cover / closing title | 48 bold |
| Section title | 36 bold |
| Slide title | 24 bold, ≤ 2 lines |
| Body | 16 |
| Conclusion band | 16 bold |
| Card / step heading | 18 bold |
| Text inside cards, tables, steps | 14 (12 when space is tight, never below 11) |
| Section number + name (kicker) | 12 bold, orange |
| Source line | 9, grey |
| Footer, page number | 8, grey |

If text does not fit at these sizes, cut words or split the slide — do not shrink.

**Fill the body area.** Content that hugs the top with the lower half empty looks unfinished
(internal feedback, 2026-12). When a slide has little content, make the blocks taller, raise
the type one step (16 → 18–20), or center the block vertically in `B.AREA` — do not leave it
top-aligned in a mostly empty area.

## Page anatomy (13.33 × 7.5 in, side margin 0.5)

Light slide:
- `y 0.30` kicker `01　セクション名` → `y 0.68` short orange rule (2.0 in) → `y 0.80` title
- symbol mark top right (x 12.23, y 0.3, 0.6 in) — keep titles ≤ 11.2 in wide
- optional conclusion band `y 1.60–2.32` (TINT, orange label + bold sentence)
- **body area**: `B.AREA` = x 0.5, y 1.7, w 12.33, h 4.8; with a conclusion band `B.AREA_LEAD`
  = y 2.6, h 3.9. Everything the user wants arranged goes here.
- `y 6.68` source line · `y 7.08` footer `Fika | Confidential` left, page number right

Dark slides (cover / section / closing): INK background, white wordmark top right, text block
left-aligned at x 0.8.

## Layouts and helpers (`scripts/brand.js`)

| Layout | Helper | Use |
|---|---|---|
| 01_表紙 | `cover(p, {kicker, title, subtitle, meta})` | first slide |
| 02_セクション扉 | `section(p, {no, title, lead})` | dividers in long decks |
| 03_タイトルのみ | `slide(p, {no, section, title, source})` | free body — the default |
| 05_結論＋自由配置 | `slide(p, {…, lead: {label, text}})` | free body under a conclusion band |
| 04_結論＋本文 | `bullets(p, {…, lead, items})` | bulleted reasoning |
| 06_2カラム | `twoCol(p, {…, left, right})` | two parallel lists |
| 07_写真＋本文 | `photo(p, {…, image, heading, items})` | one large photo + what to see |
| 08_締め | `closing(p, {title, lead, meta})` | last slide |

Free-body building blocks: `text(s, str, opts)`, `box(s, x, y, w, h, color)`.

Reference patterns (optional): `cards`, `table`, `stats`, `steps`, `chartOpts`. They exist so
that a card or a table looks the same in every deck **when one is used** — whether to use one,
and how many items it has, is decided by the content and the user's instructions.

## Hard rules

- Style is fixed, layout is free: never change colors, font, logo or frame positions for one
  deck; never refuse a layout the user asked for because no helper matches it.
- No shadows, gradients, 3D, clip-art or rounded corners. Flat rectangles and thin lines.
- No text on top of photos. Photos sit in rectangles; missing photos stay as the grey
  placeholder — never add stock images the user did not supply.
- Numbers and dates are content: never invent them; mark unknowns 〈要確認〉 and name the
  source (document, date) on the slide.
- Charts are native (`addChart` + `chartOpts`), one per slide, labels 10–11pt.
- Always save with `B.save()`.
