# Ribbon spec (shared by every editor)

The rules every app's ribbon follows so a user moving between Docs, Sheets,
Slides, PDF, Markdown and HTML meets one ribbon. They were set when
Docs' ribbon was laid out and live here so each later category PR uses the same
icons, numbers and tokens instead of a copy. Keep the
position, grouping, wording and shortcuts users know from desktop office
suites; every icon is drawn for this suite or comes from the MIT Fluent set, and
sizes and colours come from this file.

## Shared pieces (packages/ui)

| What                        | Where                                                                                | Use                                                                                                                                                                                                                                                                                                                                                                               |
| --------------------------- | ------------------------------------------------------------------------------------ | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Fluent glyph component      | `src/fluent-icon.tsx` (`@genoffice/ui/fluent-icon`)                                  | `FluentIcon` with the app's table; picks the nearest artboard (prefers the larger), `accent` paints the colour layer under the outline                                                                                                                                                                                                                                            |
| Fluent table generator      | `scripts/build-fluent-icons.mjs`                                                     | `node packages/ui/scripts/build-fluent-icons.mjs apps/<app>/scripts/fluent-icons.mjs`; output starts with `// GENERATED` and is written as Prettier formats it; never edit it                                                                                                                                                                                                     |
| Fluent meaning dictionary   | `scripts/fluent-dictionary.mjs`                                                      | one Fluent icon per meaning for the whole suite; an app map is `pick([...keys])`                                                                                                                                                                                                                                                                                                  |
| Hand-drawn glyph format     | `src/word-glyph.tsx` (`Glyph`, `WordGlyph`)                                          | 16- or 32-unit box, 1px line, `badge` + `knock`                                                                                                                                                                                                                                                                                                                                   |
| Docs' hand-drawn glyphs     | `src/office-glyphs/` (`@genoffice/ui/office-glyphs`)                                 | the suite's one table of them (`OFFICE_GLYPHS`, `OfficeGlyph`): Docs' drawings under Docs' keys, in `index` / `design` / `layout` / `review` as in `apps/docs/.../word-icons*.tsx` and held identical to them by `tests/office-glyphs.test.ts`; `suite.tsx` holds what the suite draws that Docs has no command for (Duplicate). Take a glyph from here, do not redraw or copy it |
| The same table, second name | `src/shared-glyphs.tsx` (`@genoffice/ui/shared-glyphs`)                              | `SHARED_GLYPHS` is `OFFICE_GLYPHS`; also `SMALL_GLYPHS` (letterforms), `SharedGlyph` and the ribbon's ⌄                                                                                                                                                                                                                                                                           |
| Chrome glyphs               | `src/chrome-icons.tsx` (`@genoffice/ui/chrome-icons`)                                | Save / Undo / Redo, a pane's Close, a menu's check: Docs' current drawings, one copy for every app (redraw them here, once)                                                                                                                                                                                                                                                       |
| Glyph colour classes        | `src/word-glyph.css` (`@genoffice/ui/word-glyph.css`)                                | `.wd-f-*` fills / `.wd-s-*` strokes, import after `tokens.css`                                                                                                                                                                                                                                                                                                                    |
| Glyph colour tokens         | `src/tokens.css` (`--wd-ico-*`, 16 tokens, all three blocks)                         | the only colours a ribbon glyph may use                                                                                                                                                                                                                                                                                                                                           |
| Band tokens                 | `src/tokens.css` (`--ribbon-band-*`, `--status-*`, `--zoom-*`, `--ribbon-caret-ink`) | Docs' band, rule, caret, status-view and zoom colours under suite names, for apps that have no `--docs-*` of their own                                                                                                                                                                                                                                                            |
| Numbers                     | `src/ribbon-metrics.ts` (`@genoffice/ui/ribbon-metrics`)                             | sizes below; CSS mirrors them by value                                                                                                                                                                                                                                                                                                                                            |
| Cross-app check             | `scripts/ribbon-metrics-probe.mjs`                                                   | read-only; table + same-size screenshots of every app against Docs                                                                                                                                                                                                                                                                                                                |

An app draws only the glyphs no other app has (Sheets: `sheet-glyphs-*.tsx`, PDF: `pdf-glyphs.tsx`,
Whiteboard: `board-glyphs.tsx`...) and keeps its own Fluent map (`apps/<app>/scripts/fluent-icons.mjs`).
Give an app's own drawing a name the table does not have; where one already clashes (Sheets'
`sort` is Excel's Sort button, the table's is Docs' paragraph sort) the app's lookup takes its own first. Docs still draws from its own `word-icons*.tsx`, which the table mirrors, until its next ribbon
change moves it over.

## Icons

- **Docs' glyph first, then Fluent.** A command Docs already has takes the
  glyph Docs draws for it today: most of Docs' ribbon is its own line art
  (shared as `@genoffice/ui/office-glyphs`), only cut, copy, find, replace,
  select all, the two text directions and the status-bar views and
  zoom are Fluent. A command Docs does not have uses a Fluent UI System Icon
  when its meaning matches (MIT, `@fluentui/svg-icons`, plain `<path>`
  outlines, every artboard kept). Add the meaning to `fluent-dictionary.mjs`
  once; never give the same meaning a different icon in another app, and do
  not take a dictionary name for a command Docs draws with its line art.
- **Otherwise hand-drawn** as a `Glyph`: 16-unit box drawn at 16px or 32-unit
  box at 32px, one 1px round-capped line in `currentColor`.
- **Paper** (sheets, bubbles, windows, frames) fills with `.wd-f-paper`
  (`#fafafa` light, a step brighter than the `#f5f5f5` band), never plain white
  and never left transparent.
- **Badges** (+, ✓, arrow, lock) sit over the main shape's corner at full
  size; `knock` cuts the clearance out of the body so the badge never touches
  a line. Do not shrink the main shape, and do not paint a white shape over a
  line to fake the gap (it shows on the dark band).
- **Colour** comes only from `--wd-ico-*`. The brand colour shows only on the
  selected tab's underline.
- **Blue**: a blue block (`.wd-f-blue`) is the pale
  `#83beec` (dark `#5a91bf`), with no outline of another colour; a line
  (`.wd-s-blue`) is `#3b9adc`. A mark too small to read in the pale fill (a bullet,
  a node, a pencil's lead) is `.wd-f-blue-mark`, the line's blue. A picture's sky
  is paper.
- **Orange, yellow and red** sit beside it. An outlined orange block
  (`.wd-f-orange`) and a manila surface (`.wd-f-tan`) share the pale `#f8db8f`
  (dark `#b8955a`); a bare band (`.wd-f-orange-band`: a header, a page border) is
  `#f5c678`; a sun, a swatch and a lock's outline (`.wd-f-orange-mark`) keep
  `#f2a33a`, so a lock still tells its outline from its body. A red line or small
  mark (`.wd-s-red`, `.wd-f-red`) is `#ed3d3b` (dark `#de6f6c`), a red block
  (`.wd-f-red-fill`) `#ff9198` (dark `#be7575`). These are icon colours only: the
  UI's `--danger` is its own token.
- **Ink**: glyphs draw in near-black `var(--text)`; paragraph-type line glyphs
  may use the lighter `--docs-pg-icon`-style grey so their blue marks carry
  the shape.
- **Same level, same ink size**: buttons in one row measure the same ink box
  (check with the probe's glyph widths and a 4x crop).
- Every glyph is original line art. Never trace, copy or extract another product's artwork.

## Sizes (`ribbon-metrics.ts`)

| Item                           | Value                                                                                                       | Constant                                                           |
| ------------------------------ | ----------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------ |
| Band                           | 80px fixed (`height`, never `min-height`)                                                                   | `RIBBON_BAND`                                                      |
| Compact band                   | 45px, one row, no captions                                                                                  | `RIBBON_BAND_COMPACT`                                              |
| Large glyph                    | 32px                                                                                                        | `FL_BIG`                                                           |
| Font / Paragraph row glyph     | Fluent 20px artboard (~15px ink)                                                                            | `FL_SMALL`                                                         |
| Hand-drawn glyph on that row   | 16 units drawn at 18px (`stroke-width: 0.89`)                                                               | `GLYPH_ROW`                                                        |
| Stack glyph (Cut / Copy, Find) | 16px                                                                                                        | `FL_STACK`                                                         |
| Large button plate             | 32px tall, radius 5px                                                                                       | `BIG_PLATE`, `PLATE_RADIUS`                                        |
| Large caption                  | 12px on a 13px line, two lines reserved; first lines share a baseline; never narrower than its longest word | `CAPTION_FONT`, `BIG_CAPTION_LINE`                                 |
| Small plate                    | min 24 x 22 (Word ~26 x 22)                                                                                 | `SMALL_PLATE_MIN_WIDTH`, `SMALL_PLATE_HEIGHT`                      |
| Two-row block                  | 22px rows, 9px apart (~31px centre to centre)                                                               | `SMALL_ROW_GAP`                                                    |
| Font name / size field         | 84px / 36px                                                                                                 | `FONT_NAME_FIELD`, `FONT_SIZE_FIELD`                               |
| ⌄                              | 6 x 4px, ~1.5px line, `--docs-caret-ink`-style darker ink                                                   | `CARET_WIDTH`, `CARET_HEIGHT`                                      |
| Ruler bar                      | 22px at every zoom (15 band + 1 rule + 6 strip)                                                             | `RULER_BAR_UNIT`                                                   |
| Style card / frame / gap       | 80 / 44 / 4px, 3 cards inline                                                                               | `STYLE_CARD`, `STYLE_FRAME`, `STRIP_GAP`, `MIN_CARDS`, `MAX_CARDS` |
| Status bar                     | 28px box (27 + 1px rule), 12px text                                                                         | `STATUS_BAR`, `STATUS_FONT`                                        |

## Chrome and tokens

- One flat near-white band from title bar through ribbon to status bar
  (Docs' `--ribbon-frame-bg: #f5f5f5`, rule under the ribbon `#cccccc`, status
  rule `#c1c1c1`, canvas `#ececec`), with the ribbon on two raised white cards as
  in current Office (`ribbon-cards.css`): Genspark alone on the first, on every
  tab, the tab's groups on the second. 12px corners, a soft shadow and no
  outline (`--ribbon-card-shadow`), 6px of air under the tab row.
- The Genspark mark is 28px, centred on its caption (20px on the compact band).
- Dividers between groups and inside them share one colour, `--toolbar-divider`.
- Hover / pressed plates: `--toolbar-hover` / `--toolbar-pressed`; a
  toggled-on control is the grey pressed plate and keeps its own glyph colours.
- No raw colour in a rule (CLAUDE.md; `npm run check:theme-colors`). A new
  token goes into all three blocks of `tokens.css`.
- Document data (page, cells, slide content, chart palettes, highlight maps,
  WordArt presets) never reads chrome tokens.

## Control shapes

- **Split button**: glyph and ⌄ one pill, caption centred under both, the ⌄
  plate as tall as the glyph plate, the pill stays lit while its menu is open.
- **Gallery**: white hairline frame, at most 3 hairline tiles, each with
  its name on a grey strip, the current one inside a pale accent ring; a ⌄ at the
  frame's end opens the full gallery (4 a row). Slides'
  theme, transition and animation galleries use the same frame.
- **Menu with fly-out**: level one is "16px glyph + name + ▶"; level two opens
  on hover or keyboard focus.
- **Checkbox**: 14px rounded box + label; the row has no pressed state.
- **Pen tray**: white strip, one 40 x 52 cell per pen, pen drawn upright in its ink.
- **Dropdowns** open below the ribbon, above the page. A container holding a
  dropdown must not use `transform` (it traps the menu under the band).

## Dark / compact / narrow

- Dark uses the shared dark chrome; only the glyph tokens carry dark values.
- Compact is its own one-row layout (no scaling down) at 45px.
- Narrow windows follow Office for Mac, measured from Word, Excel and PowerPoint
  (2000px to 700px). Galleries show fewer cards, spacing tightens, then one group
  at a time gives: secondary big buttons become small rows (name beside the
  glyph), the rows drop to icons, the group folds into one button with its name
  and ⌄. Then the band scrolls under its edge arrows.
- A big glyph never loses its caption. A check box and a lone small row never
  lose theirs either. A group with one command never folds.
- Rows stand two or three to a column with none left over: 2 and 4 in twos, 3
  and 6 in threes.
- A folded button always has a glyph: the armed tool's, else the group's first;
  a group with none passes `icon` (`ribbon-group.tsx`). Hints and status text go
  in the status bar, not on the band.

## Checking a category PR against Docs

1. `npm run build:all` (or `npx electron-vite build` in `apps/shell` and the apps compared).
2. `node packages/ui/scripts/ribbon-metrics-probe.mjs /tmp/ribbon-metrics --apps docs,<app>`.
3. Every row of `ribbon-metrics.md` matches the spec column or Docs; explain any row that does not.
4. Hover every visible button and open every dropdown at 2000 / 1360 / 1100px:
   the plate wraps its glyph, menus open below the band and above the page.
