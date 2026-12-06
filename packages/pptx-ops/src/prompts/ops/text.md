# Text ops

> Replace or restyle the text of a text box, shape or table: whole-body rewrite (setText), run-level font patch (setFont), paragraph format patch (setParagraphFormat), typeset math (insertEquation).

All three take `target:{slide, el}`. `el` is an element id from the outline or
`read_slide` (`e_*` ids are durable). For a direct child of a group put the
child id in `target.el` and add `group:"<group id>"`.

Font sizes are points. Colors are `"#RRGGBB"`.

### setText

`{paragraphs:[{runs:[{text,bold?,italic?,fontSize?,color?}],align?}]} (group children: add group:"<group id>")`

Replaces the element's entire text with the given paragraphs. Runs you do not
restyle inherit the formatting of the run they replace (position-wise), so a
plain `{text}` run keeps the original size, color and font. A shape that has
never had text gets a text body created (autoshapes default to centered text).

| Field                                                    | Type                                                                                          | Notes                                                                                                                                                                                                                  |
| -------------------------------------------------------- | --------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| paragraphs                                               | array                                                                                         | Required, one object per paragraph; an empty array clears the text                                                                                                                                                     |
| paragraphs[].runs                                        | array of `{text, bold?, italic?, underline?, strike?, fontSize?, fontFamily?, color?, link?}` | `fontSize` in pt; `link` is `{kind:"url",url}`, `{kind:"slide",slideIndex}`, `{kind:"action",action}` (`nextslide` / `previousslide` / `firstslide` / `lastslide` / `lastslideviewed` / `endshow`) or `null` to remove |
| paragraphs[].align                                       | `"left"` / `"center"` / `"right"` / `"justify"`                                               | Optional                                                                                                                                                                                                               |
| paragraphs[].level                                       | 0..8                                                                                          | Indent level for multi-level lists                                                                                                                                                                                     |
| paragraphs[].bullet                                      | `"char"` / `"number"` / `"none"`                                                              | Optional; `bulletChar` sets a custom glyph                                                                                                                                                                             |
| paragraphs[].lineSpacingPct, spaceBeforePt, spaceAfterPt | number                                                                                        | Optional paragraph spacing                                                                                                                                                                                             |
| paragraphs[].rtl                                         | boolean                                                                                       | Optional base direction                                                                                                                                                                                                |
| group                                                    | string                                                                                        | Only for a direct child of a group: the group id                                                                                                                                                                       |

```json
{
  "op": "setText",
  "target": { "slide": 0, "el": "e_TEXT" },
  "paragraphs": [
    { "runs": [{ "text": "Quarterly Review", "bold": true, "fontSize": 36 }], "align": "left" },
    { "runs": [{ "text": "Q3 highlights and outlook" }] }
  ]
}
```

```json
{
  "op": "setText",
  "target": { "slide": 0, "el": "e_CHILD" },
  "group": "e_GROUP",
  "paragraphs": [{ "runs": [{ "text": "Step 1" }] }]
}
```

Common mistakes

- Passing only the changed paragraph: the array replaces the whole body, so send every paragraph that should remain.
- Targeting a picture, chart or connector: only text boxes, shapes and table cells (`setTableCell`) hold text.
- Writing text into a group child without `group`: the child id alone does not resolve on the slide.

Related: `setFont` (restyle without changing the words), `setTableCell` (table cells), `findReplace` (deck-wide substitutions).

### setFont

`{font:{fontFamily?,fontSizePt?,fontSizeStep?,bold?,italic?,underline?,strike?,color?,colorScheme?}} — merges onto every run of the element`

Applies the given properties to every run of the element (or every cell of a
table) and leaves everything else untouched. Use it for "make the title blue
and bold" style requests; use `setText` when the words change.

| Field                                | Type                         | Notes                                                                                                                                                                                                                                                 |
| ------------------------------------ | ---------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| font.fontFamily                      | string                       | Omit to keep the theme font (recommended)                                                                                                                                                                                                             |
| font.fontSizePt                      | number > 0                   | Points                                                                                                                                                                                                                                                |
| font.fontSizeStep                    | {dir, mode}                  | Relative per run: 'ladder' rung or 'point' ±1                                                                                                                                                                                                         |
| font.bold, italic, underline, strike | boolean                      | Only the keys you pass change                                                                                                                                                                                                                         |
| font.color                           | `"#RRGGBB"`                  | Explicit color; clears theme-color inheritance; with `colorScheme`, the resolved shade only                                                                                                                                                           |
| font.colorScheme                     | `{scheme, lumMod?, lumOff?}` | Links the color to a theme slot (`bg1`, `tx1`, `bg2`, `tx2`, `accent1` .. `accent6`, `lumMod`/`lumOff` 0..100000); needs `font.color`, the resolved shade (no alpha, `#` optional), beside it; a diagram is drawn with `font.color` and keeps no link |
| font.shadow, glow, reflection        | object or `null`             | Text effects, shaped as in `setEffects`; `null` removes one                                                                                                                                                                                           |
| font.lang, font.noProof              | string, boolean              | Proofing language tag (`"en-US"`); `noProof` skips spelling                                                                                                                                                                                           |
| group                                | string                       | For a member of a group, at any depth: the top-level group id                                                                                                                                                                                         |

```json
{
  "op": "setFont",
  "target": { "slide": 0, "el": "e_TEXT" },
  "font": { "color": "#1A73E8", "bold": true }
}
```

```json
{ "op": "setFont", "target": { "slide": 0, "el": "e_TABLE" }, "font": { "fontSizePt": 12 } }
```

Common mistakes

- Color names such as `"blue"`: only hex `"#RRGGBB"` is accepted.
- `fontSizePt` of 0 or negative: must be a positive number of points.
- Expecting a partial-run change: the patch is element-wide; for one word use `setText` with per-run styling.

### setParagraphFormat

`{format:{align?,bullet?,lineSpacingPct?,spaceBeforePt?,spaceAfterPt?}}`

Paragraph-level formatting for every paragraph of the element: alignment,
bullets, spacing, direction, indent level.

| Field                                     | Type                                            | Notes                                        |
| ----------------------------------------- | ----------------------------------------------- | -------------------------------------------- |
| format.align                              | `"left"` / `"center"` / `"right"` / `"justify"` |                                              |
| format.bullet                             | `"char"` / `"number"` / `"none"`                | `"char"` uses `bulletChar` or a round bullet |
| format.bulletChar                         | string                                          | Custom glyph, with `bullet:"char"`           |
| format.bulletSizePct                      | number >= 0                                     | Percent of text size (100 = same)            |
| format.bulletColor                        | `"#RRGGBB"`                                     |                                              |
| format.bulletHangEmu                      | number >= 0                                     | Hanging indent in EMU                        |
| format.lineSpacingPct                     | number >= 0                                     | 100 = single spacing                         |
| format.spaceBeforePt, format.spaceAfterPt | number >= 0                                     | Points                                       |
| format.rtl                                | boolean                                         | Base direction                               |
| format.indentDelta                        | 1 or -1                                         | Shift the list level (clamped 0..8)          |
| group                                     | string                                          | For a member of a group, at any depth        |

```json
{
  "op": "setParagraphFormat",
  "target": { "slide": 0, "el": "e_TEXT" },
  "format": { "bullet": "char", "lineSpacingPct": 120, "spaceAfterPt": 6 }
}
```

Common mistakes

- Negative spacing values: all `...Pct` / `...Pt` / `...Emu` fields must be >= 0.
- Using `setParagraphFormat` to change font size: that is a run property, use `setFont`.

### insertEquation

`{latex,position?} — target:{slide, el}; or {latex,box:{x,y,cx,cy}} to create a text box for it`

Adds a typeset equation (PowerPoint's own math format) as a centered paragraph
at the `position` (`"end"`, default, or `"start"`) of a text or shape element,
or in a new text box at `box` (EMU, unit suffixes allowed; the box PowerPoint
makes for an equation: no wrap, no insets, sized to its content). PowerPoint
2010+ and GenOffice draw the formula; older readers show its one-line reading
(`E=mc^2`). LaTeX subset: `\frac`, `\sqrt[n]`, `^`, `_`,
`\sum`/`\int`/`\prod` with limits, `\left(` `\right)`, matrices, Greek
letters, accents, `\text{}`.

```json
{
  "op": "insertEquation",
  "target": { "slide": 0, "el": "e_TEXT" },
  "latex": "E = mc^2"
}
```

```json
{
  "op": "insertEquation",
  "target": { "slide": 0 },
  "box": { "x": 914400, "y": 2743200, "cx": 4572000, "cy": 914400 },
  "latex": "\\frac{a}{b} + \\sqrt{x^2 + y^2}"
}
```
