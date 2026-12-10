# Table ops

> Edit an existing table element: cell text, merges, row/column structure, row heights, column widths, cell anchors, style presets and borders.

All ops take `target:{slide, el}` where `el` is the table's id (type `table` in
the outline). `row` and `col` are 0-based. Chart edits (`setChart`) live in the
`edit_chart` tool.

### setTableCell

`{row,col,paragraphs}`

Replaces one cell's text. Runs you do not restyle inherit the cell's current
formatting, so plain `{text}` runs keep size, color and bold.

| Field      | Type                                                                                            | Notes                   |
| ---------- | ----------------------------------------------------------------------------------------------- | ----------------------- |
| row, col   | integer                                                                                         | 0-based                 |
| paragraphs | array of `{runs:[{text, bold?, italic?, fontSize?, color?}], align?, bullet?, lineSpacingPct?}` | Same shape as `setText` |

```json
{
  "op": "setTableCell",
  "target": { "slide": 0, "el": "e_TABLE" },
  "row": 0,
  "col": 0,
  "paragraphs": [{ "runs": [{ "text": "Metric", "bold": true }], "align": "center" }]
}
```

Common mistakes

- Passing the cell text as a string: it must be a paragraph array.
- Row or column outside the grid: the op reports the failing (row, col).

### tableMerge

`{kind:"merge-right"|"merge-down"|"merge-range"|"split",row,col,row2?,col2?,cols?,rows?,cells?}`

Merges the cell at (row, col) with its right or lower neighbor, merges the
rectangle from (row, col) to (row2, col2) into its top-left cell
(`merge-range`), or splits a merged cell back into its grid cells. `split`
with `cols` and/or `rows` divides any cell into that many columns and rows
(the table keeps its size, the text stays in the first piece); `cells` splits
several cells at once.

```json
{
  "op": "tableMerge",
  "target": { "slide": 0, "el": "e_TABLE" },
  "kind": "merge-right",
  "row": 0,
  "col": 0
}
```

Common mistakes

- Merging across an existing merge boundary: the op refuses; split first.

### tableStructure

`{kind:"insert-row"|"delete-row"|"insert-col"|"delete-col",index,before?,count?}`

Inserts or deletes a row or column. Insert goes after `index` unless
`before:true`. `count` (default 1) is how many: a delete takes that many rows
or columns from `index` on, an insert adds that many beside it.

Merged cells are kept, as in PowerPoint. A row or column inserted inside a
merged cell becomes part of it (the cell grows); one inserted at its edge is
made of plain cells.
Deleting a row or column a merged cell covers shrinks the cell; when that row
or column holds the cell's text, the text and formatting move to what is left
of the cell.

```json
{
  "op": "tableStructure",
  "target": { "slide": 0, "el": "e_TABLE" },
  "kind": "insert-row",
  "index": 1
}
```

```json
{
  "op": "tableStructure",
  "target": { "slide": 0, "el": "e_TABLE" },
  "kind": "delete-col",
  "index": 0
}
```

Common mistakes

- Splitting merges before inserting or deleting: not needed, and it loses the merge.
- Deleting every row or column, or past the last one: the op refuses.

### setTableRowHeight

`{row,hEmu}`

Sets one row's height in EMU (the table frame grows or shrinks accordingly).

```json
{ "op": "setTableRowHeight", "target": { "slide": 0, "el": "e_TABLE" }, "row": 0, "hEmu": 457200 }
```

### setTableCellAnchor

`{row,col,anchor:"top"|"middle"|"bottom",centered?:boolean}`

Vertical alignment of the text inside one cell. `centered:true` also centres the
text block across the cell (Top Centered, Middle Centered, Bottom Centered);
`false` takes that away.

```json
{
  "op": "setTableCellAnchor",
  "target": { "slide": 0, "el": "e_TABLE" },
  "row": 0,
  "col": 1,
  "anchor": "middle"
}
```

### setTableCellTextDirection

`{cells:[{row,col}],vert:"horz"|"vert"|"vert270"|"wordArtVert"|"eaVert"}`

Text direction of every cell listed: `vert` turns the text 90° clockwise,
`vert270` 270°, `wordArtVert` stacks the letters, `horz` is the default.

```json
{
  "op": "setTableCellTextDirection",
  "target": { "slide": 0, "el": "e_TABLE" },
  "cells": [{ "row": 0, "col": 0 }],
  "vert": "vert270"
}
```

### setTableCellMargins

`{cells:[{row,col}],margins:{l?,r?,t?,b?}|null}`

Space between the cell border and its text, in EMU, on every cell listed.
A side you leave out keeps what each cell has.
`null` puts the default back (0.1 in left and right, 0.05 in top and bottom).

```json
{
  "op": "setTableCellMargins",
  "target": { "slide": 0, "el": "e_TABLE" },
  "cells": [
    { "row": 0, "col": 0 },
    { "row": 0, "col": 1 }
  ],
  "margins": { "l": 45720, "r": 45720, "t": 45720, "b": 45720 }
}
```

### setTableColWidth

`{col,wEmu}`

Sets one column's width in EMU.

```json
{ "op": "setTableColWidth", "target": { "slide": 0, "el": "e_TABLE" }, "col": 0, "wEmu": 2743200 }
```

### setTableStyle

`{styleName} | {styleId?,firstRow?,lastRow?,firstCol?,lastCol?,bandRow?,bandCol?,keepFormatting?,shadingColor?,borderColor?,borderWidthPt?,borderPreset?}`

Restyles the whole table: apply one fixed-color preset by `styleName`, pick one
of PowerPoint's 74 built-in styles by `styleId` (gallery name such as
`"Medium Style 2 - Accent 1"` or its GUID; they follow the deck's theme
colors), or change individual region flags, cell shading and border lines. A
preset wins over the other fields; a preset or `styleId` clears direct cell
fills and borders like PowerPoint's style gallery (`keepFormatting: true`
keeps them). `slides read` shows a table's current `style`.

| Field                               | Type                  | Notes                                                                                                                                                                                                                                          |
| ----------------------------------- | --------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| styleName                           | string                | `none`, `lightGrid`, `zebraBlue`, `zebraGray`, `headerDarkBlue`, `headerOrange`, `noBorder`, `fullBorder`                                                                                                                                      |
| styleId                             | string                | Built-in gallery name or `{GUID}`: `No Style, No Grid`, `No Style, Table Grid`, `Themed Style 1/2 - Accent N`, `Light Style 1/2/3 [- Accent N]`, `Medium Style 1/2/3/4 [- Accent N]`, `Dark Style 1 [- Accent N]`, `Dark Style 2 [- Accent N]` |
| firstRow                            | boolean               | Header-row emphasis                                                                                                                                                                                                                            |
| lastRow, firstCol, lastCol, bandCol | boolean               | Total row, first/last column emphasis, banded columns                                                                                                                                                                                          |
| bandRow                             | boolean               | Banded rows                                                                                                                                                                                                                                    |
| keepFormatting                      | boolean               | With `styleId`: keep direct cell fills/borders instead of clearing them                                                                                                                                                                        |
| shadingColor                        | `#RRGGBB` or `"none"` | Cell fill for every cell                                                                                                                                                                                                                       |
| borderColor                         | `#RRGGBB`             | Border line color                                                                                                                                                                                                                              |
| borderWidthPt                       | number (pt)           | Border line width; 0 < pt <= 1584                                                                                                                                                                                                              |
| borderPreset                        | `"all"` or `"none"`   | Draw all border lines, or clear them                                                                                                                                                                                                           |

```json
{ "op": "setTableStyle", "target": { "slide": 0, "el": "e_TABLE" }, "styleName": "zebraBlue" }
```

```json
{
  "op": "setTableStyle",
  "target": { "slide": 0, "el": "e_TABLE" },
  "styleId": "Medium Style 2 - Accent 1",
  "firstRow": true,
  "bandRow": true
}
```

```json
{
  "op": "setTableStyle",
  "target": { "slide": 0, "el": "e_TABLE" },
  "firstRow": true,
  "borderPreset": "all",
  "borderColor": "#BFBFBF",
  "borderWidthPt": 1
}
```

Common mistakes

- Passing a color name (`"blue"`): colors are `#RRGGBB`.
- Mixing `styleName` with the other fields: the preset is applied and the rest is ignored.
- A built-in name in `styleName`: gallery names and GUIDs go in `styleId`.
- Restyling one cell's text: that is `setTableCell` with styled runs, not this op.

### setChart (not-ai-callable)

`{patch:ChartEdit} — use the edit_chart tool instead (a chart in a group: add group:"<top-level group id>")`

Changes a chart's type, data, colors or elements. The `edit_chart` tool exposes
this with a validated schema. With `group`, `target.el` is a chart member of
that group, at any depth; it is edited where it is and stays in the group.
