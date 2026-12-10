# Insert ops

> Create new elements on a slide: text boxes, preset shapes and lines (addElement), connectors glued to shapes, tables, native charts, SmartArt-style diagrams.

Insert ops take `target:{slide}` (no `el`) and an `offset:{x,y,cx,cy}` frame
in document-space EMU. They report the new element id in `created`; later ops
in the same transaction cannot reference it yet, so insert first and style in
the next call, or pass the style inline where the op supports it.

### addElement

`{kind:"textbox"|<preset geometry>,offset:{x,y,cx,cy},paragraphs?,fill?,stroke?,adjustments?:{<gd name>:val},bodyPr?:{autoFit?:"shrink"|"resize"}}`

Adds a text box, a preset-geometry shape, or a line/connector.

| Field       | Type                                                                                           | Notes                                                                                                                                                                                                                                              |
| ----------- | ---------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| kind        | string                                                                                         | `"textbox"`; a preset geometry (`rect`, `roundRect`, `ellipse`, `triangle`, `diamond`, `rightArrow`, `chevron`, `star5`, `hexagon`, `wedgeRoundRectCallout`, ...); or a line kind `line`, `lineArrow`, `lineArrowDouble`, `lineBent`, `lineCurved` |
| offset      | `{x, y, cx, cy}` EMU                                                                           | Required                                                                                                                                                                                                                                           |
| paragraphs  | array of `{runs:[{text, bold?, italic?, underline?, fontSize?, fontFamily?, color?}], align?}` | Optional text; `fontSize` in pt                                                                                                                                                                                                                    |
| fill        | `"#RRGGBB"` or `"#RRGGBBAA"`                                                                   | Solid fill; text boxes have none by default                                                                                                                                                                                                        |
| stroke      | `{color, widthEmu}`                                                                            | Outline; lines default to a 1 pt black stroke                                                                                                                                                                                                      |
| adjustments | `{<gdName>: number}`                                                                           | Preset adjust values, e.g. `{"adj": 25000}` for a roundRect radius                                                                                                                                                                                 |
| bodyPr      | `{autoFit?, wrap?, anchor?, insetsEmu?}`                                                       | `autoFit` `"shrink"` or `"resize"`; `wrap` `"square"`/`"none"`; `anchor` `"t"`/`"ctr"`/`"b"`                                                                                                                                                       |

```json
{
  "op": "addElement",
  "target": { "slide": 1 },
  "kind": "textbox",
  "offset": { "x": 914400, "y": 685800, "cx": 7315200, "cy": 914400 },
  "paragraphs": [
    { "runs": [{ "text": "Key Takeaways", "bold": true, "fontSize": 32 }], "align": "left" }
  ],
  "bodyPr": { "autoFit": "shrink" }
}
```

```json
{
  "op": "addElement",
  "target": { "slide": 1 },
  "kind": "roundRect",
  "offset": { "x": 914400, "y": 2286000, "cx": 3200400, "cy": 1600200 },
  "fill": "#E8F0FE",
  "stroke": { "color": "#1A73E8", "widthEmu": 12700 },
  "adjustments": { "adj": 16667 },
  "paragraphs": [
    { "runs": [{ "text": "Card title", "bold": true, "color": "#1A73E8" }], "align": "center" }
  ]
}
```

```json
{
  "op": "addElement",
  "target": { "slide": 1 },
  "kind": "lineArrow",
  "offset": { "x": 4572000, "y": 3048000, "cx": 1828800, "cy": 0 }
}
```

Common mistakes

- Building whole pages element by element on an empty deck: use `generate_deck`; `addElement` is for adding to an already designed page.
- Pixel frames: convert with the px-to-EMU factor from `read_slide`.
- `autoFit` values other than `"shrink"`/`"resize"`.

### addConnector

`{from,to,kind?:"straight"|"elbow"|"curved",fromSide?,toSide?,arrow?:"none"|"end"|"both",line?:{color?,widthPt?,dash?}}`

Draws a connector glued to two shapes (`a:stCxn`/`a:endCxn`), so PowerPoint
and later `setTransform` moves keep it attached. When `fromSide`/`toSide`
(`top`/`left`/`bottom`/`right`) are omitted, the pair of edge midpoints that
are closest to each other is chosen. The frame is derived from the two
connection points; the new element id is in `created`.

| Field            | Type                                    | Notes                                                                        |
| ---------------- | --------------------------------------- | ---------------------------------------------------------------------------- |
| from, to         | element ids                             | Two different top-level elements on `target.slide`                           |
| kind             | `straight` (default), `elbow`, `curved` |                                                                              |
| fromSide, toSide | side name                               | Pin one or both ends; omitted sides are chosen automatically                 |
| arrow            | `none`, `end` (default), `both`         | Arrowhead at the `to` end, both ends, or none                                |
| line             | `{color?, widthPt?, dash?}`             | Defaults 1 pt black solid; `dash` is an OOXML preset (`dash`, `sysDot`, ...) |

```json
{
  "op": "addConnector",
  "target": { "slide": 0 },
  "from": "e_SHAPE",
  "to": "e_PICTURE",
  "kind": "elbow",
  "line": { "color": "#1A73E8", "widthPt": 1.5 }
}
```

Common mistakes

- Drawing a free line with `addElement` and hoping it follows the shapes: only `addConnector` (or `setConnectorEndpoints` with `start`/`end`) attaches.
- Using it between a group child and a shape: connect to the group (top-level ids only).

### addPicture (not-ai-callable)

`{bytes:base64|dataURL,ext?,offset} — use insert_web_image instead`

Embeds image bytes as a new picture. The model inserts images through
`insert_web_image` (URL) so the main process downloads and center-crops them.

### replacePicture (not-ai-callable)

`{bytes:base64|dataURL,ext?} — use replace_image instead`

Swaps a picture's bytes in place. The model uses `replace_image` with a URL.
`keepEffects:true` keeps the picture's image effects (the new bytes are the old
image resampled); `layerBytes`/`layerExt` also swap the picture those effects
are worked out from. `fill:true` swaps the image of a shape's picture fill
instead, leaving how it is laid in the shape as written; `background:true`
swaps the page's own background picture (no `target.el`). `tileScale:{x,y}`
multiplies a tiled fill's scale, for an image resampled to fewer pixels.
`target.part` names a layout or master in place of a slide.

### addTable

`{rows,cols,offset:{x,y,cx,cy},colWidthsEmu?,rowHeightsEmu?,cellProps?:[[{gridSpan?,rowSpan?,hMerge?,vMerge?,anchor?}]]}`

Inserts a native table with PowerPoint's default style and empty cells. Fill
cells afterwards with `setTableCell` (one op per cell, same transaction is
fine once you know the table id from the first result).

| Field         | Type                                                                | Notes                                                                    |
| ------------- | ------------------------------------------------------------------- | ------------------------------------------------------------------------ |
| rows, cols    | integer >= 1                                                        |                                                                          |
| offset        | `{x, y, cx, cy}` EMU                                                | Columns and rows split the frame equally unless widths/heights are given |
| colWidthsEmu  | number[]                                                            | Exactly `cols` positive values                                           |
| rowHeightsEmu | number[]                                                            | Exactly `rows` positive values                                           |
| cellProps     | array of rows of `{gridSpan?, rowSpan?, hMerge?, vMerge?, anchor?}` | Row-major; `anchor` `"t"`/`"ctr"`/`"b"`; use for pre-merged headers      |

```json
{
  "op": "addTable",
  "target": { "slide": 1 },
  "rows": 3,
  "cols": 3,
  "offset": { "x": 914400, "y": 1371600, "cx": 7315200, "cy": 2286000 }
}
```

```json
{
  "op": "addTable",
  "target": { "slide": 1 },
  "rows": 2,
  "cols": 2,
  "offset": { "x": 914400, "y": 1371600, "cx": 5486400, "cy": 1371600 },
  "colWidthsEmu": [1828800, 3657600],
  "cellProps": [
    [{ "gridSpan": 2 }, { "hMerge": true }],
    [{}, {}]
  ]
}
```

Common mistakes

- `colWidthsEmu` with the wrong count: it must list exactly one width per column.
- Passing cell text here: the op creates empty cells; write text with `setTableCell`.

### addChart

`{kind:"bar"|"barStacked"|"line"|"area"|"pie"|"doughnut"|"scatter"|"radar"|"comboBarLine"|…,categories:[…],series:[{name,values:[…]}],offset,title?,colorScheme?:["#RRGGBB"],holeSizePct?}`

Inserts a native, PowerPoint-editable chart. Further kinds: `barPercentStacked`,
`lineStacked`, `linePercentStacked`, `areaStacked`, `areaPercentStacked`,
`lineNoMarkers`, `lineStackedNoMarkers`, `linePercentStackedNoMarkers` (lines
without point markers; `line` and its stacked kinds mark every point),
`lineMarkers`, `lineStackedMarkers`, `linePercentStackedMarkers` (a circle on
every point, as PowerPoint writes a new one),
`scatterMarkers` (markers only; `scatter` joins them with straight lines),
`scatterSmoothMarkers`, `scatterSmooth`, `scatterStraightMarkers`,
`scatterStraight`, `comboBarLinePrimary` (the line on the columns' own axis),
`comboBarLineSecondary` (the line bare, on a secondary axis),
`comboAreaColumn` (stacked areas, the last series as columns over them),
`bubble` (series in pairs: y values, then sizes; `categories` are the x
values), `stockHLC` and `stockOHLC` (three or four series in that order),
`bubble3D` (the same, as spheres),
`pie3D`, `bar3D` (3-D clustered column), `bar3DStacked`, `bar3DPercentStacked`,
`bar3DStandard` (a row of columns per series; the three before it lie flat
with `barDir:"bar"`), `line3D`, `area3D`, `area3DStacked`,
`area3DPercentStacked`, `surface3D`, `contour`; and `waterfall`, `funnel`, `treemap`,
`sunburst`, `histogram`, `pareto`, `boxWhisker`, which only PowerPoint 2016 or
later and this app draw (other viewers leave the frame empty).

| Field       | Type                                              | Notes                                                                                                                                                                                                     |
| ----------- | ------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| kind        | see signature                                     | `comboBarLine` draws the last series as a line on a secondary axis                                                                                                                                        |
| categories  | string[]                                          | At least one; the x-axis labels                                                                                                                                                                           |
| series      | array of `{name, values:number[]}`                | At least one; each `values` length should equal `categories` length                                                                                                                                       |
| offset      | `{x, y, cx, cy}` EMU                              |                                                                                                                                                                                                           |
| title       | string                                            | Optional chart title                                                                                                                                                                                      |
| colorScheme | `"#RRGGBB"[]`                                     | Optional series colors, cycled; omit to follow the theme                                                                                                                                                  |
| holeSizePct | number                                            | Doughnut hole size (10..90)                                                                                                                                                                               |
| barDir      | `"bar"`                                           | Optional: horizontal bars instead of columns                                                                                                                                                              |
| dataSource  | `"user"` / `"document"` / `"search"` / `"sample"` | Where the numbers came from; checked by apply_ops before the batch runs (not part of the op itself). `"search"` needs a web_search in this conversation; `"sample"` figures must be disclosed to the user |

```json
{
  "op": "addChart",
  "target": { "slide": 1 },
  "kind": "bar",
  "title": "Revenue by quarter",
  "categories": ["Q1", "Q2", "Q3", "Q4"],
  "series": [{ "name": "Revenue", "values": [120, 135, 150, 170] }],
  "offset": { "x": 914400, "y": 1371600, "cx": 7315200, "cy": 3657600 },
  "dataSource": "user"
}
```

```json
{
  "op": "addChart",
  "target": { "slide": 1 },
  "kind": "doughnut",
  "holeSizePct": 55,
  "categories": ["Direct", "Partner", "Online"],
  "series": [{ "name": "Share", "values": [45, 30, 25] }],
  "offset": { "x": 2743200, "y": 1371600, "cx": 3657600, "cy": 3657600 },
  "colorScheme": ["#1A73E8", "#34A853", "#FBBC04"]
}
```

Common mistakes

- Inventing numbers: every value needs a source (user, deck, or a search in this conversation); with none, use illustrative values and say so to the user.
- `values` shorter or longer than `categories`.
- Editing an existing chart with `addChart`: use the `edit_chart` tool, which keeps position and z-order.

### addSmartArt

`{layout,items:[…],offset,real?}`

Inserts a SmartArt-style diagram built from grouped shapes. With `real: true`
it is a real diagram instead: a graphic frame with its own data, layout, style
and colour parts, which PowerPoint opens as SmartArt (Vertical Bullet List,
Basic Process, Basic Cycle, Organization Chart, Basic Matrix, Basic Venn, Basic
Pyramid). Fourteen more layouts are only ever a real diagram, with or without
`real`: `verticalBlockList`, `horizontalBulletList`, `verticalChevronList`,
`chevronList`, `continuousBlockProcess`, `pyramidList`, `basicTimeline`,
`targetList`, `basicTarget`, `hierarchyList`, `radialList`,
`verticalPictureAccentList`, `continuousPictureList`,
`bendingPictureAccentList` (PowerPoint's layouts of those names; the last four
have places for pictures, filled in the app). A real diagram is one object, not a group: its text is
changed with `editSmartArtNode`, not with the text ops. `setFill` (a solid
colour), `setStroke` (its colour) and `setFont` (bold, italic, underline,
colour, font) on it apply to all its nodes at once, or with `node: [i]` (as in
`editSmartArtNode`) to that one item. A real `matrix` draws its
first four items, a real `venn`, `targetList` and `basicTarget` their first
seven, `radialList` its first five; a real `list` shows an item's children in a block under it,
`verticalBlockList` and `verticalChevronList` in a box beside it,
`horizontalBulletList` in a box below it, `hierarchyList` in boxes of their own
under it, a real `hierarchy` as boxes joined to it, level by level. Plain
strings in a real `hierarchy` are the first over the rest.

| Field  | Type                                                                                                                   | Notes                                                                                                                                 |
| ------ | ---------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------- |
| layout | `"list"` / `"process"` / `"cycle"` / `"hierarchy"` / `"pyramid"` / `"matrix"` / `"venn"`, or one of the fourteen above |                                                                                                                                       |
| items  | array                                                                                                                  | Node texts, in order; an item may be `{text, children:[…]}` (tree levels in `hierarchy`, boxes in `hierarchyList`, bullets elsewhere) |
| offset | `{x, y, cx, cy}` EMU                                                                                                   |                                                                                                                                       |
| real   | boolean                                                                                                                | Optional; `true` writes a real diagram                                                                                                |

```json
{
  "op": "addSmartArt",
  "target": { "slide": 1 },
  "layout": "process",
  "items": ["Discover", "Design", "Deliver"],
  "offset": { "x": 914400, "y": 1828800, "cx": 7315200, "cy": 1828800 }
}
```

### convertToSmartArt

`{layout} — target.el = a text box, placeholder or shape with text`

PowerPoint's "Convert to SmartArt". The element's paragraphs become the
diagram's items (an indented paragraph nests under the one above: tree levels
in `hierarchy`, bullets inside the node elsewhere; empty paragraphs are
skipped). The diagram is a group of plain shapes that takes the element's
frame, rotation and z-order; the element is deleted and the group's id is in
the record's `created`. Run formatting is not carried over.

| Field  | Type    | Notes                                                                              |
| ------ | ------- | ---------------------------------------------------------------------------------- |
| layout | string  | Same as `addSmartArt`                                                              |
| real   | boolean | Optional, as in `addSmartArt`: a real diagram in the element's frame (not rotated) |

```json
{ "op": "convertToSmartArt", "target": { "slide": 0, "el": "e_TEXT" }, "layout": "process" }
```

### setSmartArtItems (not-ai-callable)

`{items:[…]} — target.el = a real diagram (made with real: true)`

Replaces the items of a real diagram (strings or `{text, children:[…]}`, as in
`addSmartArt`). An item keeps the point at its place among its siblings, with
its formatting; the cached drawing follows. The element keeps its id (also in
the record's `after.elementId`). A diagram PowerPoint made is taken too: in a
layout this app also has (`slides read` shows `diagram.edit: "all"`) like one
of its own; in any other layout (`diagram.edit: "text"`) only with the same
number and nesting of items, whose text is then replaced.

### editSmartArtNode

`{action,node?:[…],id?,text?,keepChildren?} — target.el = a real diagram`

One of the SmartArt Design tab's actions on one item of a real diagram: one
this app made, or one PowerPoint made in a layout this app also has (its own
layout part stays in the file). `node` is the item's place as indexes from the
top: `[1]` is the second item, `[1, 0]` the first item under it. The diagram
keeps its nodes' formatting and is drawn again; the record's `after` has its
`elementId` and `node`, the place of the item acted on (or added) afterwards.
A PowerPoint diagram in any other layout (`slides read` shows
`diagram.edit: "text"`) takes `setText` only: the text changes in the shape the
file drew for the item, which stays where and as large as it was. A line feed
in `text` is another paragraph of the same item, not another item.

| Field        | Type      | Notes                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| ------------ | --------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| action       | string    | `addAfter` / `addBefore` (a new item beside it), `addAbove` (a new item in its place, with it underneath), `addBelow` / `addBullet` (a new last item under it), `addAssistant` (the same, as an assistant: Organization Chart only). On an assistant, `addAfter` / `addBefore` / `addAbove` add another assistant, as PowerPoint does, `promote` / `demote` (a level up or down with what is under it, as in an outline), `moveBefore` / `moveAfter` (swap with its neighbour), `delete`, `setText` |
| node         | integer[] | The item's place; required unless `id` is given                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| id           | string    | Instead of `node`: the item's model id in the data part (`dgm:pt modelId`), which names it wherever it has moved to                                                                                                                                                                                                                                                                                                                                                                                 |
| text         | string    | The new item's text for the add actions (empty when left out); required for `setText`                                                                                                                                                                                                                                                                                                                                                                                                               |
| keepChildren | boolean   | `delete` only: the items under it take its place instead of going with it                                                                                                                                                                                                                                                                                                                                                                                                                           |

```json
{
  "op": "editSmartArtNode",
  "target": { "slide": 0, "el": "e_DIAGRAM" },
  "action": "addAfter",
  "node": [0],
  "text": "Review"
}
```

Common mistakes

- Using the text ops on a diagram: its text is changed with `setText` here, one item at a time.
- `promote` on a top-level item, `demote` or `moveBefore` on a first item, `delete` on the only item: refused, nothing changes.
- Anything but `setText` on a diagram whose `diagram.edit` is `"text"`: refused; `convertSmartArt` to shapes first if its structure must change.

### setSmartArtLayout

`{layout} — target.el = a real diagram`

Change Layout: the same items, with their text, levels and formatting, in
another layout that exists as a real diagram (the `layout` names of
`addSmartArt`).

```json
{ "op": "setSmartArtLayout", "target": { "slide": 0, "el": "e_DIAGRAM" }, "layout": "cycle" }
```

### setSmartArtDirection

`{rtl:boolean} — target.el = a real diagram`

Right to Left: `true` lays the diagram out as its mirror image (the first item
at the right, a cycle counterclockwise), `false` back. `list` and `pyramid` are
the same in both directions: they keep the direction and their drawing. In an
Organization Chart the rows turn round; assistants and hanging items keep
their side. A diagram in a layout this app cannot lay out takes the direction
too: its drawing is mirrored where its layout depends on the direction.

```json
{ "op": "setSmartArtDirection", "target": { "slide": 0, "el": "e_DIAGRAM" }, "rtl": true }
```

### setSmartArtBranch

`{branch,node?:[…],id?} — target.el = an Organization Chart`

Layout of the SmartArt Design tab: how the items under one item of an
Organization Chart are set. `branch` is `standard` (side by side under it),
`both` (two to a row, left and right of the line down), `leftHanging` or
`rightHanging` (one under another on that side of the line). `node` / `id` name
the item as in `editSmartArtNode`. An item with nothing under it takes the
choice too; nothing moves until it has items.

```json
{
  "op": "setSmartArtBranch",
  "target": { "slide": 0, "el": "e_ORGCHART" },
  "node": [0],
  "branch": "rightHanging"
}
```

### setSmartArtColors

`{colors?:string,accent?:1|2|3|4|5|6,recolorPictures?:boolean} — target.el = a real diagram`

Change Colors: one of the choices of PowerPoint's gallery, written as a colours
part of this app's own. `colors` names it: `accentN` (Colored Fill), with
`Outline`, `Range` (Gradient Range), `Loop` (Gradient Loop) or `Clear`
(Transparent Gradient Range) after it for the others of an accent, e.g.
`accent2Outline`; `colorful`, `colorful2to3` … `colorful5to6`; `dark1Outline`,
`dark2Outline`, `dark2Fill`. `accent: N` is short for `colors: "accentN"`. A
range goes over the nodes from the first to the last. A colour set for all the
nodes with `setFill` / `setStroke` goes; one set for a single node (`node`)
stays.

`recolorPictures` is PowerPoint's Recolor Pictures in SmartArt Graphic, alone
or with a choice: `true` shows every picture of the diagram in two tones of the
colour its place has and keeps them so through later colours and pictures,
`false` shows them as they were put in. Refused for a diagram with no picture.

```json
{ "op": "setSmartArtColors", "target": { "slide": 0, "el": "e_DIAGRAM" }, "colors": "colorful" }
```

### setSmartArtStyle

`{style:string} — target.el = a real diagram`

SmartArt Styles: one of the choices of PowerPoint's gallery, written as a quick
style part of this app's own: `simple` (Simple Fill), `whiteOutline`, `subtle`,
`moderate`, `intense`, `polished`, `inset`, `cartoon`, `powder`, `brickScene`,
`flatScene`, `metallicScene`, `sunsetScene`, `birdsEyeScene`.

```json
{ "op": "setSmartArtStyle", "target": { "slide": 0, "el": "e_DIAGRAM" }, "style": "moderate" }
```

### resetSmartArt

`{} — target.el = a real diagram`

Reset Graphic: takes off the fill, outline and font formatting set on the
diagram or on single nodes. Items, levels and the layout stay. Refused when
there is nothing to take off.

```json
{ "op": "resetSmartArt", "target": { "slide": 0, "el": "e_DIAGRAM" } }
```

### convertSmartArt

`{to:"shapes"|"text"} — target.el = a real diagram`

Convert to Shapes: the diagram becomes an ordinary group of shapes that looks
the same, in its place and z-order. Convert to Text: it becomes a bulleted text
box, one paragraph an item, indented by level. Either way the diagram is gone
and the new element's id is in the record's `created`. Any diagram whose items
`slides read` lists can be converted, PowerPoint's in any layout included.

```json
{ "op": "convertSmartArt", "target": { "slide": 0, "el": "e_DIAGRAM" }, "to": "shapes" }
```

### setSmartArtPicture (not-ai-callable)

`{node?:[i]|id?,bytes:base64|dataURL,ext?}|{node?,id?,remove:true} — target.el = a real diagram in a picture layout`

Puts a picture in a picture place of a real diagram, or takes it out. The
picture layouts are `verticalPictureAccentList`, `continuousPictureList` and
`bendingPictureAccentList` (one place a top-level item, named by `node` or
`id`) and `radialList` (one place for the whole diagram: no `node`). The
picture is cut to fill the place, keeping its proportions. It stays with its
item through later edits and through a change to another picture layout
(between `radialList` and the lists it goes with the first item); a layout
without picture places drops it. A picture list PowerPoint made takes a
picture where its own presentation has a place for one. Bytes payload from the
UI file picker.

### addMedia (not-ai-callable)

`{kind:"video"|"audio",bytes:base64|dataURL,ext,offset}`

Embeds a video or audio file; bytes payload from the UI file picker.

### addOleObject (not-ai-callable)

`{bytes:base64|dataURL,ext:"docx"|"docm"|"doc"|"xlsx"|"xlsm"|"xlsb"|"xls"|"pptx"|"pptm"|"ppt"|"bin",icon:base64,offset,content?:{cx,cy}}`

Embeds an Office file whole as an object (Insert > Object); bytes payload from the UI file picker or a new empty file, `icon` is the PNG drawn in the frame. `bin` is any other file as a Package object: `bytes` is then the compound file holding it, and it is shown as an icon only. Without `content` the object is shown as an icon; with it the object shows its content, `icon` is a picture of the file's first page and `content` that picture's unscaled size in EMU.

### setOleObjectData (not-ai-callable)

`{bytes:base64|dataURL,preview?:{png:base64,cx,cy}} — the embedded file of an object, replaced (group members: add group:"<top-level group id>")`

Puts an edited copy of the file in the place of the one an embedded object
holds (what the file's own app saved after the object was opened). The object,
its icon and its place on the slide stay as they are. An object shown as its
content takes `preview` (a picture of the edited file, `cx`/`cy` its unscaled
size in EMU) as its new picture and keeps the scale it was shown at. An object
another application stored as `mc:Choice` + `mc:Fallback` keeps that form: both
take the new size, and the fallback picture and the VML picture are both the new
one. For a Package object `bytes` is its compound file with the edited file
inside; its icon stays. An object inside a group, at any depth, is named by its
own id with `group`; only its slice of the group changes, and when its picture
changes size the frames of the groups above it are drawn around their members again.

### addNarration (not-ai-callable)

`{bytes:base64|dataURL,ext,durationMs}`

Replaces the slide's recorded narration (Slide Show > Record): a hidden audio picture that plays from the slide start. Also turns on the deck's showNarration.

### clearNarration (not-ai-callable)

`{}`

Removes the slide's recorded narration.

### addModel3d (not-ai-callable)

`{bytes,ext,offset} — bytes payload`

Embeds a glTF binary (.glb) 3D model; bytes payload from the UI file picker.

### addInk (not-ai-callable)

`{points,color,tool?,brush?,picture} or {strokes:[{points,color,tool?,brush?,timeOffset?},…],picture} — stroke payload`

Writes one ink object as an InkML content part with a picture fallback: one stroke, or with `strokes` several as one trace each (the slide show's Keep writes a slide's strokes this way); the payload comes from the slide show's Keep and the Draw tab's erasers.

### setModel3dView (not-ai-callable)

`{ax,ay,az,poster?,posterExt?} — rendering payload`

Turns a 3D model (angles in 60,000ths of a degree) and stores the rendering the editor drew.

### pasteElements (not-ai-callable)

`{items,dx,dy,group?} — clipboard payload`

Pastes copied elements; the payload comes from the internal clipboard. With `group` (a top-level group's id) the items must be copies of members of that group: they become new members of the groups they were copied from.
