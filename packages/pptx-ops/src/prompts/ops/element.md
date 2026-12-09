# Element ops

> Change one existing element: fill, stroke, position and size, crop, opacity, z-order, grouping, shape geometry, text-body properties, effects, hyperlinks, deletion.

Every op here takes `target:{slide, el}` unless its signature says otherwise
(`flipElements` and `groupElements` take a list in `els`). Ops that say
"group children" accept a member of a group, at any depth, when you add
`group:"<top-level group id>"` and put the member's id in `target.el`.

Geometry is document-space EMU: 1 pt = 12700 EMU, 1 px = 9525 EMU on a
standard 1280 px wide deck (`read_slide` reports the exact factor for the
current deck). Angles are degrees unless the field says otherwise.

### deleteElement

`{} — no fields besides target (group members: add group:"<top-level group id>", and els:[id,…] for several at once)`

Removes a top-level element. With `group`, `target.el` (or each id in `els`)
is a member of that group, at any depth: the member is removed, the frames of
the groups it was in are drawn around what is left, and a group left empty
goes with it. A group left with one member is dissolved, as in PowerPoint: the
member takes its place in the group above, or on the slide when it was the
top-level group — the slide is then reparsed, so read it again. Ids in `els`
that name no member are skipped.

```json
{ "op": "deleteElement", "target": { "slide": 0, "el": "e_SHAPE" } }
```

Common mistakes

- Deleting a group member without `group`: the id does not resolve at top level.
- Several ops on members of one group when the first leaves it with one member: the group is gone for the later ops. Put the ids in one op's `els`.

### setFill

`{fill:"#RRGGBB"|"none"|{stops:[{pos,color}],angle?}|{scheme,lumMod?,lumOff?,color}}`

Solid, translucent, gradient or theme-linked fill of a text box or shape. Pictures, tables,
charts and connectors have no fill. Picture fills are `setImageFill` (UI only).

| Field                    | Type                                                                                                           | Notes                                                                                                  |
| ------------------------ | -------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------ |
| fill                     | `"none"`, `"#RRGGBB"`, `"#RRGGBBAA"`, `{stops, angle?, radial?, path?}` or `{scheme, lumMod?, lumOff?, color}` | Alpha byte `AA`: 00 transparent .. FF opaque                                                           |
| fill.stops               | array of `{pos, color}`                                                                                        | At least two; `pos` 0..1                                                                               |
| fill.angle               | number                                                                                                         | Linear gradient angle in 1/60000 degree (90 deg = 5400000)                                             |
| fill.radial              | boolean                                                                                                        | Radial gradient instead of linear                                                                      |
| fill.scheme              | `bg1`, `tx1`, `bg2`, `tx2`, `accent1` .. `accent6`                                                             | Links the fill to that theme color, so it follows a theme change                                       |
| fill.lumMod, fill.lumOff | whole number 0..100000                                                                                         | Optional shade modifiers of the theme color                                                            |
| fill.color               | `"#RRGGBB"`                                                                                                    | Required with `scheme`: the resolved shade (no alpha, `#` optional); diagrams draw it and keep no link |
| group                    | string                                                                                                         | Only for a direct child of a group                                                                     |

```json
{ "op": "setFill", "target": { "slide": 0, "el": "e_SHAPE" }, "fill": "#1A73E8" }
```

```json
{
  "op": "setFill",
  "target": { "slide": 0, "el": "e_SHAPE" },
  "fill": {
    "stops": [
      { "pos": 0, "color": "#1A73E8" },
      { "pos": 1, "color": "#FFFFFF" }
    ],
    "angle": 5400000
  }
}
```

```json
{
  "op": "setFill",
  "target": { "slide": 0, "el": "e_SHAPE" },
  "fill": { "scheme": "accent1", "lumMod": 60000, "lumOff": 40000, "color": "#8FAADC" }
}
```

Common mistakes

- `dk1` or `lt1` as a `fill.scheme`: not accepted here, use `tx1` or `bg1`.
- `null` to remove a fill: use `"none"`.
- Gradient with one stop: at least two stops are required.
- Targeting a picture: use `setPictureOpacity` / `setImageFill` instead.

Related: `setStroke`, `setBackground` (page background, a slide op).

### setStroke

`{stroke:{color:"#RRGGBB",widthEmu}|null} — null removes the outline`

Outline of a text box, shape or picture (picture border).

| Field           | Type                                                        | Notes                                                          |
| --------------- | ----------------------------------------------------------- | -------------------------------------------------------------- |
| stroke          | object or `null`                                            | `null` removes the outline                                     |
| stroke.color    | `"#RRGGBB"`                                                 | Required when stroke is an object                              |
| stroke.widthEmu | number > 0                                                  | 12700 EMU = 1 pt                                               |
| stroke.dash     | string                                                      | Preset dash name (`"dash"`, `"sysDot"`, ...); `"solid"` clears |
| stroke.cap      | `"flat"` / `"rnd"` / `"sq"`                                 | Optional                                                       |
| stroke.compound | `"sng"` / `"dbl"` / `"thickThin"` / `"thinThick"` / `"tri"` | Optional                                                       |
| stroke.join     | `"round"` / `"bevel"` / `"miter"`                           | Optional                                                       |
| stroke.gradient | `{stops:[{pos,color}], angle}`                              | Gradient line; angle in 1/60000 degree                         |
| group           | string                                                      | Only for a direct child of a group                             |

```json
{
  "op": "setStroke",
  "target": { "slide": 0, "el": "e_SHAPE" },
  "stroke": { "color": "#333333", "widthEmu": 19050 }
}
```

```json
{ "op": "setStroke", "target": { "slide": 0, "el": "e_PICTURE" }, "stroke": null }
```

Common mistakes

- Width in points: `widthEmu` is EMU; multiply points by 12700.
- `remove:true` or `"none"`: the outline is removed by passing `stroke: null`.

### setTransform

`{box:{x,y,cx,cy},rotDeg?} (group children: absBox instead of box, plus group:"<group id>")`

Moves, resizes and rotates an element. `box` is the full new frame in EMU; pass
all four numbers even when only one changes (read the current values from
`read_slide` or an `execute_slide_script` `els` entry).

| Field           | Type                 | Notes                                                                      |
| --------------- | -------------------- | -------------------------------------------------------------------------- |
| box             | `{x, y, cx, cy}` EMU | Required for top-level elements                                            |
| rotDeg          | number               | Degrees clockwise; omitted = 0                                             |
| absBox          | `{x, y, cx, cy}` EMU | Group children only: document-space frame (the op converts to child space) |
| group           | string               | Group children only                                                        |
| resizeTableGrid | boolean              | Tables only: redistribute columns/rows to the new frame                    |

```json
{
  "op": "setTransform",
  "target": { "slide": 0, "el": "e_TEXT" },
  "box": { "x": 914400, "y": 685800, "cx": 7315200, "cy": 1143000 }
}
```

```json
{
  "op": "setTransform",
  "target": { "slide": 0, "el": "e_CHILD" },
  "group": "e_GROUP",
  "absBox": { "x": 1828800, "y": 1828800, "cx": 1828800, "cy": 914400 },
  "rotDeg": 15
}
```

Common mistakes

- Pixel values in `box`: convert with the px-to-EMU factor from `read_slide`.
- Sending only `cx`/`cy`: the rect must carry all of x, y, cx, cy.
- For several elements with relative math (align, distribute) prefer `execute_slide_script`, which computes from live geometry.

### setConnectorEndpoints

`{p1:{x,y},p2:{x,y},start?:{targetId,idx}|null,end?:{targetId,idx}|null}`

Re-routes a connector between two points and optionally attaches its ends to
shapes so it follows later moves. The element must be a connector (line,
arrow, elbow or curved connector).

| Field      | Type                                 | Notes                                                                                                 |
| ---------- | ------------------------------------ | ----------------------------------------------------------------------------------------------------- |
| p1, p2     | `{x, y}` EMU                         | Required; frame and flips are derived from them                                                       |
| start, end | `{targetId, idx}`, `null` or omitted | Attach to connection point `idx` of an element; `null` detaches; omitted keeps the current attachment |

```json
{
  "op": "setConnectorEndpoints",
  "target": { "slide": 0, "el": "e_LINE" },
  "p1": { "x": 914400, "y": 914400 },
  "p2": { "x": 3657600, "y": 2743200 },
  "start": { "targetId": "e_SHAPE", "idx": 3 },
  "end": null
}
```

Common mistakes

- Using it on a plain shape: only connectors are accepted; for shapes use `setTransform`.
- A `targetId` that is not on the slide: the op fails instead of silently detaching; pass `null` to detach.

### rerouteConnectors

`{} — no fields besides target (the connector; group members: add group:"<top-level group id>")`

PowerPoint's "Reroute Connectors": moves each attached end of a connector to
the connection site of its shape that makes the connector shortest. The sites
are the ones the shape's geometry has (the four edge midpoints of a rectangle,
eight points round an ellipse, the corners and edge midpoints of a triangle,
…), also for a shape inside a group. With both ends attached the closest pair
of sites wins; with one end attached the free end stays where it is. Succeeds without
changes when the connector already uses the best sites. One connector per op.
With `group`, `target.el` is a connector that is a member of that group, at any
depth: the sites are compared in the space the connector sits in, so a turned
or flipped group picks the same pair as the group unturned, and the connector
stays on them.

```json
{ "op": "rerouteConnectors", "target": { "slide": 0, "el": "e_LINE" } }
```

Common mistakes

- A connector with no attached end: the op fails; attach it with `setConnectorEndpoints` (`start`/`end`) or create it with `addConnector`.

### flipElements

`{els:[id,…],axis:"h"|"v"} — target.el unused`

Mirrors one or more elements horizontally or vertically around their own
centers. Any element with a frame flips (shapes, text boxes, pictures, groups).

| Field | Type           | Notes                                             |
| ----- | -------------- | ------------------------------------------------- |
| els   | string[]       | Non-empty list of element ids on `target.slide`   |
| axis  | `"h"` or `"v"` |                                                   |
| group | string         | Optional: flip children inside that group instead |

```json
{ "op": "flipElements", "target": { "slide": 0 }, "els": ["e_SHAPE", "e_PICTURE"], "axis": "h" }
```

### setPictureSrcRect

`{srcRect:{l,t,r,b}|null} — crop fractions 0..1, null removes the crop`

Non-destructive crop of a picture: each side is the fraction of the source
image removed from that edge. The frame stays; the remaining image stretches to
fill it. Optionally pass `box` to shrink the frame in the same op. With `group`
(the top-level group's id) the picture is a member of that group, at any depth;
its frame is then changed with `frame`, in the picture's own axes, so it holds
whatever rotation or flip the picture and its groups have.

| Field   | Type                         | Notes                                                                                                                                                   |
| ------- | ---------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------- |
| srcRect | `{l?, t?, r?, b?}` or `null` | Each 0..1 (exclusive of 1); `l + r < 1` and `t + b < 1`; missing sides = 0; a negative side leaves the frame empty past that edge                       |
| box     | `{x, y, cx, cy}` EMU         | Optional new frame applied together with the crop                                                                                                       |
| frame   | `{l, t, w, h}`               | Group members only: the new left and top edges and the new size as fractions of the present frame (`{l:0.1,t:0,w:0.8,h:1}` trims a tenth off each side) |

```json
{
  "op": "setPictureSrcRect",
  "target": { "slide": 0, "el": "e_PICTURE" },
  "srcRect": { "l": 0.1, "t": 0, "r": 0.1, "b": 0.2 }
}
```

```json
{ "op": "setPictureSrcRect", "target": { "slide": 0, "el": "e_PICTURE" }, "srcRect": null }
```

Common mistakes

- Percentages such as 10: fractions are 0..1, so 10 percent is 0.1.
- Opposing crops summing to 1 or more: nothing would remain visible.

### setRedaction

`{label: string|null}`

Withhold a picture, video or audio shape from the model, or stop withholding it.
`label` is the only name a model ever sees in place of the shape; `null` clears
it and leaves the shape exactly as it was.

This is how a reader hides a picture they must not disclose, so the model can
still lay out the slide around it. The shape itself is untouched — no bytes are
removed and the file still opens everywhere.

Text is withheld differently, through the text-editing surface, which marks the
runs under a selection rather than the element. This op only takes pictures.

```json
{ "op": "setRedaction", "target": { "slide": 0, "el": "e_PICTURE" }, "label": "company logo" }
```

```json
{ "op": "setRedaction", "target": { "slide": 0, "el": "e_PICTURE" }, "label": null }
```

### setPictureOpacity

`{opacity:0..1}`

Whole-image transparency of a picture. `1` is fully opaque and removes the effect.

```json
{ "op": "setPictureOpacity", "target": { "slide": 0, "el": "e_PICTURE" }, "opacity": 0.6 }
```

Common mistakes

- Percent values: 60 percent is `0.6`.
- Non-picture targets: shapes take translucency through `setFill` with an `"#RRGGBBAA"` color.

### reorderElement

`{dir:"front"|"back"|"forward"|"backward"} (group members: add group:"<top-level group id>", and "to" may give the place)`

Changes the z-order (stacking) of an element on its slide. With `group`,
`target.el` is a member of that group and moves among the members of its own
group only; `to` is its place there (0 = back) instead of `dir`.

```json
{ "op": "reorderElement", "target": { "slide": 0, "el": "e_SHAPE" }, "dir": "back" }
```

Common mistakes

- Repeating `front`/`back` on an element already at that extreme fails; check the outline order first.

### setElementName (not-ai-callable)

`{name} — the object name shown in the Selection Pane (group members: add group:"<top-level group id>")`

Renames an object (`<p:cNvPr name>`). The slide is reparsed, so the element id
changes; the record's `after.elementId` is the new one.

With `group` this op, `setElementHidden` and `setElementLocked` act on one member
of that group, at any depth: `target.el` is the member's element id or the `id`
of its `<p:cNvPr>` (which also names a hidden member, left out of the outline).
`after.elementId` is then the group's new id and `after.member` the member's
`<p:cNvPr>` id.

### setElementHidden (not-ai-callable)

`{hidden:true|false} — hide or show an object (group members: add group)`

Sets `<p:cNvPr hidden>`. A hidden object is not drawn on the slide, in the show
or in exports, and stays in the file. The slide is reparsed, so element ids
change; the record's `after.elementId` is the new one.

### setElementLocked (not-ai-callable)

`{locked:true|false} — lock or unlock an object (group members: add group)`

PowerPoint's Lock, written as the object's DrawingML lock attributes (`noMove`,
`noResize`, `noRot` and the rest of the set on `a:spLocks` or its sibling for
the object's kind). A locked object is not moved, sized or rotated by hand; its
text and formatting still change. The slide is reparsed, so element ids change;
the record's `after.elementId` is the new one.

### setElementAspectLock (not-ai-callable)

`{locked:true|false} — Size > Lock aspect ratio on an object`

Sets or removes `noChangeAspect` on the object's own lock list (`a:spLocks`,
`a:picLocks` or the sibling for its kind). An object that has it is sized as a
whole: a size typed for one side scales the other, and Shift+arrow changes both.
The slide is reparsed, so element ids change; the record's `after.elementId` is
the new one.

### setElementAltText (not-ai-callable)

`{text} — the alt text of an object; empty removes it`

Sets `<p:cNvPr descr>`. The slide is reparsed, so element ids change; the
record's `after.elementId` is the new one.

### formatPicture (not-ai-callable)

`{patch:{lum?,recolor?,imageEffects?,baked?,transparent?,geometry?,style?,reset?,size?}, group?, targets?:[{el,group?,baked?,imageEffects?}]} — Picture Format adjustments`

Brightness/contrast (`<a:lum>`), a recolor (`<a:grayscl>`, `<a:duotone>`,
`<a:biLevel>`), Set Transparent Color (`<a:clrChange>`), Crop to Shape
(`geometry`), a picture style (frame geometry, outline and effects together),
or Reset Picture. `imageEffects` (`saturation`, `colorTemp`, `artistic`) go in
the blip's `a14:imgProps` layer and need `baked`: the picture with them applied
(`{base64, ext}`), which becomes the main blip while the layer keeps the image
as it was. `group` names the top-level group of a member picture; `targets`
formats several pictures at once. The slide is reparsed, so element ids change;
the record's `after.elementId` / `after.targets` are the new ones.

### groupElements

`{els:[id,id,…]} — at least two ids; target.el unused`

Groups two or more top-level elements: shapes, text boxes, pictures (video,
audio and ink among them), charts of every kind and embedded objects (not
tables, diagrams or groups). The result reports the new group id
in `created`; the children keep editable through `group:"<group id>"`,
a chart with `setChart`. Grouping a video or audio takes its Play, Pause and
Stop effects off the slide, whatever starts them, as PowerPoint does.

```json
{ "op": "groupElements", "target": { "slide": 0 }, "els": ["e_SHAPE", "e_TEXT"] }
```

### ungroupElement

`{} — target.el is the group`

Dissolves a group; its direct children become top-level elements with new ids
(positions preserved). Read the slide again before editing them.

```json
{ "op": "ungroupElement", "target": { "slide": 0, "el": "e_GROUP" } }
```

### setShapeGeometry

`{prst:"<OOXML preset geometry name>"}`

Swaps the preset geometry of a shape (for example `rect` to `roundRect`,
`ellipse`, `triangle`, `rightArrow`, `chevron`, `star5`, `hexagon`). Text,
fill, stroke and frame stay.

```json
{ "op": "setShapeGeometry", "target": { "slide": 0, "el": "e_SHAPE" }, "prst": "hexagon" }
```

Common mistakes

- Applying it to a picture, table or chart: only shapes with a preset geometry qualify.

### setShapeAdjust

`{adjust:{<gdName>:number,…}} — preset-geometry avLst values (group children: add group)`

Sets adjustment handles of a preset geometry, for example the corner radius of
a rounded rectangle (`adj`, 0..50000) or arrow head proportions (`adj1`,
`adj2`).

```json
{ "op": "setShapeAdjust", "target": { "slide": 0, "el": "e_SHAPE" }, "adjust": { "adj": 16667 } }
```

Common mistakes

- Fractions like 0.25: adjustment values are the raw avLst numbers (25 percent of the range is 25000 for most presets).

### setShapeCustomGeometry

`{path:{w,h,cmds:[{op:"M"|"L"|"C"|"Q"|"Z",pts:[…]}]}} — freeform path replacing the shape's geometry (group children: add group)`

Turns a shape into a freeform (PowerPoint "Edit Points"): the preset or
previous custom geometry is replaced by one closed or open path. `w`/`h` set
the path coordinate space and normally equal the element's `cx`/`cy` in EMU so
`pts` are EMU inside the element box. The first command must be `M`; `pts`
holds 2 numbers for `M`/`L`, 4 for `Q`, 6 for `C`, none for `Z`. Fill, line,
text and effects are kept.

```json
{
  "op": "setShapeCustomGeometry",
  "target": { "slide": 0, "el": "e_SHAPE" },
  "path": {
    "w": 1828800,
    "h": 914400,
    "cmds": [
      { "op": "M", "pts": [0, 914400] },
      { "op": "L", "pts": [914400, 0] },
      { "op": "L", "pts": [1828800, 914400] },
      { "op": "Z", "pts": [] }
    ]
  }
}
```

Common mistakes

- Pictures, tables, charts and connectors: only text boxes and shapes take a path.
- Points outside 0..w / 0..h draw outside the element box (allowed, but the selection frame stays the box).

### mergeShapes

`{ids:[id,id,…],mode:"union"|"combine"|"fragment"|"intersect"|"subtract"} — target.el unused`

PowerPoint's "Merge Shapes". The first id becomes the result and keeps its
fill, line, effects, text and name; the other shapes are deleted. The result is
a freeform in an unrotated box (its bounding box); curves are approximated by
short line segments. A picture that comes first stays a picture, clipped to the
result with its image where it was (it keeps its own rotation and flips); a
picture further down the list gives its frame, or the shape it is cropped to.
Members of a group are not merged (as in PowerPoint): ungroup first.

| Field | Type     | Notes                                                                                                                                                                 |
| ----- | -------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| ids   | string[] | Two or more shapes, text boxes or pictures on `target.slide`; order matters                                                                                           |
| mode  | string   | `union` all areas; `combine` all areas minus the overlaps; `intersect` the common area; `subtract` the first minus the others; `fragment` every distinct region apart |

`fragment` returns one shape per region (extra ones are text-less copies of the
first, ids in the record's `created`); the other modes return one shape whose
separate pieces and holes are sub-paths.

```json
{ "op": "mergeShapes", "target": { "slide": 0 }, "ids": ["e_SHAPE", "e_TEXT"], "mode": "union" }
```

Common mistakes

- Lines, connectors, videos, tables, charts or groups in `ids`: only closed shapes, text boxes and pictures merge (ungroup first).
- `group` with members of a group: refused. Ungroup with `ungroupElement`, then merge the top-level shapes.
- `intersect` of shapes that do not overlap (or a `subtract` that removes everything): the op fails and nothing changes.

### setTextAnchor

`{anchor:"top"|"middle"|"bottom"} (group members: add group:"<top-level group id>")`

Vertical alignment of the text inside its box. A member of a group takes it
too, at any depth, named with its top-level group.

```json
{ "op": "setTextAnchor", "target": { "slide": 0, "el": "e_TEXT" }, "anchor": "middle" }
```

### setTextBodyProps

`{props:{vert?:"horz"|"eaVert"|"vert"|"vert270"|"wordArtVert",autofit?:"none"|"shrink"|"resize",insets?:{l?,t?,r?,b?} (EMU),wrap?:boolean,numCol?:1..16,spcCol?:EMU,warp?:{prst}|null,text3d?:{camera?,bevel?}}} (group children: add group:"<group id>")`

Text-body properties: writing direction, autofit behavior, internal margins,
word wrap and text columns. Pass at least one property.

| Field         | Type                                                             | Notes                                                                                |
| ------------- | ---------------------------------------------------------------- | ------------------------------------------------------------------------------------ |
| props.vert    | `"horz"` / `"eaVert"` / `"vert"` / `"vert270"` / `"wordArtVert"` | `"horz"` clears vertical text                                                        |
| props.autofit | `"none"` / `"shrink"` / `"resize"`                               | `shrink` scales text down on overflow, `resize` grows the shape                      |
| props.insets  | `{l?, t?, r?, b?}` EMU                                           | Only the given sides change                                                          |
| props.wrap    | boolean                                                          | `false` lets a line overflow instead of wrapping                                     |
| props.numCol  | number 1..16                                                     | Text columns; `1` goes back to a single column                                       |
| props.spcCol  | number (EMU)                                                     | Gap between columns; kept only with more than one column                             |
| props.warp    | `{prst}` or `null`                                               | WordArt transform: a `prstTxWarp` name (`textArchUp`, `textWave1`, `textInflate`, …) |
| props.text3d  | `{camera?, bevel?}`                                              | 3-D rotation and bevel of the text, as in `setEffects`                               |
| group         | string                                                           | The top-level group of a member, at any depth                                        |

```json
{
  "op": "setTextBodyProps",
  "target": { "slide": 0, "el": "e_TEXT" },
  "props": { "autofit": "shrink", "insets": { "l": 91440, "r": 91440 } }
}
```

### setEffects

`{effects:{shadow?:{color:"#RRGGBB(AA)",blurRad,dist,dirDeg,inner?,sx?,sy?,kxDeg?}|null,glow?:{color,radius,scheme?}|null,reflection?:{blurRad,startA(0..1),endPos(0..1),dist,endA?}|null,softEdge?:EMU|null,camera?:{prst,rot?,fov?}|null,bevel?:{prst,w?,h?}|null,bevelBottom?:{prst,w?,h?}|null,lightRig?:{rig,dir?},material?,extrusion?:EMU|null,contour?:{w,color}|null}} — null clears; EMU distances (12700/pt)`

Shadow, glow, reflection, soft-edge, bevel and 3-D rotation effects. Each key you pass is replaced;
`null` clears that effect; keys you omit stay as they are. Pass at least one key.
A member of a group takes effects too, at any depth: `group:"<top-level group id>"`.

| Field                                          | Type                                                                         | Notes                                                                                                                                                     |
| ---------------------------------------------- | ---------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------- |
| effects.shadow                                 | `{color, blurRad, dist, dirDeg, inner?, sx?, sy?, kxDeg?, kyDeg?}` or `null` | `color` may carry alpha `"#RRGGBBAA"`; `blurRad`/`dist` EMU; `dirDeg` degrees                                                                             |
| effects.glow                                   | `{color, radius, scheme?}` or `null`                                         | `radius` EMU; `scheme` (`accent1`…) writes the colour as that theme colour                                                                                |
| effects.reflection                             | `{blurRad, startA, endPos, dist, endA?}` or `null`                           | `startA`/`endPos`/`endA` fractions 0..1                                                                                                                   |
| effects.softEdge                               | number EMU or `null`                                                         | Feather radius                                                                                                                                            |
| effects.camera                                 | `{prst, rot?, fov?}` or `null`                                               | 3-D rotation: a camera preset (`isometricLeftDown`, `perspectiveRelaxed`, `obliqueTopLeft`, …); `rot:{lat,lon,rev}` in 60000ths of a degree               |
| effects.bevel                                  | `{prst, w?, h?}` or `null`                                                   | Top bevel: `circle`, `relaxedInset`, `cross`, `coolSlant`, `angle`, `softRound`, `convex`, `slope`, `divot`, `riblet`, `hardEdge`, `artDeco`; `w`/`h` EMU |
| effects.lightRig, material, extrusion, contour | see signature                                                                | `<a:lightRig rig dir>`, `<a:sp3d prstMaterial extrusionH contourW>`                                                                                       |

```json
{
  "op": "setEffects",
  "target": { "slide": 0, "el": "e_SHAPE" },
  "effects": { "shadow": { "color": "#00000066", "blurRad": 50800, "dist": 38100, "dirDeg": 90 } }
}
```

```json
{
  "op": "setEffects",
  "target": { "slide": 0, "el": "e_SHAPE" },
  "effects": { "shadow": null, "glow": null }
}
```

Common mistakes

- An empty `effects` object: at least one key is required.
- Points for `dist`/`blurRad`: these are EMU (12700 per point).

### setLink

`{link:{kind:"url",url}|{kind:"slide",slideIndex}|{kind:"action",action}|null}`

Hyperlink on a whole element (click action). `null` removes the link. Links on
individual runs are set through `setText` run `link` fields.

| Field       | Type                                                                                                   | Notes                                                                                                                    |
| ----------- | ------------------------------------------------------------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------------ |
| link.kind   | `"url"` / `"slide"` / `"action"`                                                                       | `url` opens in the browser; `slide` jumps to `slideIndex` (0-based); `action` is a PowerPoint show action                |
| link.action | `"nextslide"` / `"previousslide"` / `"firstslide"` / `"lastslide"` / `"lastslideviewed"` / `"endshow"` | Written as `ppaction://hlinkshowjump` with no relationship, exactly like PowerPoint's Action Settings navigation buttons |

```json
{
  "op": "setLink",
  "target": { "slide": 0, "el": "e_SHAPE" },
  "link": { "kind": "url", "url": "https://example.com" }
}
```

```json
{
  "op": "setLink",
  "target": { "slide": 0, "el": "e_SHAPE" },
  "link": { "kind": "slide", "slideIndex": 1 }
}
```

```json
{
  "op": "setLink",
  "target": { "slide": 0, "el": "e_SHAPE" },
  "link": { "kind": "action", "action": "nextslide" }
}
```

### setAction

`{click?:{link,sound?,highlight?}|null,hover?:{link,sound?,highlight?}|null} (group members: add group:"<top-level group id>")`

PowerPoint's Action Settings on a whole element: what a click (`click`) or the
pointer moving over it (`hover`) does in the show. A side left out keeps what
the element has; `null` removes it. Written as `a:hlinkClick` / `a:hlinkHover`.
A shape or picture inside a group takes an action too, at any depth.

| Field     | Type                                                 | Notes                                                                    |
| --------- | ---------------------------------------------------- | ------------------------------------------------------------------------ |
| link      | a `setLink` target, a custom show (below), or `null` | Required. `null` follows nothing (a sound or the highlight alone)        |
| sound     | `{name, wavBase64}` or `"keep"`                      | A WAV file played with the action; `"keep"` leaves the sound already set |
| highlight | boolean                                              | Flash the element when the action runs                                   |

```json
{
  "op": "setAction",
  "target": { "slide": 0, "el": "e_SHAPE" },
  "click": { "link": { "kind": "action", "action": "nextslide" }, "highlight": true }
}
```

```json
{ "op": "setAction", "target": { "slide": 0, "el": "e_SHAPE" }, "hover": null }
```

`link` also takes `{kind:"customshow",id,return?}`: the show plays the custom
show with that `id` (`slides read` lists the deck's `customShows`) from its
first slide; with `return: true` it comes back to this slide when the custom
show ends, without it the show goes on as the custom show and ends with it.

`link` also takes a file outside the deck: `{kind:"file",target}` (Other File)
or `{kind:"presentation",target,slide?,title?,slideId?}` (Other PowerPoint
Presentation; `slide` counts from 1, `slideId` is that slide's `p:sldId id` in
the other file). `target` is a `file:` URL or a path relative to the deck. The
show asks before it opens the file.

Common mistakes

- Leaving `link` out: pass `null` when the action only plays a sound.
- A sound that is not a WAV file: PowerPoint embeds action sounds as WAV only.

### alignElements

`{els:[ids],mode:"left"|"centerH"|"right"|"top"|"centerV"|"bottom",to?:"selection"|"slide"}`

Lines up several top-level elements on one edge or center line. By default
the reference is the selection's bounding box (at least two elements);
`to: "slide"` aligns to the slide edges and accepts a single element. Frames
are the axis-aligned boxes `slides read` reports (rotation is ignored, as in
PowerPoint's Align menu); attached connectors follow.

| Field | Type                                 | Notes                                                                   |
| ----- | ------------------------------------ | ----------------------------------------------------------------------- |
| els   | array of element ids                 | Top-level elements only; group children are refused (arrange the group) |
| mode  | see signature                        | `centerH` = same vertical center line, `centerV` = same horizontal one  |
| to    | `"selection"` (default) or `"slide"` | Reference box                                                           |

```json
{
  "op": "alignElements",
  "target": { "slide": 0 },
  "els": ["e_TEXT", "e_SHAPE"],
  "mode": "left"
}
```

Common mistakes

- One element without `to: "slide"`: aligning a single box to itself does nothing.
- Expecting text inside the box to move: this moves frames; text alignment is `setParagraphFormat`.

### distributeElements

`{els:[ids],axis:"horizontal"|"vertical",to?:"selection"|"slide"}`

Spaces elements evenly along one axis. `selection` (default, at least three
elements) keeps the two outer elements and spreads the gaps between the rest;
`to: "slide"` gives equal gaps between the slide edges and every element (one
or more elements). Only the coordinate along `axis` changes.

```json
{
  "op": "distributeElements",
  "target": { "slide": 0 },
  "els": ["e_TEXT", "e_SHAPE", "e_PICTURE"],
  "axis": "horizontal"
}
```

Common mistakes

- Two elements with the default `to`: there is no gap to even out; align them or pass `to: "slide"`.

### setImageFill (not-ai-callable)

`{source:{mediaPath}|{bytes:base64|dataURL,ext},tile?} — use the image tools instead`

Picture or texture fill of a shape. The payload is image bytes or an existing
media part path, which the model cannot produce; the UI's fill picker uses it.
