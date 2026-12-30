# Slide ops

> Whole-page operations: delete, duplicate, insert blank or by layout, move, background, hide, transition, auto-advance, animations, speaker notes, comments.

Slide ops take `target:{slide}` only. `slide` is a 0-based index or a durable
`"s_<n>"` id from the outline. Structural ops (delete, duplicate, insert, move)
shift later indices; when you batch several in one transaction, later ops are
still resolved against the live deck, so prefer durable ids or order the batch
from the last page to the first.

### deleteSlide

`{}`

Removes the page. A deck must keep at least one slide.

```json
{ "op": "deleteSlide", "target": { "slide": 1 } }
```

### duplicateSlide

`{}`

Inserts a copy right after the page. `clearText:true` empties the text boxes
so the copy serves as a layout-preserving blank.
The copy lands at the source index + 1; the result echoes only the source
target, so address the new page by that index when you fill it.

```json
{ "op": "duplicateSlide", "target": { "slide": 0 } }
```

```json
{ "op": "duplicateSlide", "target": { "slide": 0 }, "clearText": true }
```

### addBlankSlide

`{} — inserts after target.slide`

Inserts a new blank page (same layout and background as `target.slide`) right
after it.

```json
{ "op": "addBlankSlide", "target": { "slide": "s_1" } }
```

### addSlideWithLayout

`{layout:<name>|<index>} — inserts after target.slide (default: after the last slide)`

Inserts a page bound to one of the deck's layouts, with that layout's
placeholders as empty prompt boxes. `layout` is the layout's gallery name or
its 0-based index as listed by `slides read --layouts`; the error names every
layout when the reference misses. The new slide's id is reported in `created`.

```json
{ "op": "addSlideWithLayout", "target": { "slide": "s_1" }, "layout": "Blank" }
```

Common mistakes

- Guessing layout names from another deck: list them with `slides read --layouts` first.
- Filling the new placeholders in the same batch: they get ids only after the insert; `slides read` the new slide, then `setText`.

### pasteSlide (not-ai-callable)

`{afterIndex,bundle|png,mode?} — clipboard payload`

Pastes a copied slide bundle from the internal clipboard.

### insertSlidePptx (not-ai-callable)

`{source,at?,replace?} — generated-page landing payload (use generate_deck/regenerate_slide)`

Lands a generated one-slide pptx into the deck; the generation tools call it.

### moveSlide

`{to} — 0-based destination index`

Moves the page to a new position.

```json
{ "op": "moveSlide", "target": { "slide": 1 }, "to": 0 }
```

### setSlideLayout

`{layout?:<name>|<index>} — omitted: snap placeholders back to the current layout`

Re-links the page to another layout (existing shapes stay where they are;
missing layout placeholders are added as empty prompt boxes). Without `layout`
the current layout is re-applied, moving placeholders back to their layout
positions.

```json
{ "op": "setSlideLayout", "target": { "slide": 0 }, "layout": 0 }
```

### setBackground

`{kind:"solid"|"gradient"|"reset"|"graphics"|"image",color?,from?,to?,angleDeg?,radial?,hidden?} — image kind needs a bytes source (use set_slide_background)`

Page background. Full-bleed decorative rectangles that act as a backdrop are
recolored along with it. One slide per op; for "all pages" send one op per
slide in the same transaction.

| Kind         | Fields                               | Notes                                                                                 |
| ------------ | ------------------------------------ | ------------------------------------------------------------------------------------- |
| `"solid"`    | `color`                              | `"#RRGGBB"`                                                                           |
| `"gradient"` | `from`, `to`, `angleDeg?`, `radial?` | Two-stop gradient; `angleDeg` in degrees (default 0); `radial:true` ignores the angle |
| `"reset"`    | none                                 | Remove the page override and inherit the layout/master background                     |
| `"graphics"` | `hidden`                             | `true` hides the master's background graphics on this page                            |
| `"image"`    | `source`                             | Bytes or media-part payload; not usable from `apply_ops`                              |

```json
{ "op": "setBackground", "target": { "slide": 0 }, "kind": "solid", "color": "#0B1F3A" }
```

```json
{
  "op": "setBackground",
  "target": { "slide": 1 },
  "kind": "gradient",
  "from": "#0B1F3A",
  "to": "#1A73E8",
  "angleDeg": 90
}
```

```json
{ "op": "setBackground", "target": { "slide": 1 }, "kind": "reset" }
```

Common mistakes

- Dark backgrounds without lightening the text: follow up with `setFont` color changes on the page's text.
- `kind:"image"` from the model: use the picture tools; the op needs bytes.

### setHidden

`{hidden:boolean}`

Hides or shows the page in the slide show (it stays in the deck).

```json
{ "op": "setHidden", "target": { "slide": 1 }, "hidden": true }
```

### setTransition

`{kind:"none"|"fade"|"push"|"wipe"|…, variant?}`

Slide transition, one of PowerPoint's. Accepted kinds: `none`, `morph`, `fade`,
`push`, `wipe`, `split`, `reveal`, `cut`, `randomBars`, `shape`, `pull`
(Uncover), `cover`, `flash`, `fallOver`, `drape`, `curtains`, `wind`,
`prestige`, `fracture`, `crush`, `peelOff`, `pageCurl`, `airplane`, `origami`,
`dissolve`, `checkerboard`, `blinds`, `clock`, `ripple`, `honeycomb`,
`glitter`, `vortex`, `shred`, `switch`, `flip`, `gallery`, `cube`, `doors`,
`box`, `comb`, `zoom`, `random`, `pan`, `ferrisWheel`, `conveyor`, `rotate`,
`window`, `orbit`, `flyThrough`. `variant` picks one of the kind's Effect
Options; left out, PowerPoint's first is used. Sides (`fromBottom`,
`fromLeft`, `fromRight`, `fromTop`) for push, pan, vortex, cube, box, rotate
and orbit; sides and corners (`fromTopRight`, `fromBottomRight`,
`fromTopLeft`, `fromBottomLeft`) for wipe, cover and pull; `verticalOut`,
`horizontalIn`, `horizontalOut`, `verticalIn` for split; `smoothly`,
`throughBlack` for fade; `circle`, `diamond`, `plus`, `in`, `out` for shape;
`vertical`, `horizontal` for randomBars, blinds, comb, doors and window;
`clockwise`, `counterclockwise`, `wedge` for clock; `in`, `out` for zoom;
`left`, `right` for switch, flip, fallOver, drape, wind, peelOff, airplane and
origami; `fromRight`, `fromLeft` for gallery, ferrisWheel and conveyor.

```json
{ "op": "setTransition", "target": { "slide": 0 }, "kind": "fade" }
```

Common mistakes

- Names from other tools such as `"slide"` or `"swirl"`: only the kinds listed above are accepted; the error lists them.

### setTransitionOptions (not-ai-callable)

`{variant?,durationMs?,advanceOnClick?} — direction, length and click advance of the transition already set`

Changes the transition the page already has: `variant` is one of the kind's
Effect Options (listed under setTransition), `durationMs` how long it runs,
`advanceOnClick` whether a mouse click moves on. Keys left out stay as they
are. The Transitions tab owns it.

### setTransitionSound (not-ai-callable)

`{sound:"none"|"stop"|{name,wavBase64}} or {loop:boolean} — the sound the slide change starts`

`"stop"` is PowerPoint's Stop Previous Sound; `{name, wavBase64}` embeds a
WAV file under that name. `loop` alone is Loop Until Next Sound on the sound
already set. The sound stays when the transition's kind changes.
The Transitions tab owns it.

### copyTransition (not-ai-callable)

`{from:number} — the target slide takes the transition of slide "from" as the file has it`

Copies the whole transition of slide `from` (effect, direction, duration,
click and timed advance) onto the target, a direction the model does not list
included. Apply To All on the Transitions tab owns it.

### setAdvanceTime

`{ms:number|null} — auto-advance; null clears`

Automatic advance after the given milliseconds; `null` returns to click-to-advance.

```json
{ "op": "setAdvanceTime", "target": { "slide": 0 }, "ms": 5000 }
```

### setAnimations (not-ai-callable)

`{items:[{sourceId,groupId?,effect,trigger,durationMs,delayMs,triggerId?,triggerGroupId?,…}]} — the whole timeline; triggerId = the element whose click plays the item`

Rewrites the page's animation timeline; addressed by raw shape ids, so the UI
animation pane owns it for now. An item on a member of a group, at any depth,
carries `groupId`: the top-level group's id, with the member's id in `sourceId`
(`triggerGroupId` does the same for `triggerId`).

### addAnimation

`{effect,kind?,trigger?,duration?,delay?,direction?,variant?,paragraph?,motionPath?,presetXml?,after?} — target:{slide, el}; one effect appended to the page timeline (group members: add group:"<top-level group id>")`

Adds one animation for the element at the end of the page's timeline (or right
after position `after`). The timeline is read back as `animations[]` in
`slides read`, each item with its `seq` (0-based position), `el`, `effect`,
`kind`, `trigger`, `durationMs`, `delayMs`.

With `group`, `target.el` is a member of that group, at any depth: the member
plays the effect by itself inside the group, and an effect on the group still
plays on the whole group. Such an item is read back with `group` next to `el`;
pass both back to address it. A motion path is in fractions of the slide
whatever groups the member sits in.

| Field      | Type                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | Notes                                                                                                                                             |
| ---------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------- |
| effect     | entrance `appear` `fade` `flyIn` `wipe` `wipeDown` `splitIn` `bounce` `flipIn` `zoom` `blinds` `checkerboard` `dissolveIn` `peekIn` `randomBars` `shapeIn` `strips` `wedge` `wheel` `expand` `swivel` `fadedZoom` `centerRevolve` `ascend` `descend` `growTurn` `riseUp` `spinner` `stretch` `compress` `boomerang` `credits` `curveUp` `floatAcross` `pinwheel` `spiralIn` `basicSwivel` `drop` `flip` `whip`; emphasis `pulse` `spin` `grow` `teeter` `fillColor` `lineColor` `transparency` `complementaryColor` `complementaryColor2` `contrastingColor` `darken` `desaturate` `lighten` `objectColor` `colorPulse` `blink` `fontColor` `boldFlash` `brushColor` `underline` `growWithColor` `shimmer` `boldReveal` `wave`; exit `disappear` `fadeOut` `flyOut` `wipeOut` `shrink` `zoomOut` `blindsOut` `checkerboardOut` `dissolveOut` `peekOut` `randomBarsOut` `shapeOut` `splitOut` `stripsOut` `wedgeOut` `wheelOut` `contract` `swivelOut` `fadedZoomOut` `centerRevolveOut` `collapse` `ascendOut` `descendOut` `shrinkTurn` `sinkDown` `spinnerOut` `stretchy` `boomerangOut` `bounceOut` `creditsOut` `curveDown` `floatAcrossOut` `pinwheelOut` `spiralOut` `basicSwivelOut` `dropOut` `flipOut` `whipOut`; `motionPath`; media `mediaPlay` `mediaPause` `mediaStop` (video/audio elements only) | Required unless `presetXml` is given. The names past the first few of each class are PowerPoint's own presets, written as PowerPoint writes them  |
| kind       | `"entrance"` / `"emphasis"` / `"exit"` / `"path"` / `"media"`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Optional cross-check; rejected when it does not match the effect                                                                                  |
| trigger    | `"onClick"` (default) / `"withPrev"` / `"afterPrev"`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | `withPrev` starts with the previous effect, `afterPrev` after it ends                                                                             |
| duration   | ms >= 0                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Default per effect (appear 0, fade 500, spin 2000, PowerPoint's own length for its presets); `durationMs` also accepted                           |
| delay      | ms >= 0                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Default 0; `delayMs` also accepted                                                                                                                |
| direction  | `"top"` / `"bottom"` / `"left"` / `"right"`; flyIn/flyOut also `"topLeft"` / `"topRight"` / `"bottomLeft"` / `"bottomRight"`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| variant    | the effect's Effect Options off their default, joined by `+`: `"vertical"`, `"out+box"`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Only for the effects listed below; a value that is not one of the effect's own is rejected. Read back as `variant`                                |
| paragraph  | 0-based index                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Animate one paragraph of a text body instead of the whole shape                                                                                   |
| motionPath | `"M 0 0 L 0.25 0"`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | With `effect:"motionPath"`; coordinates are fractions of the slide size                                                                           |
| presetXml  | one `<p:par>…</p:par>` block                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Verbatim effect exported from PowerPoint for presets outside the list; every `<p:spTgt spid>` must be this element's shape id; kept byte-for-byte |
| after      | seq                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Insert right after that timeline position instead of appending                                                                                    |

Effect Options (`variant`), one choice per list, the first of each list being the default
unless marked:

- `blinds` `randomBars` `basicSwivel` and their exits: `horizontal` / `vertical`
- `checkerboard`: `across` / `down`; `checkerboardOut`: `across` / `up`
- `peekIn` `peekOut`: `bottom` / `left` / `right` / `top`
- `splitIn` `splitOut`: `horizontalIn` / `horizontalOut` / `verticalIn` (default) / `verticalOut`
- `strips` `stripsOut`: `leftDown` / `leftUp` / `rightDown` / `rightUp`
- `stretch` `collapse`: `across` / `bottom` / `left` / `right` / `top`
- `shapeIn` `shapeOut`: `in` / `out` (default `in` for shapeIn, `out` for shapeOut) and `circle` / `box` / `diamond` / `plus`
- `wheel` `wheelOut`: spokes `1` / `2` / `3` / `4` / `8`
- `zoom`: `in` / `inCenter` / `inSlightly` / `out` / `outBottom` / `outSlightly`; `zoomOut`: `out` / `outCenter` / `outSlightly` / `in` / `inBottom` / `inSlightly`
- `fadedZoom` `fadedZoomOut`: `objectCenter` / `slideCenter`
- `spin`: `clockwise` / `counterclockwise` and `quarter` / `half` / `full` (default) / `two`
- `grow`: `horizontal` / `vertical` / `both` (default) and `tiny` / `smaller` / `larger` (default) / `huge`
- `transparency`: `25` / `50` (default) / `75` / `100`

flyIn, flyOut, wipe and wipeOut take `direction` instead.

```json
{
  "op": "addAnimation",
  "target": { "slide": 0, "el": "e_TEXT" },
  "effect": "flyIn",
  "direction": "left",
  "trigger": "afterPrev",
  "duration": 600
}
```

### removeAnimation

`{seq} — target:{slide}; or target:{slide, el} to drop every animation of that element (group members: add group:"<top-level group id>")`

Removes one timeline item by `seq`, or all items targeting an element (with
`group`, a member of that group). Later items renumber; read the page again
before the next batch.

```json
{ "op": "removeAnimation", "target": { "slide": 0, "el": "e_TEXT" } }
```

### reorderAnimation

`{seq,to} — target:{slide}; move a timeline item`

Moves the item at `seq` to position `to` (both 0-based, inside the timeline).

```json
{ "op": "reorderAnimation", "target": { "slide": 0 }, "seq": 2, "to": 0 }
```

### setNotes

`{text} — speaker notes`

Replaces the page's speaker notes (paragraphs separated by newlines). An empty
string clears them. Notes never affect the canvas.

```json
{
  "op": "setNotes",
  "target": { "slide": 0 },
  "text": "Open with the headline number.\nPause for questions before the next section."
}
```

### setNarrationScript

`{sentences:[{text,say?,el?,group?,paragraph?,action?,also?}]|null,voice?,language?,speed?,tone?}`

Writes the page's narration script: what is said on the page, one sentence per
entry, in speaking order. The speaker notes are the presenter's own and are left
as they are. `sentences:null` removes the script with what it wrote: the audio it
was voiced into, the advance time and the timed entrances.

| Field       | Meaning                                                                                              |
| ----------- | ---------------------------------------------------------------------------------------------------- |
| `text`      | The sentence as written; it is also the caption.                                                     |
| `say`       | How to pronounce it when the written form would be read wrong (a brand name, an abbreviation).       |
| `el`        | The element the sentence is about. Give it on the first sentence that talks about that element.      |
| `group`     | The top-level group `el` is a member of.                                                             |
| `paragraph` | One 0-based paragraph of `el` instead of the whole element.                                          |
| `action`    | `appear` (default): the element comes in as the sentence starts. `highlight`: it is pointed at only. |
| `also`      | The other elements of a sentence about several at once (a comparison): `[{el,group?,paragraph?}]`.   |

`language` is the code of the language the script is written in (`en`, `zh`, `ja`,
`fr`): give it on every script. The voice goes by it.

Write for the ear: short sentences, no bullet symbols, numbers the way they are
read aloud. Link a sentence to an element only when it really is about that
element; an opening or a transition sentence has no `el`. The title and other
content the viewer should see from the start take `highlight`, or no link.
An element that appears with no entrance of its own is given one that suits
it: a chart is drawn along its axis, a table comes down from its top, a
picture grows into place, anything else fades in.

`tone` is how the talk is spoken, the same on every page: `excited`, `confident`,
`happy`, `curious`, `reassuring`, `thoughtful` or `serious`. Without it the voice
reads plainly.

The fields `startMs`, `endMs`, `voiced`, `sent` and `audio` belong to the voicing step
of the app and the CLI (`slides narrate`); leave them out. A script written
here is voiced there. `genoffice guide slides narration` has the rules for
writing, linking and pacing a whole deck's narration.

```json
{
  "op": "setNarrationScript",
  "target": { "slide": 0 },
  "sentences": [
    { "text": "This page covers how the quarter went." },
    { "text": "Revenue grew by a third.", "el": "e_TEXT", "action": "highlight" },
    { "text": "Most of it came from the new region.", "el": "e_SHAPE" }
  ]
}
```

### addComment

`{text,author}`

Adds a review comment to the page.

```json
{
  "op": "addComment",
  "target": { "slide": 0 },
  "text": "Consider a stronger verb in the title.",
  "author": "AI Assistant"
}
```

### deleteComment

`{authorId,idx}`

Removes a comment identified by its author id and index within that author's
comments on the page (both come from the comments pane data).

```json
{ "op": "deleteComment", "target": { "slide": 0 }, "authorId": 0, "idx": 0 }
```
