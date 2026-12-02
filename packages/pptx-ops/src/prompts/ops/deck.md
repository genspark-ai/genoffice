# Deck ops

> Presentation-wide operations with no target: page size, find and replace, header/footer, theme, sections.

Deck ops carry no `target`. They affect every slide (or the presentation's
metadata), so read the deck outline first and confirm the scope with the user
when the request is ambiguous.

### setSlideSize

`{cx,cy} — EMU page size, whole deck`

Changes the page size of the whole deck. Element positions are not rescaled;
follow up with `execute_slide_script` when content must be re-laid out.
Common sizes: 16:9 is 12192000 x 6858000, 4:3 is 9144000 x 6858000.

```json
{ "op": "setSlideSize", "cx": 12192000, "cy": 6858000 }
```

### findReplace

`{find,replace,matchCase?,slideIndex?} — whole deck unless slideIndex`

Text substitution inside runs across text boxes, shapes, table cells and direct
group children. Matches that span two differently formatted runs are not
replaced.

| Field      | Type             | Notes                                       |
| ---------- | ---------------- | ------------------------------------------- |
| find       | non-empty string |                                             |
| replace    | string           | May be empty to delete the text             |
| matchCase  | boolean          | Default false                               |
| slideIndex | integer          | Restrict to one page                        |
| elementId  | string           | Restrict to one element (with `slideIndex`) |
| firstOnly  | boolean          | Replace only the first match                |

```json
{ "op": "findReplace", "find": "2023", "replace": "2024" }
```

```json
{
  "op": "findReplace",
  "find": "Acme Corp",
  "replace": "Acme Corporation",
  "matchCase": true,
  "slideIndex": 0
}
```

Common mistakes

- Expecting a report of zero changes: the op fails when nothing matched, so a "not found" error is normal feedback, not a fault.

### applyHeaderFooter

`{settings:{footer?,slideNum?,date?,dateAuto?}} — every slide`

Footer text, slide numbers and date on every page (through the master's
placeholders).

| Field             | Type             | Notes                                         |
| ----------------- | ---------------- | --------------------------------------------- |
| settings.footer   | string or `null` | `null` or empty hides the footer              |
| settings.slideNum | boolean          | Show page numbers                             |
| settings.date     | string or `null` | Fixed date text; `null` or empty hides it     |
| settings.dateAuto | boolean          | Dynamic date field that updates in PowerPoint |

```json
{
  "op": "applyHeaderFooter",
  "settings": { "footer": "Acme Corporation - Confidential", "slideNum": true }
}
```

Common mistakes

- Re-sending identical settings: the op reports "nothing changed" as an error; skip it when the values are already in place.

### setSections

`{sections:[{id,name,slideIndices},…]} — full replace`

Replaces the whole section list. Each section lists the 0-based indices of its
slides in order; every slide should belong to exactly one section. Ids are
GUIDs in braces; reuse existing ids to keep a section's identity, mint a new
GUID for a new one.

```json
{
  "op": "setSections",
  "sections": [
    { "id": "SECTION_ID", "name": "Introduction", "slideIndices": [0] },
    { "id": "{6F1D2B0A-4C3E-4F58-9A21-0D7E5B3C9A11}", "name": "Details", "slideIndices": [1] }
  ]
}
```

Related: `addSection`, `renameSection`, `removeSection`, `moveSection` for single changes.

### applyTheme

`{name,colors:{dk1?,lt1?,dk2?,lt2?,accent1?..accent6?,hlink?,folHlink?},majorFont?,minorFont?} — "#RRGGBB" slots, whole deck`

Rewrites the theme color scheme (and optionally the heading/body fonts) of the
whole deck. Content that references scheme colors or theme fonts follows;
explicit colors, fonts and page backgrounds stay as authored.

| Field     | Type                                  | Notes                                                                                                  |
| --------- | ------------------------------------- | ------------------------------------------------------------------------------------------------------ |
| name      | non-empty string                      | Theme name written into the file                                                                       |
| colors    | object of scheme slots to `"#RRGGBB"` | Slots: `dk1`, `lt1`, `dk2`, `lt2`, `accent1`..`accent6`, `hlink`, `folHlink`; six hex digits, no alpha |
| majorFont | string                                | Heading font                                                                                           |
| minorFont | string                                | Body font                                                                                              |

```json
{
  "op": "applyTheme",
  "name": "Ocean",
  "colors": {
    "dk1": "#0B1F3A",
    "lt1": "#FFFFFF",
    "dk2": "#1F3B5C",
    "lt2": "#E8F0FE",
    "accent1": "#1A73E8",
    "accent2": "#34A853",
    "accent3": "#FBBC04",
    "accent4": "#EA4335",
    "accent5": "#9AA0A6",
    "accent6": "#5F6368",
    "hlink": "#1A73E8",
    "folHlink": "#7B1FA2"
  },
  "majorFont": "Georgia",
  "minorFont": "Calibri"
}
```

Common mistakes

- Alpha in scheme colors (`"#RRGGBBAA"`): theme slots take six hex digits only.
- Passing `colors` as an array: it is a slot-to-color object.

### replaceFont (not-ai-callable)

`{from,to} — font names; whole deck`

Rewrites every explicit `from` typeface (Latin, East Asian, complex script and
symbol) on the slides, their layouts and masters, the notes pages, the notes
and handout masters, charts and SmartArt, and the theme's heading/body fonts
to `to`, as the Replace Fonts dialog does.

### setThemeColors (not-ai-callable)

`{name,colors} — the twelve scheme slots as "#RRGGBB"; whole deck`

Swaps the theme's colour scheme and nothing else, as picking a variant on the
Design tab does: content that refers to scheme colours follows, explicit colours
and fonts stay.

### setShowSetup (not-ai-callable)

`{setup:{loop,showNarration,showAnimation,useTimings,range?,customShow?,type?}} — whole deck`

Writes the Set Up Show dialog's choices into the deck's show properties:
looping, playing narration and animations, advancing on saved timings, the
slides to play — a 1-based `range:{start,end}`, or `customShow` (the id of a
custom show), or neither for all — and the show `type` (`speaker`, `window` or
`kiosk`; kept when omitted).

### setProperties (not-ai-callable)

`{core?:{title?,subject?,creator?,keywords?,description?,category?,…},app?:{company?,manager?,hyperlinkBase?},custom?:{name:value},customKinds?:{name:"text"|"number"|"bool"|"date"}} — whole deck`

Writes the Properties dialog's fields into the docProps parts: `core` and `app`
values are strings, `custom` values strings, numbers or booleans; `null`
removes a property. A part the deck does not have yet is created when a value
is set. `customKinds` states the type a custom value is stored as. A change to
`app` also brings the part's HeadingPairs and TitlesOfParts (fonts used, theme,
slide titles) in line with the deck.

### setReadOnlyRecommended (not-ai-callable)

`{on:boolean} — whole deck`

File > Always Open Read-Only: marks the deck as one to open read-only (an
extension of presProps), or takes the mark off. A recommendation only: the
reader may still choose to edit.

### setViewSettings (not-ai-callable)

`{snapToGrid?,gridSpacing?,guides?:[{orient:"horz"|"vert",pos}]} — whole deck`

The Grid and Guides choices PowerPoint keeps in the file: whether objects snap
to the grid (the slide view in viewProps), the grid spacing in EMU, and the
guides themselves (`pos` in EMU from the top or left edge of the slide; the
whole list is replaced). Whether the guides show is kept by the app, not the
file. Pass at least one.

### setPartGuides (not-ai-callable)

`{part:<path>,guides:[{orient:"horz"|"vert",pos}]} — one slide master or layout`

The guides of a slide master or a slide layout, kept in that part's own
extension list as PowerPoint keeps them (`pos` in EMU; the whole list is
replaced, an empty one removes it). A guide with no colour of its own takes
the one PowerPoint gives: orange-red on a master, amber on a layout.

### setMasterPlaceholder (not-ai-callable)

`{master:"notes"|"handout",placeholder:"hdr"|"dt"|"sldImg"|"body"|"ftr"|"sldNum",visible:boolean} — whole deck`

Shows or hides one placeholder of the notes master or the handout master, as
the check boxes of the Notes Master and Handout Master tabs do. Hiding removes
the placeholder's shape; showing puts the default one back. A deck without the
master gets PowerPoint's default one first. `sldImg` and `body` exist on the
notes master only.

### applyPageHeaderFooter (not-ai-callable)

`{settings:{header:string|null,footer:string|null,date:string|null,dateAuto?:boolean,pageNumber:boolean}} — whole deck`

Header and Footer > Notes and Handouts, Apply to All: the header, footer, date
and page number of the notes pages and the printed handouts. `null` leaves an
item off the pages; `dateAuto` makes the date a field that updates itself. The
notes master and the handout master take the texts and a `<p:hf>` naming what
is off, and every notes slide carries the placeholders that are on. A deck
without the masters gets PowerPoint's default ones first.

### setHandoutSetup (not-ai-callable)

`{orientation:"portrait"|"landscape"} — whole deck`

Handout Master's Handout Orientation: turns the page that notes and handouts
share. Every placeholder frame on the two masters, and any a notes slide sets
itself, keeps its share of the page. Slides Per Page is not kept in the file.

### setCustomShows (not-ai-callable)

`{shows:[{id,name,slideIndexes}]} — whole deck`

Replaces the deck's custom shows, as the Custom Shows dialog does. Each show
lists slides by index in play order; a slide may appear more than once.

### addSection

`{atSlideIndex,name}`

Starts a new section at the given slide (that slide and the following ones up to
the next section move into it).

```json
{ "op": "addSection", "atSlideIndex": 1, "name": "Appendix" }
```

### renameSection

`{id,name}`

```json
{ "op": "renameSection", "id": "SECTION_ID", "name": "Overview" }
```

### removeSection

`{id} — keeps the slides`

Removes the section header; its slides join the previous section.

```json
{ "op": "removeSection", "id": "SECTION_ID" }
```

### moveSection

`{id,dir:"up"|"down"}`

Swaps the section (with all its slides) with its neighbor.

```json
{ "op": "moveSection", "id": "SECTION_ID", "dir": "down" }
```
