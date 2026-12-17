# Deck spec for `genoffice create --type pptx --spec`

The designed-deck path (`genoffice guide slides design`) keeps one page per file:

```
deck/pages/01.json   { "title": "The 40% squeeze", "type": "cover", "layout": "cover_typography_hero", "background": "#0E1A2B", "elements": [ ... ] }
deck/pages/02.json   { "title": "Where the margin went", "type": "content", "layout": "three_column_cards", "background": "#FFFFFF", "elements": [ ... ] }
```

`title`, `type` and `layout` echo the page's outline entry; the builder ignores them, the checks compare them. `genoffice slides check deck/pages/01.json` builds and audits one file, then checks it against `outline.json` and `style.json` (looked up beside the file and one folder up, or `--outline <file>`): file `NN.json` is outline entry `pages[N-1]`; an echoed field that disagrees or placeholder copy exits 1, a missing title or a planned photo without an image is a warning, and colors the deck style does not name are listed in `detail.style.offPalette`. `genoffice create --type pptx --spec deck/pages [--outline deck/outline.json] --out deck.pptx` takes every `*.json` in the folder in name order (`01`, `02`, … `10`), one slide each, runs the same checks on every file and refuses to build when the page count differs from the outline or a page disagrees with its entry. `genoffice slides replace deck.pptx --slide n --spec deck/pages/NN.json` rebuilds slide n from its file after checking it against entry n.

`--spec` also accepts one file holding the whole deck, `{ "pages": [ {...}, {...} ] }`, a bare array of pages, or a single page object. Up to 60 pages. Every page becomes one 16:9 slide; the canvas is **1280 × 720 px**, origin top-left, all `x` `y` `w` `h` integers in px. Elements paint in array order (first = bottom). Colors are `#RRGGBB` or `#RRGGBBAA` (`AA` alpha, `00` transparent).

A whole-deck file (or a single page object) may set another slide size with `"size": [width, height]`, the canvas in px at 96 dpi: `[960, 720]` is 4:3, `[1123, 794]` A4 landscape, `[794, 1123]` A4 portrait, `[720, 720]` square, `[720, 1280]` 9:16. Every page of the deck shares it and is laid out on that canvas; 1 px stays 0.75 pt, so the type sizes above keep their meaning. A side runs from 96 to 5376 px. In the page-folder form the size is written once, as `"size"` in `outline.json`: `slides check` lays each page file out on that canvas and `create --spec <dir>` builds the deck in it; `slides replace` lays the page out on the canvas of the deck it goes into. A deck built from one spec file returns `detail.fix`, per page, with what a corrected spec clears (the same findings `slides check` gives a page file).

Beside `background` and `elements` a page takes two optional fields. `"notes"` is the speaker notes, plain text with paragraphs separated by `\n` (up to 8000 characters): what the presenter says on this slide, not a copy of what it shows. `"transition"` is how the show moves onto the slide: `fade`, `push`, `wipe`, `split` or `cover`; left out, the slide appears without one. Neither is drawn on the canvas.

## Outline

`deck/outline.json` is the plan the pages are written from; `genoffice slides check` validates it:

```json
{
  "topic": "Regional logistics review 2024",
  "core_hook": "Margins fell 40% while volume grew",
  "pages": [
    {
      "title": "The 40% squeeze",
      "type": "cover",
      "layout": "cover_typography_hero",
      "brief": "Main title, subtitle with the period, presenter line; dark background from the deck style.",
      "image_queries": []
    },
    {
      "title": "Where the margin went",
      "type": "content",
      "layout": "three_column_cards",
      "brief": "Three cards: fuel +31%, wages +18%, spot rates -22% (2024 vs 2022), one source line each.",
      "image_queries": ["container port cranes at dawn"]
    }
  ]
}
```

`type` is usually `cover`, `content`, `data` or `closing`, and `layout` a variant from the design guide's layout library; another word is accepted for either when none fits, with a warning. `image_queries` holds an English scene query per photo slot or a ready `http(s)` URL; `[]` for a page without photos. Errors from the check: a missing title, type, layout, brief, core hook or image_queries entry, placeholder copy (`XX%`, `lorem`, `TBD`). Warnings: a type or layout outside the usual ones, a layout repeated on consecutive content or data pages, a thin brief, a non-English query, fewer than three layout variants across the body pages, a first page that is not a cover, a last page that is not a closing page.

## Element types

**Shape**

```json
{
  "type": "shape",
  "shape": "roundRect",
  "x": 80,
  "y": 120,
  "w": 360,
  "h": 200,
  "fill": "#1F3A5F",
  "stroke": { "color": "#FFFFFF", "widthPt": 1 },
  "valign": "middle",
  "paragraphs": [
    { "align": "center", "runs": [{ "text": "Label", "sizePt": 14, "color": "#FFFFFF" }] }
  ]
}
```

`shape` is a PowerPoint preset geometry: `rect`, `roundRect`, `ellipse`, `triangle`, `rightArrow`, `leftArrow`, `upArrow`, `downArrow`, `chevron`, `diamond`, `parallelogram`, `trapezoid`, `hexagon`, `pentagon`, `pie`, `donut`, `star5`, `heart`, `cloud`, or any other preset name (`round2SameRect`, `snip1Rect`, `wedgeRoundRectCallout`, `plus`, `star4`, `bracePair`, …); one of the lines `line`, `lineArrow`, `lineArrowDouble`; or `path` (below). An unknown name is built as `rect` with a warning. The lines draw the diagonal of their box from top-left to bottom-right and need a `stroke`; add `"flipV": true` to draw it from bottom-left to top-right instead, or `"flipH": true` to mirror it horizontally; a horizontal rule is a box with `h: 1`. The two flags mirror any shape — a `rightArrow` with `"flipH": true` points left. A shape needs a `fill` or a `stroke` (or both). `paragraphs` is optional label text, vertically centered unless `valign` says otherwise. A `roundRect` takes `"radius"`: the corner radius in px, at most half the short side; without it the corners get PowerPoint's default rounding, a sixth of the short side. A `rect` with a `radius` is built as a `roundRect`. Three optional looks: `"gradient": { "angle": 90, "stops": [{ "pos": 0, "color": "#1F3A5F" }, { "pos": 100, "color": "#0E1A2B" }] }` fills the shape with a linear gradient instead of `fill` (two to eight stops, `pos` in percent; the angle runs clockwise, 0 left to right and 90 top to bottom); `"dash": "dash"` or `"dot"` inside `stroke` breaks the outline; `"shadow": { "color": "#00000033", "x": 0, "y": 4, "blur": 12 }` drops a shadow, offsets and blur in px as in CSS. More looks: `"radial": true` inside `gradient` spreads the stops from the center outwards instead of along the angle; `"inset": true` inside `shadow` draws it inside the shape; `"glow": { "color": "#4FD1C580", "radius": 12 }` is a soft halo, radius in px.

A `path` shape draws SVG path data, the way to put an icon or a custom outline on the page as an editable vector:

```json
{
  "type": "shape",
  "shape": "path",
  "path": "M12 2 L22 22 H2 Z",
  "viewBox": [24, 24],
  "x": 100,
  "y": 100,
  "w": 48,
  "h": 48,
  "stroke": { "color": "#1F3A5F", "widthPt": 2 }
}
```

`path` is the `d` attribute of an SVG `<path>`: every command is accepted (relative ones, `H` `V`, smooth curves, arcs), and several subpaths may share one string. `viewBox` is `[width, height]` or `[minX, minY, width, height]` in path units; without it the path's own bounds are used. The viewBox is stretched onto the element box, so give the box the same aspect ratio. A stroked path gets round ends and joins; `fill`, `gradient`, `stroke`, `shadow` and `glow` apply as on any shape. Path data that does not parse drops the element.

Shapes, text boxes and images take `"rot"`: degrees clockwise around the center of the box; `x` `y` `w` `h` describe the box before it is turned.

**Text**

```json
{
  "type": "text",
  "x": 80,
  "y": 60,
  "w": 800,
  "h": 90,
  "valign": "top",
  "paragraphs": [
    {
      "align": "left",
      "lineSpacingPct": 110,
      "spaceAfterPt": 6,
      "bullet": false,
      "runs": [
        {
          "text": "Headline",
          "sizePt": 36,
          "bold": true,
          "color": "#0E1A2B",
          "font": "Helvetica Neue"
        }
      ]
    }
  ]
}
```

Run fields: `text` (required), `sizePt` (6 to 400), `bold`, `italic`, `underline`, `strike`, `color`, `font`, `spacingPt` (letter spacing in pt, negative tightens), `baseline` (`super` or `sub`), `highlight` (a marker color behind the text), `link` (an `http(s)` URL the run opens), `field` (`"slideNumber"` makes the run the slide's number: `text` holds the number the page has now, and it stays right when slides are added, removed or moved). Paragraph fields: `runs` (required), `align` (`left` `center` `right` `justify`), `lineSpacingPct` (60 to 300), `spaceBeforePt` and `spaceAfterPt` (0 to 96), `bullet` (true = a • bullet with a hanging indent, `"number"` = 1. 2. 3.), `level` (0 to 8, each level indents further). A text box with `"vertical": true` is set in East Asian vertical writing, lines top to bottom and columns right to left; the builder leaves its height alone. A paragraph may mix runs of different size, weight and color (a big number run beside a small unit run). Text boxes have zero inner padding and wrap at their width; the builder measures every plain text box and grows it downwards when the content is taller (it never shrinks a box).

**Image**

```json
{ "type": "image", "url": "./assets/hero.jpg", "x": 660, "y": 80, "w": 540, "h": 560 }
```

`url` is a local file path (absolute, or relative to the current directory and then to the spec file's folder), a `data:` URL, or an `http(s)` URL that genoffice downloads. The image is center-cropped to fill its box (object-fit: cover), so give the box roughly the picture's aspect ratio: a box that keeps less than half of the picture (a portrait product shot in a flat strip) lands but is reported as a warning. Optional: `"mask": "ellipse"` crops the picture to an ellipse (a circle in a square box), `"radius"` rounds its corners (px, at most half the short side), `"opacity"` (0 to 1) fades it, `"focus": [x, y]` says which part of the picture the crop keeps (0 to 1 across and down: `[0, 0.5]` keeps the left edge, `[0.5, 0]` the top; the center without it), `"shadow"` as on a shape, `"rot"`. Up to 8 images per page. An image that cannot be read is dropped and listed in `detail.imageFailures`.

**Table**

```json
{
  "type": "table",
  "x": 80,
  "y": 200,
  "w": 900,
  "h": 240,
  "sizePt": 12,
  "color": "#222222",
  "colWidths": [2, 1, 1],
  "border": { "color": "#DDDDDD", "widthPt": 0.5 },
  "rows": [
    [
      { "text": "Region", "bold": true, "fill": "#1F3A5F", "color": "#FFFFFF" },
      {
        "text": "Revenue, $M",
        "colSpan": 2,
        "align": "center",
        "fill": "#1F3A5F",
        "color": "#FFFFFF"
      }
    ],
    ["North", "120", "135"],
    ["South", "98", { "text": "112", "bold": true }]
  ]
}
```

A native, editable table. `rows` lists the cells row by row; a cell is a string, or an object with `text` plus the run fields (`sizePt`, `bold`, `italic`, `color`, `font`) and `align`, or an object with `paragraphs` for mixed runs. Cell fields: `fill`, `valign` (`top` `middle` `bottom`, default middle), `colSpan`, `rowSpan`. As in HTML, a cell covered by a neighbour's span is left out of its row. The table's own `sizePt`, `color` and `font` apply to every run that does not set them. `colWidths` and `rowHeights` are proportions, scaled to fill `w` and `h`, and are ignored unless they list one entry per column or row; without them the columns and rows are even. `border` rules every cell edge, or only the top and bottom of every row with `"sides": "horizontal"`; leave it out for a borderless table. `"padding": [x, y]` (or one number for both) is the cell padding in px, left/right and top/bottom, 0 to 60; without it the cells keep PowerPoint's default margins, about 10 px at the sides and 5 px above and below. A row grows when its text needs more height, so `h` is the minimum. Up to 4 tables per page, 40 rows and 20 columns each.

**Chart**

```json
{
  "type": "chart",
  "chart": "bar",
  "x": 80,
  "y": 160,
  "w": 640,
  "h": 400,
  "title": "Revenue by quarter",
  "categories": ["Q1", "Q2", "Q3", "Q4"],
  "series": [{ "name": "Revenue", "values": [120, 135, 150, 170] }],
  "colors": ["#1F3A5F"],
  "legend": "bottom",
  "dataLabels": true
}
```

A native chart, editable in PowerPoint with its data. `chart` is one of `bar`, `barStacked`, `barPercentStacked` (every bar filled to 100%, the series as shares), `line`, `area`, `areaStacked`, `areaPercentStacked`, `pie`, `doughnut`, `scatter`, `bubble`, `radar`, `comboBarLine` (the last series drawn as a line on a secondary axis). A `bubble` chart takes its series in pairs, the y values and then the bubble sizes, with the x values as `categories`. `categories` are the x-axis labels and every series carries one number per category; a series with a missing or non-numeric value is dropped, never plotted as zero. Optional: `title`, `colors` (one per series, cycled; per slice for `pie` and `doughnut`; per bar for a `bar` chart with one series, the way to pick one bar out), `color` (the color of the chart's own text: title, axis labels, legend, data labels; left out, it takes the color most of the page's text is set in, so a chart on a dark page stays readable), `legend` (`top` `bottom` `left` `right` `none`), `dataLabels`, `horizontal` (the three bar kinds only), `holeSizePct` (`doughnut`, 10 to 90), `labelPosition` (`insideEnd`, `center` or `right`: where the data labels sit), `numberFormat` (a spreadsheet format code for the value axis and the labels: `0%`, `#,##0`, `$0.0"M"`), `sizePt` (the chart's own text, 6 to 48), `gridlines`, `"valueAxis": false` and `"categoryAxis": false` (the axis is left out, its scale still applies), `gapPct` and `overlapPct` (the bar kinds: the gap between categories and how far a category's bars overlap, in % of a bar's width), `lineWidthPt` and `markerSizePt` (`line` and the line of `comboBarLine`). Every figure comes from the material; a chart is not the place for illustrative numbers. Up to 4 charts per page.

**Row and column**

```json
{
  "type": "row",
  "x": 80,
  "y": 220,
  "w": 1120,
  "gap": 24,
  "children": [
    {
      "type": "column",
      "fill": "#FFFFFF",
      "radius": 16,
      "padding": 24,
      "gap": 10,
      "children": [
        {
          "type": "text",
          "paragraphs": [{ "runs": [{ "text": "+31%", "sizePt": 44, "bold": true }] }]
        },
        {
          "type": "text",
          "paragraphs": [{ "runs": [{ "text": "Fuel cost, 2024 vs 2022", "sizePt": 14 }] }]
        }
      ]
    },
    { "type": "column", "fill": "#FFFFFF", "radius": 16, "padding": 24, "gap": 10, "children": [] }
  ]
}
```

Layout containers: the builder measures the text and places the children, so nothing inside them carries coordinates or a text height. A `column` stacks its children top to bottom, each as wide as the column. A `row` sets them side by side, as tall as the tallest: equally wide, unless a child gives `w` (px) or `flex` (its share of the free width, default 1). They are expanded into ordinary elements before the page is validated, so everything below applies to what they produce.

A container placed on the page carries `x`, `y` and `w`; `h` is optional and a minimum, the container grows with its content. Children carry no `x` / `y`. A text child carries no `h`. Any other child (shape, image, table, chart) takes its `h`, or without one fills the room its container has left: a row's full height, or what remains of a column that has an `h` or sits in a row. `gap` is the space between children (0 to 400, default 12) and `padding` the inner margin, a number or `[x, y]` for left/right and top/bottom. A container with `fill`, `gradient` or `stroke` draws that box behind its children, with `radius`, `shadow` and `glow` as on a shape: a card, as tall as its content plus padding (default padding 20, otherwise 0). `"valign": "middle"` or `"bottom"` places a column's content in a taller box, or a row's shorter children against the tallest; `"align": "center"` or `"right"` places a column child narrower than the column.

A child may carry `gapBefore`, the space before it in place of its container's gap (a subtitle 6 px under its title in a column whose gap is 24). `"valign": "spread"` on a column with an `h` spaces its children over the whole height, the first at the top and the last at the bottom. A text child with `"fit": "shrink"` keeps the lines it would have on a page-wide box: its sizes come down in steps until its own width holds it, by half at the most and never under 8 pt, which is how a hero number stays on one line in a narrow card. Text that still does not fit at half its size wraps: the box is too narrow for it, and the row needs fewer or wider children.

Containers nest up to four deep (a row of columns, a column holding a title and a row). Elements outside a container are placed by `x` `y` `w` `h` as before and paint in array order together with the containers; inside one, the box is painted first and the children after it in order. Findings name a child by its path: `element 3.1` is `children[1]` of the container at `elements[3]`, and `element 3` is the container's own box.

## Deck style and names

A deck may carry its style as data, and its pages then refer to it by name. Put it in `style.json` beside the page files (or one folder up), or as `"style"` in a whole-deck file or a single page object:

```json
{
  "colors": {
    "background": "#0B1220",
    "backgrounds": { "cover": "#060A14" },
    "text": "#E8EEF7",
    "muted": "#8A97AD",
    "accent1": "#00D1B2",
    "surface": "#131C2E",
    "border": "#24314A"
  },
  "fonts": { "title": "PingFang SC", "latin": "Arial", "body": "PingFang SC" },
  "text": {
    "title": { "sizePt": 36, "bold": true, "font": "title" },
    "body": { "sizePt": 16 },
    "caption": { "sizePt": 12, "color": "muted" },
    "number": { "sizePt": 52, "bold": true, "color": "accent1", "font": "latin" }
  },
  "boxes": {
    "card": {
      "fill": "surface",
      "stroke": { "color": "border", "widthPt": 1 },
      "radius": 12,
      "padding": 24,
      "gap": 10
    }
  },
  "language": "Calm and exact; titles top left; one teal rule above each title."
}
```

`colors` needs `background` and `text`, `fonts` needs `body`, `text` needs at least one style; every other name is the author's (lowercase first letter, letters, digits, `_`, `-`). A text style takes `sizePt`, `bold`, `italic`, `color`, `font`, `spacingPt`, `align`, `lineSpacingPct`; a box style `fill`, `gradient`, `stroke`, `radius`, `shadow`, `glow`, `padding`, `gap`. `language` is prose for what is not a value.

On a page:

- A text element takes `"style"`, a text style name, and may give its words as `"text"` in place of `paragraphs` (`"\n"` starts a new paragraph): `{ "type": "text", "style": "title", "x": 80, "y": 60, "w": 900, "h": 60, "text": "Exports hit a record" }`. A run takes `"style"` too. A field written beside a style wins over it.
- A row, a column or a shape takes `"style"`, a box style name; a shape's own label takes `"textStyle"`. A table takes `"style"` for its cells' text.
- Wherever a color goes, a name from `colors` may stand for the hex value, and a `font` may be a name from `fonts`.

The names are resolved before anything else is done with the page, so everything in this document applies to the result. A style name the deck style does not have is reported as a warning and the element keeps its own fields.

## Validation

Elements missing numeric geometry, lying fully outside the canvas, or of an unknown type are dropped with a warning. Text, tables, charts and shapes that carry text are clamped to the canvas when they stick out; an image or a textless shape keeps its box, so a decoration can bleed past an edge (the part outside the slide is not shown), and the audit reports it only once it has left the slide entirely. Text elements without any text, shapes without fill or stroke, tables without any cell text and charts without categories or a numeric series are dropped. Two text boxes on one page with identical or near-identical text (a subtitle restating the chart caption) are kept but warned about, as is an image box that crops away more than half of its picture. A page with no surviving element fails; the deck fails only when no page survives. Everything dropped or warned about is reported in `detail.issues` per page.

## After building

Elements get durable ids (`e_*`) and slides `s_<n>`; `genoffice slides read deck.pptx --json` lists them for follow-up `genoffice slides apply` ops. `genoffice slides audit` reports out-of-bounds, text overflow and overlap per slide with the same ids; `genoffice slides render` writes one PNG per slide for visual review; `genoffice slides replace --slide n --spec <page.json>` swaps one slide for a rebuilt page (its element ids are new).
