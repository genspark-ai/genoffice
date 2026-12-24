/**
 * RenderTree — a data-driven abstract draw list (the render layer's core asset).
 *
 * Design intent (plan A): parse the Slide element tree into a pure data structure
 * of "converted pixel geometry + resolved styles + laid-out text glyph boxes".
 * Fidelity verification locks onto this layer (coordinates/metrics/wrapping are
 * unit-testable without a canvas); Konva is just a thin adapter that draws the
 * RenderTree.
 *
 * All geometry units = px (absolute target-canvas coordinates), with viewport
 * scale and nested group offsets already applied.
 */
import type { Fill, Stroke } from '@genoffice/pptx-engine'
import type { PlacedBox } from './coords'
import type { PictureProjection } from './picture-3d'
import type { ExtrusionRender, Scene3DProps } from './scene3d'

export type RenderNodeType =
  | 'shape' // vector shape (may contain text)
  | 'picture' // image
  | 'text' // plain text box
  | 'group' // group (only carries children; its geometry is for nesting)
  | 'table' // table (cells positioned relative to the table's top-left)
  | 'chart' // chart (draw primitives positioned relative to the chart box's top-left)
  | 'placeholder-chip' // passthrough placeholder chip

export interface RenderNodeBase {
  id: string
  type: RenderNodeType
  box: PlacedBox
  /** Source Slide element id, used by the edit layer to locate write-backs */
  sourceId: string
  /** Durable element id ("e_*", from a16:creationId / cNvPr bytes): survives
      save→reopen, reparse and group/ungroup — what the AI layer shows and accepts */
  durableId?: string
  /** master/layout decoration node: read-only display, not selectable/draggable/snappable */
  decoration?: boolean
  /**
   * Full-page background-like element (bottom-of-z-order full-page fill/picture,
   * no text): still selectable by click, but not draggable, excluded from marquee
   * results/snapping, and marquee drags may start on top of it.
   */
  background?: boolean
  /** PowerPoint's Lock: selectable and editable, but not moved, sized or rotated by hand */
  locked?: boolean
  /** Size > Lock aspect ratio (`noChangeAspect`): the object is sized as a whole */
  aspectLocked?: boolean
  /** A markup-compatibility block that is no object a group holds: Group leaves it out */
  noGroup?: true
}

/** Resolved render fill (RGBA / gradient stops / image dataUrl). */
export type RenderFill =
  | { kind: 'none' }
  | { kind: 'solid'; color: string }
  | {
      kind: 'gradient'
      stops: Array<{ pos: number; color: string }>
      angleDeg: number
      /** <a:lin scaled="1">: angle stretches with the box aspect (45° runs corner-to-corner) */
      scaled?: boolean
      radial?: boolean
      /** Actual <a:path path> kind (circle/rect/shape); rendering approximates all as radial */
      path?: 'circle' | 'rect' | 'shape'
      /** Radial focus center as width/height fractions (from <a:fillToRect>; default 0.5/0.5) */
      center?: { x: number; y: number }
      /** <a:tileRect> insets as shape fractions (negative = tile extends past the shape) */
      tileRect?: { l: number; t: number; r: number; b: number }
    }
  | {
      kind: 'image'
      dataUrl?: string
      mode: 'stretch' | 'tile'
      /** Translucent picture fill (alphaModFix, 0-1) */
      alpha?: number
      /** Image maps into this inset subrect of the shape (stretch fillRect, fractions) */
      fillRect?: { l: number; t: number; r: number; b: number }
      /** [dark, light] duotone colors mapped over image luminance */
      duotone?: [string, string]
      /** Legacy brightness/contrast picture adjustment (-1..1 each) */
      lum?: { bright: number; contrast: number }
      /** clrChange: pixels matching `from` become `to` (#RRGGBB or #RRGGBBAA) */
      clrChange?: { from: string; to: string }
      /** biLevel threshold (0-1): luminance at or above renders white, below black */
      biLevel?: number
      /** Tile grid: scale in px-per-image-px, anchor offsets in px, and the algn anchor.
          `frame` is the box the grid anchors to, in shape-local px (default: the shape
          box); table cells anchor to the whole table so one picture spans the cells. */
      tile?: {
        scaleX: number
        scaleY: number
        txPx: number
        tyPx: number
        algn: string
        frame?: { x: number; y: number; w: number; h: number }
      }
    }
  | {
      kind: 'pattern'
      /** ST_PresetPatternVal (pct50, ltDnDiag, ...) */
      preset: string
      fg: string
      bg: string
      /** Pattern cell edge in canvas px (8 mask pixels at 96dpi, viewport-scaled) */
      cellPx: number
    }

export interface RenderStroke {
  color: string
  widthPx: number
  /** Line width (pt, viewport-independent; for property panel display/editing) */
  widthPt: number
  dash?: number[]
  /** OOXML prstDash preset name (for property panel display/editing) */
  dashPreset?: string
  /** Canvas line cap (from <a:ln cap>; canvas default butt when absent) */
  cap?: 'butt' | 'round' | 'square'
  /** Canvas line join (from <a:round>/<a:bevel>/<a:miter>) */
  join?: 'round' | 'bevel' | 'miter'
  /** Compound line type (<a:ln cmpd>; drawn single on canvas, kept for editing round-trip) */
  compound?: 'sng' | 'dbl' | 'thickThin' | 'thinThick' | 'tri'
  /** Gradient line (<a:ln><a:gradFill>); color then holds the first stop as a fallback */
  gradient?: { stops: Array<{ pos: number; color: string }>; angleDeg: number; scaled?: boolean }
}

/** Outer shadow converted to px. */
/**
 * The gaussian PowerPoint blurs an outer shadow with, for the file's blur radius: a 25 pt
 * blur is half strength at the edge and a fifth 13 px out at 128 dpi, a 10 pt one a
 * quarter 4 px out.
 */
export function shadowSigma(blurPx: number): number {
  return blurPx * 0.36
}

/** Glow: `blurPx` is the file's radius */
export interface RenderGlow {
  color: string
  blurPx: number
}

/**
 * How PowerPoint spreads a glow of radius r: the shape grown by half of it, the edge
 * blurred over the rest (full strength to 0.2 r, half at 0.5 r, gone by 0.9 r).
 */
export function glowSpread(radiusPx: number): { growPx: number; sigmaPx: number } {
  return { growPx: radiusPx * 0.5, sigmaPx: radiusPx * 0.18 }
}

/** Reflection: flipped fading copy drawn below the node. */
export interface RenderReflection {
  blurPx: number
  /** Opacity at the touching edge (0..1) */
  startAlpha: number
  /** Fade extent as a fraction of the node height (0..1) */
  endPos: number
  distPx: number
}

export interface RenderShadow {
  color: string
  blurPx: number
  offsetX: number
  offsetY: number
  /** Source distance (px) and direction (deg) — offsetX/offsetY lose the direction
   * when the distance is 0 (perspective presets), so editors read these instead */
  distPx?: number
  dirDeg?: number
  /** Inner shadow (cast inside the shape edges) — the renderer draws an inset overlay instead of canvas shadow props */
  inner?: boolean
  /** Perspective silhouette scale (1 = 100%; scaleY may be negative = flipped upward) */
  scaleX?: number
  scaleY?: number
  /** Perspective silhouette skew (degrees) */
  skewXDeg?: number
  skewYDeg?: number
  /** Silhouette anchor edge/corner ('b', 'bl', 'br', ...) */
  algn?: string
}

/** A laid-out text glyph block (one contiguous same-format span within a line). */
export interface GlyphRun {
  text: string
  /** px coordinate relative to the text box top-left (baseline left endpoint) */
  x: number
  /** Baseline y (px relative to the text box top-left) */
  baselineY: number
  fontFamily: string
  /** The model run's raw font name (absent when the run has no explicit font — fontFamily is then
   * a layout default or missing-font substitution product; editors must commit this, never fontFamily,
   * or the display fallback gets silently written into the file as an explicit font). */
  srcFontFamily?: string
  fontSizePx: number
  color: string
  bold: boolean
  italic: boolean
  underline: boolean
  /** Strikethrough (<a:rPr strike>) */
  strike?: boolean
  /** Underline style other than a single line (<a:rPr u>: dbl, heavy, dotted, dash, wavy…) */
  underlineStyle?: string
  /** Underline colour when it is not the text's (<a:uFill>) */
  underlineColor?: string
  /** Two strike lines (strike="dblStrike") */
  strikeDouble?: boolean
  /** Casing the run is shown in; `text` is already cased, `srcText` is what the file holds */
  cap?: 'small' | 'all'
  srcText?: string
  /** Small caps: a lowercase stretch, set at the reduced size */
  capLower?: boolean
  /** The model run's character spacing in points and its own East Asian face (theme references left out), as the file states them */
  letterSpacingPt?: number
  /** the run's own kerning threshold in points (a:rPr kern; 0 = off), when the file states one */
  kernPt?: number
  eaFont?: string
  /** The run's own proofing language (a:rPr lang), and whether the spelling check skips it */
  lang?: string
  noProof?: boolean
  /** Text highlight color (<a:rPr><a:highlight>, drawn as a background behind the run) */
  highlight?: string
  /** Raw super/subscript baseline % (positive = superscript; for editor round-trips, the shift is baked into baselineY) */
  baselinePct?: number
  /** Run width (px, including metrics and letter spacing) */
  widthPx: number
  /** Logical token order before bidi visual reordering; editable DOM uses this to preserve source text order. */
  logicalOrder?: number
  /** Letter spacing (px, appended after each char, may be negative; maps to <a:rPr spc>, fed to canvas letterSpacing by the renderer) */
  letterSpacingPx?: number
  /** Kern pairs disabled (fontSize below the rPr kern threshold): the draw layer must not kern either */
  kerningOff?: boolean
  /** Text outline (<a:rPr><a:ln>, commonly used by WordArt) */
  outline?: { color: string; widthPx: number }
  /** Run outer shadow (px), drawn via canvas shadow props */
  shadow?: {
    color: string
    blurPx: number
    offsetX: number
    offsetY: number
    /** A perspective shadow (<a:outerShdw sx sy kx ky algn>): a transformed copy, not an offset one */
    scaleX?: number
    scaleY?: number
    skewXDeg?: number
    skewYDeg?: number
    algn?: string
  }
  /** WordArt gradient text fill (resolved stops; angleDeg 0 = left→right, 90 = top→bottom) */
  gradient?: { stops: Array<{ pos: number; color: string }>; angleDeg: number; scaled?: boolean }
  /** Run glow (zero-offset canvas shadow) */
  glow?: { color: string; blurPx: number }
  /** Run reflection: the renderer draws a faded mirrored copy below the baseline */
  reflection?: boolean
  /** Extra per-char spacing spread in by justify alignment (px); draw-only, the editor ignores it and doesn't store it */
  justifyExtraPx?: number
  /** Super/subscript baseline shift (px, positive = up; <a:rPr baseline>), already baked into baselineY */
  baselineShiftPx?: number
  /** Drawn rotated 90° clockwise (x/baselineY is the rotation anchor): Latin words in eaVert columns, or every glyph of a vert block */
  rotate90?: boolean
  /** Drawn rotated 90° counterclockwise (vert270 blocks; x/baselineY is the rotation anchor) */
  rotate270?: boolean
  /** Bullet glyph (non-body content injected by layout; text editors should skip it) */
  isBullet?: boolean
  /**
   * Withheld from the model: this run's words are marked, and `text` still holds
   * them — the canvas draws the real thing, only the model's view substitutes the
   * label. Set from the engine's `TextRun.redact`; layout splits a run into tokens,
   * so every token of a marked run carries the same label.
   */
  redact?: string
  /** Numbered bullet: its buAutoNum scheme (ribbon highlight / toggle semantics) */
  numType?: string
  /** Numbered bullet: the paragraph's explicit startAt (editing preview counts from it) */
  startAt?: number
  /** Picture bullet: image data URL drawn in a widthPx × ascentPx box on the baseline (text is ''; ascentPx is the image height, widthPx follows its aspect) */
  image?: string
  /**
   * The run is an equation, drawn as `image` in a widthPx box from ascentPx above the
   * baseline to descentPx below it; `text` is its one-line reading. One unit for the editor.
   */
  equation?: {
    descentPx: number
    /** the equation itself (the run's a14:m block), so a copy of the drawn unit is still the equation */
    xml: string
  }
  /** RTL direction-level run (Arabic/Hebrew): the renderer must set canvas direction=rtl so punctuation/neutral chars land on the far side */
  rtl?: boolean
  /** Source model run index (into Paragraph.runs); the editor uses it to merge fragments and trace back original formatting */
  srcRunIdx?: number
  /** The run is a dynamic field of this type (slidenum, datetime1…): `text` is what it shows now */
  field?: string
  /** The field's `a:fld id`: a copy pasted into other text is written with it, as PowerPoint pastes one */
  fieldId?: string
  /** Run hyperlink ("slide:N" or url, from TextRun.hyperlink); editor round-trips it, follow actions re-resolve live */
  link?: string
  /** The run font's real ascent (px); used by the renderer for baseline→top conversion (falls back to 0.8em) */
  ascentPx?: number
}

/** A laid-out line of text. */
export interface TextLine {
  runs: GlyphRun[]
  /** Line top y (px relative to the text box top-left) */
  top: number
  height: number
  /** Legacy: line advance when it exceeded height (external leading). The 1.2em
   *  PowerPoint line model folds everything into height; kept for stored decks. */
  advance?: number
  /** This line starts a model paragraph (false/absent = auto-wrap continuation of the previous one; the editor splits paragraphs on it) */
  paraStart?: boolean
  /** Trailing whitespace swallowed when wrapping (the editor re-adds a space when joining lines; hard breaks/CJK wrapping don't set it) */
  trailingSpace?: boolean
  /** The exact swallowed whitespace (spaces / U+3000 / tabs); absent on stored decks → a single space */
  trailingText?: string
  /** The line ends with an <a:br/> soft break; value = the sentinel run's model index (the editor round-trips soft breaks with it) */
  softBreakAfter?: number
  /** Paragraph horizontal alignment (editor display) */
  align?: 'left' | 'center' | 'right' | 'justify'
  /** Effective paragraph base direction is RTL (explicit a:pPr rtl or first-strong-character inference); ribbon/editor display state */
  rtl?: boolean
  /** Paragraph indent level (editor Tab multi-level list display) */
  level?: number
  /** Paragraph left margin in px (editor display: body text starts here, not at the inset edge) */
  marLPx?: number
  /** First-line indent in px (editor display; only applies when the paragraph has no bullet) */
  indentPx?: number
  /** On a paragraph's first line: its format in file units (Font / Paragraph dialogs) */
  para?: ParaFormat
  /** Baseline offset minus the line's ascent, signed (canvas baseline = top + leadAbove + ascent;
   *  positive when the line box is taller than the glyphs, negative when shorter — the editor overlay compensates) */
  leadAbove?: number
}

export interface ParaFormat {
  marLEmu: number
  indentEmu: number
  /** null = given as a percentage of the line */
  spaceBeforePt: number | null
  spaceAfterPt: number | null
  lineSpacingPct?: number
  lineExactPt?: number
  /** the runs' casing; 'mixed' when they differ */
  cap: 'none' | 'small' | 'all' | 'mixed'
  /** the runs' a:rPr spc in points; null when they differ */
  letterSpacingPt: number | null
  /** the runs' a:rPr kern in points (0 = off); undefined when none states one, null when they differ */
  kernPt?: number | null
}

export interface RenderTextLayout {
  lines: TextLine[]
  /** Insets (px) */
  insets: { l: number; t: number; r: number; b: number }
  /** Vertical alignment */
  anchor: 'top' | 'middle' | 'bottom'
  /** The text block is centred across the box as well (anchorCtr) */
  anchorCtr?: boolean
  /** Font scale actually applied by autofit (<1 when shrinking) */
  fontScale: number
  /** Line-spacing reduction actually applied by autofit (0-0.2, tied to the fontScale step) */
  lnSpcReduction?: number
  /** Total content height after layout (px), used for vertical alignment positioning */
  contentHeight: number
  /** Ink bottom (last baseline + descent, px): PowerPoint's basis for auto table row heights */
  inkBottom?: number
  /** bodyPr wrap (false = no wrapping, overflows the box; the editor also doesn't wrap) */
  wrap: boolean
  /** bodyPr autofit mode (noAutofit/normAutofit/spAutoFit), surfaced for the format pane */
  autofit?: 'none' | 'shrink' | 'resize'
  /** bodyPr numCol / spcCol when the text flows in more than one column, surfaced for the Columns dialog */
  columns?: { count: number; gapEmu: number }
  /** bodyPr vert. eaVert/wordArtVert: vertical column layout (lines = columns, right→left;
   * wordArtVert keeps Latin upright too). vert/vert270: whole-block rotation (lines keep
   * pre-rotation tops/heights; every run carries rotate90/rotate270). */
  vert?: 'eaVert' | 'vert' | 'vert270' | 'wordArtVert'
  /** WordArt text extrusion: glyphs get offset copies in this color behind them (px) */
  extrusion?: { color: string; dx: number; dy: number }
  /** WordArt envelope warp: the renderer bends glyphs along the preset's curves */
  txWarp?: { prst: string; adj?: Record<string, number> }
  /** <a:bodyPr> scene3d/sp3d as the file has it (3-D rotation and bevel of the text) */
  scene3d?: Scene3DProps
}

/** Connector/line endpoint arrow description (for rendering, sizes converted to px). */
export interface ArrowEndRender {
  /** Arrow type: triangle/stealth/diamond/oval/arrow (line arrow) */
  type: 'arrow' | 'triangle' | 'stealth' | 'diamond' | 'oval'
  /** Arrow width (px), the lateral dimension */
  widthPx: number
  /** Arrow length/depth (px), the longitudinal dimension */
  lengthPx: number
}

export interface ShapeRenderNode extends RenderNodeBase {
  type: 'shape' | 'text'
  /** Placeholder type (title/ctrTitle/subTitle/body/…); empty placeholders draw hint text on the canvas */
  placeholder?: string
  /** Insert > Text Box rather than Insert > Shape: the edit overlay must not center a fresh body */
  txBox?: boolean
  presetGeometry?: string
  /** Raw avLst adjust values (OOXML units) for the edit layer's adjust handles */
  adjust?: Record<string, number>
  /** Exact corner radius for roundRect-style geometry (px, computed from avLst adj; 50% of the min side = pill) */
  cornerRadiusPx?: number
  /** Point list of closed-polygon preset geometry (triangle/diamond/arrow…) (local px, drawn closed) */
  polygonPoints?: number[]
  /** SVG path (local px, d format): custGeom / arc-style presets, fill + stroke */
  pathData?: string
  /** Fill-only subpath (OOXML path stroke="0", e.g. an arc's pie sector) */
  fillPathData?: string
  /** Stroke-only subpath (OOXML path fill="none", e.g. arcs, brackets) */
  strokePathData?: string
  /** Subpath filled a shade darker than the shape and outlined (an action button's glyph) */
  shadePathData?: string
  /** Connector/straight line: polyline points (local px, flips baked in) + head/tail arrow descriptions */
  line?: {
    points: number[]
    /** Curve control points (bezier, 4 points per segment [cx1,cy1,cx2,cy2,x,y], relative to the polyline start) */
    bezier?: number[]
    headEnd?: ArrowEndRender
    tailEnd?: ArrowEndRender
    /** An end is joined to a shape (<a:stCxn>/<a:endCxn>) */
    connected?: true
  }
  fill: RenderFill
  /** <a:fillOverlay>: second fill drawn over the base with multiply blending */
  fillOverlay?: RenderFill
  /** Soft-edge feather radius (px) */
  softEdgePx?: number
  stroke?: RenderStroke
  shadow?: RenderShadow
  glow?: RenderGlow
  reflection?: RenderReflection
  /** scene3d+sp3d extrusion: pre-projected shaded faces (painter order) replacing the flat geometry */
  extrusion?: ExtrusionRender
  /** scene3d/sp3d as the file has it, for the edit layer (camera, bevel) */
  scene3d?: Scene3DProps
  text?: RenderTextLayout
}

export interface RenderInkStroke {
  /** RRGGBB */
  color: string
  /** brush size, px */
  widthPx: number
  heightPx: number
  highlighter?: true
  /** brush size as the file has it, EMU */
  brush: { width: number; height: number }
  /** alternating x, y */
  points: number[]
}

export interface PictureRenderNode extends RenderNodeBase {
  type: 'picture'
  /**
   * Withheld from the model. A picture, a video or an audio clip has no words to
   * redact: the point is that the model is not handed a reference it could fetch.
   * Note the render tree carries only `media`'s *kind* — `PictureRenderNode.media`
   * is `'video' | 'audio'`, never the target — so an external `r:link` URL does
   * not reach this layer at all. This flag is what keeps it from reaching the
   * model view.
   */
  redact?: string
  dataUrl?: string
  /** Opaque backdrop behind the image (OLE previews render on a white canvas; metafiles are often transparent) */
  bgColor?: string
  /** Read-only preview of an embedded OLE object (PowerPoint treats the frame as a shape, not a picture) */
  ole?: true
  /** Shape fill from the pic's own spPr, always drawn behind the (possibly translucent) image */
  fill?: RenderFill
  /** [dark, light] duotone colors applied to the picture pixels */
  duotone?: [string, string]
  /** scene3d/sp3d as the file has it, for the edit layer (camera, bevel) */
  scene3d?: Scene3DProps
  /** How that camera, depth and bevel are drawn; `box` stays the flat frame (selection, hit-testing) */
  projection?: PictureProjection
  /** Brightness/contrast applied to the picture pixels (-1..1 each) */
  lum?: { bright: number; contrast: number }
  /** clrChange applied to the picture pixels before duotone */
  clrChange?: { from: string; to: string }
  /** biLevel threshold (0-1) applied to the picture pixels after clrChange, before duotone */
  biLevel?: number
  /** Saturation (1 = 100%), colour temperature (K) and artistic effect; the image already shows them */
  imgEffects?: {
    saturation?: number
    colorTemp?: number
    artistic?: { name: string; trans?: number }
  }
  /** Picture shape-geometry clip (picture styles): three channels matching shape geometry; clip when any is set */
  clip?: { cornerRadiusPx?: number; polygonPoints?: number[]; pathData?: string }
  /** Source image crop ratios (0..1, how much each side is cropped) */
  srcRect?: { l: number; t: number; r: number; b: number }
  /** Whole-image opacity (0..1; default 1) */
  opacity?: number
  /** Soft-edge feather radius (px) */
  softEdgePx?: number
  /** Audio/video (the image is the poster frame): the render layer overlays a play/speaker badge */
  media?: 'video' | 'audio'
  /** A 3D model (the image is its latest rendering): am3d:rot, 60,000ths of a degree */
  model3d?: { ax: number; ay: number; az: number }
  /** Ink read from an InkML part (the image is its fallback picture): strokes in px from the box's corner */
  ink?: RenderInkStroke[]
  stroke?: RenderStroke
  shadow?: RenderShadow
  glow?: RenderGlow
  reflection?: RenderReflection
  /** Source element cNvPr name (the edit layer identifies its own elements, e.g. freehand ink) */
  name?: string
  /** Source element cNvPr descr payload (freehand ink vector points etc.) */
  descr?: string
}

export interface GroupRenderNode extends RenderNodeBase {
  type: 'group'
  /** children boxes are in group-local coords (relative to the group top-left); ext/chExt scaling is baked into the geometry */
  children: RenderNode[]
  /**
   * ext/chExt scaling (group box size / child coordinate system size). Already baked into
   * children boxes at build time; the render container must **not** apply it again. Kept only
   * for the edit pipeline to convert between local px and child EMU.
   */
  childScaleX?: number
  childScaleY?: number
  /**
   * A real diagram in one of this app's layouts, drawn as a group: one object whose
   * children are a picture of its items. The items are edited as a list, not in place.
   */
  smartArt?: {
    /** empty for a layout this app has no geometry for */
    layout: string
    /** only the text of the items can be changed: a diagram in such a layout */
    textOnly?: boolean
    items: SmartArtTextItem[]
    /** where each item that has a shape of its own is drawn, in group-local px */
    nodes: Array<{
      path: number[]
      x: number
      y: number
      w: number
      h: number
      rot?: number
      /** the shape that holds the item's text */
      own?: true
      /** that shape lists other lines too */
      more?: true
    }>
    /** the id of each item, in the order of the outline: names an item whatever its place */
    ids: string[]
    /** the ids of the items that are assistants */
    assts?: string[]
    /** runs right to left */
    rtl?: true
    /** the theme accent it is coloured in */
    accent?: number
    /** the choice of Change Colors and of SmartArt Styles its parts are, where they are one */
    colors?: string
    style?: string
    /** its pictures are recoloured with it */
    recolor?: true
    /** the places for pictures, in group-local px; no path for the diagram's one place */
    slots?: Array<{ path?: number[]; x: number; y: number; w: number; h: number; filled: boolean }>
  }
}

export interface SmartArtTextItem {
  text: string
  children?: SmartArtTextItem[]
}

export interface ChipRenderNode extends RenderNodeBase {
  type: 'placeholder-chip'
  kind: string // chart/table/smartart/...
  label: string
}

/** A positioned table cell (coordinates relative to the table top-left, px; merged placeholder cells aren't emitted). */
export interface TableCellRender {
  x: number
  y: number
  w: number
  h: number
  /** Model coordinates (rows[row][col], col is the tc index, not the logical column), for edit write-backs */
  row: number
  col: number
  /** Merge anchor span (>1 means splittable; default 1) */
  gridSpan?: number
  rowSpan?: number
  fill: RenderFill
  /** Border lines on the four sides (default none) */
  borders?: { l?: RenderStroke; r?: RenderStroke; t?: RenderStroke; b?: RenderStroke }
  /** <a:cell3D> bevel bands drawn over the (already darkened) fill */
  bevel?: import('./cell-bevel').CellBevelRender
  text?: RenderTextLayout
}

export interface TableRenderNode extends RenderNodeBase {
  type: 'table'
  cells: TableCellRender[]
  /** Table-style <a:tblBg>: drawn under the cells (alpha band fills composite over it) */
  bgFill?: TableCellRender['fill']
  /** Grid line offsets relative to the box (px): gridX has nCols+1 entries, gridY nRows+1.
      gridX stays in logical column order; when rtl is set, visual x = table width − gridX. */
  gridX: number[]
  gridY: number[]
  /** tblPr rtl="1": cell geometry is mirrored (logical column 1 rendered rightmost) */
  rtl?: boolean
  /** tblPr header-row / banded-row toggles (for the Ribbon "Table Design" display) */
  styleFlags?: { firstRow: boolean; bandRow: boolean }
}

// ── Charts (precomputed draw primitives, coordinates relative to the chart box top-left, px) ──

export interface ChartLabel {
  text: string
  /** Text top-left */
  x: number
  y: number
  fontSizePx: number
  color: string
  bold?: boolean
  italic?: boolean
  /** Chart text typeface (ChartModel.fontFamily); unset = the renderer's Calibri stack */
  fontFamily?: string
  /** Rotation angle (e.g. -90 for a value-axis title) */
  rotationDeg?: number
  /** <a:rPr spc> letter spacing (px after each char) */
  letterSpacingPx?: number
  /** Data-label box (c:dLbls/c:spPr): fill / outline color and the measured text width it wraps */
  fill?: string
  stroke?: string
  w?: number
}

/** Current chart style (for the Ribbon "Chart Design" display; kind aligns with EditChartOp.kind). */
export interface ChartStyleInfo {
  kind:
    | 'bar'
    | 'bar3D'
    | 'barStacked'
    | 'line'
    | 'area'
    | 'pie'
    | 'pie3D'
    | 'doughnut'
    | 'scatter'
    | 'radar'
    | 'comboBarLine'
    | 'funnel'
    | 'sunburst'
    | 'treemap'
    | 'waterfall'
    | 'histogram'
    | 'pareto'
    | 'boxWhisker'
    | 'surface'
    | 'unknown'
  /** The Change Chart Type entry this chart is (tells a horizontal bar and a 100% stacked
   *  column from `kind`'s parents); absent when no entry describes it */
  presetKind?:
    | Exclude<ChartStyleInfo['kind'], 'unknown' | 'surface'>
    | 'barH'
    | 'barHStacked'
    | 'barHPercentStacked'
    | 'barPercentStacked'
    | 'lineStacked'
    | 'linePercentStacked'
    | 'lineNoMarkers'
    | 'lineStackedNoMarkers'
    | 'linePercentStackedNoMarkers'
    | 'lineMarkers'
    | 'lineStackedMarkers'
    | 'linePercentStackedMarkers'
    | 'scatterMarkers'
    | 'scatterSmoothMarkers'
    | 'scatterSmooth'
    | 'scatterStraightMarkers'
    | 'scatterStraight'
    | 'comboBarLinePrimary'
    | 'comboBarLineSecondary'
    | 'comboAreaColumn'
    | 'areaStacked'
    | 'areaPercentStacked'
    | 'bubble'
    | 'stockHLC'
    | 'stockOHLC'
    | 'surface3D'
    | 'surfaceWireframe3D'
    | 'contour'
    | 'contourWireframe'
    | 'bar3DStacked'
    | 'bar3DPercentStacked'
    | 'bar3DStandard'
    | 'barH3D'
    | 'barH3DStacked'
    | 'barH3DPercentStacked'
    | 'line3D'
    | 'area3D'
    | 'area3DStacked'
    | 'area3DPercentStacked'
    | 'bubble3D'
  legendPos: 'b' | 't' | 'l' | 'r' | 'none'
  dataLabels: boolean
  /** Which marks are labelled, with what and where; absent for the plain values of every series */
  dataLabelSpec?: {
    on: 'all' | 'lastSeries' | 'lastPoint'
    value?: boolean
    seriesName?: boolean
    categoryName?: boolean
    percent?: boolean
    pos?: 'inEnd' | 'ctr' | 'r'
  }
  valAxisTickOut?: boolean
  catAxisTickOut?: boolean
  catAxisHidden?: boolean
  catAxisLineHidden?: boolean
  dropLines?: boolean
  hiLowLines?: boolean
  gridlines: boolean
  minorGridlines?: boolean
  /** Gridlines standing on the category axis (the X axis of an X Y chart) */
  catGridlines?: boolean
  catMinorGridlines?: boolean
  /** A doughnut's hole, percent of its diameter */
  holeSizePct?: number
  dataTable?: boolean
  title?: string
  /** What PowerPoint titles the chart when it has no title of its own: a pie's series name */
  autoTitle?: string
  catAxisTitle?: string
  valAxisTitle?: string
  gapWidthPct?: number
  overlapPct?: number
  valAxisHidden?: boolean
}

export interface ChartRenderNode extends RenderNodeBase {
  type: 'chart'
  /** Inserted by this app (cNvPr descr="aislides-chart"): chart editing enabled; passthrough charts lack this flag */
  appCreated?: boolean
  styleInfo?: ChartStyleInfo
  /** Whole-chart background (chartSpace spPr, e.g. picture fill) drawn under all primitives */
  bgFill?: RenderFill
  /** Whole-chart frame border (chartSpace spPr ln) drawn over all primitives */
  border?: { color: string; widthPx: number }
  /** Plot-area fill/border rectangle, drawn under the gridlines */
  plotRect?: {
    x: number
    y: number
    w: number
    h: number
    fill?: RenderFill
    borderColor?: string
    borderWidthPx?: number
  }
  /** Gridlines / axis lines */
  gridLines: Array<{
    x1: number
    y1: number
    x2: number
    y2: number
    color: string
    dash?: number[]
    widthPx?: number
  }>
  axisLines: Array<{
    x1: number
    y1: number
    x2: number
    y2: number
    color: string
    widthPx: number
  }>
  /** Tick / category / legend / axis-title text */
  labels: ChartLabel[]
  /** Bars */
  bars: Array<{ x: number; y: number; w: number; h: number; color: string; fill?: RenderFill }>
  /** Polylines (points is flat [x0,y0,x1,y1,...]); closed+fill for filled radar charts etc. */
  polylines: Array<{
    points: number[]
    color: string
    widthPx: number
    smooth?: boolean
    closed?: boolean
    fill?: string
    dash?: number[]
  }>
  /** Data-point markers (circles) */
  markers: Array<{ x: number; y: number; r: number; color: string }>
  /** Legend swatches */
  swatches: Array<{ x: number; y: number; w: number; h: number; color: string }>
  /** Freeform filled paths (SVG data), painter's order — pseudo-3D pie rims / bar extrusion faces */
  paths?: Array<{ d: string; fill: string; stroke?: string; strokeWidthPx?: number; dy?: number }>
  /** Pie/doughnut wedges (angles: 12 o'clock = -90°, clockwise, Konva Arc semantics) */
  wedges?: Array<{
    cx: number
    cy: number
    outerR: number
    innerR: number
    startDeg: number
    sweepDeg: number
    color: string
    /** Outline-only wedge (c:dPt noFill); color then only feeds the legend swatch */
    noFill?: boolean
    /** Per-point outline; undefined = default hairline white separator */
    stroke?: string
    strokeWidthPx?: number
  }>
  /** The data marks a click can pick (bars, pie wedges, the points, lines and areas of a
   *  series), each with the data row and the point it stands for; nothing is drawn from these */
  picks?: ChartPick[]
}

export type ChartPick = {
  row: number
  pt: number
  /** What a fill can colour through this mark: only its series, or nothing. Absent: the
   *  series and the point alike */
  fill?: 'series' | 'none'
} & (
  | { x: number; y: number; w: number; h: number }
  | {
      cx: number
      cy: number
      outerR: number
      innerR: number
      startDeg: number
      sweepDeg: number
    }
  /** A data point: a marker or a bubble of radius `r`, 0 where nothing marks the point */
  | { px: number; py: number; r: number }
  /** The half of a series line nearer to the point, `tol` its width */
  | { x1: number; y1: number; x2: number; y2: number; tol: number }
  /** The part of an area nearer to the point, as x, y pairs */
  | { poly: number[] }
)

export type RenderNode =
  | ShapeRenderNode
  | PictureRenderNode
  | GroupRenderNode
  | TableRenderNode
  | ChartRenderNode
  | ChipRenderNode

export interface RenderSlide {
  widthPx: number
  heightPx: number
  /** Viewport scale (fitWidthPx / slide baseline px width) — geometry coordinates already include it */
  scale: number
  background: RenderFill
  /** The slide carries its own <p:bg> override (enables "reset background") */
  bgOwn?: boolean
  /** <p:sld showMasterSp="0">: master/layout background graphics hidden on this slide */
  bgGraphicsHidden?: boolean
  nodes: RenderNode[]
  /** Hidden slide (<p:sld show="0">): thumbnails get a badge, skipped during presentation */
  hidden?: boolean
  /** Slide part path (ppt/slides/slideN.xml): stable identity across insert/delete/reorder */
  partPath?: string
}

// Convenience type re-exports (for internal render logic)
export type { Fill, Stroke }
