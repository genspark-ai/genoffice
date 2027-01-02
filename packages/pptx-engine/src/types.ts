/**
 * pptx-engine data model
 *
 * Design principles:
 * 1. The in-house model is the core asset (Canva-style): rendering / editing /
 *    saving all revolve around it.
 * 2. Byte-level fidelity: every parseable element carries a dual anchor —
 *    `slideXmlRange` (original XML byte range) + `originalXml` (original slice).
 *    On save, untouched elements pass through as their original bytes.
 * 3. Inheritance chain pre-resolved: elements carry `resolved` final styles
 *    (merged slide→layout→master→theme); the render layer uses them directly and
 *    never walks inheritance. The original pptx's layout/master/theme are never
 *    written back.
 * 4. Risky content is passthrough: only a placeholder is shown, original bytes
 *    pass through on save.
 *
 * Coordinate unit: EMU (English Metric Unit, 1 inch = 914400 EMU, 1 px@96dpi = 9525 EMU).
 * Angle unit: 60000ths of a degree (OOXML native), with a convenience `deg` field.
 */
import type { DgmLayoutKey } from './dgm-model'

// ── Geometry ───────────────────────────────────────────────────────────

export interface EmuRect {
  /** Top-left x (EMU), relative to the containing coordinate system (slide or owning group's child coords) */
  x: number
  /** Top-left y (EMU) */
  y: number
  /** Width (EMU) */
  cx: number
  /** Height (EMU) */
  cy: number
}

export interface Transform {
  offset: EmuRect
  /** Rotation in 1/60000 degree units; deg = rot / 60000 */
  rot: number
  flipH: boolean
  flipV: boolean
}

// ── Color / fill / stroke (inheritance resolved to final values) ────────

/** Resolved final color: uniform #RRGGBB(AA) or 'none' */
export type ResolvedColor = string

export type Fill =
  | { type: 'none' }
  | { type: 'solid'; color: ResolvedColor }
  | {
      type: 'gradient'
      stops: Array<{ pos: number; color: ResolvedColor }>
      angle?: number
      /** <a:lin scaled="1">: the angle stretches with the fill box aspect (45° runs corner-to-corner) */
      scaled?: boolean
      /** <a:path path>: circle/rect/shape = radial/path gradient (linear by default) */
      path?: 'circle' | 'rect' | 'shape'
      /** <a:fillToRect> insets as fractions (may exceed 0..1); defines the gradient focus */
      fillTo?: { l: number; t: number; r: number; b: number }
      /** <a:tileRect> insets as fractions; negative values grow the gradient tile past the shape */
      tileRect?: { l: number; t: number; r: number; b: number }
    }
  | {
      type: 'image'
      mediaRef: string
      mode?: 'stretch' | 'tile'
      /** <a:blip><a:alphaModFix amt> (0-1, translucent picture fills e.g. washed-out backgrounds) */
      alpha?: number
      /** <a:stretch><a:fillRect> insets as fractions: the image maps into this subrect of the shape */
      fillRect?: { l: number; t: number; r: number; b: number }
      /** <a:blip><a:duotone>: [dark, light] colors mapped over image luminance (theme texture backgrounds) */
      duotone?: [string, string]
      /** <a:blip><a:clrChange>: pixels matching `from` are replaced with `to` (#RRGGBB or #RRGGBBAA; alpha 0 = color-to-transparent) */
      clrChange?: { from: string; to: string }
      /** <a:blip><a:lum>: legacy brightness/contrast picture adjustment (-1..1 each) */
      lum?: { bright: number; contrast: number }
      /** <a:blip><a:biLevel thresh>: luminance >= thresh (0-1) renders white, below black */
      biLevel?: number
      /** <a:tile>: offsets (EMU), scale fractions and anchor alignment of the tile grid */
      tile?: { tx: number; ty: number; sx: number; sy: number; algn: string }
    }
  | { type: 'pattern'; fg: ResolvedColor; bg: ResolvedColor; preset: string }

/** OOXML arrowhead size: sm/med/lg (width or length direction), med by default */
export type ArrowEndSize = 'sm' | 'med' | 'lg'

/** Line-end arrow decoration (<a:headEnd>/<a:tailEnd>) */
export interface ArrowEnd {
  /** Arrowhead type */
  type: 'arrow' | 'triangle' | 'stealth' | 'diamond' | 'oval' | 'none'
  /** Width size (horizontal, med by default) */
  w?: ArrowEndSize
  /** Length size (vertical/depth, med by default) */
  len?: ArrowEndSize
}

export interface Stroke {
  fill: Fill
  /** Line width (EMU) */
  width: number
  dash?: string
  cap?: 'flat' | 'round' | 'square'
  /** Line join <a:round>/<a:bevel>/<a:miter> (omitted when absent) */
  join?: 'round' | 'bevel' | 'miter'
  /** Compound line type (<a:ln cmpd>, single when absent) */
  compound?: 'sng' | 'dbl' | 'thickThin' | 'thinThick' | 'tri'
  /** Line head decoration <a:headEnd> (omitted when absent or none) */
  headEnd?: ArrowEnd
  /** Line tail decoration <a:tailEnd> (omitted when absent or none) */
  tailEnd?: ArrowEnd
}

/** Glow <a:glow>: color + radius (EMU) */
export interface GlowEffect {
  color: ResolvedColor
  radius: number
}

/** Reflection <a:reflection>: flipped fading copy below the shape */
export interface ReflectionEffect {
  /** Blur radius (EMU) */
  blurRad: number
  /** Opacity at the touching edge (0..1, <a:reflection stA>) */
  startA: number
  /** Fade extent as a fraction of the shape (0..1, <a:reflection endPos>) */
  endPos: number
  /** Offset distance (EMU) */
  dist: number
  /** Opacity where it ends (0..1, <a:reflection endA>; 0 when the file states none) */
  endA?: number
}

/** Outer or inner shadow (<a:outerShdw> / <a:innerShdw>; the most common effectLst entries) */
export interface ShadowEffect {
  color: ResolvedColor
  /** Blur radius (EMU) */
  blurRad: number
  /** Offset distance (EMU) */
  dist: number
  /** Direction (degrees, clockwise, 0 = right) */
  dirDeg: number
  /** <a:innerShdw> (shadow cast inside the shape edges) instead of <a:outerShdw> */
  inner?: boolean
  /** Perspective outerShdw silhouette scale (1 = 100%; sy may be negative = flipped) */
  sx?: number
  sy?: number
  /** Perspective outerShdw silhouette skew (degrees) */
  kxDeg?: number
  kyDeg?: number
  /** Shadow alignment anchor (<a:outerShdw algn>, e.g. 'b', 'bl', 'br') */
  algn?: string
}

// ── Text ───────────────────────────────────────────────────────────────

/** A run of contiguous same-format text (maps to <a:r>); line breaks/soft returns split into separate runs or paragraphs */
/** Where a run's displayed style values were inherited from (`slides read` reports them). */
export interface RunStyleSource {
  fontSize: string
  fontFamily: string
  color: string
  bold: string
  italic: string
}

export interface TextRun {
  text: string
  /**
   * Verbatim paragraph child that is not an <a:r> (an <mc:AlternateContent> math
   * block); `text` is its plain-text fallback for layout and display, save emits
   * these bytes unchanged.
   */
  rawXml?: string
  /** provenance of fontSize / fontFamily / color / bold / italic: 'run', 'paragraph defRPr', 'shape lstStyle', 'layout placeholder', 'master bodyStyle', 'theme minor', … */
  styleSrc?: RunStyleSource
  bold?: boolean
  /** Run has no explicit b (bold resolved from inheritance); rebuild/patch omits b to keep the master/layout linkage */
  boldImplicit?: boolean
  italic?: boolean
  /** Run has no explicit i (see boldImplicit) */
  italicImplicit?: boolean
  underline?: boolean
  /** Original underline style (sng/dbl/wavy…); underline is the display boolean, write-back restores from this */
  underlineStyle?: string
  strike?: boolean
  /** Original strikethrough style (sngStrike/dblStrike); strike is the display boolean, write-back restores from this */
  strikeStyle?: string
  /** Original rPr carried an explicit u="none" — an override of inherited underline the rebuild path must re-emit */
  underlineExplicitNone?: boolean
  /** Underline colour from <a:uFill><a:solidFill> (absent = the underline follows the text colour) */
  underlineColor?: ResolvedColor
  /** The underline colour or the East Asian face was set this session: the patch path writes
   *  the a:uFill / a:ea child, which it otherwise leaves as the file has it */
  underlineColorDirty?: boolean
  eaFontDirty?: boolean
  /** With eaFontDirty: the Latin face changed in the same step and is written first */
  latinFontDirty?: boolean
  /**
   * Withheld from the model: `label` is the only part a model ever sees, in
   * place of this run's words. The words themselves stay in the document and in
   * the file — a run is a mark over real text, never a replacement for it.
   *
   * It is stored on the model rather than left to ride along in the XML because
   * two save paths discard anything they do not model: the structural rebuild
   * (`rebuildTxBody`, taken when the run count changes) regenerates `<a:rPr>`
   * from scratch, and the patch path rewrites `u`/`b`/`i`/`sz` from the model.
   * Verified against this engine, not assumed: an `<a:extLst>` left in the
   * original `<a:rPr>` survives an in-place text patch but is lost on rebuild.
   *
   * `underline` is the visible half and is NOT free: the patch path writes
   * `u="none"` for a run whose model does not carry it, so applying a
   * redaction must also set `underline` or the mark becomes invisible.
   */
  redact?: string
  /** Original rPr carried strike="noStrike" (see underlineExplicitNone) */
  strikeExplicitNone?: boolean
  /** Explicit cap attribute verbatim (incl. "none"); `cap` below holds the resolved display value, which may be inherited */
  capExplicit?: string
  /** Verbatim color node of the run's explicit solidFill when it is not a plain srgbClr
   * (schemeClr/prstClr/sysClr/… or srgbClr with modifiers). The rebuild path re-emits it
   * instead of baking the resolved display value in; cleared when the user changes the color. */
  colorNodeXml?: string
  /** Font size (pt) */
  fontSize?: number
  /** Run has no explicit sz (inherits); rebuild/injected rPr omits sz to avoid baking in the master font size */
  fontSizeImplicit?: boolean
  /** Letter spacing <a:rPr spc> (pt, may be negative; PowerPoint stores 1/100pt) */
  letterSpacing?: number
  /** spc the run takes from its paragraph/level defRPr when it has none of its own (pt); display only, never written back */
  letterSpacingInherited?: number
  /** Kerning threshold <a:rPr kern> (pt): kern pairs apply only at fontSize ≥ this; 0 = never.
   *  Absent = PowerPoint's 12 pt default (probe-measured: 18 pt kerns, 10 pt does not). */
  kern?: number
  /** Font family (final font name after theme inheritance, for render/editor display) */
  fontFamily?: string
  /** Resolved a:latin family when fontFamily came from the ea/cs bucket: PowerPoint draws the
   *  run's Latin characters with it (prod_026: "ISO 45001" inside Hangul runs sets in Calibri) */
  latinFamily?: string
  /**
   * CJK script hint for substituting fontFamily when it is missing, mirroring
   * PowerPoint: the run's altLang/lang CJK tag wins (prod_043: KR font declared
   * charset=134 but altLang="ko-KR" → Malgun), else the @charset declared on the
   * picked rPr font bucket (prod_079: JP-named font, no altLang, charset=134
   * GB2312 → Microsoft YaHei). Name classification is only the last resort.
   */
  fontScriptHint?: 'ja' | 'ko' | 'sc' | 'tc'
  /**
   * The run's East Asian language: its own altLang/lang, else the nearest inherited level
   * default that carries a lang. 'none' = tagged with a non-East-Asian language (en-US);
   * absent = no tag on the run or anywhere in its inheritance chain. PowerPoint for Mac with
   * a Korean UI applied no East Asian rules to such text (a deck with no lang anywhere broke
   * Hangul mid-word, like en-US), so layout applies none unless the host passes
   * `defaultEaLang`. PowerPoint picks East Asian line-breaking rules by this tag, not by the
   * characters (PowerPoint for Mac probes):
   * - kinsoku and hanging punctuation use the language's own character sets, and en-US
   *   text has none ("。" may start a line);
   * - space-delimited Hangul words stay whole only in Korean-tagged text (an en-US run
   *   breaks inside the last word that does not fit);
   * - latinLnBrk="1" splits Latin words mid-word except in Korean-tagged text, where it
   *   splits Hangul words instead.
   */
  eaLang?: 'ja' | 'ko' | 'sc' | 'tc' | 'none'
  /** The run's own rPr lang / altLang, written back when the run is regenerated so an edit
   *  does not strip the language its line breaking depends on. */
  lang?: string
  altLang?: string
  /** a:rPr noProof: the spelling check leaves the run alone */
  noProof?: boolean
  /**
   * Original <a:latin>/<a:ea> typeface text (incl. +mj-lt/+mn-ea theme refs).
   * Present = the user has not changed the font: patches keep the original bytes
   * and regeneration writes the original values back, so CJK/Latin dual fonts and
   * theme linkage survive; cleared when the user changes the font (along with
   * fontImplicit)
   */
  latinFont?: string
  eaFont?: string
  /** Original <a:cs> typeface (complex-script bucket), written back on the rebuild path */
  csFont?: string
  /** Run has no explicit font declaration (inherits/theme); patches don't inject latin/ea when the font is unchanged */
  fontImplicit?: boolean
  /** Textless marker synthesized from <a:endParaRPr> (empty paragraph): its props belong to the paragraph mark and are never written back as run props */
  paraMark?: boolean
  /**
   * Effective character casing ('all' | 'small', explicit rPr cap or inherited from
   * placeholder styles). Display-only: the render layer uppercases; never written back.
   */
  cap?: string
  color?: ResolvedColor
  /** Text highlight color <a:rPr><a:highlight> (drawn as a background behind the run) */
  highlight?: ResolvedColor
  /** color is display-only (from schemeClr/inheritance, not an explicit run srgbClr);
   * the patch path won't write srgbClr from it, avoiding baking in theme colors and breaking theme switches */
  colorFollowsTheme?: boolean
  /** rPr has no solidFill at all (color purely inherited); the rebuild path writes no fill.
   * Explicit schemeClr is not included here (materialized as srgbClr on rebuild to keep visuals) */
  colorInherited?: boolean
  /** Superscript/subscript baseline offset (%) */
  baseline?: number
  /** Hyperlink target, rId resolved at parse: external url, or "slide:N" (0-based) for in-doc jumps */
  hyperlink?: string
  /** Run-level <a:hlinkClick> original r:id/action/tooltip (written back verbatim; absent on a run
   * whose hyperlink was set this session until ensureRunLinkRels allocates the relationship) */
  hyperlinkRId?: string
  hyperlinkAction?: string
  hyperlinkTooltip?: string
  /** underline=true came from hlink styling, not an explicit u attr; write-back never emits u from it */
  underlineImplicit?: boolean
  /** Dynamic field <a:fld type="…"> (slidenum/datetime…); text is the cached value */
  field?: string
  /** The field's id as the file gives it (a braced GUID); a field made here gets a new one on write */
  fieldId?: string
  /** The field came in a paste from other text: PowerPoint writes it with an empty <a:pPr/> */
  fieldCopied?: boolean
  /** Text outline <a:rPr><a:ln> (common in WordArt); width in EMU */
  outline?: {
    color: ResolvedColor
    widthEmu: number
    /** the file states no width (PowerPoint's own form for a colour picked on plain text): none is written back */
    noWidth?: boolean
  }
  /** the outline comes from an inherited list style, not the run: it is drawn, never written on the run */
  outlineInherited?: boolean
  /** the outline was set or removed by an edit: write it back instead of keeping the original bytes */
  outlineDirty?: boolean
  /** Run-level outer shadow (<a:rPr>/defRPr <a:effectLst><a:outerShdw>) */
  shadow?: ShadowEffect
  /** WordArt gradient text fill (<a:rPr><a:gradFill>); color keeps a mid-stop fallback */
  gradient?: {
    stops: Array<{ pos: number; color: ResolvedColor }>
    angle?: number
    scaled?: boolean
  }
  /** Run-level glow (<a:rPr><a:effectLst><a:glow>) */
  glow?: GlowEffect
  /** Run-level reflection (<a:rPr><a:effectLst><a:reflection>), rendered as a faded mirror */
  reflection?: boolean
  /** effects set or removed by an edit, applied to the run's <a:effectLst> on write-back */
  effectsPatch?: import('./effects-xml').EffectLstPatch
}

export type TextAlign = 'left' | 'center' | 'right' | 'justify'

/**
 * Modeled subset of <a:pPr><a:defRPr> (see Paragraph.defRPr). Typefaces keep the raw
 * attribute (incl. +mn-lt/+mj-ea theme references); the color is resolved for display
 * and materialized as srgbClr on rebuild, like run colors.
 */
export interface ParagraphDefaultRunProps {
  /** sz (pt) */
  fontSize?: number
  bold?: boolean
  italic?: boolean
  /** cap: 'all' | 'small' | 'none' */
  cap?: string
  /** spc (pt) */
  letterSpacing?: number
  color?: ResolvedColor
  /** Raw <a:solidFill> child (schemeClr/prstClr/srgbClr+mods) captured verbatim so a rebuild
   *  re-emits the theme link and modifiers instead of baking the computed srgbClr. */
  colorNodeXml?: string
  latinFont?: string
  eaFont?: string
  csFont?: string
}

export interface Paragraph {
  runs: TextRun[]
  /**
   * How many leading runs are still the ones the file has at their places (absent = all).
   * With fewer than `runs`, this paragraph is rebuilt and its neighbours are not.
   */
  keptRuns?: number
  align?: TextAlign
  /** provenance of align: 'paragraph' or the inheritance layer */
  alignSrc?: string
  /** Paragraph base direction (a:pPr rtl): true = RTL base, false = explicit LTR base, absent = inferred from the first strong character */
  rtl?: boolean
  /** Effective East Asian hanging-punctuation switch (own pPr, else lstStyle/master level); absent = PowerPoint default, on */
  hangingPunct?: boolean
  /** <a:pPr latinLnBrk="1"> ("allow Latin text to wrap in the middle of a word"): Hangul words then break per syllable like CJK; absent = word wrap */
  latinLnBrk?: boolean
  /** <a:pPr eaLnBrk="0"> switches off East Asian line-break rules (kinsoku: no closing mark at a line start, no opening bracket at a line end) */
  eaLnBrk?: boolean
  /** Indent level (bullet level) */
  level?: number
  /** Line spacing (%, 100 = single) or absolute (pt, via lineExact) */
  lineHeight?: number
  lineExact?: number
  /** Space before/after (pt, spcPts) or as a percentage of single line height (spcPct, 100 = one line) */
  spaceBefore?: number
  spaceAfter?: number
  spaceBeforePct?: number
  spaceAfterPct?: number
  bullet?: {
    type: 'none' | 'char' | 'number' | 'blip'
    char?: string
    /** <a:buBlip> picture bullet: media zip path (resolved through the part's rels) */
    mediaRef?: string
    /** <a:buBlip><a:blip r:embed>: kept so a rebuild re-emits the same relationship */
    blipEmbedId?: string
    color?: ResolvedColor
    /** Raw <a:buClr> child captured verbatim (schemeClr/prstClr/srgbClr+mods) so a rebuild
     *  keeps the theme link instead of baking the computed srgbClr. */
    colorNodeXml?: string
    /** <a:buFont> typeface (symbol fonts like Wingdings) */
    font?: string
    /** <a:buSzPct> (%, 100 = same size as text) */
    sizePct?: number
    /** <a:buSzPts> absolute glyph size (pt); wins over sizePct */
    sizePt?: number
    /** <a:buAutoNum type> (arabicPeriod/romanLcParen…) */
    numType?: string
    /** <a:buAutoNum startAt>: first number of the sequence (default 1) */
    startAt?: number
  }
  /** Paragraph left indent marL (EMU) */
  marL?: number
  /** Paragraph right indent marR (EMU) */
  marR?: number
  /** First-line indent (EMU, negative = hanging indent, common with bullets) */
  indent?: number
  /** <a:tabLst> custom tab stops (EMU from the text-frame left inset; laid out as left stops) */
  tabStops?: Array<{ pos: number; algn?: string }>
  /** <a:pPr defTabSz>: default tab grid (EMU, PowerPoint default 914400 = 1") */
  defTabSz?: number
  /**
   * Paragraph-level default run properties <a:pPr><a:defRPr>. PowerPoint resolves a
   * run attribute as run rPr → this node → lstStyle/placeholder/master chain, so
   * runs missing sz/b/fill take them from here (python-pptx `paragraph.font`, WPS
   * exports). Parsed for display inheritance and written back by the rebuild path
   * so the runs keep their look after a structural edit.
   */
  defRPr?: ParagraphDefaultRunProps
  /**
   * Which paragraph properties come from an explicit <a:pPr> (rather than display
   * values inherited from lstStyle/placeholder/master). The rebuild path writes
   * only explicit items to avoid baking in inheritance; paragraphs produced by
   * parse always have this field, newly created elements may omit it (omitted =
   * all treated as explicit). Set the matching bit when the user edits a property.
   */
  pPrExplicit?: {
    align?: boolean
    lnSpc?: boolean
    spcBef?: boolean
    spcAft?: boolean
    bullet?: boolean
    marL?: boolean
    marR?: boolean
    indent?: boolean
    tabLst?: boolean
    defTabSz?: boolean
    hangingPunct?: boolean
    latinLnBrk?: boolean
    eaLnBrk?: boolean
  }
}

/** Text-box body-level properties */
export interface TextBody {
  paragraphs: Paragraph[]
  /** Vertical alignment */
  anchor?: 'top' | 'middle' | 'bottom'
  /** <a:bodyPr anchorCtr="1">: center the text block's bounding box horizontally */
  anchorCtr?: boolean
  /** Insets (EMU): left/top/right/bottom */
  insets?: { l: number; t: number; r: number; b: number }
  /** Autofit: none | shrink font to fit | resize box */
  autofit?: 'none' | 'shrink' | 'resize'
  /** <a:normAutofit fontScale>: font-shrink ratio precomputed by PowerPoint (0-1), used directly for rendering */
  fontScale?: number
  /** <a:normAutofit lnSpcReduction>: line-spacing reduction ratio (0-1, at most 0.2) */
  lnSpcReduction?: number
  wrap?: boolean
  /** <a:bodyPr vert>: vertical text (Japanese tategaki etc.). Read-only display — write-back keeps original bodyPr bytes */
  vert?: 'eaVert' | 'vert' | 'vert270' | 'wordArtVert'
  /** <a:bodyPr numCol>: body text flows across N columns (fill one, then the next) */
  numCol?: number
  /** <a:bodyPr spcCol>: gap between columns (EMU) */
  spcCol?: number
  /** <a:bodyPr><a:scene3d>+<a:sp3d>: WordArt text extrusion (camera angles in degrees) */
  extrusion3d?: { color: ResolvedColor; depthEmu: number; latDeg: number; lonDeg: number }
  /** <a:bodyPr><a:prstTxWarp>: WordArt envelope warp */
  txWarp?: { prst: string; adj?: Record<string, number> }
  /** <a:bodyPr><a:scene3d>/<a:sp3d>: 3-D rotation and bevel of the text */
  scene3d?: Scene3D
}

// ── Elements ───────────────────────────────────────────────────────────

export type ElementType =
  | 'text' // text box (may be text-only, no fill)
  | 'shape' // autoshape (may carry text)
  | 'picture' // picture
  | 'group' // group
  | 'table' // table (a:tbl inside a graphicFrame; read-only render, saved as original bytes)
  | 'chart' // chart (graphicFrame referencing a chart part; read-only render, saved as original bytes)
  | 'passthrough' // protected block (smartart/ole/connector/animation anchor etc., display-only for now)

/** Dual anchor — the core of byte-level fidelity */
export interface ByteAnchor {
  /** Index of this element among the top-level elements of its slideN.xml (0-based) */
  spIndex: number
  /** Original XML slice (passed through verbatim on save when untouched) */
  originalXml: string
  /** Range [start, end) of the original XML within the slideN.xml string */
  range: [number, number]
  /** Non-shape spTree bytes between this shape and the next (mc:AlternateContent etc.), replayed verbatim on rebuild */
  gapAfter?: string
}

/** Paragraph-property dirty flags: which pPr groups need a surgical patch (set by element-level paragraph formatting ops). */
export interface PPrDirty {
  bullet?: boolean
  /** Indent level lvl (Tab/⇧Tab multi-level lists) */
  level?: boolean
  lnSpc?: boolean
  spcBef?: boolean
  spcAft?: boolean
  align?: boolean
  /** Paragraph base direction rtl attribute */
  rtl?: boolean
  /** marL + indent as a pair (bullet indent linkage) */
  indents?: boolean
  /** Restrict the patch to these paragraph indices; absent = all paragraphs */
  paraIndices?: number[]
}

interface ElementBase {
  id: string
  type: ElementType
  anchor: ByteAnchor
  transform: Transform
  /** Editor dirty flag: when true, save must regenerate OOXML; otherwise originalXml passes through */
  dirty?: boolean
  /**
   * Text-moved flag: a traced paragraph landed at a different index than its
   * source (reorder, split or insert), so the in-place patch would inherit the
   * attributes of the old paragraph now sitting at that position. Set by setText and
   * consumed by patchTextElementXml, which rebuilds the txBody instead; it stays
   * set until the element is reparsed/materialized (a rebuild cannot clear it while
   * the moved text still occupies a foreign position).
   */
  textMoved?: boolean
  /** Geometry dirty flag: when true, save patches <a:xfrm> in place (orthogonal to text patches) */
  dirtyTransform?: boolean
  /** Fill dirty flag: when true, save patches the spPr fill node in place */
  dirtyFill?: boolean
  /** Stroke dirty flag: when true, save patches the spPr <a:ln> in place */
  dirtyStroke?: boolean
  /** Picture-crop dirty flag: when true, save patches p:blipFill's <a:srcRect> in place */
  dirtySrcRect?: boolean
  /** Paragraph-property dirty flags: on save, surgically patch pPr per <a:p> (run bytes untouched) */
  dirtyPPr?: PPrDirty
  /** Placeholder type (title/body/…), located via layout/master inheritance */
  placeholder?: string
  /**
   * Read from the Choice of an <mc:AlternateContent> PowerPoint wraps a shape with
   * an equation in; edits land there, and its Fallback is a picture of the shape.
   */
  mathChoice?: boolean
  /** <p:cNvSpPr txBox="1">: an Insert > Text Box, which stays top-left where an autoshape centers */
  txBox?: boolean
  name?: string
  /**
   * <p:cNvPr descr="…">: editor-owned metadata payload (e.g. vector points of
   * freehand ink), written back verbatim with originalXml on save so the editable
   * state can be restored on reopen.
   */
  descr?: string
  /**
   * Withheld from the model, at element granularity. Only a picture can carry
   * one: images, video and audio have no words to redact, so the point is that
   * the model is not handed a reference it could fetch.
   *
   * Shape-level rather than run-level, because a picture is atomic — there is
   * no run inside it to mark. `media.target` is the reason this is not merely
   * cosmetic: for video and audio it can be an **external URL** (`r:link` of
   * `videoFile`/`audioFile`), so emitting it hands the model a link it can
   * replay, signed or not.
   *
   * The label is what the model sees. The `target`, the duration and the
   * dimensions must not be.
   */
  redact?: string
  /**
   * <p:cNvPr id>: matching key between group children and slices of the group's
   * originalXml (for in-group editing). parseGroup iterates children grouped by
   * tag, which differs from document order, so index alignment is not possible.
   */
  nvId?: string
  /** A shape of a diagram's drawing: the id of the point of the data model it draws (`dsp:sp modelId`) */
  modelId?: string
  /** Connector attachment <a:stCxn>/<a:endCxn>: target shape cNvPr id + connection point index (for move-following) */
  connection?: {
    start?: { id: number; idx: number }
    end?: { id: number; idx: number }
  }
}

/**
 * <a:custGeom> custom geometry (read-only render; save passes originalXml through,
 * never written back). Each field is a normalized SVG path (M/L/C/Q/Z, coords 0..1
 * relative to the w/h declared by <a:path>; arcTo converted to cubic); the render
 * layer scales it to the element frame.
 */
export interface CustomGeometry {
  /** Main fill+stroke path */
  path?: string
  /** stroke="0" subpath: fill only (e.g. the pie sector of arc shapes) */
  fillPath?: string
  /** fill="none" subpath: stroke only (e.g. guide arcs) */
  strokePath?: string
}

/**
 * <a:scene3d> + <a:sp3d>: 3D scene (camera + light rig) and shape extrusion.
 * Angles are in 1/60000 degree (OOXML ST_Angle); lengths in EMU.
 */
export interface Scene3D {
  /** <a:camera prst> preset name (ST_PresetCameraType) */
  cameraPreset: string
  /** <a:camera><a:rot>: overrides the preset's angles when present */
  cameraRot?: { lat: number; lon: number; rev: number }
  /** <a:camera fov> field of view, 60,000ths of a degree */
  cameraFov?: number
  /** <a:lightRig rig> preset name (ST_LightRigType) */
  lightRig?: string
  /** <a:lightRig dir>: rig rotation in 45° steps (tl/t/tr/l/r/bl/b/br) */
  lightDir?: string
  /** <a:lightRig><a:rot> */
  lightRot?: { lat: number; lon: number; rev: number }
  /** <a:sp3d extrusionH> extrusion depth (EMU) */
  extrusionEmu?: number
  /** <a:sp3d z> shape z-position in the scene (EMU) */
  zEmu?: number
  /** <a:sp3d><a:extrusionClr> resolved color for the extruded side walls */
  extrusionColor?: ResolvedColor
  /** <a:sp3d prstMaterial> (legacyWireframe renders edges only) */
  material?: string
  /** <a:sp3d><a:bevelT>: front-face bevel (width/height EMU, ST_BevelPresetType; defaults 76200/circle) */
  bevelTop?: { wEmu: number; hEmu: number; preset: string }
  /** <a:sp3d><a:bevelB>: back-face bevel */
  bevelBottom?: { wEmu: number; hEmu: number; preset: string }
  /** <a:sp3d contourW> with <a:contourClr>: a line of that width around the 3-D shape; width 0 is the colour alone, not drawn */
  contour?: { wEmu: number; color: ResolvedColor }
}

export interface TextElement extends ElementBase {
  type: 'text' | 'shape'
  /** Shape's preset geometry (rect/ellipse/roundRect/…); absent for text */
  presetGeometry?: string
  /** Preset geometry adjust values <a:avLst>: e.g. roundRect's adj (1/1000 %, 50000 = pill) */
  adjust?: Record<string, number>
  /** Custom geometry (mutually exclusive with presetGeometry) */
  customGeometry?: CustomGeometry
  /** spPr carried neither a:prstGeom nor a:custGeom (non-placeholder): PowerPoint draws only the text */
  noGeometry?: true
  fill?: Fill
  /** <p:sp useBgFill="1"> without an spPr fill of its own: painted with the slide's effective background fill */
  useBgFill?: boolean
  /** <a:effectLst><a:fillOverlay>: second fill composited over the base (PowerPoint blends
   *  with the record's blend mode; the renderer approximates every mode as multiply) */
  fillOverlay?: Fill
  stroke?: Stroke
  shadow?: ShadowEffect
  glow?: GlowEffect
  reflection?: ReflectionEffect
  scene3d?: Scene3D
  /** Soft edges <a:softEdge rad> (EMU feather radius) */
  softEdge?: number
  text?: TextBody
}

export interface InkTrace {
  /** RRGGBB */
  color: string
  /** brush size, EMU */
  width: number
  height: number
  highlighter?: true
  /** slide EMU when read, alternating x, y */
  points: number[]
}

export interface PictureInk {
  /** the content part's frame the points were read in; the element's box is this plus `pad` */
  frame: EmuRect
  /** half the widest brush, by which the Fallback picture is larger than the frame on each side */
  pad: { x: number; y: number }
  traces: InkTrace[]
}

/** Fraction cropped from each edge (0..1; negative leaves the frame empty past that edge) */
export interface PictureSrcRect {
  l: number
  t: number
  r: number
  b: number
}

export interface PictureElement extends ElementBase {
  type: 'picture'
  /** Picture media path inside the zip (word/ppt/media/imageN.ext) */
  mediaRef: string
  /** Decoded dataURL (for rendering, may be lazy-loaded) */
  dataUrl?: string
  /** Source crop <a:srcRect>: fraction cropped from each edge (0..1) */
  srcRect?: PictureSrcRect
  /** <a:tile> fill mode: the bitmap repeats across the frame instead of stretching to it */
  tile?: true
  /** Whole-image opacity <a:blip><a:alphaModFix amt> (0..1, 1 = opaque; default 1) */
  opacity?: number
  /** Soft edges <a:softEdge rad> (EMU feather radius) */
  softEdge?: number
  /**
   * Audio/video (a:videoFile/a:audioFile under p:nvPr): blipFill is the poster
   * frame; target is the media file's zip path or an external URL (external).
   */
  media?: { kind: 'video' | 'audio'; target?: string; external?: boolean }
  /**
   * A 3D model (mc:AlternateContent: am3d:model3d in the Choice, this picture in the Fallback):
   * the .glb zip path and am3d:rot in 60,000ths of a degree.
   */
  model3d?: { target?: string; rot: { ax: number; ay: number; az: number } }
  /** Ink (mc:AlternateContent: p:contentPart with an InkML part in the Choice, this picture in the Fallback) */
  ink?: PictureInk
  /** Picture outline geometry <a:prstGeom> (ellipse avatars/rounded-corner frames etc. from picture styles; rect omitted) */
  presetGeometry?: string
  adjust?: Record<string, number>
  /** Picture outline <a:custGeom> (the image is clipped to the custom path; mutually exclusive with presetGeometry) */
  customGeometry?: CustomGeometry
  /** <a:scene3d> on the pic: a flat 180° camera rotation mirrors the bitmap */
  scene3d?: Scene3D
  /** Shape fill from the pic's own spPr, drawn as a backdrop behind the image */
  fill?: Fill
  /** <a:blip><a:duotone> on the picture blip */
  duotone?: [string, string]
  /** <a:blip><a:clrChange> on the picture blip */
  clrChange?: { from: string; to: string }
  /** <a:blip><a:lum> brightness/contrast on the picture blip (-1..1 each) */
  lum?: { bright: number; contrast: number }
  /** <a:blip><a:biLevel> threshold (0-1) on the picture blip */
  biLevel?: number
  /** Saturation, colour temperature and artistic effect of the imgProps extension; the blip already shows them */
  imgEffects?: import('./picture-format').PictureImageEffects
  /** The picture before its image effects: the part this app's blip extension names, else the imgProps layer */
  layerRef?: string
  /** The imgProps layer names no part: its effects are in the picture and cannot be taken back */
  layerBurnt?: true
  stroke?: Stroke
  shadow?: ShadowEffect
  glow?: GlowEffect
  reflection?: ReflectionEffect
}

export interface GroupElement extends ElementBase {
  type: 'group'
  children: SlideElement[]
  /** Child coordinate system (<a:chOff>/<a:chExt>), used to map child coords to the parent */
  childOffset?: EmuRect
}

export interface PassthroughElement extends ElementBase {
  type: 'passthrough'
  /** Protection reason category, for the UI placeholder chip */
  kind: 'chart' | 'smartart' | 'table' | 'ole' | 'connector' | 'media' | 'unknown'
  /**
   * SmartArt read-only preview: shapes parsed from the pptx's built-in prerendered
   * drawing part (diagrams/drawingN.xml), coordinate origin (0,0), size ≈ transform
   * ext (the diagram canvas). Render-only; save still uses the anchor's original bytes.
   */
  previewShapes?: SlideElement[]
  /**
   * A diagram in one of this app's own layouts: its items can be replaced
   * (setDiagramItems), and its preview and cached drawing are a function of the
   * data part and the frame's size, kept so by syncDiagramFrames.
   */
  diagram?: {
    /** null for a layout this app has no geometry for (`textOnly`) */
    layout: DgmLayoutKey | null
    /** another application's layout part, kept as it is; `layout` is the one of this app's it is laid out like */
    foreign?: true
    /** the preview is the file's own cached drawing: nothing is laid out again until the parts are edited */
    cached?: true
    /** only the text of the items can be changed */
    textOnly?: true
    /** which of this app's definitions of the layout the file holds */
    version: 1 | 2
    items: Array<{ text: string; children?: unknown[] }>
    /** the drawing `previewShapes` were built from: the layout's output for the parts and frame then */
    drawn: string
    /** where the drawing shows each item that has a shape of its own, in the frame's space (EMU) */
    nodes?: Array<{
      path: number[]
      x: number
      y: number
      cx: number
      cy: number
      rot?: number
      own?: true
      more?: true
    }>
    /** the model id of each item, in the order of the outline: an item's name whatever its place */
    ids?: string[]
    /** the ids of the items that are assistants of the item they are under */
    assts?: string[]
    /** runs right to left: the drawing is the layout's mirror image */
    rtl?: true
    /** which accent of the theme its colours part colours it in */
    accent?: 1 | 2 | 3 | 4 | 5 | 6
    /** the choice of Change Colors and of SmartArt Styles its parts are, where they are one */
    colors?: string
    style?: string
    /** Recolor Pictures in SmartArt Graphic is on: its pictures are shown in the colours of their shapes */
    recolor?: true
    /** the places for pictures the layout has, in the frame's space (EMU); no path for the diagram's one place */
    slots?: Array<{
      path?: number[]
      x: number
      y: number
      cx: number
      cy: number
      filled: boolean
    }>
  }
  /** OLE read-only preview: the preview picture embedded in the graphicFrame (stretched to fill the frame when rendering). */
  previewPicture?: PictureElement
  /** Render nothing (no placeholder chip): unparseable mc:AlternateContent kept only for byte fidelity */
  noChip?: boolean
}

// ── Table (p:graphicFrame → a:tbl) ───────────────────────────────────

/** Cell borders on all four edges (no border by default; table-style inheritance not yet supported). */
export interface TableCellBorders {
  l?: Stroke
  r?: Stroke
  t?: Stroke
  b?: Stroke
}

export interface TableCell {
  /** Cell text (reuses the TextBody model; anchor/insets already overridden per tcPr) */
  text?: TextBody
  /** Cell fill (explicit tcPr fill; table-style inheritance not yet supported) */
  fill?: Fill
  borders?: TableCellBorders
  /** <a:tcPr><a:cell3D>: bevelled cell (width EMU from a:bevel@w, default 76200) */
  bevel?: { widthEmu: number; preset?: string; lightDir?: string }
  /** Horizontal merge span in columns (gridSpan, default 1) */
  gridSpan?: number
  /** Vertical merge span in rows (rowSpan, default 1) */
  rowSpan?: number
  /** Placeholder cell covered by a merge (hMerge/vMerge), not rendered */
  merged?: boolean
}

export interface TableElement extends ElementBase {
  type: 'table'
  /** Column widths (EMU, from a:tblGrid/a:gridCol) */
  colWidths: number[]
  /** Row heights (EMU, from a:tr@h) */
  rowHeights: number[]
  /** rows[r][c], aligned with rowHeights/colWidths */
  rows: TableCell[][]
  /** a:tblPr/a:tableStyleId (built-in GUID or a custom style in ppt/tableStyles.xml) */
  styleId?: string
  /** tblPr's region toggles (echoed in the Ribbon's "Table Design") */
  styleFlags?: {
    firstRow: boolean
    bandRow: boolean
    lastRow?: boolean
    firstCol?: boolean
    lastCol?: boolean
    bandCol?: boolean
  }
  /** tblPr rtl="1": PowerPoint mirrors the grid horizontally (logical column 1 renders rightmost) */
  rtl?: boolean
  /** Table-style <a:tblBg>: drawn under the cells (alpha band fills composite over it) */
  bgFill?: Fill
}

// ── Chart (p:graphicFrame → c:chart reference) ───────────────────────

export interface ChartElement extends ElementBase {
  type: 'chart'
  /** Parsed chart data model (see chart.ts) */
  chart: import('./chart').ChartModel
  /** c:userShapes text/shape overlays, already in slide coordinates; render-only (never saved back) */
  userShapes?: TextElement[]
}

export type SlideElement =
  TextElement | PictureElement | GroupElement | TableElement | ChartElement | PassthroughElement

// ── Slide / presentation ───────────────────────────────────────────────

export interface Slide {
  /** Path inside the zip, e.g. ppt/slides/slide1.xml */
  path: string
  /** Full original slideN.xml string (the base for save patches) */
  originalXml: string
  /** Body prefix / suffix (bytes outside the <p:spTree> content, kept verbatim on save) */
  bodyPrefix: string
  bodySuffix: string
  elements: SlideElement[]
  /** Structure dirty flag: set after element add/remove; save rebuilds the whole slide (complements element-level dirty) */
  structureDirty?: boolean
  /** Inheritance sources (for rendering, never written back) */
  layoutPath?: string
  masterPath?: string
  /** Background (inheritance resolved) */
  background?: Fill
  /** The slide carries its own <p:bg> override (false/absent = inherited from layout/master) */
  bgOwn?: boolean
  /** <p:sld showMasterSp="0">: master/layout background graphics hidden on this slide */
  masterSpHidden?: boolean
  /**
   * master/layout decoration layer (read-only render, never written back):
   * non-placeholder concrete shapes on the master (logos/color bars) + enabled
   * footer/slide-number/date placeholders. Drawn below elements, above background.
   */
  decorations?: SlideElement[]
}

export interface SlideSize {
  cx: number // EMU
  cy: number // EMU
}

export interface SlideDeck {
  /** Bytes of every zip entry of the original pptx (untouched entries written back byte-for-byte on save) */
  // The actual byte storage is held by zip.ts's PackageArchive; only parse results live here
  slides: Slide[]
  size: SlideSize
  /** Original SHA-256 (verified before save to ensure the file was not changed externally) */
  originalHash: string
}
