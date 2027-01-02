import type { ChartModel } from '@genoffice/pptx-engine/chart-part'
import type { BlockLinkField, LinkFieldEdits } from './link-fields'
import type { RevisionResolution, RevisionXmlMode, TrackedChangeRecord } from './revision-xml'
import type { DocumentProperties } from './doc-properties'
import type { EffectivePPr, EffectiveRPr } from './resolve-props'
import type { MathPr } from './math-pr'
import type { PictureHyperlink } from './picture-hyperlink'
import type { DrawingRelSize } from './relative-size'

/** Picture watermark found in a header part (VML picture frame behind the body). */
export interface PictureWatermarkInfo {
  /** header-part relationship of the image */
  rId: string
  widthPt: number
  heightPt: number
  washout: boolean
}

/** author/date of one tracked change (a w:ins or w:del wrapper). */
export interface RevisionInfo {
  author: string
  /** ISO timestamp from w:date */
  date?: string
  /** w16du:dateUtc, the UTC twin of w:date written by Word 2023+ */
  dateUtc?: string
  /** original w:id, kept so an edited paragraph re-emits stable ids */
  id?: string
  /** w:name of the move range (w:moveFrom / w:moveTo): the source and the destination share it */
  move?: string
}

/**
 * Tracked property change (w:tblPrChange / w:trPrChange / w:tcPrChange / w:tblGridChange /
 * w:tblPrExChange / w:sectPrChange / w:numberingChange / w:cellMerge). The record itself
 * stays in the raw property bytes; the writer resolves it from `resolved`: 'accept' drops
 * the record, 'reject' puts `oldXml` (the recorded previous properties) back. A model field
 * set to null is the accept shorthand the editor uses.
 */
export interface PropChangeInfo extends RevisionInfo {
  /** inner XML of the previous properties; absent for records without one (numberingChange, cellMerge) */
  oldXml?: string
  /** w:cellMerge only: merge state after / before the revision (w:vMerge / w:vMergeOrig) */
  vMerge?: string
  vMergeOrig?: string
  resolved?: 'accept' | 'reject'
}

/** A styled text run inside a paragraph-like block. */
/** w14:textOutline stroke: hex without '#', width in points, opacity 0..1 when below 1 */
export interface TextOutline {
  color: string
  widthPt: number
  alpha?: number
}

/** w:outline / w:emboss / w:imprint / w:shadow (the legacy Word text effects) */
export type TextEffect = 'outline' | 'emboss' | 'imprint' | 'shadow'

/** w14:glow halo: color hex without '#', radius in points, alpha 0..1 */
export interface TextGlow {
  color: string
  radiusPt: number
  alpha?: number
}

/**
 * w14:shadow outer shadow: color hex without '#', alpha 0..1, blur and
 * distance in points, direction in degrees clockwise from pointing right
 */
export interface TextShadow {
  color: string
  alpha?: number
  blurPt: number
  distPt: number
  dirDeg: number
  /** only where the shadow is not the text's own size and upright: w14's scale (1/1000 percent), skew and anchor */
  shape?: { sx: number; sy: number; kx: number; ky: number; algn: string }
}

/**
 * w14:reflection, the mirror image under the text: its opacity where it
 * touches the text (0..1), how much of the text's height it shows before it
 * has faded out (0..1), its blur and its gap from the text in points
 */
export interface TextReflection {
  startAlpha: number
  endPos: number
  /** its opacity where it ends, where that is not Office's usual 0.3% */
  endAlpha?: number
  blurPt: number
  distPt: number
}

/**
 * a stop of a gradient text fill: where it sits (0..1), hex without '#',
 * opacity 0..1 when below 1. `color` is what is drawn; where it is `base`
 * made brighter or darker by `brightness` percent (w14:lumMod / w14:lumOff
 * the way Office writes a brightness), the two say how.
 */
export interface TextFillStop {
  pos: number
  color: string
  alpha?: number
  base?: string
  brightness?: number
}

/** w14:fillToRect: where a path gradient starts, each side in 1/1000 percent in from that edge */
export interface TextFillRect {
  l: number
  t: number
  r: number
  b: number
}

/**
 * w14:textFill, what the glyphs are filled with. `angleDeg` of a linear
 * gradient is clockwise from pointing right (`scaled` is w14:lin's flag); a
 * `path` gradient spreads from `fillToRect` instead, the centre without one.
 */
export type TextFill =
  | { kind: 'none' }
  | { kind: 'solid'; color: string; alpha?: number }
  | {
      kind: 'gradient'
      stops: TextFillStop[]
      angleDeg: number
      scaled?: boolean
      path?: 'circle' | 'rect' | 'shape'
      fillToRect?: TextFillRect
    }

/**
 * The text effects a run sets itself, as the editor changed them: a key that
 * is present was set (or cleared, with null) there; an absent one is left as
 * the file has it.
 */
export interface TextFxOwn {
  outline?: TextOutline | null
  shadow?: TextShadow | null
  glow?: TextGlow | null
  reflection?: TextReflection | null
  /** a solid w14:textFill: written in the run's colour, which Word keeps beside it as w:color */
  fill?: string | null
  /** a fill a colour alone cannot say (a gradient, a transparent colour); null hands the fill back to `fill` */
  textFill?: TextFill | null
}

export type TextboxVert =
  'eaVert' | 'vert' | 'vert270' | 'wordArtVert' | 'wordArtVertRtl' | 'mongolianVert'

export const TEXTBOX_VERTS: readonly TextboxVert[] = [
  'eaVert',
  'vert',
  'vert270',
  'wordArtVert',
  'wordArtVertRtl',
  'mongolianVert',
]

/** how an enclosed character is fitted to its enclosure */
export type EncloseStyle = 'none' | 'shrink' | 'enlarge'

export interface EqLayout {
  /** single: one item overlaid with nothing, shown as plain text (`b`) */
  kind: 'enclose' | 'combine' | 'single'
  a: string
  b: string
  /** enclose only; a field read from the file keeps whatever sizes it has */
  style?: EncloseStyle
  xml?: string
}

/** w:eastAsianLayout w:combineBrackets: what encloses two lines in one */
export const COMBINE_BRACKETS = ['round', 'square', 'angle', 'curly'] as const
export type CombineBrackets = (typeof COMBINE_BRACKETS)[number]

/** Word 2010 OpenType features of a run (Font > Advanced > Advanced Typography) */
export interface RunOpenType {
  /** w14:ligatures: none, standard, standardContextual, historicalDiscretional, all… */
  ligatures?: string
  /** w14:numForm */
  numForm?: 'default' | 'lining' | 'oldStyle'
  /** w14:numSpacing */
  numSpacing?: 'default' | 'proportional' | 'tabular'
  /** w14:stylisticSets ids (1-20); [] is none */
  stylisticSets?: number[]
  /** w14:cntxtAlts */
  cntxtAlts?: boolean
}

export interface Run {
  text: string
  /**
   * Original <w:rPr> slice (serialized from the parse tree). Written back via
   * mergeRPrModel when the run is rebuilt: unmodeled properties (bdr/double
   * underline/themeColor/all four rFonts slots…) are kept verbatim, and
   * modeled fields are only rebuilt when they differ from the raw encoding (i.e. edited).
   */
  rawRPr?: string
  /** character style id (w:rStyle); "Hyperlink" is implied by `link` and never stored here */
  styleId?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  /** the run's own w:u w:val when it is not `single` (double, thick, dotted, wave…).
   *  undefined on an underlined run leaves the file's own value as it is */
  underlineStyle?: string
  /** the run's own w:u w:color, hex without '#'; 'auto' is the text colour.
   *  undefined leaves the file's own value as it is */
  underlineColor?: string
  strike?: boolean
  /** hex color without '#', e.g. "FF0000"; 'auto' = explicit w:color auto (Word's automatic
   * colour, overrides an inherited style colour; rendered as the default ink) */
  color?: string
  /** font size in half-points (OOXML w:sz) */
  sizeHalfPoints?: number
  /** primary font family (w:rFonts, eastAsia ?? ascii ?? hAnsi) */
  font?: string
  /** `font` is a backfill for an empty EA theme slot (<a:ea typeface=""/>), not a document choice
   * (display keeps the Word-look face; line metrics follow the theme's Latin face like LO) */
  eaSlotEmpty?: boolean
  /** Latin-slot font (w:rFonts ascii/hAnsi) when the run declares one; may equal `font`.
   * Kept separate so editing one script's font never flattens the other slot. */
  fontAscii?: string
  /** Display only, never saved: the face whose metrics lay out text decoded from the
   *  Symbol font, which declares no face of its own once decoded. */
  metricFace?: string
  /** Explicit East Asian slot; unlike `font`, never derived from a Latin fallback. */
  eastAsiaFont?: string
  /** w:lang w:eastAsia of the run or its character style (display-only: Word applies
   *  kinsoku / hanging / punctuation compression only under a CJK East Asian language) */
  eastAsiaLang?: string
  /** complex-script-slot font (w:rFonts w:cs, literal attribute only — theme refs stay in rawRPr) */
  fontCs?: string
  /** font/fontAscii values that were resolved from theme refs at parse time; generate
   * treats model == resolved as untouched so the raw theme attrs are not materialized */
  themeRFonts?: { font?: string; fontAscii?: string }
  /** color value resolved from a w:themeColor ref at parse time; generate treats
   * model == resolved as untouched so the raw theme attrs (and cached w:val) survive */
  themeColor?: string
  /** Complex-script font (w:rFonts cs/cstheme, theme-resolved). Display only; saving is kept faithful by rawRPr */
  csFont?: string
  /** right-to-left run (w:rtl): text stored in logical order, rendered RTL */
  rtl?: boolean
  /** Character spacing (w:spacing, twips, may be negative) */
  charSpacingTwips?: number
  /** w:kern threshold in half-points (0 = explicitly off) */
  kernHalfPoints?: number
  /** w:caps ('all') / w:smallCaps ('small'), 'none' = explicit off */
  caps?: 'all' | 'small' | 'none'
  /** w:vanish hidden text, resolved through the style chain at parse (an explicit
   *  run value wins; w:specVanish style separators stay visible). Display only */
  vanish?: boolean
  /** the run's own w:vanish (tri-state); this is what saves, `vanish` may be inherited */
  vanishOwn?: boolean
  /** the run is off the character grid (w:snapToGrid off, resolved through the style chain). Display only */
  offGrid?: boolean
  /** the run's own w:snapToGrid (tri-state); this is what saves */
  snapToGridOwn?: boolean
  /** Horizontal character scale percent (w:w); displayed as approximated spacing */
  charScalePct?: number
  /** OOXML named highlight color (w:highlight), e.g. "yellow" */
  highlight?: string
  /** character shading fill, hex without '#' (w:shd w:fill, non-auto); highlight wins when both are set */
  shading?: string
  /** pattern/theme-resolved shading colour when it differs from `shading` (display only) */
  shadingDisplay?: string
  /** WordArt text outline (w14:textOutline solidFill). Display only; saving is kept faithful by rawRPr */
  textOutline?: TextOutline
  /** legacy text effect (w:outline/w:emboss/w:imprint/w:shadow). Display only; saving is kept faithful by rawRPr */
  textEffect?: TextEffect
  /** w:dstrike double strikethrough (false = explicit off overriding the style) */
  dstrike?: boolean
  /** w14:glow halo. Display only; saving is kept faithful by rawRPr */
  glow?: TextGlow
  /** w14:shadow outer shadow. Display only; saving is kept faithful by rawRPr */
  textShadow?: TextShadow
  /** w14:reflection. Display only; saving is kept faithful by rawRPr */
  textReflection?: TextReflection
  /** w14:textFill where it says more than the run's colour does. Display only */
  textFill?: TextFill
  /** the outline, shadow and glow set in the editor: what the save writes on the run itself */
  fxOwn?: TextFxOwn
  /** w:position baseline shift in half-points (positive = raised) */
  positionHalfPoints?: number
  /** character border (w:bdr): style keyword, width in eighths of a point, hex color
   *  without '#' (absent = auto), text gap in points. Resolved through the style chain: display only */
  bdr?: { val: string; sz: number; color?: string; space?: number }
  /** the run's own w:bdr; null is an explicit "no border" over what a style gives. This is
   *  what saves (`bdr` may be inherited); undefined leaves the file's own element as it is */
  bdrOwn?: Run['bdr'] | null
  /** the run's own w:fitText: the width its text is fitted into, in twips; 0 is "none".
   *  undefined leaves the file's own element as it is */
  fitTextTwips?: number
  /** the run's own w:eastAsianLayout: two lines in one (combine, with the id that groups the
   *  runs of one such region, in brackets or not) and horizontal in vertical (vert, fitted
   *  into the line or not). An object with neither is "none"; undefined leaves the file's
   *  own element as it is */
  eaLayout?: {
    combine?: true
    brackets?: CombineBrackets
    vert?: true
    vertCompress?: true
    id?: number
  }
  /** the run's own w:lang, by slot (proofing language); undefined = not touched, {} = none */
  lang?: { val?: string; eastAsia?: string; bidi?: string }
  /** the run's own w:noProof (not spell or grammar checked); undefined = not touched */
  noProof?: boolean
  /** rtl run (explicit w:rtl, or inherited from its style chain): bold/italic/size
   * were read from the Cs twins (w:bCs/w:iCs/w:szCs) */
  cs?: boolean
  /** right-to-left run: w:rtl of its own or from its style chain (`cs` is also set
   *  by w:cs alone). Display only, never written */
  effRtl?: boolean
  /** the run resolved through its whole chain (docDefaults, table style, paragraph
   *  style, character style, direct; Cs twins by the rtl chain, toggles XOR'd).
   *  Display only: the direct fields above are what saves */
  effective?: EffectiveRPr
  /** superscript / subscript (w:vertAlign) */
  vertAlign?: 'superscript' | 'subscript'
  /** the run's own emphasis mark (w:em); 'none' removes the file's own.
   *  undefined leaves the file's own element as it is */
  em?: 'dot' | 'comma' | 'circle' | 'underDot' | 'none'
  /** the run's own OpenType features (w14); an absent key leaves the file's own element as it is */
  otf?: RunOpenType
  /** hyperlink info; rId references an existing relationship in the original docx.
   *  plain: unstyled run of a bookmark link (Word shows it in the paragraph's ink) */
  link?: {
    href: string
    rId?: string
    anchor?: string
    history?: string
    targetFrame?: string
    docLocation?: string
    tooltip?: string
    plain?: boolean
  }
  /**
   * ids of comments whose range covers this run. Only set when the whole
   * commentRangeStart..End pair lives inside the same paragraph, so an edited
   * paragraph can re-emit the markers without touching its neighbors.
   */
  commentIds?: string[]
  /** run is inside a w:ins (tracked insertion) */
  ins?: RevisionInfo
  /** run is inside a w:del (tracked deletion; text came from w:delText) */
  del?: RevisionInfo
  /**
   * The run is a footnote/endnote reference marker (w:footnoteReference /
   * w:endnoteReference). `text` holds the display number; the marker itself
   * is what saves (Word renumbers automatically).
   */
  noteRef?: {
    kind: 'footnote' | 'endnote'
    id: string
    /** w:customMarkFollows: the reference shows this text instead of a number (and takes no number) */
    customMark?: string
    /** w:numFmt its section states for this kind of note; absent = the kind's default */
    numFmt?: string
    /** bookmarks that wrap this mark alone: what a NOTEREF field names */
    bookmarks?: string[]
  }
  /**
   * An index entry (XE) field attached AFTER this run's text. Invisible in
   * Word; kept in the run model so marked paragraphs stay editable.
   */
  xeTerm?: string
  /** what follows the entry's text in its XE field: `\t "See also …"`, `\r Bookmark`, `\b`, `\i` */
  xeSwitches?: string
  /**
   * A table of authorities citation (TA) field attached after this run's text, as the
   * instruction's switches (`\l "long citation" \c 1`). Invisible like an index entry and
   * carried the same way: such a run has an empty `xeTerm` too, so everything that keeps
   * an index entry whole keeps this.
   */
  taInstr?: string
  /** the long citation of `taInstr` in the formatted pieces its field code carries, when it has any */
  taRuns?: FieldTextRun[]
  /** A table of contents entry (TC) field after this run's text, carried as a citation is: `"Entry" \f F \l 2` */
  tcInstr?: string
  /**
   * Where a link field (INCLUDETEXT, INCLUDEPICTURE, LINK) opens: its instruction. The
   * field's result is the ordinary content up to the run with `linkEnd`, in this paragraph
   * or a later one. Carried in the index entry's slot (an empty `xeTerm`); `fldLock` applies.
   */
  linkBegin?: string
  /** where the link field opened by the nearest unclosed `linkBegin` before it closes */
  linkEnd?: true
  /**
   * One end of a bookmark that covers a range of text rather than a paragraph: its start,
   * or with `end` where it closes, in this paragraph or a later one. Read only for the bookmarks
   * Paste link makes (LINK_SOURCE_PREFIX); carried in the index entry's slot (an empty `xeTerm`).
   * The save pairs the two ends under one id. `live`: the end as the editor holds it, which
   * is always written anew, so the two ends of a range never come from different saves.
   */
  rangeMark?: { name: string; end?: true; live?: true }
  /**
   * The run is a cross-reference (REF field) to the named bookmark; `text`
   * holds the cached display result. Regenerates as a full REF field.
   */
  refField?: string
  /** exact original REF instruction text; written back verbatim so switches (\r, \p, ...) survive */
  refInstr?: string
  /** Generic inline field (DATE/TIME/NUMPAGES/FILENAME etc.): full instruction text; run text is the cached result */
  instrField?: string
  /** Logical Zotero field shared by all cached-result runs, including runs in adjacent paragraphs. */
  zoteroFieldId?: number
  /** Position of this run inside a Zotero field that may span several paragraphs. */
  zoteroFieldPart?: 'single' | 'begin' | 'inside' | 'end'
  /** Original field-begin run XML (w:fldChar + w:ffData), written back verbatim so form-field
   * definitions survive; when set, the run text is a synthesized glyph (☐/☒), not a cached result */
  fldBeginXml?: string
  /** the field's begin fldChar carries w:dirty="true" (it came so, or its result is not computed here): Word asks to update fields on open */
  fldDirty?: true
  /** the field's begin fldChar carries w:fldLock: its result is never recomputed */
  fldLock?: true
  /**
   * A SET or ASK field Word has run: the text it gave its bookmark. The field
   * shows nothing; the text is written back as its result, under the bookmark.
   */
  fldBookmarkText?: string
  /** w:sdtPr of a content-control checkbox (w14:checkbox) wrapping this run; the run text is the
   * box glyph, and write-back sets w14:checked from it */
  sdtCheckboxXml?: string
  /**
   * Run-level formatting revision (w:rPrChange): records the review info, the modeled
   * subset of the pre-revision formatting (drives the on-screen reject preview) and the
   * recorded previous w:rPr verbatim (`oldRPr`: its inner children; what reject writes).
   * Accept = keep the current formatting and clear the record.
   */
  rPrChange?: RevisionInfo & {
    oldRPr?: string
    old?: {
      bold?: boolean
      italic?: boolean
      underline?: boolean
      strike?: boolean
      color?: string
      sizeHalfPoints?: number
      font?: string
      fontAscii?: string
      charSpacingTwips?: number
      charScalePct?: number
      highlight?: string
      vertAlign?: 'superscript' | 'subscript'
      styleId?: string
      caps?: 'all' | 'small' | 'none'
      dstrike?: boolean
      vanishOwn?: boolean
      snapToGridOwn?: boolean
      kernHalfPoints?: number
      positionHalfPoints?: number
      shading?: string
      rtl?: boolean
      /** w:rtl of the earlier formatting, own or through its style chain */
      effRtl?: boolean
      themeColor?: string
    }
  }
  /**
   * The run is an atomic inline formula. `text` holds the flat OMML token
   * strip (previews / word count); `omml` is the original math zone or display group,
   * emitted verbatim when the paragraph regenerates. When decoded from a
   * MathType OLE embed, `oleXml` / `oleRawRPr` carry the original <w:object>
   * and <w:rPr> so untouched saves round-trip the OLE embed verbatim until the
   * user explicitly converts/edits it into native OMML.
   */
  math?: {
    omml: string
    display?: boolean
    /** the fragment ends in a <w:br/> run: Word starts the next m:oMath on a new line */
    breakAfter?: boolean
    /** original <w:object> fragment for a MathType OLE equation decoded to OMML */
    oleXml?: string
    /** original <w:rPr> XML of the OLE run, re-emitted verbatim with oleXml */
    oleRawRPr?: string
    /** original o:OLEObject ProgID (e.g. "Equation.DSMT4") */
    oleProgId?: string
  }
  /**
   * The run is a single symbol-font glyph (w:sym). `text` holds the display
   * character; the element regenerates with its original font and hex char so
   * Word keeps the glyph instead of a literal private-use code point.
   */
  sym?: { font: string; char: string }
  /**
   * Phonetic guide (w:ruby). `text` holds the base characters; `rt` the
   * phonetic text; `xml` the exact <w:ruby> fragment, re-wrapped in a w:r
   * and emitted verbatim when the paragraph regenerates.
   */
  ruby?: { rt: string; xml: string }
  /** Entire protected MathType numbering field. Its cached display text may be empty. */
  mathTypeFieldXml?: string
  /**
   * Enclosed characters or combined characters: an EQ field that overlays
   * its parts. Enclose: `a` is the enclosure, `b` the text inside it.
   * Combine: `a` is the upper line, `b` the lower. `text` holds the plain
   * characters. `xml` is the field as the file has it, emitted verbatim; one
   * made or changed in the editor has none and is written from the parts.
   */
  eqLayout?: EqLayout
  /**
   * Picture carried by this run (table cell, or a paragraph mixing text and
   * pictures). `dataUrl` is for display; `xml` is the exact <w:drawing>
   * fragment, re-wrapped in a w:r and emitted verbatim on regeneration.
   * `wrap`/offsets are display-only anchor geometry of a floating picture
   * (wp:anchor); absent = inline.
   */
  image?: {
    dataUrl: string
    /** the same picture as the SVG its blip names (svgBlip): drawn instead of the bitmap */
    vectorUrl?: string
    /** the outside file the picture is linked to (the target of its blip's `r:link`), as written */
    linkTarget?: string
    /** where the picture leads when followed (the a:hlinkClick of its wp:docPr), as the file has it */
    hyperlink?: PictureHyperlink
    widthPx?: number
    heightPx?: number
    xml: string
    wrap?: ImageWrap
    offsetXEmu?: number
    offsetYEmu?: number
    /** wp:positionV relativeFrom page/margin with a posOffset: offsetYEmu is a page position, not a paragraph offset */
    relV?: 'page' | 'margin' | 'line'
    /** wp:positionH relativeFrom page/margin with a posOffset: offsetXEmu measures from that edge */
    relH?: 'page' | 'margin'
    /** wp:align keywords (display-only; the band is relH / relV, column / paragraph when absent) */
    posH?: 'left' | 'center' | 'right'
    posV?: 'top' | 'center' | 'bottom'
    /** wp:anchor text-wrap distances (EMU; display-only) */
    wrapDistTopEmu?: number
    wrapDistBottomEmu?: number
    wrapDistLeftEmu?: number
    wrapDistRightEmu?: number
    /** wp:anchor allowOverlap="0" (display-only collision hint) */
    noOverlap?: boolean
    /** picture outline (pic:spPr a:ln solid fill, display-only) */
    border?: { color: string; widthPt: number }
    /** wp:positionV relativeFrom="line" align="center": the floating picture
     *  centers on its anchor line instead of hanging below it (display-only) */
    lineCenterV?: boolean
    /** pic a:xfrm rot in degrees clockwise 0-359 / flipH / flipV (display-only; the xml saves verbatim) */
    rotDeg?: number
    flipH?: boolean
    flipV?: boolean
    /** picture recolor (a:lum / a:grayscl / a:biLevel), display-only */
    effects?: ImageEffects
    /** fill placement (a:stretch/a:fillRect) as fractions of the box; negative = bleed (display-only) */
    fillRect?: { l: number; t: number; r: number; b: number }
    /** in-line picture: what wp:effectExtent adds above and below the picture's line (px) */
    effectTopPx?: number
    effectBottomPx?: number
    /** in-line picture: the face and size that size the extra under its line */
    lineFont?: string
    lineFontEastAsia?: string
    lineSizeHalfPoints?: number
    /** the embedded part is an EMF / WMF: dataUrl is its raster */
    metafile?: boolean
    /** stacking rank of a floating picture (wp:anchor relativeHeight above Word's base); absent is the base */
    zOrder?: number
    /** the rank was compressed from a wild relativeHeight the xml still carries */
    zOrderNormalized?: boolean
    /** pictures of a picture-only wpg group stacked bottom first, each placed in
     *  fractions of the image box; dataUrl is the first of them (display-only) */
    layers?: {
      dataUrl: string
      x: number
      y: number
      w: number
      h: number
      /** a:srcRect of this picture, fractions of its bitmap */
      crop?: { l: number; t: number; r: number; b: number }
      /** width over height of the placed picture */
      aspect?: number
    }[]
    /** VML horizontal rule (v:rect o:hr), alone or sharing the paragraph with text:
     *  drawn as a rule on a line of its own like Word (dataUrl is empty). The line is
     *  as tall as the rule run's own font (sizeHalfPoints = the run's w:sz), not the
     *  paragraph's tallest run; widthPx/align only when the style declares a width
     *  (width:0 = full column width) */
    rule?: {
      colorHex?: string
      thicknessPx?: number
      sizeHalfPoints?: number
      widthPx?: number
      align?: 'center' | 'right'
    }
  }
}

/** One comment from word/comments.xml (read-only display model). */
/** a picture inside a comment: shown under the comment's text and saved back into it (genoffice#2040) */
export interface CommentImage {
  mime: NewImage['mime']
  /** the picture bytes, base64 */
  base64: string
  /** the display size, px (the drawing's extent) */
  widthPx: number
  heightPx: number
}

export interface CommentInfo {
  id: string
  author: string
  initials?: string
  /** ISO timestamp from w:date */
  date?: string
  /** plain text, paragraphs joined with \n */
  text: string
  /** the picture the comment carries; absent for a text-only comment */
  image?: CommentImage
  /** Reply: the parent comment's w:id (resolved via the paraId relation in commentsExtended) */
  parentId?: string
  /** Resolved (w15:done) */
  done?: boolean
  /** w14:paraId of the comment's last paragraph (the commentsExtended link key; assigned on save for new comments) */
  paraId?: string
}

export type ParaAlign = 'left' | 'center' | 'right' | 'justify' | 'distribute'

/**
 * Preserved shell of a structured document tag (w:sdt) wrapping this block.
 * The original <w:sdt>…<w:sdtPr>…</w:sdtPr>…<w:sdtContent> opening bytes and
 * the closing </w:sdtContent></w:sdt> bytes are stored here so that saving can
 * re-wrap the regenerated paragraph XML in the original SDT shell (byte-fidelity rule).
 */
export interface SdtShell {
  /** human-visible alias label (w:sdtPr/w:alias @w:val), may be empty */
  alias: string
  /** programmatic tag (w:sdtPr/w:tag @w:val), may be empty */
  tag: string
  /**
   * lock state (w:sdtPr/w:lock @w:val): 'sdtLocked' (the control cannot be
   * deleted), 'contentLocked' (its content cannot be edited),
   * 'sdtContentLocked' (both) or 'unlocked'; empty when the control has no lock
   */
  lock: string
  /** control id (w:sdtPr/w:id @w:val), empty when the control carries none */
  id: string
  /**
   * control type: 'text' = plain/rich text, 'date' = date picker,
   * 'dropdown' = drop-down list/combo box, 'checkbox' = Word 2013 checkbox,
   * 'unknown' = unrecognised sdtPr content
   */
  controlType: 'text' | 'date' | 'dropdown' | 'checkbox' | 'unknown'
  /**
   * Original XML bytes from the opening <w:sdt> up to and including the
   * <w:sdtContent> tag (i.e. everything BEFORE the paragraph content).
   * This is emitted verbatim before the regenerated paragraph XML on save.
   */
  openXml: string
  /**
   * Closing bytes "</w:sdtContent></w:sdt>" (emitted after the paragraph XML).
   */
  closeXml: string
  /**
   * Set when one w:sdt was split into several blocks (multi-paragraph
   * sdtContent, e.g. a Word TOC). Blocks sharing a group belong to the same
   * sdt; only the first carries openXml and only the last carries closeXml.
   */
  group?: number
  /**
   * 0-based nesting depth of this wrapper inside the block's control chain
   * (0 = outermost). Only set on Block.sdtShells entries: sdtShell keeps just
   * the outermost wrapper for compatibility.
   */
  level?: number
  /**
   * docxIndex of the block whose original xml physically owns this level's
   * opening bytes. A control split into several blocks keeps its open bytes on
   * the first block and its close bytes on the last, so a level can be
   * unwrapped without guessing which identical </w:sdtContent></w:sdt> slice
   * belongs to it.
   */
  openBlock?: number
  /** byte offset of openXml inside that block's original xml */
  openOffset?: number
  /** docxIndex of the block owning this level's closing bytes */
  closeBlock?: number
  /** byte offset of closeXml inside that block's original xml */
  closeOffset?: number
}

/**
 * A run-level (inline) content control inside a paragraph, read-only: its
 * bytes stay in the paragraph's original xml, so reading never changes the
 * run text or the model of the paragraph.
 */
export interface InlineContentControl {
  /** programmatic tag (w:sdtPr/w:tag), may be empty */
  tag: string
  /** human-visible title (w:sdtPr/w:alias), may be empty */
  title: string
  /** lock state (w:sdtPr/w:lock), empty when the control carries none */
  lock: string
  /** control id (w:sdtPr/w:id), empty when the control carries none */
  id: string
  /** the plain text that sits inside the control */
  text: string
}

/** One custom tab stop from w:tabs/w:tab. Positions are in twips. */
export interface TabStop {
  /** position in twips (w:pos); percent of the text column when rel is set */
  pos: number
  /** tab alignment (w:val) */
  val: 'left' | 'center' | 'right' | 'decimal' | 'bar' | 'clear'
  /** leader character (w:leader): none/dot/hyphen/underscore/heavy/middleDot */
  leader?: 'none' | 'dot' | 'hyphen' | 'underscore' | 'heavy' | 'middleDot'
  /** display-only stop synthesized from a w:ptab (absolute position tab):
   *  pos is a percent of the column width. Never written back to w:tabs. */
  rel?: 'margin'
  /** display-only stop inherited from the paragraph style chain. Never written back to w:tabs. */
  inherited?: true
}

/** Declared look of one w:pBdr side. */
export interface ParaBorderLine {
  /** hex without '#' (w:color); undefined = auto */
  color?: string
  /** line width in pt (w:sz eighth-points / 8) */
  szPt?: number
  /** gap between the text and the line in pt (w:space); absent = 0 */
  spacePt?: number
  /** w:val none/nil with a w:space: no line, but the space still pads the paragraph (Word) */
  none?: true
  /** line style (w:val) when it is not `single` */
  val?: string
  /** w:shadow: Word's Shadow setting, a drop shadow at the bottom-right of the box */
  shadow?: true
  /** w:frame: Word's 3-D setting */
  frame?: true
}

/** per-side w:pBdr lines; null = explicit none/nil (cancels a basedOn parent's side) */
export type ParaBorderSides = Partial<Record<'t' | 'b' | 'l' | 'r', ParaBorderLine | null>>

/** Paragraph-level formatting that survives regeneration (subset of w:pPr). */
/**
 * Absolutely positioned paragraph frame (w:framePr). All lengths in twips;
 * x/y measure from the anchor's top-left (page anchors by default). Height is
 * auto unless hTwips is set — auto frames grow with substituted-font wrap
 * instead of clipping.
 */
export interface ParaFrame {
  /** Auto-height, unwrapped frame with explicit page coordinates (including zero). */
  pagePositioned?: true
  /** frame width (w:w); text wraps inside it */
  wTwips: number
  /** frame height (w:h); omit for auto height */
  hTwips?: number
  /** height rule, only written with hTwips (default 'atLeast') */
  hRule?: 'atLeast' | 'exact'
  /** x offset from the hAnchor's left edge (w:x) */
  xTwips: number
  /** y offset from the vAnchor's top edge (w:y) */
  yTwips: number
  /** horizontal anchor (w:hAnchor, default 'page') */
  hAnchor?: 'page' | 'margin' | 'text'
  /** vertical anchor (w:vAnchor, default 'page') */
  vAnchor?: 'page' | 'margin' | 'text'
  /** body-text wrapping around the frame (w:wrap, default 'none') */
  wrap?: 'none' | 'around' | 'through' | 'notBeside' | 'auto' | 'tight'
  /** clearance between the frame and wrapping text (w:hSpace / w:vSpace, twips) */
  hSpaceTwips?: number
  vSpaceTwips?: number
  /** relative placement that overrides x / y (w:xAlign / w:yAlign) */
  xAlign?: 'left' | 'center' | 'right' | 'inside' | 'outside'
  yAlign?: 'top' | 'center' | 'bottom' | 'inside' | 'outside' | 'inline'
  /** w:anchorLock */
  anchorLock?: boolean
}

/** text flow of a frame, cell or section (w:textDirection): tbRl = vertical with
 *  upright CJK, tbRlV = everything rotated 90° clockwise, btLr = rotated counterclockwise */
export type TextFlowDirection = 'tbRl' | 'tbRlV' | 'btLr'

/**
 * Picture color adjustments from the blip (a:lum bright/contrast, a:grayscl,
 * a:biLevel). Percentages are stored as fractions (40000 → 0.4).
 */
export interface ImageEffects {
  bright?: number
  contrast?: number
  grayscale?: boolean
  /** a:biLevel thresh: luminance at or above it paints white, below it black */
  biLevelThresh?: number
  /** a:duotone: the '#RRGGBB' colours black and white are drawn in, the tones between spread over them */
  duotone?: [string, string]
}

/**
 * Text frame box of a w:framePr paragraph (display-only): the paragraph is
 * laid out at the frame's width/height instead of the full column, and
 * wrapping frames anchored to the text float beside the following lines.
 */
export interface ParaFrameBox {
  wTwips?: number
  hTwips?: number
  hRule?: 'atLeast' | 'exact'
  hSpaceTwips?: number
  vSpaceTwips?: number
  /** w:wrap around/auto/through/tight with w:vAnchor text: floats at the frame side */
  floatSide?: 'left' | 'right'
}

/**
 * Character-unit indents a w:ind specifies (w:leftChars / w:rightChars /
 * w:firstLineChars / w:hangingChars), in hundredths of a character — the way
 * CJK documents express "first-line indent: 2 characters". An explicit 0 is
 * recorded as such: Word writes it to mean "this indent is absolute", and it
 * cancels the value inherited from a parent style.
 */
export interface CharIndents {
  left?: number
  right?: number
  firstLine?: number
  hanging?: number
}

/** which CJK auto-space gaps a paragraph gets: true = letters and digits, false = none,
 *  'latin' = letters only (w:autoSpaceDN off), 'digits' = digits only (w:autoSpaceDE off) */
export type AutoSpace = boolean | 'latin' | 'digits'

export interface ParaFormat {
  /** w:jc */
  align?: ParaAlign
  /** line spacing as a multiple of single (w:spacing w:line / 240, lineRule="auto") */
  lineSpacing?: number
  /**
   * F1 precise line-height rule (from w:spacing w:lineRule):
   * 'auto'    = multiple spacing; lineSpacing is the multiplier (e.g. 1.0 = single, 1.5 = 1.5x)
   * 'atLeast' = line height at least N twips (lineRawTwips), else the font's natural height
   * 'exact'   = fixed line height of N twips (lineRawTwips), never expands
   * undefined = same as 'auto' (backward compatible)
   */
  lineRule?: 'auto' | 'atLeast' | 'exact'
  /** raw w:spacing w:line value in twips (used in atLeast/exact modes) */
  lineRawTwips?: number
  /** left indent in twips (w:ind w:left); an explicit 0 is kept — it cancels a style or numbering indent */
  indentLeft?: number
  /** right indent in twips (w:ind w:right); explicit 0 kept */
  indentRight?: number
  /** first-line indent in twips; positive = w:firstLine, negative = w:hanging, explicit 0 kept.
   *  Character-unit indents (w:firstLineChars…) are already resolved into these
   *  twips fields at parse time — see resolveCharIndents. */
  indentFirstLine?: number
  /** the active character-unit indents (direct w:ind or style chain) the twips
   *  fields above were resolved from. Parse-side only: a save that rebuilds w:ind
   *  writes the matching `*Chars="0"` for them (mergePPrFormat), or Word keeps
   *  preferring the character indent over the new twips value on reload. */
  charIndents?: CharIndents
  /** the character-unit indents the paragraph's OWN w:ind declares (style-chain
   *  chars excluded, explicit zeros included). The editor maps these to its
   *  direct-formatting model and the save path writes them back as `*Chars`
   *  attributes; an indent the style chain alone provides must not become
   *  direct formatting (issue #1892). */
  directCharIndents?: CharIndents
  /** space above the paragraph in twips (w:spacing w:before) */
  spaceBefore?: number
  /** space below the paragraph in twips (w:spacing w:after) */
  spaceAfter?: number
  /** w:beforeAutospacing: Word ignores the literal and uses its HTML auto value (14pt) */
  spaceBeforeAuto?: boolean
  /** w:afterAutospacing: Word ignores the literal and uses its HTML auto value (14pt) */
  spaceAfterAuto?: boolean
  /** start the paragraph on a new page (w:pageBreakBefore) */
  pageBreakBefore?: boolean
  /** keep this paragraph on same page as the next paragraph (w:keepNext) */
  keepNext?: boolean
  /** keep all lines of this paragraph on the same page (w:keepLines) */
  keepLines?: boolean
  /** skip this paragraph's lines in section line numbering (w:suppressLineNumbers) */
  suppressLineNumbers?: boolean
  /** widow/orphan control (w:widowControl; Word default=true) */
  widowControl?: boolean
  /** snap lines to the section docGrid (w:snapToGrid; default on) — false only when explicitly off */
  snapToGrid?: boolean
  /** w:adjustRightInd on the pPr itself (tri-state; Word default on) */
  adjustRightInd?: boolean
  /** opt out of the document's automatic hyphenation (w:suppressAutoHyphens) */
  suppressAutoHyphens?: boolean
  /** left/right indents are inside/outside: they swap on even pages (w:mirrorIndents) */
  mirrorIndents?: boolean
  /** the heading opens with its body folded away (w15:collapsed, "Collapsed by default") */
  collapsed?: boolean
  /** CJK auto spacing after merging the style chain (w:autoSpaceDE/DN; Word default both on) */
  autoSpace?: AutoSpace
  /** w:autoSpaceDE as written on the paragraph (CJK/Latin letters) */
  autoSpaceDE?: boolean
  /** w:autoSpaceDN as written on the paragraph (CJK/digits) */
  autoSpaceDN?: boolean
  /** w:wordWrap (Word default on); false = lines may break inside hangul words */
  wordWrap?: boolean
  /** w:overflowPunct (Word default on); false = a trailing CJK stop never hangs past the margin */
  overflowPunct?: boolean
  /** w:wordWrap as written on the paragraph (wordWrap also carries the style chain's off) */
  wordWrapDirect?: boolean
  /** w:overflowPunct as written on the paragraph (overflowPunct also carries the style chain's off) */
  overflowPunctDirect?: boolean
  /** w:kinsoku as written on the paragraph (Word default on) */
  kinsoku?: boolean
  /** w:topLinePunct as written on the paragraph (Word default off) */
  topLinePunct?: boolean
  /** w:textAlignment as written on the paragraph: top / center / baseline / bottom / auto */
  textAlignment?: string
  /** paragraph-style chain w:lang w:eastAsia (BCP-47): runs without their own value inherit it */
  eastAsiaLang?: string
  /** ignore spacing next to same-style paras (w:contextualSpacing); false = explicit off overriding the style */
  contextualSpacing?: boolean
  /** paragraph shading fill, hex without '#' (w:shd w:fill) */
  shadingFill?: string
  /** display-only blend for pattern shading (w:shd pctNN/stripes over the fill):
   *  drives the rendered background; never written back — the raw w:shd
   *  round-trips through shadingFill */
  shadingDisplay?: string
  /** explicit w:shd without a fill (w:fill="auto"): cancels the style's shading (display-only) */
  shadingClear?: boolean
  /** paragraph shading pattern (w:shd w:val other than clear) and its colour (w:color, hex; absent = auto) */
  shadingPattern?: { val: string; color?: string }
  /** paragraph borders, subset of "tblr" e.g. "b" or "tblr" (w:pBdr, single lines) */
  borders?: string
  /**
   * style details for the `borders` sides: hex color (no '#', default auto),
   * thickness in eighth-points (default 4 = 0.5pt), gap to the text in points
   * (w:space, Word clamps to 0–31, default 1)
   */
  borderStyle?: { color?: string; szEighths?: number; spacePt?: number }
  /** per-side color/width of `borders` (w:color / w:sz); side absent = auto color, default width */
  borderLines?: Partial<Record<'t' | 'b' | 'l' | 'r', ParaBorderLine>>
  /** sides the direct w:pBdr resets (none/nil), subset of "tblr": display-only, cancels the style's side */
  borderReset?: string
  /** w:space (pt) of reset sides: undrawn padding, top/bottom in the flow, left/right widen the shading box (display-only) */
  borderPad?: Partial<Record<'t' | 'b' | 'l' | 'r', number>>
  /** custom tab stops from w:tabs (non-empty overrides default 0.5in grid) */
  tabStops?: TabStop[]
  /** first-line drop cap (w:framePr w:dropCap="drop|margin") */
  dropCap?: { type: 'drop' | 'margin'; lines: number; /** w:hSpace, twips */ hSpace?: number }
  /**
   * positioned paragraph frame (w:framePr, P19 canvas pages): the paragraph
   * leaves the text flow and renders at an absolute position. Takes
   * precedence over dropCap (both target the single w:framePr element).
   */
  frame?: ParaFrame
  /** frame width/height/wrap read from w:framePr (display-only; the element itself is preserved) */
  frameBox?: ParaFrameBox
  /** w:pPr w:textDirection (Word only honors it inside a frame) */
  textDirection?: TextFlowDirection
  /**
   * RTL paragraph (w:bidi). align stores the visual value: per Word's quirk,
   * w:jc left/right swap meaning in bidi paragraphs; parsing converts to the
   * visual direction and writing back converts again. false is written as an
   * explicit off: the paragraph is left-to-right under a right-to-left style.
   */
  bidi?: boolean
  /** w:bidi inherited from the style chain / pPrDefault: align is mirrored like
   * an own w:bidi, but nothing is written back (display-only) */
  bidiInherited?: boolean
  /**
   * w:sz (half-points) governing a run-less paragraph's line height: the
   * paragraph-mark rPr, else the last (dropped) empty run's rPr. Set only when
   * the paragraph has no runs, so empty lines keep their Word height.
   */
  emptyRunSizeHalfPoints?: number
  /**
   * w:rFonts (ascii/hAnsi/eastAsia) from the same sources: the empty line lays
   * out with this face's metrics. Read-only for fidelity — generate leaves the
   * paragraph-mark rPr bytes untouched unless the size changed.
   */
  emptyRunFontFamily?: string
  /** w:sz (half-points) of the paragraph-mark rPr: Word sizes a list number or bullet from the mark, not from the first run */
  markSizeHalfPoints?: number
  /** w:color the paragraph-mark rPr declares (hex, or 'auto'): it beats the style colour on a list marker (display only) */
  markColor?: string
  /** w:highlight of the paragraph-mark rPr: Word highlights the list marker with it (display only) */
  markHighlight?: string
  /** the paragraph resolved through its whole chain (display only; the direct fields above are what saves) */
  effective?: EffectivePPr
}

/** Section line numbering (sectPr w:lnNumType) */
export interface LineNumbering {
  /** every n-th line gets a visible number (w:countBy, default 1) */
  countBy: number
  /** first displayed number after a restart (w:start + 1; Word treats w:start as skipped lines) */
  start: number
  /** gap between the number and the text column (w:distance, twips); absent = consumer default */
  distance?: number
  /** w:restart (default newPage) */
  restart: 'continuous' | 'newPage' | 'newSection'
}

/**
 * Document grid (w:docGrid) — a key property for Chinese documents.
 * With type=lines, each line's height is rounded up to align with linePitch (twips).
 */
export interface DocGrid {
  /** w:type: 'default'|'lines'|'linesAndChars'|'snapToChars', default 'default' */
  type: 'default' | 'lines' | 'linesAndChars' | 'snapToChars'
  /** line pitch (twips, w:linePitch); effective for lines/linesAndChars */
  linePitch?: number
  /** characters per line (derived from w:charSpace; effective for linesAndChars/snapToChars) */
  charSpace?: number
}

/** w:footnotePr / w:endnotePr: document-wide in settings.xml, overridable per sectPr */
export interface NoteProps {
  /** footnotes: pageBottom (default) | beneathText; endnotes: docEnd (default) | sectEnd */
  pos?: 'pageBottom' | 'beneathText' | 'sectEnd' | 'docEnd'
  /** w:numFmt (decimal, lowerRoman, chicago, ...); absent = decimal for footnotes, lowerRoman for endnotes */
  numFmt?: string
  /** w:numStart (default 1) */
  numStart?: number
  /** w:numRestart (default continuous) */
  numRestart?: 'continuous' | 'eachSect' | 'eachPage'
}

/** Page setup stored in the trailing w:sectPr. All lengths in twips. */
export interface SectionSettings {
  pageWidth: number
  pageHeight: number
  orientation: 'portrait' | 'landscape'
  marginTop: number
  marginRight: number
  marginBottom: number
  marginLeft: number
  /** negative w:pgMar w:top in the file: the body starts exactly marginTop (the
   *  absolute value) from the page edge and a tall header never pushes it down */
  marginTopFixed?: boolean
  /** negative w:pgMar w:bottom: same fixed semantics for the footer side */
  marginBottomFixed?: boolean
  /** w:pgMar w:gutter (twips): already folded into the margin on its side (gutterSide), kept to restore the raw value on save */
  gutter?: number
  /** sectPr w:rtlGutter: the binding-side gutter sits at the right of the page */
  rtlGutter?: boolean
  /** settings.xml w:gutterAtTop: the gutter sits above the page instead of at the binding side */
  gutterAtTop?: boolean
  /** simple single-line box page border (w:pgBorders) */
  pageBorder: boolean
  /** page border box details (parse-side; pageBorder stays the on/off flag) */
  pageBorderProps?: {
    /** pages the border applies to (w:display); undefined = all pages */
    display?: 'firstPage' | 'notFirstPage'
    /** distance basis (w:offsetFrom): 'page' = space from the page edge, 'text' = from the text area */
    offsetFrom?: 'page' | 'text'
    /** w:zOrder="back": the border paints behind the text; undefined = in front */
    zOrder?: 'back'
    /** border distance in points (max across sides' w:space) */
    spacePt: number
    /** line width in points (max across sides; see the per-side widthPt) */
    widthPt: number
    /** hex without '#', first side declaring a literal color */
    color?: string
    /** per-side lines; a missing side draws no border */
    sides?: Partial<
      Record<
        'top' | 'right' | 'bottom' | 'left',
        {
          /** OOXML line style (w:val: single, double, thinThickSmallGap, …) or an art border name */
          val: string
          /** line width in points (w:sz eighth-points / 8); art borders: tiled pattern height (w:sz in points) */
          widthPt: number
          /** border distance in points (w:space) */
          spacePt: number
          /** hex without '#' */
          color?: string
          /** w:val names one of Word's bitmap art borders (gems, zigZagStitch, …) */
          art?: true
          /** w:shadow="1": Word's Shadow setting (drop shadow at the bottom-right) */
          shadow?: true
          /** w:frame="1": Word's 3-D setting */
          frame?: true
        }
      >
    >
  }
  /** number of text columns (w:cols w:num), 1 = normal */
  columns: number
  /** column gap (w:cols w:space, twips; OOXML default 720) */
  colSpace?: number
  /**
   * explicit unequal column widths (w:cols w:equalWidth="0" > w:col w:w),
   * twips, layout order; length must equal `columns`. Absent = equal columns.
   * applySectionSettings only rebuilds w:cols children when this is provided.
   */
  colWidths?: number[]
  /** gap after each unequal column but the last (w:col w:space, twips); absent = colSpace after each */
  colSpaces?: number[]
  /**
   * w:cols w:equalWidth: false when the section declares unequal columns; true
   * is set by an edit that asks for equal columns, so save drops the w:col list
   */
  colEqualWidth?: boolean
  /** a rule drawn between the columns (w:cols w:sep) */
  colSep?: boolean
  /** line numbering (sectPr w:lnNumType): numbers beside body lines in the left margin */
  lineNumbers?: LineNumbering
  /**
   * section base direction (sectPr w:bidi): Word fills columns right-to-left.
   * undefined = leave the document's tag untouched (round-trip safe).
   */
  bidi?: boolean
  /** Header distance from the page top (w:pgMar w:header, twips; default 720). A tall header pushes the body down */
  headerDist?: number
  /** Footer distance from the page bottom (w:pgMar w:footer, twips; default 720). A tall footer pushes the body up */
  footerDist?: number
  /** Vertical alignment of page content (sectPr w:vAlign): center/both/bottom; default top */
  vAlign?: 'top' | 'center' | 'both' | 'bottom'
  /** line grid (w:docGrid), key for Chinese official documents; affects line-height rounding */
  docGrid?: DocGrid
  /** text flow direction (sectPr w:textDirection), e.g. tbRl = vertical CJK; absent = horizontal lrTb */
  textDirection?: string
  /** w:noEndnote: with endnotes at the end of each section, this section hands its own to the next one */
  noEndnote?: boolean
  /**
   * w:formProt: false when the sectPr switches it off, so the section stays
   * editable in a document protected for forms; a section that says nothing is protected.
   */
  formProt?: false
  /** this sectPr's own w:footnotePr (only the fields it declares) */
  footnotePr?: NoteProps
  /** this sectPr's own w:endnotePr (only the fields it declares) */
  endnotePr?: NoteProps
  /**
   * w15:footnoteColumns: columns the page's footnote area is laid out in (1-4).
   * Absent = as many as the section has text columns (Word's "Match section layout").
   */
  footnoteColumns?: number
}

/** One section: settings + start type + block ownership + header/footer refs (read-only enumeration; editing still goes through sectPr XML) */
export interface PageNumberChapter {
  /** the heading level (1-9) whose number is the chapter number */
  style: number
  /** hyphen | period | colon | emDash | enDash */
  sep: string
}

/** what stands between a chapter number and the number behind it, by `w:chapSep` name */
export const CHAPTER_SEPARATORS: Record<string, string> = {
  hyphen: '-',
  period: '.',
  colon: ':',
  emDash: '\u2014',
  enDash: '\u2013',
}

export interface SectionInfo {
  settings: SectionSettings
  /** Section-break type w:type (how this section starts; meaningless for the first section), default nextPage */
  startType: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage' | 'nextColumn'
  /** docxIndex range of this section's blocks (inclusive; the section-break paragraph / trailing hidden sectPr block belong to this section) */
  firstBlockIndex: number
  lastBlockIndex: number
  /** raw sectPr XML fragment of this section */
  sectPrXml: string
  /** different first page for this section (w:titlePg) */
  titlePg: boolean
  /** page renumbering start value (w:pgNumType w:start); absent = continue from the previous section */
  pageNumberStart?: number
  /** page number format (w:pgNumType w:fmt): decimal/lowerRoman/upperLetter/... */
  pageNumberFmt?: string
  /** the chapter number in front of the page number (w:pgNumType w:chapStyle / w:chapSep) */
  pageNumberChapter?: PageNumberChapter
  /** header/footer reference rIds, by variant */
  headerRefs: Partial<Record<'default' | 'first' | 'even', string>>
  footerRefs: Partial<Record<'default' | 'first' | 'even', string>>
  /** editor-side: created by a not yet saved section break; its sectPr lives in the break paragraph's generated XML, not in a parsed block */
  pendingBreak?: true
}

/** one rich paragraph of a header / footer part */
export interface HfParagraph extends ParaFormat {
  /** w:pStyle (a style the document defines): written back on save, so Word keeps
   *  the paragraph in its Header / Footer style. Its properties are already
   *  resolved into this format; the reference only names the style. */
  styleId?: string
  /** w:framePr w:xAlign — text frame floated at the margin edge; the line
   *  overlays the following paragraph's flow line instead of stacking (Word) */
  frameXAlign?: 'left' | 'center' | 'right'
  /** surfaced content of a floating textbox (wp:anchor / absolute VML shape):
   *  drawn at the anchor in Word, so it adds no strip flow height */
  boxAnchored?: boolean
  /** that textbox's placement; the strip draws the paragraph inside a box at
   *  the anchor position instead of stacking it (absent: stacked) */
  box?: HfTextBox
  /** w:ptab alignments indexed by overall tab order (regular w:tab slots are undefined); margin-relative, ignores tab stops */
  ptabAligns?: Array<'left' | 'center' | 'right' | undefined>
  /** face that sizes an empty paragraph's line: the mark's East Asian font
   *  under w:hint="eastAsia", else its Latin font (Word; the document-wide
   *  CJK factor would over-reserve a Latin-marked blank line) */
  emptyRunFont?: string
  runs: Run[]
  /** the flow line of a paragraph whose only content is a protected drawing
   *  (anchored logo, textbox, picture watermark). Display-only — saving keeps
   *  that paragraph's bytes; text typed in the line is a paragraph after it. */
  lineOnly?: boolean
  /** saving writes the paragraph back there; one without it is new */
  source?: HfSource
  /** typed after the paragraph before it, not yet a paragraph of the part: it
   *  stands in that one's place, so what follows there (a picture on a line of
   *  its own) stays below it. HfImage.line counts places, not such paragraphs. */
  samePlace?: true
  /** layout-table row: one entry per cell, rendered as columns. Saving keeps the
   *  part's original w:tbl bytes and only regenerates cells flagged `rewrite`. */
  cells?: HfTableCell[]
  /** geometry of the layout-table row the cells belong to */
  row?: HfTableRow
}

export interface HfSource {
  /** steps from the part's root to the w:p, joined by '/': the index among the
   *  w:p / w:tbl / w:sdt / w:customXml there; a w:sdt steps into its content */
  at: string
  /** text of a text box in that paragraph: shown, never written */
  box?: true
  /** inside a control bound to a data store, which Word fills: shown, never written */
  bound?: true
  /** split off the paragraph at `at`: saved right before / after it, in its control */
  half?: 'before' | 'after'
}

/** display geometry of a header/footer layout-table row */
export interface HfTableRow {
  /** w:trHeight (twips) */
  heightTwips?: number
  /** w:trHeight w:hRule (absent = atLeast) */
  heightRule?: 'atLeast' | 'exact'
  /** left edge of the table from the strip edge (twips): w:tblInd, which legacy
   *  layout (compatibilityMode < 15) measures to the cell text, so the border
   *  sits one left cell margin further out */
  indentTwips?: number
  /** text after a tab that runs past the cell edge: Word 2013+ wraps it onto
   *  the next line, legacy layout leaves it beyond the edge (clipped) */
  tabOverflow?: 'wrap' | 'clip'
  /** w:bidiVisual: cells run right to left */
  bidiVisual?: boolean
  /** settings.xml doNotUseHTMLParagraphAutoSpacing: cell paragraph spacing adds instead of collapsing */
  additiveSpacing?: boolean
  /** where the row came from: index of the w:tbl among the part's top-level
   *  tables and of the w:tr inside it (saving patches edited cells there) */
  source?: { tbl: number; tr: number }
  /** w:jc of the table: Word centres / right-aligns the whole row in the strip column */
  align?: 'center' | 'right'
  /** the table's grid width (twips): what w:jc / w:tblpPr position */
  widthTwips?: number
  /** w:tblpPr: a page- or margin-anchored table sits at its page coordinates
   *  (overhanging the strip column on either side) instead of the strip flow */
  float?: HfTableFloat
}

export interface HfTableFloat {
  xTwips?: number
  yTwips?: number
  horzAnchor?: 'page' | 'margin' | 'text'
  vertAnchor?: 'page' | 'margin' | 'text'
  xSpec?: 'left' | 'center' | 'right' | 'inside' | 'outside'
}

/** display props of one paragraph inside a layout-table cell */
export type HfCellParaProps = Pick<
  ParaFormat,
  | 'align'
  | 'bidi'
  | 'indentLeft'
  | 'indentRight'
  | 'indentFirstLine'
  | 'borders'
  | 'borderLines'
  | 'borderPad'
  | 'tabStops'
  | 'spaceBefore'
  | 'spaceAfter'
  | 'lineRule'
  | 'lineRawTwips'
  | 'lineSpacing'
  | 'wordWrap'
> & {
  styleId?: string
  /** the paragraph style's run size; runs without their own w:sz inherit it */
  sizeHalfPoints?: number
}

/** floating textbox holding header/footer paragraphs; placement fields mirror
 *  HfImage. Consecutive HfParagraph entries with the same id share one box. */
export interface HfTextBox extends Pick<
  HfImage,
  | 'widthPx'
  | 'heightPx'
  | 'behind'
  | 'posH'
  | 'posV'
  | 'posXPx'
  | 'posYPx'
  | 'posHRel'
  | 'posVRel'
  | 'wrap'
> {
  id: number
  /** wps:bodyPr / v:textbox text insets (px): left, top, right, bottom; absent = Word's 0.1in / 0.05in */
  insets?: [number, number, number, number]
  /** wps:bodyPr anchor: vertical placement of the text inside the box */
  vAlign?: 'top' | 'center' | 'bottom'
  /** wps:bodyPr wrap="none": a single line that grows the box instead of wrapping */
  nowrap?: boolean
  /** a:spAutoFit / mso-fit-shape-to-text: the box grows with its text; without it
   *  Word keeps the declared size and clips the overflow */
  autofit?: boolean
  /** index (in the part's paras) of the paragraph the box shares with other
   *  runs; paragraph-relative offsets measure from that paragraph's top */
  anchorPara?: number
  /** a:xfrm@rot of the shape (degrees clockwise); VML `rotation:` style */
  rotDeg?: number
  /** a:ln@w / VML `strokeweight` of the shape outline (px) */
  borderWidthPx?: number
  /** a:ln solid fill / VML `strokecolor` of the shape outline (RGB hex, no #) */
  borderColor?: string
}

/** one cell of a header/footer layout-table row */
export interface HfTableCell {
  /** cell paragraphs, each rendered as its own block line (Word stacks them) */
  paras: Run[][]
  /** per-paragraph props aligned with paras (undefined = plain) */
  paraProps?: Array<HfCellParaProps | undefined>
  align?: ParaAlign
  /** column width as % of the row (w:tcW, falling back to tblGrid) */
  widthPct?: number
  /** declared column width (w:tcW dxa / spanned tblGrid columns), twips */
  widthTwips?: number
  /** cell shading fill (w:tcPr w:shd w:fill hex, non-auto) */
  fill?: string
  /** resolved borders: w:tcBorders over the table's edge/inside lines, each
   *  shared line assigned to one cell (right/bottom of the earlier cell) */
  borders?: CellBorders
  vAlign?: 'top' | 'center' | 'bottom'
  /** cell margins (twips): w:tcMar over w:tblCellMar; absent sides use Word's
   *  defaults (0 top/bottom, 108 left/right) */
  marTwips?: CellMargins
  /** w:vMerge restart: number of rows the cell spans (its content sizes none
   *  of them; Word lays it over the merged rows) */
  vSpan?: number
  /** w:vMerge continuation: an empty placeholder under the spanning cell */
  vMergeContinue?: true
  /** paras were flattened out of a nested table: display-only, not editable */
  locked?: true
  /** editor-side: the cell's paragraphs changed; saving regenerates them from
   *  `paras` inside the original w:tc */
  rewrite?: true
  /** editor-side: indexes of paragraphs whose `paraProps` changed; saving
   *  rebuilds only the pPr groups that differ from `priorParaProps` */
  rewriteFormat?: number[]
  /** editor-side: paraProps as loaded, aligned with `paras` */
  priorParaProps?: Array<HfCellParaProps | undefined>
}

/** one w:lvl of a numbering definition */
export interface NumberingLevel {
  /** w:numFmt, e.g. "decimal" | "bullet" | "lowerLetter" | "upperRoman" | "chineseCountingThousand" */
  numFmt: string
  /** w14 custom numFmt enumeration (numFmt "custom"), e.g. "α, β, γ, ..." */
  customFormat?: string
  /** w:lvlText, e.g. "%1." or "%1.%2" (placeholders %n = counter of level n-1) or a bullet glyph */
  lvlText: string
  /** w:start, default 1 */
  start: number
  /** w:suff — what follows the marker (Word default: tab up to the hanging edge) */
  suff?: 'tab' | 'space' | 'nothing'
  /** w:isLgl: every placeholder in lvlText renders as decimal (Arabic formats keep theirs) */
  isLgl?: boolean
  /** w:lvlJc: which edge of the marker sits at the marker position */
  lvlJc?: 'left' | 'center' | 'right'
  /** w:pPr/w:ind left/start (twips); fallback geometry for items without their own w:ind.
   *  Any w:ind on the level sets it (0 when the attribute is absent). */
  indentLeft?: number
  /** w:pPr/w:ind right/end (twips): the end-side indent of the item's text */
  indentRight?: number
  /** w:pPr/w:bidi: the level's items lay out right-to-left (start = right edge) */
  bidi?: boolean
  /** w:pPr/w:ind hanging (twips): width reserved for the number/bullet marker */
  hanging?: number
  /** w:pPr/w:ind positive firstLine (twips): the marker starts right of the text indent */
  firstLine?: number
  /** w:rPr/w:sz of the marker itself (half-points) */
  szHalfPoints?: number
  /** w:rPr/w:rFonts of the marker (bullet glyphs in Symbol/Wingdings need decoding) */
  font?: string
  /** w:rPr/w:color of the marker (hex, non-auto) */
  color?: string
  /** w:lvlPicBulletId: the level draws a w:numPicBullet image instead of lvlText */
  picBulletId?: number
  /** data URL of that picture bullet's media part; unset when it cannot be resolved */
  picBulletSrc?: string
  /** w:rPr/w:b and w:i of the marker */
  bold?: boolean
  italic?: boolean
  /** w:pPr/w:tabs first tab position (twips) */
  tabStop?: number
  /** w:pStyle: paragraphs in this style take the level */
  pStyle?: string
  /** w:lvlRestart */
  lvlRestart?: number
}

/** one w:num entry from word/numbering.xml (abstractNum levels + overrides applied) */
export interface NumberingDef {
  numId: string
  /** counters continue across w:num entries sharing an abstractNum */
  abstractNumId: string
  /** ilvl -> level definition */
  levels: Record<number, NumberingLevel>
  /** ilvl -> w:lvlOverride/w:startOverride value (restart markers) */
  startOverrides: Record<number, number>
  /** the list style its abstractNum belongs to (w:numStyleLink) or defines (w:styleLink) */
  listStyleId?: string
}

/** a named list style: a w:style of type "numbering" and the levels its abstractNum (w:styleLink) holds */
export interface ListStyleInfo {
  styleId: string
  name: string
  /** the style's own w:numPr numId, pointing at the defining abstractNum; absent on "No List" */
  numId?: string
  levels: Record<number, NumberingLevel>
  custom?: boolean
  isDefault?: boolean
}

/** Content for the default page header / footer. */
export interface HeaderFooter {
  text: string
  /** append an automatic page number (PAGE field), footer only */
  pageNumber?: boolean
  /**
   * Rich paragraphs; when present they are the content source of truth and
   * the part regenerates one w:p per entry (PAGE_MARK \u2014 or a user-typed '#'
   * when no PAGE_MARK exists \u2014 becomes the PAGE field when pageNumber is
   * set). Absent = legacy single centered line.
   */
  paras?: HfParagraph[]
  /** a built-in design took the strip: nothing the part held is kept but its watermark */
  replaces?: true
  /** set by an edit: `paras` save by source even when none kept one */
  sourcePlaces?: true
  /** editor-side: bytes of pictures inserted into the part, keyed by the
   *  placeholder token their drawing XML carries (see SaveOptions.newPictures) */
  newPictures?: Record<string, { base64: string; mime: NewImage['mime']; svgBase64?: string }>
  /** floating pictures moved or resized in the strip, keyed by HfImage.drawing */
  pictureEdits?: Record<number, HfPictureEdit>
  /** paragraph alignment of picture-only lines in the strip, keyed by HfImage.line.n */
  pictureAlign?: Record<number, 'left' | 'center' | 'right'>
  /** what Edit > Links did to the part's linked pictures, keyed by HfLinkedPicture.drawing */
  pictureLinks?: Record<number, HfPictureLink>
  /** what Edit > Links did to the link fields of the part (HfPartInfo.linkFields) */
  linkFieldEdits?: LinkFieldEdits
  /** where pictures of the part's own list lead from now on, keyed by
   *  HfImage.hlinkDrawing; null takes the link off */
  pictureHyperlinks?: Record<number, PictureHyperlink | null>
  /** only pictureEdits / pictureLinks / pictureHyperlinks / linkFieldEdits changed: the part's text paragraphs keep their bytes */
  pictureOnly?: boolean
  /** tracked changes the editor accepted / rejected in the part: replayed on the
   *  original bytes before the paragraphs regenerate */
  revisionsResolved?: RevisionResolution[]
  /** editor-side: `paras` only mirror the resolutions; the part keeps its
   *  original bytes with the resolutions applied instead of regenerating */
  keepContent?: true
  /** what the part's PAGE and SECTIONPAGES fields store: the first page the layout shows
   *  it on (Word stores the number of one page the part printed on); absent = "1" */
  fieldResults?: { page: string; sectionPages: number }
}

/** a floating header/footer picture's new box: its top-left corner page-relative
 *  px on each axis it moved along; an axis left out keeps its own base and
 *  offset (a resize from the far edge) */
export interface HfPictureEdit {
  posXPx?: number
  posYPx?: number
  widthPx: number
  heightPx: number
}

/** a picture of a header/footer part that names an outside file (its blip's `r:link`) */
export interface HfLinkedPicture {
  /** ordinal of its <w:drawing> in the part XML */
  drawing: number
  /** the file it is linked to, as the relationship is written */
  target: string
  /** its wp:docPr id when no other drawing of the part has it: finds the picture again on a run */
  docPr?: string
}

/** a linked picture of a header/footer part after Change Source, Update Now or Break Link */
export interface HfPictureLink {
  /** the file it names from now on; null: the link is gone, the picture keeps its bytes */
  target: string | null
  /** the bytes read from the file by Update Now, embedded in place of the old ones */
  bytes?: { base64: string; mime: NewImage['mime'] }
  docPr?: string
}

/** Placeholder for NUMPAGES (total pages) fields in headers/footers; the renderer substitutes the total page count and saving writes the field back (PAGE uses PAGE_MARK the same way) */
export const TOTAL_PAGES_MARK = '\uE000'
/** Placeholder for PAGE fields in headers/footers; a private-use character so literal '#' text in the part can never be mistaken for the field position */
export const PAGE_MARK = '\uE001'
/** Placeholder for SECTIONPAGES fields in headers/footers: the renderer substitutes the page count of the page's section, saving writes the field back */
export const SECTION_PAGES_MARK = '\uE002'

/** display-only image in a header/footer part (logos etc.; saving preserves the part's bytes) */
export interface HfImage {
  dataUrl: string
  widthPx?: number
  heightPx?: number
  /** wp:anchor floating / VML position:absolute (otherwise inline) */
  floating?: boolean
  /** behind body text (negative VML z-index / wp:anchor behindDoc): picture watermarks */
  behind?: boolean
  /** the header's picture watermark shape (Word's WordPictureWatermark / ours) */
  watermark?: boolean
  /** VML mso-position-horizontal / wp:positionH wp:align */
  posH?: 'left' | 'center' | 'right'
  /** VML mso-position-vertical / wp:positionV wp:align */
  posV?: 'top' | 'center' | 'bottom'
  /** wp:positionH wp:posOffset (px); origin per posHRel */
  posXPx?: number
  /** wp:positionV wp:posOffset (px); origin per posVRel */
  posYPx?: number
  /** wp:positionH relativeFrom: the band offsets/alignments measure in (left/rightMargin = the side margin strips; inside/outside map to them) */
  posHRel?: 'page' | 'margin' | 'leftMargin' | 'rightMargin'
  /** wp:positionV relativeFrom ('paragraph' also covers 'line'; top/bottomMargin = the header/footer margin bands) */
  posVRel?: 'page' | 'margin' | 'paragraph' | 'topMargin' | 'bottomMargin'
  /** wp:anchor wrap mode; square/tight/through/topBottom header images push the body below them */
  wrap?: 'none' | 'square' | 'tight' | 'through' | 'topBottom'
  /** v:imagedata gain / blacklevel as fractions (Word's washout preset: 0.3 / 0.35) */
  washout?: { gain: number; blackLevel: number }
  /** the turn (pic a:xfrm rot, VML style rotation), degrees clockwise about the box center */
  rotationDeg?: number
  /**
   * v:textpath WordArt (text watermark): the renderer stretches the string's
   * glyph ink to the box like Word's fitshape; dataUrl is empty
   */
  wordArt?: {
    text: string
    fontFamily?: string
    bold?: boolean
    italic?: boolean
    colorHex: string
    opacity: number
  }
  /** w:jc of the containing paragraph (inline images follow paragraph alignment) */
  align?: 'left' | 'center' | 'right'
  /** index (in the part's paras) of the layout-table row whose cell holds the
   *  anchor run; paragraph-relative vertical offsets measure from that row's top */
  anchorPara?: number
  /** source crop (a:srcRect) as fractions of the source picture (display-only) */
  crop?: { l: number; t: number; r: number; b: number }
  /** ordinal of its <w:drawing> in the part XML: set on single-picture anchors,
   *  the ones the strip can move and resize (HeaderFooter.pictureEdits keys) */
  drawing?: number
  /** wp:anchor distL/distR/distT/distB (px): text clearance of a wrapped drawing */
  wrapDistPx?: { l: number; r: number; t: number; b: number }
  /** HfLinkedPicture.drawing of the picture, when it is linked to a file */
  linkDrawing?: number
  /** the line a picture on a line of its own stands on. `n` counts such lines of
   *  the part (the pictures of one paragraph share theirs); `before` is how many
   *  of the part's paragraphs come before the line, so it is drawn before the
   *  paragraph of that index; the spacing is its paragraph's own (twips). */
  line?: {
    n: number
    before: number
    spaceBefore?: number
    spaceAfter?: number
    /** its paragraph's HfSource.at */
    at?: string
    /** no text paragraph of the part comes before it */
    lead?: true
  }
  /** ordinal of its <w:drawing> in the part XML, on a picture that can lead
   *  somewhere when followed: one picture with a wp:docPr, on a line of its own
   *  or floating (HeaderFooter.pictureHyperlinks keys) */
  hlinkDrawing?: number
  /** where the picture leads now */
  hlink?: PictureHyperlink
}

/** Parsed content of one header/footer part (any w:type variant). */
export interface HfPartInfo {
  /** plain text, PAGE fields shown as PAGE_MARK, NUMPAGES as TOTAL_PAGES_MARK, SECTIONPAGES as SECTION_PAGES_MARK */
  text: string
  hasPageNumber: boolean
  paras: HfParagraph[]
  /** images in the part (display-only; text edits do not affect their bytes) */
  images?: HfImage[]
  /** the part's pictures linked to files, for Edit > Links */
  linkedPictures?: HfLinkedPicture[]
  /** the INCLUDETEXT / LINK fields of the part's XML, text boxes included, for Edit > Links */
  linkFields?: BlockLinkField[]
}

/** One display run of footnote/endnote body text (for page-bottom rendering; editing still uses plain text) */
export interface NoteRun {
  text: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  /** hex without '#' */
  color?: string
  sizeHalfPoints?: number
  /** Latin font (direct w:ascii, else w:hAnsi) */
  fontAscii?: string
  /** East-Asian font (w:eastAsia) — save-side only, parse does not recover it */
  font?: string
  /** w:caps ('all') / w:smallCaps ('small') display transform, 'none' = explicit off */
  caps?: 'all' | 'small' | 'none'
  /** w14:textOutline solid srgb stroke (display only) */
  textOutline?: TextOutline
  /** run is inside a w:ins (tracked insertion) */
  ins?: RevisionInfo
  /** run is inside a w:del (tracked deletion; text came from w:delText) */
  del?: RevisionInfo
  /** w:vertAlign through the run's whole chain (a "(1)" mark's brackets wear the reference style) */
  vertAlign?: 'superscript' | 'subscript'
  /** stands for the note's own number where the file puts it after other text (text is '') */
  refMark?: true
}

/** Paragraph properties of one note paragraph, resolved through its style chain (display only) */
export interface NoteParaFormat {
  /** the visual side: w:jc left / right of a w:bidi paragraph arrive swapped */
  align?: ParaAlign
  indentLeftTwips?: number
  indentRightTwips?: number
  /** negative = hanging */
  indentFirstLineTwips?: number
  /** widow/orphan control turned off: a single line may stay on or move to a page */
  widowControl?: false
  keepLines?: true
}

/** One footnote or endnote (display/edit model; separators are preserved separately). */
export interface NoteInfo {
  /** original w:id, unique within its part */
  id: string
  /** plain text, paragraphs joined with \n */
  text: string
  /** rich display runs (one group per paragraph); gone when an edit rebuilds the note as plain text */
  richParas?: NoteRun[][]
  /** paragraph properties, one entry per paragraph; absent when every paragraph has the defaults */
  paraFormats?: NoteParaFormat[]
  /** no w:footnoteRef/w:endnoteRef run in the note body: Word renders the entry without a number mark */
  noRefMark?: true
  /** the white space between the number mark and the text, where it is not one space */
  markGap?: string
  /** the first note paragraph is right-to-left (w:bidi, own or through its style chain) */
  bidi?: true
  /** the bookmarks that open inside the note, as the file has them (a note edited since is rewritten without them) */
  bookmarks?: string[]
  /** the INCLUDETEXT / LINK fields of the note as the file has them, for Edit > Links */
  linkFields?: BlockLinkField[]
  /** what Edit > Links did to them: made in the note's own XML when it is written */
  linkFieldEdits?: LinkFieldEdits
  /** a new note inserted with a custom mark: `text` opens with it, and the entry writes it as the superscript mark run */
  customMark?: string
  /** made in this session: the file holds no bytes for it, whatever entry once had its id */
  created?: true
  /** the note was converted from the other kind in this session: where its bytes live in the file */
  origin?: { kind: 'footnote' | 'endnote'; id: string }
  /** w:pStyle of the first note paragraph (notes without one render with Normal metrics) */
  styleId?: string
  /** the note body holds a Zotero citation field (note text is displayed flat, so the
   *  field is invisible to the Zotero bridge until note fields are editable) */
  zoteroField?: true
  /** spacing of the first note paragraph resolved through its style chain and docDefaults (twips) */
  spacing?: {
    beforeTwips?: number
    afterTwips?: number
    lineRule?: 'auto' | 'atLeast' | 'exact'
    lineRawTwips?: number
  }
  /** tracked changes the editor accepted / rejected in this note: replayed on the
   *  entry's original bytes at save (the rich runs already show the outcome) */
  revisionsResolved?: RevisionResolution[]
}

/** the notes part's separator paragraph (w:type="separator"): its style and resolved spacing size the separator row */
export interface NoteSeparator {
  styleId?: string
  spacing?: NoteInfo['spacing']
}

/** display-only run of a field result: the Run subset the passthrough renderer paints */
export type FieldRun = Pick<
  Run,
  | 'text'
  | 'bold'
  | 'italic'
  | 'underline'
  | 'color'
  | 'sizeHalfPoints'
  | 'font'
  | 'fontAscii'
  | 'csFont'
  | 'effRtl'
  | 'link'
  | 'styleId'
  | 'math'
>

/** a piece of field text with the direct formatting it carries */
export interface FieldTextRun {
  text: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
}

/** Display/edit model for a protected field paragraph. */
export interface FieldDisplay {
  /** tocLine: "text .... page"; text: plain visible result; pageBreak: invisible marker */
  kind: 'tocLine' | 'text' | 'pageBreak'
  /** visible text (tocLine: entry title; text: whole result) */
  left?: string
  /** page number for tocLine */
  right?: string
  /** the tocLine's title in pieces, when some of it is bold, italic or underlined (a citation's original formatting) */
  leftRuns?: FieldTextRun[]
  /** the page number in pieces, when some of it is bold or italic (an index entry's marked pages) */
  rightRuns?: Array<{ text: string; bold?: boolean; italic?: boolean }>
  /** TOC outline level 1-9 */
  level?: number
  /** bookmark anchor of the tocLine hyperlink (_Toc...), for click-to-jump */
  anchor?: string
  /** tocLine whose whole result is a tracked deletion (left/right hold the deleted text) */
  deleted?: boolean
  /** the deleted tocLine's paragraph mark is deleted too: Word's markup view shows no line at all */
  markDeleted?: boolean
  /** numbering marker of the entry's w:numPr ("1.", "1.1."), computed at parse time */
  num?: string
  /** display-only metrics of the entry paragraph (direct pPr/run values; Word
   *  sizes TOC lines by them while the style carries nothing) */
  szHalfPoints?: number
  /** face of the visible result runs (text fields: dominant; tocLine: leading run): drives the line factor */
  fontFamily?: string
  /** tocLine: eastAsia face of the first result run with CJK ink when the leading run is Latin;
   *  Word sizes the line by the tallest face on it */
  eaFontFamily?: string
  /** tocLine: effective ascii face of the page-number run when it differs from fontFamily;
   *  Word sizes the line by the max ascent plus the max descent of both faces */
  pageFontFamily?: string
  /** tocLine: face of the outline-number run when it differs from the title's */
  numFontFamily?: string
  /** tocLine whose leading result run is bold */
  bold?: boolean
  /** character style (w:rStyle) of the tocLine's leading result run */
  runStyleId?: string
  /** tocLine with num: width (twips) of the number cell, from the first line's start to the
   *  left tab stop the title jumps to; absent = a fixed gap after the number */
  numTabTwips?: number
  /** tocLine: effective first-line indent (twips, negative = hanging); the wrapper drops the
   *  paragraph's own indents, so the entry body applies it */
  hangTwips?: number
  /** leader of the tocLine's right tab stop (direct pPr, else the style); undefined = unknown, drawn as dots */
  leader?: TabStop['leader']
  /** position (twips, from the column edge) of that right tab stop; absent = the column edge */
  rightTabTwips?: number
  /** tocLine of a w:bidi paragraph: indents and the tab stop are measured from the right edge */
  bidi?: boolean
  /** generated tocLine whose page follows the title after this separator, with no right tab (TOC \p, INDEX \e) */
  pageSep?: string
  /** generated tocLine that never shows a page number (TOC \n, a heading line) */
  noPage?: boolean
  /** generated tocLine that is not a link to its target (a TOC without \h) */
  noLink?: boolean
  /** formatted result runs of a text field (italic journal names, a manual
   *  drop-cap letter next to body text); their joined text equals `left` */
  runs?: FieldRun[]
  /** text field with no visible result (a paragraph holding only a fldChar end):
   *  Word shows an empty paragraph, so the renderer keeps its line box */
  emptyLine?: boolean
  /** explicit paragraph alignment (text fields): overrides the doc default */
  align?: 'left' | 'center' | 'right' | 'justify'
  lineRule?: 'auto' | 'atLeast' | 'exact'
  lineRawTwips?: number
  lineSpacing?: number
  /** direct w:spacing before/after and w:ind of the field paragraph (twips): the
   *  protected wrapper otherwise inherits the document default paragraph spacing.
   *  A hanging indent is a negative first line. */
  spaceBeforeTwips?: number
  spaceAfterTwips?: number
  /** direct w:beforeAutospacing / w:afterAutospacing (Word's HTML auto spacing) */
  spaceBeforeAuto?: boolean
  spaceAfterAuto?: boolean
  indentLeftTwips?: number
  indentRightTwips?: number
  indentFirstLineTwips?: number
  /** settings.xml doNotUseHTMLParagraphAutoSpacing: spacing lays out as padding, auto = 0 */
  additiveSpacing?: boolean
}

/** Editable text tokens inside an OMML formula; the surrounding math tree is preserved. */
export interface FormulaDisplay {
  tokens: string[]
  /** MathML Core markup for native 2D rendering (absent = flat token fallback) */
  mathml?: string
  /** the paragraph's <m:oMath> fragments, so token edits can re-derive mathml */
  omml?: string
  /** LaTeX source recovered by ommlToLatex; enables full re-editing (absent = token edits only) */
  latex?: string
  /** effective maths run size (m:r w:sz, else paragraph mark / style / defaults); absent = renderer default */
  sizeHalfPoints?: number
  /** m:oMathParaPr/m:jc; absent = centred like Word's default */
  align?: 'left' | 'right' | 'center' | 'centerGroup'
  /** an m:oMathPara: the document's math margins apply (a bare math-only paragraph is inline maths) */
  mathPara?: boolean
  /** the m:oMathPara has no m:jc of its own and follows settings.xml m:defJc */
  jcDefault?: boolean
  /** the paragraph's own alignment, which a jcDefault equation follows when m:dispDef is off */
  paraAlign?: 'left' | 'right' | 'center'
  /** direct w:spacing / w:ind of the equation paragraph (twips), as on FieldDisplay */
  spaceBeforeTwips?: number
  spaceAfterTwips?: number
  spaceBeforeAuto?: boolean
  spaceAfterAuto?: boolean
  indentLeftTwips?: number
  indentRightTwips?: number
  indentFirstLineTwips?: number
  additiveSpacing?: boolean
  /** true when decoded from a MathType OLE embed (originalXml is <w:object>, not <m:oMath>) */
  oleMathType?: boolean
}

/** One axis of an embedded chart (c:catAx / c:valAx / c:dateAx) */
export interface ChartAxis {
  /** axis title text; an empty c:title shows Word's "Axis Title" placeholder */
  title?: string
  /** axis line color, hex without '#'; absent = a:noFill */
  line?: string
  /** c:delete: the axis (labels and line) is not drawn */
  deleted?: boolean
  /** tick-label size in pt (c:txPr sz); absent = renderer default */
  fontPt?: number
  /** tick-label color (c:txPr solid fill), hex without '#'; absent = renderer default */
  color?: string
  /** major gridline color (c:majorGridlines); absent = the part draws no major gridlines */
  gridLine?: string
}

/** One data series of an embedded chart, read from the cached values in its chart part. */
export interface ChartSeries {
  name?: string
  /** cached numeric values by category position; null = gap in the cache */
  values: (number | null)[]
  /** explicit series fill (c:ser/c:spPr solid fill), hex without '#' */
  color?: string
  /** explicit per-point fills (c:dPt), e.g. pie slice colors; sparse by point index */
  pointColors?: (string | null)[]
  /** scatter/bubble: numeric x of each point (c:xVal) */
  xValues?: (number | null)[]
  /** bubble: point sizes (c:bubbleSize) */
  sizes?: (number | null)[]
  /** scatter: connect the points (c:scatterStyle line*, unless the series line is a:noFill) */
  line?: boolean
}

export type ChartexLayout =
  'waterfall' | 'funnel' | 'treemap' | 'sunburst' | 'boxWhisker' | 'histogram' | 'pareto'

/**
 * Display/edit model of an embedded chart, extracted from its chart part
 * (word/charts/chartN.xml). Edits patch only cached texts/numbers in that
 * part; the chart structure stays untouched. The embedded workbook is NOT
 * updated, so Word's "Edit Data" sheet will still show the pre-edit numbers.
 */
export interface ChartDisplay {
  /** zip path of the chart part this model was read from */
  partPath: string
  /** the part is one of ours and nobody has changed it since: it can be written anew from
   *  this model, whatever the number of categories and series (see chart-rebuild.ts) */
  rebuildable?: boolean
  /** stock: the series are read per category as high / low / close (four: open first);
   *  surface: the series are the rows of a grid over the categories, drawn from above */
  kind:
    'bar' | 'line' | 'pie' | 'area' | 'scatter' | 'bubble' | 'radar' | 'stock' | 'surface' | 'other'
  /** a chart of the 2014 extension (cx:): the shape it is drawn as. `kind` stays the nearest
   *  classic kind, which the legend and the plot margins go by */
  layout?: ChartexLayout
  /** bar charts: c:barDir="bar" (horizontal bars); default is column direction */
  horizontal?: boolean
  /** c:grouping: series stack per category (percentStacked normalizes each category to 100%) */
  grouping?: 'stacked' | 'percentStacked'
  /** line/radar charts: draw point markers (c:marker) */
  markers?: boolean
  /** radar charts: c:radarStyle (filled draws opaque polygons) */
  radarStyle?: 'standard' | 'marker' | 'filled'
  /** doughnut hole as % of the radius (c:holeSize); absent = solid pie */
  holePct?: number
  /** pie: slice offset from the center as % of the radius (c:explosion) */
  explosionPct?: number
  /** data labels (c:dLbls show* flags, label text size/color, c:numFmt); absent = none */
  dataLabels?: {
    val?: boolean
    pct?: boolean
    cat?: boolean
    fontPt?: number
    color?: string
    numFmt?: string
  }
  /** title text size in pt (c:title rich text sz); absent = renderer default */
  titleFontPt?: number
  /** legend text size in pt (c:legend/c:txPr sz); absent = renderer default */
  legendFontPt?: number
  /** legend position (c:legend/c:legendPos); absent = no c:legend element */
  legendPos?: 'b' | 'l' | 'r' | 't' | 'tr'
  /** the chart part has no c:legend (models built without one keep the default legend) */
  noLegend?: boolean
  /** chart-area border color (c:chartSpace/c:spPr/a:ln), hex without '#'; absent = no border */
  frameLine?: string
  /** bottom (x) and left (y) axes as classified by c:axPos; absent = not in the part */
  xAxis?: ChartAxis
  yAxis?: ChartAxis
  /** c:dTable: data table under the plot (showKeys puts legend keys in the row header) */
  dataTable?: { keys: boolean; horz: boolean; vert: boolean; outline: boolean; line?: string }
  /** chart title; undefined when the chart has no title part (then not editable) */
  title?: string
  categories: string[]
  series: ChartSeries[]
  /** series color cycle from the chart style + theme accents (hex, no '#'); absent = Office default */
  palette?: string[]
  /** display size (from wp:extent), editable via the corner resize handle */
  widthPx?: number
  heightPx?: number
  /** a 3-D chart (c:bar3DChart, c:line3DChart, c:area3DChart, c:pie3DChart) as the stage it is drawn on */
  stage?: ChartModel
  /** the categories as read with the stage: one that differs later was edited in the document */
  stageCategories?: string[]
}

/** One SmartArt shape from the precomputed diagram drawing part (dsp:sp), in px */
export interface DiagramShape {
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  /** a:prstGeom preset (roundRect/ellipse/...); rendering approximates by radius */
  prst?: string
  /** solid fill (hex without '#') */
  fillHex?: string
  /** a:ln stroke color (hex without '#'); connectors (prst=line, zero cx/cy) render as rules */
  lnHex?: string
  /** a:ln stroke width in px */
  lnWPx?: number
  /** picture fill (a:blipFill) */
  imageDataUrl?: string
  /** a:stretch/a:fillRect fractions of the picture fill (negative = bleed) */
  fillRect?: { l: number; t: number; r: number; b: number }
  /** paragraph texts of the shape's txBody */
  texts?: string[]
  fontSizePt?: number
  textColorHex?: string
  /** rotation in degrees (a:xfrm rot / 60000) */
  rotDeg?: number
  flipH?: boolean
  flipV?: boolean
  /** dsp:txXfrm: the text's own frame in diagram px; rotDeg is its net turn
   *  (shape rot + txXfrm rot), so text on a turned shape stays upright */
  textBox?: { xPx: number; yPx: number; wPx: number; hPx: number; rotDeg?: number }
  /** paragraphs of the txBody, set together with textBox */
  paras?: DiagramPara[]
  textBold?: boolean
  /** a:bodyPr anchor */
  textAnchor?: 't' | 'ctr' | 'b'
  /** a:bodyPr lIns/tIns/rIns/bIns in px */
  textInsetsPx?: { l: number; t: number; r: number; b: number }
}

/** One paragraph of a diagram shape's text */
export interface DiagramPara {
  text: string
  align?: 'left' | 'center' | 'right' | 'justify'
  rtl?: boolean
  /** a:buChar */
  bullet?: string
  /** a:pPr marL / indent in px (a bullet hangs in a negative indent) */
  marginPx?: number
  indentPx?: number
}

/** SmartArt display-only degrade from diagrams/drawingN.xml (Word's resolved layout) */
export interface DiagramDisplay {
  widthPx: number
  heightPx: number
  shapes: DiagramShape[]
  /** anchored-drawing offset of the diagram's own wp:anchor (EMU) */
  offsetXEmu?: number
  offsetYEmu?: number
  /** wrapNone/behind/front anchor (or sharing a paragraph with other drawings): leaves the flow like Word */
  floating?: boolean
  /** drawing-canvas display (lockedCanvas): text renders at its raw font size
   *  and overflows the scaled child geometry instead of clipping (LO behavior) */
  canvas?: boolean
}

/** A new chart to embed at save time (becomes word/charts/chartN.xml + relationship). */
export interface NewChart {
  /** scatter reads `categories` as the x of each point (a category that is not a number
   *  takes its 1-based position) */
  kind: 'bar' | 'line' | 'pie' | 'area' | 'radar' | 'scatter' | 'stock' | 'surface'
  /** a chart of the 2014 extension: saved as a chartEx part of this layout; `kind` is then
   *  the nearest classic kind, as it reads back */
  layout?: ChartexLayout
  /** bar charts: horizontal bars (Word's Bar) instead of columns */
  horizontal?: boolean
  title?: string
  categories: string[]
  series: Array<{ name: string; values: (number | null)[] }>
}

/** Editable interchange model of one table cell (type === 'table' blocks). */
export interface TableParagraph extends ParaFormat {
  runs: Run[]
  /** the paragraph's tracked property change (w:pPrChange) as the editor holds it: JSON of Block.pPrChangeInfo; absent = none */
  pPrChange?: string
  pPrResolution?: { source: string; mode: RevisionXmlMode }
  /** w:pStyle of the cell paragraph (style CSS: fonts/spacing reach cell content) */
  styleId?: string
  /** bookmark names whose w:bookmarkStart/End sit in the cell paragraph (REF/TOC anchors) */
  bookmarks?: string[]
  /** _-prefixed Word-internal bookmark names (_Ref/_Toc/_Hlk), re-emitted for the same reason */
  hiddenBookmarks?: string[]
  /** comment ranges no run of the cell paragraph carries: they open here (see Block.commentStarts) */
  commentStarts?: string[]
  /** comment ranges no run of the cell paragraph carries: they close here */
  commentEnds?: string[]
  /** list paragraph inside the cell (w:numPr) */
  list?: { kind: 'bullet' | 'ordered'; numId: string; ilvl: number }
}

/** One cell border (a w:tcBorders child element) */
export interface CellBorder {
  /** w:val, e.g. single/dashed/double; 'none' means explicitly no border */
  style: string
  /** w:sz, in 1/8 pt units */
  szEighths?: number
  /** hex without '#', or 'auto' */
  color?: string
}

export interface CellBorders {
  top?: CellBorder
  left?: CellBorder
  bottom?: CellBorder
  right?: CellBorder
  /** w:tl2br — top-left to bottom-right diagonal ("\") */
  tl2br?: CellBorder
  /** w:tr2bl — top-right to bottom-left diagonal ("/") */
  tr2bl?: CellBorder
}

/** Table-level borders (w:tblBorders), including inner horizontal/vertical lines.
 *  The diagonals are cell-level only: CT_TblBorders has no tl2br/tr2bl child. */
export interface TableBorders extends CellBorders {
  insideH?: CellBorder
  insideV?: CellBorder
}

/** Cell margins (twips); unspecified sides inherit the table-level/Word defaults (0 top/bottom, 108 left/right) */
export interface CellMargins {
  top?: number
  left?: number
  bottom?: number
  right?: number
}

export interface TableCell {
  /** paragraph texts inside the cell */
  paras: string[]
  /** inside an editing permission range open to everyone (w:permStart w:edGrp="everyone"): editable in a read-only protected document */
  permEditable?: boolean
  /** rich paragraph content; when present this is the formatting source of truth */
  richParas?: TableParagraph[]
  /** this cell's margin overrides (w:tcMar) */
  cellMarTwips?: CellMargins
  /** nested tables inside this cell (shown as read-only sub-tables; bytes kept faithful by the outer table) */
  nestedTables?: TableModel[]
  /** anchored shapes/textboxes inside cell paragraphs (display-only; Word grows the row to hold them) */
  anchoredBoxes?: TextboxDisplay[]
  /** per anchored box: index of its anchor paragraph (positionV "paragraph" origin); absent = cell top */
  anchoredBoxAnchors?: number[]
  /**
   * per anchored box: a paragraph holding only the drawings of its anchor
   * paragraph, which that paragraph's boxes can be saved from outside the
   * table; null where the boxes are not the paragraph's anchored drawings one for one
   */
  anchoredBoxXml?: (string | null)[]
  /** per nested table: how many cell paragraphs precede it (reading-order anchor); absent = after all paragraphs */
  nestedTableAnchors?: number[]
  colSpan?: number
  /** display-only placeholder spanning a row's w:gridBefore/w:gridAfter columns (no borders/fill, not written back as w:tc) */
  gridGap?: boolean
  /** 'restart' opens a vertical merge, 'continue' is a merged-away cell */
  vMerge?: 'restart' | 'continue'
  /** cell shading fill, hex without '#' (w:shd w:fill) */
  fill?: string
  /** text colour every run shares, else the table style's; hex without '#' */
  color?: string
  bold?: boolean
  /** the table style's shading and conditional lines for this cell under the table's
   *  w:tblLook (table-style-cells.ts): drawn under the cell's own fill / borders and
   *  never saved, since Word keeps them in the style */
  styleFill?: string
  styleBorders?: CellBorders
  /** what the table style's conditional formatting hands to runs without their own rPr;
   *  the cell paints only these (the aggregates above are already carried by the runs) */
  styleColor?: string
  styleBold?: true
  align?: ParaAlign
  /** vertical alignment (w:vAlign): top (default)/center/bottom */
  vAlign?: 'top' | 'center' | 'bottom'
  /** vertical text (w:textDirection): tbRl = vertical right-to-left, btLr = horizontal rotated 90° (bottom-up);
   *  lrTb = explicitly horizontal (an edit clearing a parsed direction) */
  textDirection?: 'tbRl' | 'btLr' | 'lrTb'
  /** w:noWrap: the cell never wraps its text */
  noWrap?: boolean
  /** w:tcFitText: each paragraph is one line, squeezed or spread to the cell's width */
  fitText?: boolean
  /** w:hideMark: the end-of-cell mark does not count toward the row height */
  hideMark?: boolean
  /** the preferred width is measured in percent of the table (w:tcW w:type="pct") */
  widthPct?: boolean
  /** the editor changed textDirection / cellMarTwips / noWrap / fitText: regeneration writes them
   *  from the model instead of keeping the rawTcPr bytes */
  tcPrEdited?: boolean
  /** legacy horizontal merge (w:hMerge, intermediate parse state): continue cells fold into the restart cell to their left */
  hMerge?: 'restart' | 'continue'
  /** cell borders (w:tcBorders); undefined = no tcBorders (table-level/style borders apply) */
  borders?: CellBorders
  /** raw <w:tcPr>…</w:tcPr> bytes: surgically patched on regeneration so unmodeled
   *  properties (tcMar/textDirection etc.) are not lost */
  rawTcPr?: string
  /** cell-level revision (tcPr w:cellIns / w:cellDel) */
  cellRevision?: { kind: 'ins' | 'del' } & RevisionInfo
  /** tracked cell-property change (tcPr w:tcPrChange); null = accepted */
  tcPrChange?: PropChangeInfo | null
  /** tracked vertical-merge revision (tcPr w:cellMerge); null = accepted */
  cellMerge?: PropChangeInfo | null
}

export type TableAutoFitMode = 'contents' | 'window' | 'fixed'

/** A table's preferred width (w:tblW): none, a length, or a share of the text column in percent. */
export type TablePreferredWidth =
  { type: 'auto' } | { type: 'dxa'; twips: number } | { type: 'pct'; pct: number }

/** Word's Table Style Options (w:tblLook). */
export interface TableLook {
  firstRow: boolean
  lastRow: boolean
  firstColumn: boolean
  lastColumn: boolean
  bandedRows: boolean
  bandedColumns: boolean
}

/** Editable interchange model of a table block, extracted from or generated to OOXML. */
export interface TableModel {
  rows: TableCell[][]
  /** relative column widths in percent (from w:tblGrid) */
  colWidthsPct?: number[]
  /** absolute column widths in twips (w:tblGrid); only when every gridCol > 0 */
  colWidthsTwips?: number[]
  /** table width as a percentage of the body width (w:tblW type="pct"); absolute widths are ignored when set */
  widthPct?: number
  /** autofit layout (no fixed w:tblLayout; w:tblW auto/absent/zero or pct): display may widen columns to min-content */
  autoLayout?: boolean
  /** colWidthsTwips are the unequal w:tblGrid Word saved for an autofit (tblW auto or dxa) table: Word's own
   * layout, already sized to its words, so display widens a column only past a true overflow */
  layoutGrid?: boolean
  /** autofit pct table with no w:tcW on any cell: Word ignores the grid and sizes the columns
   * from their content (min/max-content distribution), so display must do the same */
  contentAutofit?: boolean
  /** editable Word AutoFit mode (w:tblLayout + w:tblW) */
  autoFit?: TableAutoFitMode
  /** w:tblW as declared; undefined = the width `autoFit` implies. Written as is */
  preferredWidth?: TablePreferredWidth
  /** explicit positive w:tblW type="dxa" without a fixed layout: Word draws a left-aligned
   * table at its declared grid even past the paper edge */
  dxaWidth?: boolean
  /** literal w:tblLayout type="fixed": Word keeps the declared column widths even when the
   * table runs past the paper edge (content clips there), so display must never narrow them */
  fixedLayout?: boolean
  /** display only, never saved: an autofit table drawn at the grid Word saved (a pct
   *  table whose grid is Word's own layout), so the page breaks a too-long word inside
   *  its column like Word instead of widening the column */
  drawFixed?: boolean
  /** sum of the column widths w:noWrap cells pin at their w:tcW (twips): over the text column,
   *  Word shrinks every pinned column proportionally and the noWrap cells wrap after all */
  noWrapPinnedTwips?: number
  /** table-level default cell margins (w:tblCellMar) */
  cellMarTwips?: CellMargins
  /** w:tblCellSpacing (twips, half the gap between adjacent cells); cells render boxed with gaps */
  cellSpacingTwips?: number
  /** table shading (tblPr w:shd), hex without '#'; shows through transparent cells and cell-spacing gaps */
  fill?: string
  /** table-level borders (w:tblBorders); undefined = not declared (default gridlines apply) */
  borders?: TableBorders
  /** the borders are the table style's (no w:tblBorders of its own): drawn, never saved */
  bordersFromStyle?: true
  /** the table's own w:tblStyleRowBandSize: rows per band, over the style's */
  rowBandSize?: number
  /** table horizontal alignment (tblPr w:jc); default left */
  align?: 'left' | 'center' | 'right'
  /** table left indent (w:tblInd, twips; effective only with left alignment) */
  indentTwips?: number
  /**
   * absolutely positioned floating table (w:tblpPr + w:tblOverlap, P19 canvas
   * pages): x/y in twips from the anchors' top-left (page anchors by
   * default). Only applies when the tblPr is built fresh (generated tables).
   */
  floatPos?: {
    xTwips: number
    yTwips: number
    horzAnchor?: 'page' | 'margin' | 'text'
    vertAnchor?: 'page' | 'margin' | 'text'
    /** w:tblpXSpec / w:tblpYSpec alignment keywords (display; win over x/y) */
    xSpec?: 'left' | 'center' | 'right' | 'inside' | 'outside'
    ySpec?: 'top' | 'center' | 'bottom' | 'inside' | 'outside'
    /** gap between the floating table and surrounding text (w:*FromText) */
    distanceTwips?: CellMargins
  }
  /** floating table (w:tblpPr): text wraps around the side opposite the anchor */
  floatSide?: 'left' | 'right' | null
  /** per-row height (twips, w:trHeight; null = not set), aligned with rows */
  rowHeightsTwips?: Array<number | null>
  /** per-row height rule (w:trHeight w:hRule; absent/legacy models = atLeast), aligned with rows */
  rowHeightRules?: Array<'atLeast' | 'exact' | null>
  /** per-row repeat-as-header flag (w:trPr/w:tblHeader), aligned with rows */
  repeatHeaderRows?: Array<boolean | null>
  /** per-row w:cantSplit (row may not break across pages); null = keep the original trPr bytes */
  rowCantSplit?: Array<boolean | null>
  /** alt text (tblPr w:tblCaption / w:tblDescription); '' removes the element, undefined leaves it */
  caption?: string
  description?: string
  /** per-row raw <w:trPr>…</w:trPr> bytes (passed through verbatim), aligned with rows */
  rawTrPrs?: Array<string | null>
  /** row-level revisions (trPr w:ins/w:del = inserted/deleted row), aligned with rows */
  rowRevisions?: Array<({ kind: 'ins' | 'del' } & RevisionInfo) | null>
  /** table style reference (w:tblStyle w:val); '' = explicitly no style, undefined = leave as-is */
  tblStyleId?: string
  /** conditional table-style switches (w:tblLook) */
  tableLook?: TableLook
  /** RTL table (tblPr w:bidiVisual): columns display right to left */
  bidiVisual?: boolean
  /** tracked table-property change (tblPr w:tblPrChange); null = accepted */
  tblPrChange?: PropChangeInfo | null
  /** tracked grid change (tblGrid w:tblGridChange); null = accepted */
  tblGridChange?: PropChangeInfo | null
  /** per-row tracked row-property change (trPr w:trPrChange), aligned with rows */
  rowPrChanges?: Array<PropChangeInfo | null>
  /** per-row raw <w:tblPrEx>…</w:tblPrEx> bytes (passed through verbatim), aligned with rows */
  rawTblPrExs?: Array<string | null>
  /** per-row tracked table-property exception change (tblPrEx w:tblPrExChange), aligned with rows */
  rowTblPrExChanges?: Array<PropChangeInfo | null>
}

/**
 * One ink annotation (freehand strokes) to write at save time. Becomes a floating
 * anchored picture (wp:anchor, in front of text) inside its anchor paragraph;
 * word/media/... + relationship are created like NewImage.
 */
export interface NewInkImage {
  /** index into the finalBlocks array of the anchor block */
  blockIndex: number
  /** transparent PNG bytes, base64 encoded */
  base64: string
  widthPx: number
  heightPx: number
  /** offset from the text column's left edge (may be negative) */
  offsetXPx: number
  /** offset from the top of the anchor paragraph (may be negative) */
  offsetYPx: number
  /** opaque editor payload stored in wp:docPr descr (stroke vectors) */
  payload?: string
}

/** One ink annotation read back from a document (display/restore model). */
export interface InkInfo {
  /** docxIndex of the paragraph carrying the anchored drawing */
  anchorIndex: number
  offsetXPx: number
  offsetYPx: number
  widthPx: number
  heightPx: number
  /** embedded PNG as data URL; null when the media part is unreadable */
  dataUrl: string | null
  /** editor stroke payload from wp:docPr descr; null when absent */
  payload: string | null
}

/**
 * Text wrapping of a floating image (wp:anchor):
 * square-* = square wrap (text flows around, image on left/right), topBottom = top and
 * bottom, behind = behind text, front = in front of text.
 */
/**
 * Wrap modes. tight/through still render approximated as square, but the model keeps
 * them distinct for fidelity: the wrap element is not rebuilt unless the wrap is
 * explicitly changed, and repositioning reuses the original wrapTight/wrapThrough
 * bytes (including wp:wrapPolygon) as a whole. A picture switched to tight/through
 * is written with the outline of its rectangle.
 */
export type ImageWrap =
  | 'square-left'
  | 'square-right'
  | 'tight-left'
  | 'tight-right'
  | 'through-left'
  | 'through-right'
  | 'topBottom'
  | 'behind'
  | 'front'

/** wp:anchor distT / distB / distL / distR, in EMU */
export interface AnchorWrapDistances {
  topEmu?: number | null
  bottomEmu?: number | null
  leftEmu?: number | null
  rightEmu?: number | null
}

/** A new image to embed at save time (becomes word/media/... + relationship). */
export interface NewImage {
  /** raw image bytes, base64 encoded (empty when sourcePart is set) */
  base64: string
  mime: 'image/png' | 'image/jpeg' | 'image/gif'
  /**
   * the picture as an SVG file, base64 encoded: written as a second media part
   * the blip names in its Office 2016 svgBlip extension, the raster bytes
   * staying as the fallback older readers show
   */
  svgBase64?: string
  /** reuse this media part of the document being saved instead of landing base64 */
  sourcePart?: string
  /** Word's Link to File: the outside file the picture also names (`r:link`, an external relationship) */
  linkTarget?: string
  /** where the picture leads when followed (an a:hlinkClick on its wp:docPr) */
  hyperlink?: PictureHyperlink
  widthPx: number
  heightPx: number
  /** paragraph alignment for the image (w:jc) */
  align?: 'left' | 'center' | 'right'
  /** alternative text (wp:docPr descr) */
  altText?: string
  /** floating wrap mode; absent = inline */
  wrap?: ImageWrap
  /**
   * numeric anchor position in EMU (only with `wrap`): positionH relative to
   * the column, positionV relative to the anchor paragraph. Absent = the
   * wrap mode's default <wp:align> placement. `relativeTo: 'page'` pins both
   * axes to the page box instead (full-page backgrounds).
   */
  posOffsetEmu?: { x: number; y: number; relativeTo?: 'page' | 'margin' }
  /** distance from text of a floating picture (only with `wrap`); a side left out keeps the default */
  wrapDistEmu?: AnchorWrapDistances
  /**
   * margin-relative align pair (Word position-gallery presets; only with
   * `wrap`): written as <wp:align> relative to the margin box — the same
   * bytes the original-image patch path (imagePatchOf.posH/posV) produces.
   * Ignored when `posOffsetEmu` is set (numeric offsets win, like the patch
   * path); needs both axes to take effect.
   */
  posH?: 'left' | 'center' | 'right'
  posV?: 'top' | 'center' | 'bottom'
  /**
   * stacking rank among anchored drawings (only with `wrap`): written as
   * relativeHeight base + zOrder, so overlapping behindDoc anchors keep a
   * deterministic paint order (higher = in front). Absent = base value.
   */
  zOrder?: number
  /**
   * explicit w:spacing on the picture's holder paragraph. Layout-rebuilding
   * writers (pdf2docx) set this so the paragraph does not inherit the
   * template docDefaults (space-after + multiplied line height).
   */
  paraSpacing?: {
    beforeTwips?: number
    afterTwips?: number
    lineTwips?: number
    lineRule?: 'exact' | 'atLeast'
  }
  /** rotation in degrees clockwise (a:xfrm rot) */
  rotDeg?: number
  /** mirror flips (a:xfrm flipH/flipV) */
  flipH?: boolean
  flipV?: boolean
}

export type BlockType = 'paragraph' | 'heading' | 'listItem' | 'table' | 'image' | 'passthrough'

/** direct w:ind of a textbox anchor paragraph (twips; negative firstLine = hanging) */
export interface StrayIndent {
  leftTwips?: number
  rightTwips?: number
  firstLineTwips?: number
}

/** one anchored rule over a text paragraph; px from the column left / paragraph top (space-before included) */
export interface RuleOverlay {
  xPx: number
  yPx: number
  widthPx: number
  /** effective w:spacing before (px): the paragraph box starts below it */
  spaceBeforePx: number
  thicknessPx?: number
  colorHex?: string
}

export interface Block {
  /** stable id for editor bookkeeping */
  id: string
  type: BlockType
  /**
   * Index of the top-level element in <w:body> of the ORIGINAL document.xml.
   * This is the patch anchor. null for blocks created in the editor.
   */
  docxIndex: number | null
  /** exact XML slice from the original document.xml (patch passthrough basis) */
  originalXml: string | null
  /** top-level paragraph inside an editing permission range open to everyone: editable in a read-only protected document */
  permEditable?: boolean
  /** expanded from a w:altChunk part: the chunk's own (modern) layout, not the host's compat mode */
  altChunk?: boolean
  /** heading level 1-9 (type === 'heading') */
  level?: number
  /** level comes from a direct w:outlineLvl on a non-heading style: outline/TOC
   * entry only, rendered with body formatting (Word never restyles for outlineLvl) */
  outlineOnly?: boolean
  /** original w:pStyle val, if any */
  styleId?: string
  /** list info (type === 'listItem') */
  list?: { kind: 'bullet' | 'ordered'; numId: string; ilvl: number }
  /** paragraph-level formatting (paragraph / heading / listItem) */
  format?: ParaFormat
  /** user bookmarks starting in this paragraph (w:bookmarkStart, _internal names excluded) */
  bookmarks?: string[]
  /** Word internal bookmarks (_Ref/_Toc/_Hlk…): hidden from UI, re-emitted on rebuild so REF/TOC anchors survive editing */
  hiddenBookmarks?: string[]
  /** Cross-paragraph comment ranges: ids whose start falls in this paragraph only (end is in a later one). Re-emitted at paragraph start on rebuild to avoid orphaned endpoints */
  commentStarts?: string[]
  /** Cross-paragraph comment ranges: ids whose end falls in this paragraph only. end+reference are re-emitted at paragraph end on rebuild */
  commentEnds?: string[]
  /**
   * Exact original <w:pPr> slice (paragraph / heading / listItem). Regenerated
   * paragraphs reuse it verbatim (text-only edits) or merge format changes
   * into it, so pPr constructs the format model cannot express (keepNext,
   * tabs, paragraph-mark rPr, pPrChange revisions...) survive editing.
   */
  rawPPr?: string
  /** rich text content (paragraph / heading / listItem) */
  runs?: Run[]
  /** human label for protected blocks (localized strings like "Table 3×4", "Image", "Chart") */
  label?: string
  /** plain-text preview for protected blocks */
  previewText?: string
  /** tracked-change records inside a passthrough block's original bytes (deleted fields, unknown content): the editor lists and resolves them through this summary */
  revisionRecords?: TrackedChangeRecord[]
  /** data URL for inline display (type === 'image', or the packaged OLE preview on passthrough) */
  imageDataUrl?: string
  /** further VML pictures sharing one paragraph (PDF-to-DOCX page-anchored table grids), display-only */
  vmlExtraPictures?: Array<{
    imageDataUrl: string
    imageWidthPx: number
    imageHeightPx: number
    imageOffsetXEmu: number
    imageOffsetYEmu: number
    imageWrap: 'behind' | 'front'
    imageRelH: 'page' | 'margin'
    imageRelV: 'page' | 'margin'
  }>
  /** the same picture as the SVG its blip names (svgBlip): drawn instead of the bitmap, never saved from */
  imageVectorUrl?: string
  /** the picture's part is a metafile (EMF / WMF): imageDataUrl is a bitmap drawn from it */
  imageMetafile?: boolean
  /** OLE embed ProgID (o:OLEObject), e.g. "Excel.Sheet.12"; drives the friendly type caption */
  oleProgId?: string
  /** display size from wp:extent in CSS px (type === 'image') */
  imageWidthPx?: number
  imageHeightPx?: number
  /** source crop (a:srcRect) as fractions of the source picture (display-only) */
  imageCrop?: { l: number; t: number; r: number; b: number }
  /** picture recolor (a:lum / a:grayscl / a:biLevel), display-only */
  imageEffects?: ImageEffects
  /** fill placement (a:stretch/a:fillRect) as fractions of the shape box; negative = bleed (display-only) */
  imageFillRect?: { l: number; t: number; r: number; b: number }
  /** Preserved whitespace before an inline picture and its paragraph indents (display-only). */
  imageLeadingText?: string
  imageLeadingFont?: string
  imageLeadingExplicitSpaceWidthPx?: number
  imageLeadingImplicitSpaceCount?: number
  imageParagraphIndentLeft?: number
  imageParagraphIndentRight?: number
  imageParagraphIndentFirstLine?: number
  /** effective w:spacing before/after (twips) of the picture's paragraph: direct,
   *  else the style chain / docDefaults (the wrapper carries no data-style) */
  imageParagraphSpaceBefore?: number
  imageParagraphSpaceAfter?: number
  imageParagraphSpaceBeforeAuto?: boolean
  imageParagraphSpaceAfterAuto?: boolean
  /** settings.xml doNotUseHTMLParagraphAutoSpacing, as FieldDisplay.additiveSpacing */
  imageParagraphAdditiveSpacing?: boolean
  /** direct w:spacing line rule of the picture paragraph: an auto multiple adds
   *  (m - 1) x the mark's single line below the picture */
  imageParagraphLineTwips?: number
  imageParagraphLineRule?: 'auto' | 'atLeast' | 'exact'
  /** paragraph mark rPr (rFonts ascii, eastAsia, sz): sizes that extra line */
  imageMarkFont?: string
  imageMarkFontEastAsia?: string
  imageMarkSizeHalfPoints?: number
  /** wp:inline wp:effectExtent top/bottom (px): Word adds them to the picture line */
  imageEffectExtentTopPx?: number
  imageEffectExtentBottomPx?: number
  /** the block's paragraph keeps its own empty line in Word (sized by the
   *  paragraph mark): side-wrapped anchored pictures, invisible VML picts.
   *  clear = a w:br w:clear in that paragraph: the line resumes below the floats on that side */
  anchorLine?: { styleId?: string; format?: ParaFormat; clear?: 'all' | 'left' | 'right' }
  /** anchored thin-line shapes (fill-in blanks, underline rules) a text paragraph
   *  carries: drawn over the paragraph at their column/paragraph offsets, display only */
  ruleOverlays?: RuleOverlay[]
  /** paragraph alignment of the image (w:jc) */
  imageAlign?: 'left' | 'center' | 'right'
  /** the drawing paragraph's own w:ind left (twips): an inline text box
   *  starts at the indent like any inline content (a photo caption box
   *  indented into the right column) */
  imageIndentLeftTwips?: number
  /** text wrapping of a floating image (wp:anchor); absent = inline (in line with text) */
  imageWrap?: ImageWrap
  /** side-wrapped picture that no text fits beside (a floating table takes the
   *  rest of the column): render as a band at its offset instead of a CSS float */
  imageBand?: boolean
  /** wp:anchor text-wrap distances (EMU; display-only) */
  imageWrapDistTopEmu?: number
  imageWrapDistBottomEmu?: number
  imageWrapDistLeftEmu?: number
  imageWrapDistRightEmu?: number
  /**
   * stacking rank of a floating image among overlapping anchors, decoded from
   * wp:anchor relativeHeight minus the 251658240 base (0 when at/below base).
   * Higher paints in front. Round-trips so opening an untouched doc and saving
   * preserves the original z-order, and the editor's bring-forward/send-back
   * commands write it back. Absent = inline / base level.
   */
  imageZOrder?: number
  /**
   * imageZOrder was compressed from a wild producer relativeHeight
   * (LibreOffice writes 1, 2, …). Word paints by the raw value, so once any
   * wrap/z-order edit rewrites one anchor to base+rank encoding, every
   * normalized sibling must be rewritten too or the saved paint order
   * inverts (save-time harmonization; untouched documents keep their bytes).
   */
  imageZOrderNormalized?: boolean
  /**
   * Horizontal/vertical posOffset (in EMU) of a floating image (wp:anchor
   * with wp:positionH/V using posOffset, not align). Used for free-position
   * drag. Absent when the image uses named alignment (left/center/right) or
   * is inline.
   */
  imageOffsetXEmu?: number
  imageOffsetYEmu?: number
  /** wp:positionV relativeFrom page/margin with a posOffset: imageOffsetYEmu is a page position */
  imageRelV?: 'page' | 'margin' | 'line'
  /** wp:positionH relativeFrom page/margin with a posOffset: imageOffsetXEmu measures from that edge */
  imageRelH?: 'page' | 'margin'
  /** wp:anchor locked="1": moving the picture must not change its anchor paragraph */
  imageAnchorLocked?: boolean
  /** margin-relative wp:align of a floating image (Word position-gallery presets) */
  imagePosH?: 'left' | 'center' | 'right'
  imagePosV?: 'top' | 'center' | 'bottom'
  /** picture rotation in degrees clockwise 0-359 (pic a:xfrm rot / 60000) */
  imageRotDeg?: number
  /** picture mirror flips (pic a:xfrm flipH/flipV) */
  imageFlipH?: boolean
  imageFlipV?: boolean
  /** alternative text of the picture (wp:docPr descr) */
  imageAlt?: string
  /** the outside file the picture is linked to (the target of its blip's `r:link`), as written */
  imageLink?: string
  /** where the picture leads when followed: its own a:hlinkClick, else the w:hyperlink it stands in */
  imageHlink?: PictureHyperlink
  /** the picture is no DrawingML drawing (a VML one): it has no wp:docPr to keep a hyperlink on */
  imageNoHlink?: boolean
  /** picture outline (pic:spPr a:ln solid fill; display-only, like crop) */
  imageBorder?: { color: string; widthPt: number }
  /** editable structure (type === 'table'); untouched original XML still saves byte-identically */
  table?: TableModel
  /** display-only rendering for field passthrough paragraphs (TOC lines etc.) */
  fieldDisplay?: FieldDisplay
  /** true for body-trailing elements (w:sectPr) that are never shown in the editor */
  hidden?: boolean
  /** protected drawing that is just a decorative rule; render as a line, not a chip */
  decorative?: boolean
  /** stroke display of a decorative rule (a:ln); absent = default 1px full-width line */
  ruleColorHex?: string
  ruleThicknessPx?: number
  ruleWidthPx?: number
  /** picture whose rel/media is broken (or metafile-only): render an empty frame + alt text */
  brokenImage?: boolean
  /**
   * Invisible range marker leaked to body top level (w:bookmarkEnd, w:proofErr…):
   * renders as nothing but keeps its body position. Not `hidden` — hidden blocks
   * are moved to the body tail on save, which would relocate the marker.
   */
  invisibleMarker?: boolean
  /** display-only content of anchored textboxes (code boxes, callouts) */
  textboxes?: TextboxDisplay[]
  anchorSnapToGrid?: false
  /** the anchor paragraph's own text runs next to content textboxes (display-only) */
  strayRuns?: Run[]
  /** w:pStyle of the anchor paragraph; styles strayRuns via data-style */
  strayStyleId?: string
  /** the anchor paragraph's direct w:ind (display-only, lays out the stray line) */
  strayIndent?: StrayIndent
  /** w:jc of the anchor paragraph (direct or style): aligns the stray line */
  strayAlign?: ParaAlign
  /** the anchor paragraph is right-to-left (own or inherited w:bidi); strayAlign is the visual value */
  strayBidi?: true
  /** numbering reference of the anchor paragraph: its stray line carries the marker and counts in the list */
  strayList?: { numId: string; ilvl: number }
  /** text tokens of an OMML formula, in document order */
  formulaDisplay?: FormulaDisplay
  /** display/edit model of an embedded chart (set on chart-labeled blocks) */
  chartDisplay?: ChartDisplay
  /** display-only SmartArt degrade from the precomputed diagram drawing part */
  diagramDisplay?: DiagramDisplay
  /**
   * When this block was wrapped in a w:sdt (structured document tag), the
   * original sdtPr + shell bytes are stored here for save-time re-wrapping.
   * The block's runs/format are from sdtContent and are fully editable;
   * saving patches only those runs while keeping the sdt shell verbatim.
   * Holds only the outermost wrapper; read sdtShells for the whole chain.
   */
  sdtShell?: SdtShell
  /**
   * Every block-level control wrapping this block, outermost first (nested
   * controls are captured level by level; sdtShell keeps the outermost for
   * compatibility). Each entry carries its own metadata and open/close bytes,
   * plus the block that owns those bytes, so a specific level can be unwrapped.
   */
  sdtShells?: SdtShell[]
  /**
   * Run-level (inline) content controls inside a paragraph, read-only: they
   * are reported with their tag/title/lock/id and inner text, while their
   * bytes stay untouched in the paragraph's original xml.
   */
  inlineContentControls?: InlineContentControl[]
  /**
   * Move revision: 'from' = content was moved away (shown with strikethrough + red bg),
   * 'to' = content was moved here (shown with green bg). Accept/reject via del/ins marks.
   */
  moveRevision?: 'from' | 'to'
  /**
   * When this paragraph has a tracked paragraph-property change (w:pPrChange),
   * this carries the revision author/date for the review UI badge and navigation.
   * The raw pPrChange XML is preserved in rawPPr and used for accept/reject.
   */
  pPrChangeInfo?: {
    author: string
    date?: string
    dateUtc?: string
    id?: string
    old?: ParaFormat & {
      type?: 'docParagraph' | 'docHeading' | 'docListItem'
      styleId?: string
      level?: number
      kind?: 'bullet' | 'ordered'
      numId?: string
      ilvl?: number
    }
  }
  /** Block insertion/deletion wrapper (w:ins/w:del around a w:tbl &c). A whole paragraph takes the paragraph-mark record instead — the shape readers resolve. */
  blockRevision?: { kind: 'ins' | 'del' } & RevisionInfo
  /** Tracked deletion of the paragraph mark (w:pPr/w:rPr/w:del): Word joins the paragraph into the next one. */
  paraMarkDel?: { author: string; date?: string; dateUtc?: string; id?: string }
  /** Tracked insertion of the paragraph mark (w:pPr/w:rPr/w:ins): rejecting joins the paragraph into the next one. */
  paraMarkIns?: { author: string; date?: string; dateUtc?: string; id?: string }
  /** Tracked formatting change of the paragraph mark (w:pPr/w:rPr/w:rPrChange). */
  paraMarkRPrChange?: { author: string; date?: string; dateUtc?: string; id?: string }
  /** Tracked numbering change (w:pPr/w:numPr/w:numberingChange); the record lives in rawPPr. */
  numberingChange?: PropChangeInfo
  /** Tracked section-property change (w:sectPr/w:sectPrChange) of a section-break paragraph or the trailing hidden sectPr block. */
  sectPrChange?: PropChangeInfo
}

/** numbering marker of a textbox paragraph, resolved at parse time (display only) */
export interface TextboxListMarker {
  text: string
  /** list identity for save-back (w:numPr): which numbering definition this
   * marker comes from; absent on synthesized/edited markers is fine — the
   * editor sets it when the user toggles a list inside the box */
  numId?: string
  ilvl?: number
  /** 'bullet' | 'ordered', from the numbering level's numFmt; drives the
   * sub-editor's list toggle state */
  kind?: 'bullet' | 'ordered'
  /** bullet declared in a symbol-encoded font: drawn with the substitute-glyph styling */
  symbol?: boolean
  /** picture bullet (w:lvlPicBulletId): data URL drawn in place of the text */
  picBulletSrc?: string
  /** numbering level w:ind left/right/hanging/firstLine (twips), used when the paragraph has no w:ind of its own */
  indentLeft?: number
  indentRight?: number
  hanging?: number
  firstLine?: number
  /** numbering level w:rPr/w:sz (half-points) */
  szHalfPoints?: number
  /** szHalfPoints above the paragraph text size: the marker grows the line by its natural height */
  oversized?: boolean
  /** w:suff other than the default tab */
  suff?: 'space' | 'nothing'
}

/** one paragraph inside an anchored textbox */
export interface TextboxParaDisplay extends ParaFormat {
  /** w:pStyle id, rendered as data-style so the document style CSS applies */
  styleId?: string
  runs: Run[]
  listMarker?: TextboxListMarker
  /** table row inside the box: one entry per cell, rendered as columns with
   *  their own borders / widths (display-only; the box turns readOnly) */
  cells?: HfTableCell[]
  row?: HfTableRow
  /**
   * Tracked paragraph-property change inside the box (w:pPrChange): the
   * record's summary for the review list, and the pre-change formatting
   * (modeled subset) a reject restores in the editor. The save-side revert
   * swaps the whole pPr for the record's old one read from the original
   * bytes, so unmodeled properties revert faithfully too (genoffice#2892).
   */
  pPrChangeInfo?: { id?: string; author?: string; date?: string }
  /** the formatting the record's old w:pPr carries (undefined when it has none) */
  pPrChangeOld?: ParaFormat
  /** set by the editor's accept / reject; the save applies it to the block XML */
  pPrResolved?: 'accept' | 'reject'
}

/** a:headEnd / a:tailEnd w and len; absent = med */
export interface LineEndSize {
  w?: 'sm' | 'lg'
  len?: 'sm' | 'lg'
}

/**
 * Display model of an anchored textbox. Text edits are patched back into the
 * original XML via patchTextboxParas; everything else saves byte-identical.
 */
export interface TextboxDisplay {
  /** hex without '#' */
  fill?: string
  /** a:alpha of a solid fill, 0..1 (only when below 1) */
  fillAlpha?: number
  /** hex without '#' */
  borderColor?: string
  /** box width from wp:extent in CSS px (render fidelity) */
  widthPx?: number
  /**
   * "Wrap text in shape" is off and "Resize shape to fit text" on: Word draws the box as
   * wide as its longest line, whatever width is saved (see boxFitsText)
   */
  fitsText?: boolean
  /**
   * fixed box height in CSS px. Only set when the shape's autofit is off,
   * i.e. Word renders the box at this exact height and clips overflow.
   */
  heightPx?: number
  /** original fixed height; edited boxes may grow but never shrink below this */
  minHeightPx?: number
  /** text body insets from wps:bodyPr, in CSS px */
  insetTopPx?: number
  insetRightPx?: number
  insetBottomPx?: number
  insetLeftPx?: number
  /**
   * DrawingML preset geometry name (a:prstGeom prst="...") for shape rendering.
   * Absent for plain rectangular textboxes (rect = default).
   */
  prst?: string
  /** a:prstGeom a:avLst guide values (`val` formulas only), by guide name */
  prstAdjust?: Record<string, number>
  /** arrow ends of an open preset outline (a:headEnd / a:tailEnd of a shape that is not a line) */
  lineEnds?: 'head' | 'tail' | 'both'
  /** a:headEnd / a:tailEnd w and len of the arrowed ends, where either is not `med` */
  lineEndSizes?: { head?: LineEndSize; tail?: LineEndSize }
  /**
   * a:custGeom outline as normalized SVG path channels (coords 0..1, scaled to
   * the box by the renderer), display-only. Wins over prst when present.
   */
  pathData?: { path?: string; fillPath?: string; strokePath?: string }
  /**
   * WordArt preset id (e.g. 'wordArt-1').  When set, the editor applies
   * large-text CSS approximation (color + optional text-stroke).
   * This field is display-only; it is never written to OOXML.
   */
  wordArtId?: string
  /** text outline of imported VML WordArt (v:textpath strokecolor), display-only */
  textOutline?: { colorHex: string; widthPx: number }
  /** single-line content (WordArt strings never wrap) */
  nowrap?: boolean
  /** vertical anchoring of the text body (wps:bodyPr anchor="ctr|b"), display-only */
  vAlign?: 'center' | 'bottom'
  /** default text color from the shape style's a:fontRef (hex without '#'); a run's own color wins */
  textColor?: string
  /**
   * Ordinal of this box's first w:txbxContent among all non-fallback
   * w:txbxContent segments in the block XML. The save path addresses the box
   * by it — positional matching skews whenever a paragraph also renders boxes
   * that consume no segment (ink-only shapes, WordArt, pictures).
   */
  txbxIndex?: number
  /**
   * wps:cNvPr id of the owning DrawingML shape (pic:cNvPr for a photo box).
   * A box with no txbxIndex has no w:txbxContent yet: its first text commit
   * injects a fresh wps:txbx into the shape addressed by this id.
   */
  shapeId?: string
  /**
   * Ordinal of the top-level w:drawing an ungrouped shape was read from. The
   * save path addresses the drawing by it: a shape without text is not among
   * the drawings counted for text boxes.
   */
  drawingIndex?: number
  /**
   * Sides sized as a share of the page (wp14:sizeRelH / sizeRelV). The file's
   * cached extent is what is drawn; the share is applied when it is edited or
   * the page setup changes.
   */
  sizeRel?: DrawingRelSize
  /**
   * Content holds tables / content controls flattened into display lines, so
   * paras do not map 1:1 onto the w:txbxContent w:p children the patch-save
   * path rewrites. The editor must not offer text editing for this box or a
   * commit would corrupt the table (sidebars).
   */
  readOnly?: boolean
  /** a pic:pic sharing its paragraph with other drawings, rendered as a filled box: it is a picture, not a shape */
  picture?: boolean
  /**
   * The text runs down the box (wps:bodyPr vert): `eaVert` keeps CJK upright
   * and turns Latin, `vert` turns everything clockwise, `vert270` turns
   * everything the other way and stacks its lines left to right, `wordArtVert`
   * stacks upright letters, `mongolianVert` is `vert` with lines left to right.
   */
  vert?: TextboxVert
  /** a child of a wpg group: the group's one anchor places it together with its siblings */
  grouped?: boolean
  /** the way down to the box from that group: which child it descends from, group by group */
  groupPath?: number[]
  paras: TextboxParaDisplay[]
  /** this box's own wp:anchor offset (EMU); with `floating`, the box positions
   *  absolutely at the offset from the paragraph's flow origin */
  offsetXEmu?: number
  offsetYEmu?: number
  /** moved on its own among the drawings of its paragraph: where it stood on
   *  its page (EMU from the paper's corner) when its offsets were `at` */
  ownMove?: { pageXEmu: number; pageYEmu: number; atXEmu: number; atYEmu: number }
  /** wrapNone/behind/front anchors — or any anchored shape sharing its
   *  paragraph with other drawings — leave the flow like Word (absolute
   *  position, no flow height) instead of stacking as blocks */
  floating?: boolean
  /** behindDoc="1" anchor: this box paints under the body text */
  behind?: boolean
  /** wrapNone anchor: overlays the text with no flow footprint (a cell row does not grow for it) */
  noWrap?: boolean
  /** wp:anchor relativeHeight rank (display-only): paint order among overlapping floats */
  z?: number
  /** first-page page-anchored cover art: offsets are raw page coordinates and
   *  the box positions against the page box, not the anchor paragraph */
  pagePinned?: boolean
  /** page/margin-relative posOffset V rendered from the anchor paragraph: the
   *  canvas re-pins the box to its page top (Word treats the offset as
   *  absolute on the anchor's page, wherever the anchor sits) */
  pageRelV?: boolean
  /** `page` keeps its page Y under a header push; `margin` follows the body top (Word) */
  pageRelVFrom?: 'page' | 'margin'
  /** page/margin-relative X: absolute on the page in Word — a column-translated
   *  anchor block must not drag the box sideways (the canvas undoes --col-dx) */
  pageRelX?: boolean
  /** `page`: the X offset measures from the paper edge (margin-relative and
   *  resolved offsets measure from the column start) */
  pageRelXFrom?: 'page'
  /** layoutInCell="0" on a cell-anchored drawing: Word positions it against the
   *  page/column instead of the cell, and the row does not grow to hold it */
  outsideCell?: boolean
  /** wrapTopAndBottom (paragraph/line-relative V): the anchor paragraph keeps
   *  flow height down to this box bottom (px) so following text resumes below */
  bandBottomPx?: number
  /** wp:inline group child: the drawing's extent height (px). Grouped shapes
   *  place absolutely, so the anchor line reserves this height in flow (Word) */
  inlineExtentPx?: number
  /** the extent width (px) of a wp:inline group that is its paragraph's only drawing:
   *  the one object the paragraph's justification places */
  inlineExtentWidthPx?: number
  /** wrapTopAndBottom box at a page position its anchor paragraph cannot
   *  reserve (the anchor's own place on the page is unknown at parse time):
   *  the obstacle pass keeps the lines of its page out of its rows */
  pageBand?: boolean
  /** the band's top edge (px, offset component of bandBottomPx); the renderer
   *  adds the live box height so in-editor autogrow moves the band with it */
  bandTopPx?: number
  /** column-spanning wrapSquare band: Word keeps the box on its anchor's page
   *  and lets it overflow the bottom margin instead of pushing it whole */
  bandOverflow?: boolean
  /** wrapSquare/Tight/Through anchor: text may flow beside the box, a table cannot */
  wrapSides?: boolean
  /** wp:anchor distL/distR/distT/distB of a side-wrapped floating box (px): the
   *  renderer's obstacle pass widens the wrap rectangle by them */
  wrapDistPx?: { l: number; r: number; t: number; b: number }
  /** in-column wrapSquare box: the renderer floats it on this side so body
   *  text flows beside it like Word; wrapEdgePx is the box's distance from
   *  that column edge (negative when it protrudes), wrapGapPx the text clearance */
  wrapSide?: 'left' | 'right'
  wrapEdgePx?: number
  wrapGapPx?: number
  /** band reserved only to keep a following table below the box: empty paragraphs
   *  before that table still sit beside the box (inside the band) like Word */
  bandBeside?: boolean
  /** rotation in degrees clockwise (a:xfrm rot / 60000) */
  rotDeg?: number
  /** border width in CSS px (a:ln w) */
  borderWidthPx?: number
  /** dashed/dotted border (a:prstDash) */
  borderDash?: 'dashed' | 'dotted'
  /** the a:prstDash value itself (sysDot, lgDashDot...), beside the plain look of borderDash */
  borderDashStyle?: string
  /** a:gradFill of the shape; `fill` then holds the one colour it comes closest to */
  fillGradient?: Extract<TextFill, { kind: 'gradient' }>
  /** a picture fill put on in the editor: the placeholder its bytes are saved under */
  fillImageToken?: string
  /** a straight line with its only arrow at the start: drawn as the reversed line, so
   *  flipH / flipV are turned over from what the file says */
  lineHeadOnly?: boolean
  /** pattern-filled line (a:ln a:pattFill): preset name and background hex; borderColor is the foreground */
  borderPattern?: { prst: string; bg?: string }
  /** picture fill (a:blipFill in the shape properties, or a pic:pic photo
   *  sharing a multi-drawing paragraph), as a data URL */
  fillImageDataUrl?: string
  /** a:duotone of a picture box's blip: see ImageEffects.duotone */
  fillImageDuotone?: [string, string]
  /** tile the picture fill (a:tile) instead of stretching it */
  fillTile?: boolean
  /** straight connector with a real vertical extent: drawn corner-to-corner
   *  instead of as a level rule (flips pick the diagonal) */
  lineDiag?: boolean
  /** straight connector with a zero-width extent: a vertical stroke down the
   *  middle of a grab band, which is centred on the authored x */
  lineVert?: boolean
  /** straight connector with a zero-height extent (Word's level line): a level
   *  stroke across the middle of a grab band, which is centred on the authored y */
  lineFlat?: boolean
  /** a:xfrm flipH/flipV (connector direction) */
  flipH?: boolean
  flipV?: boolean
}

/** Final body content decided by the editor at save time. */
export type FinalBlock =
  { source: 'original'; docxIndex: number } | { source: 'generated'; block: GeneratedBlock }

/** Content the generator can turn into an OOXML <w:p> fragment. */
export interface GeneratedBlock {
  type: 'paragraph' | 'heading' | 'listItem'
  level?: number
  /** heading by direct w:outlineLvl only: write the level, never a Heading style */
  outlineOnly?: boolean
  styleId?: string
  list?: { kind: 'bullet' | 'ordered'; numId: string; ilvl: number }
  format?: ParaFormat
  /** emit this exact <w:pPr> instead of rebuilding it (see Block.rawPPr) */
  rawPPr?: string
  /** bookmark names to re-emit at the paragraph start (w:bookmarkStart/End pair) */
  bookmarks?: string[]
  /** internal (_-prefixed) bookmark names, re-emitted before `bookmarks` */
  hiddenBookmarks?: string[]
  /** cross-paragraph comment range starts to re-emit at paragraph start */
  commentStarts?: string[]
  /** cross-paragraph comment range ends (+reference) to re-emit at paragraph end */
  commentEnds?: string[]
  runs: Run[]
  /**
   * When this block was originally wrapped in a w:sdt, re-wrap the generated
   * paragraph XML with this shell on save (byte-fidelity rule for the sdt structure).
   */
  sdtShell?: SdtShell
  /**
   * JSON {author,date?,id?} when the block originally had a pPrChange.
   * Set to null by the editor when the user accepts/rejects the pPrChange revision;
   * applyRawPPr then strips <w:pPrChange> from rawPPr so the saved file is clean.
   */
  pPrChange?: string | null
  /** JSON paragraph-mark revision; null = accepted/rejected, strip the w:del / w:ins from the mark's rPr */
  paraMarkDel?: string | null
  paraMarkIns?: string | null
  /** null = accepted (record dropped); JSON with resolved:'reject' = the old mark rPr comes back */
  paraMarkRPrChange?: string | null
  /** JSON numbering-change record; null = accepted/rejected, strip w:numberingChange from rawPPr */
  numberingChange?: string | null
  /** JSON section-change record; null = accepted, JSON with resolved:'reject' = the old sectPr comes back */
  sectPrChange?: string | null
  /** Used by editor dirty detection; SaveBlock carries the actual wrapper metadata. */
  blockRevision?: ({ kind: 'ins' | 'del' } & RevisionInfo) | null
}

/** display-only formatting a paragraph style contributes (for on-screen fidelity) */
export interface StyleDisplay {
  sizeHalfPoints?: number
  /** w:kern threshold in half-points (0 = explicitly off) */
  kernHalfPoints?: number
  /** w14 OpenType typography (ligatures, number forms, stylistic sets, contextual alternates) */
  otf?: RunOpenType
  /** hex without '#', or 'auto' (explicit w:color auto resetting a basedOn colour) */
  color?: string
  bold?: boolean
  italic?: boolean
  /** Cs twins (w:bCs/w:iCs/w:szCs): the set rtl runs read instead of bold/italic/
   * sizeHalfPoints (probed, no cross-fallback) — select via styleRunFormat */
  boldCs?: boolean
  italicCs?: boolean
  sizeCsHalfPoints?: number
  /** style rPr w:rtl: inherited rtl for runs without their own flag */
  rtl?: boolean
  underline?: boolean
  /** w:u w:val and w:color (hex or 'auto') of an underlining style */
  underlineStyle?: string
  underlineColor?: string
  strike?: boolean
  /** character border (rPr w:bdr) inherited by runs without their own */
  bdr?: Run['bdr']
  eastAsiaFont?: string
  font?: string
  /** latin-slot font when it differs from the east-asian one (w:ascii/w:hAnsi) */
  fontAscii?: string
  /** the EA face is a backfill for an empty theme slot (<a:ea typeface=""/>), not a document choice */
  eaSlotEmpty?: boolean
  /** complex-script font (w:rFonts cs/cstheme) */
  csFont?: string
  /** character spacing (rPr w:spacing, twips, may be negative) */
  charSpacingTwips?: number
  /** style-level pPr w:tabs (Word's built-in Header/Footer styles carry the center/right stops) */
  tabStops?: TabStop[]
  /** w:caps ('all') / w:smallCaps ('small') display transform, 'none' = explicit off */
  caps?: 'all' | 'small' | 'none'
  /** character shading from the style rPr (w:shd, display fill hex without '#') */
  shading?: string
  /** style rPr w14:textOutline inherited by runs without their own */
  textOutline?: TextOutline
  /** style rPr w14:textFill where it says more than the style's colour does */
  textFill?: TextFill
  /** style rPr w14:reflection; null where the style switches an inherited one off */
  textReflection?: TextReflection | null
  /** multiple of single line spacing (w:spacing w:line, lineRule auto) */
  lineSpacing?: number
  /** F1: lineRule for accurate height calculation */
  lineRule?: 'auto' | 'atLeast' | 'exact'
  /** F1: raw line twips for atLeast/exact */
  lineRawTwips?: number
  spaceBeforeTwips?: number
  spaceAfterTwips?: number
  /** style-level w:beforeAutospacing / w:afterAutospacing (Word HTML auto = 14pt) */
  spaceBeforeAuto?: boolean
  spaceAfterAuto?: boolean
  /** indents from the style definition (w:pPr w:ind, twips; hanging is stored as a negative
   *  firstLine; an explicit 0 is kept so a child style cancels its parent's indent) */
  indentLeftTwips?: number
  indentRightTwips?: number
  indentFirstLineTwips?: number
  /** character-unit indents from the style definition; their twips value depends
   *  on each paragraph's text, so the parser resolves them per paragraph */
  indentChars?: CharIndents
  /** F1: keepNext from style definition */
  keepNext?: boolean
  /** keepLines from style definition */
  keepLines?: boolean
  /** suppressLineNumbers from style definition */
  suppressLineNumbers?: boolean
  /** pageBreakBefore from style definition */
  pageBreakBefore?: boolean
  /** widowControl from style definition (tri-state: a child style's explicit on overrides the chain) */
  widowControl?: boolean
  /** w:suppressAutoHyphens from style definition (tri-state: explicit off overrides the chain) */
  suppressAutoHyphens?: boolean
  /** w:adjustRightInd from style definition (tri-state) */
  adjustRightInd?: boolean
  /** F1: contextualSpacing from style definition */
  contextualSpacing?: boolean
  /** paragraph alignment from the style (w:pPr w:jc) */
  align?: 'left' | 'center' | 'right' | 'justify' | 'distribute'
  /** style pPr w:bidi: rtl base direction inherited by its paragraphs */
  bidi?: boolean
  /** paragraph shading from the style (w:pPr w:shd w:fill, hex without '#'); 'auto' = explicit
   *  no-fill that cancels the basedOn chain's shading */
  shadingFill?: string
  /** paragraph borders from the style (w:pPr w:pBdr, theme colors resolved; display-only) */
  borderSides?: ParaBorderSides
  /** w:autoSpaceDE from the style pPr (CJK/Latin letters) */
  autoSpaceDE?: boolean
  /** w:autoSpaceDN from the style pPr (CJK/digits) */
  autoSpaceDN?: boolean
  /** w:wordWrap from the style pPr; false = character-level breaking of hangul words */
  wordWrap?: boolean
  /** w:overflowPunct from the style pPr; false = no hanging line-end punctuation */
  overflowPunct?: boolean
  /** style rPr w:lang w:eastAsia (BCP-47) */
  eastAsiaLang?: string
  /** style rPr w:lang w:val (BCP-47) */
  lang?: string
  /** style-level w:vanish (hidden text, e.g. z-TopofForm/z-BottomofForm HTML form markers) */
  vanish?: boolean
  /** style rPr w:snapToGrid: false takes the style's runs off the character grid */
  snapToGrid?: boolean
}

/** display-only formatting a table style contributes (fills applied per tblLook flags) */
/** run/cell formatting one w:tblStylePr condition contributes on screen */
export interface TableCondFormat {
  fill?: string
  bold?: boolean
  italic?: boolean
  color?: string
  sizeHalfPoints?: number
  caps?: 'all' | 'small' | 'none'
  /** Latin-slot font (w:rFonts ascii/hAnsi, theme refs resolved) */
  fontAscii?: string
  charSpacingTwips?: number
  /** conditional cell borders (w:tcPr w:tcBorders); layered under explicit cell borders */
  borders?: CellBorders
  /** conditional cell margins (w:tcPr w:tcMar) */
  cellMarTwips?: CellMargins
  /** conditional w:pPr spacing / w:jc of the cell paragraphs (read by the property resolver) */
  paraSpacing?: TableParaSpacing
  paraJc?: string
}

export interface TableParaSpacing {
  beforeTwips?: number
  afterTwips?: number
  lineRawTwips?: number
  lineRule?: 'auto' | 'atLeast' | 'exact'
  lineSpacing?: number
}

export interface TableStyleDisplay {
  /** whole-table cell shading (hex without '#') */
  fill?: string
  /** whole-table run formatting (style-level w:rPr) */
  wholeTable?: {
    color?: string
    bold?: boolean
    italic?: boolean
    sizeHalfPoints?: number
    kernHalfPoints?: number
  }
  /** conditional first-row formatting (w:tblStylePr w:type="firstRow") */
  firstRow?: TableCondFormat
  /** conditional first/last-column and last-row formatting (w:tblStylePr) */
  firstCol?: TableCondFormat
  lastCol?: TableCondFormat
  lastRow?: TableCondFormat
  /** odd-band row shading (band1Horz) */
  band1Fill?: string
  /** even-band row shading (band2Horz) */
  band2Fill?: string
  /** banded-row cell borders / margins (band1Horz / band2Horz tcPr); fills stay in band*Fill */
  band1Horz?: TableCondFormat
  band2Horz?: TableCondFormat
  /** rows per horizontal band (style-level w:tblStyleRowBandSize) */
  rowBandSize?: number
  /** style-level table borders (w:tblPr w:tblBorders); fallback when the document level has none */
  borders?: TableBorders
  /** style-level cell margins (w:tblPr w:tblCellMar) */
  cellMarTwips?: CellMargins
  /** style-level w:pPr spacing applied to every cell paragraph (TableGrid carries
   * after=0/line=240 — the reason Word tables are tight while body text is loose) */
  paraSpacing?: TableParaSpacing
  /** style-level w:pPr w:jc applied to every cell paragraph (Calendar styles center) */
  paraJc?: string
}

export interface StyleInfo {
  styleId: string
  name: string
  type: 'paragraph' | 'character' | 'table'
  headingLevel?: number
  /** headingLevel came from a basedOn ancestor, not this style's name or w:outlineLvl */
  headingLevelInherited?: true
  /** own w:outlineLvl 9: body text even when a basedOn ancestor is a heading */
  headingOutlineOff?: true
  /** w15:collapsed of the style or the nearest basedOn ancestor declaring it */
  collapsed?: boolean
  /** w:basedOn (the parent's own id, unresolved) */
  basedOn?: string
  /** w:semiHidden — Word itself hides it from the style gallery (e.g. DefaultParagraphFont) */
  semiHidden?: boolean
  /** w:qFormat — candidate for Word's quick style gallery */
  qFormat?: boolean
  /** w:uiPriority — Word's gallery / styles pane sort key (missing = 0) */
  uiPriority?: number
  /** w:unhideWhenUsed — a semiHidden style enters the gallery once the document uses it */
  unhideWhenUsed?: boolean
  /** w:customStyle="1" — user-defined, not one of Word's built-ins */
  custom?: boolean
  /** character shell linked to a paragraph style ("Heading 1 Char"); Word does not show it separately */
  linkedCharShell?: boolean
  /** rendering hints from the style definition, basedOn chain resolved; never written back on save */
  display?: StyleDisplay
  /** table-style rendering hints (type === 'table') */
  tableDisplay?: TableStyleDisplay
  /** w:pPr/w:numPr on the style — list numbering referenced via pStyle (ListBullet/ListNumber);
   *  'none' = explicit w:numId 0 (cancels numbering inherited via basedOn) */
  numPr?: { numId: string; ilvl: number } | 'none'
  /** w:default="1" — Word applies this style to every paragraph without a w:pStyle */
  isDefault?: boolean
}

/** document-wide defaults from styles.xml w:docDefaults (display-only) */
export interface DocDefaults {
  sizeHalfPoints?: number
  /** rPrDefault Cs twins (w:szCs / w:bCs / w:iCs) */
  sizeCsHalfPoints?: number
  boldCs?: boolean
  italicCs?: boolean
  /** pPrDefault w:widowControl: false = widow/orphan protection off for the whole document */
  widowControl?: boolean
  /** pPrDefault w:ind in twips (left/start, right/end, firstLine > 0 / hanging < 0); the root of every paragraph's indent chain */
  indentLeftTwips?: number
  indentRightTwips?: number
  indentFirstLineTwips?: number
  /** pPrDefault w:ind *Chars attributes, resolved per paragraph like a style's */
  indentChars?: CharIndents
  /** rPrDefault w:kern threshold in half-points (0 = explicitly off) */
  kernHalfPoints?: number
  /** rPrDefault w14 OpenType typography */
  otf?: RunOpenType
  /** default Latin font (rPrDefault w:rFonts w:ascii) */
  asciiFont?: string
  /** default Chinese font (rPrDefault w:rFonts w:eastAsia) — determines the CJK line-height factor */
  eastAsiaFont?: string
  /** eastAsiaFont is a lang-based backfill for an empty theme slot, not a document choice */
  eaSlotEmpty?: boolean
  /** eastAsiaFont was backfilled from w:lang w:eastAsia, not declared */
  eaFromLang?: boolean
  /** rPrDefault references the theme EA slot (w:eastAsiaTheme); Word always resolves it to an installed face */
  eaThemeSlot?: boolean
  /** default complex-script font (rPrDefault w:rFonts w:cs / w:cstheme, theme-resolved) */
  csFont?: string
  /** bold/italic/color from rPrDefault (display-layer defaults, used by canvas CSS) */
  bold?: boolean
  italic?: boolean
  /** hex without '#' */
  color?: string
  lineSpacing?: number
  /** F1: lineRule for accurate height calculation */
  lineRule?: 'auto' | 'atLeast' | 'exact'
  /** F1: raw line twips for atLeast/exact */
  lineRawTwips?: number
  /** F1: paragraph spacing before default (twips); undefined = not set in docDefaults */
  spaceBeforeTwips?: number
  /** F1: paragraph spacing after default (twips); undefined = not set in docDefaults */
  spaceAfterTwips?: number
  /** docDefaults-level w:beforeAutospacing / w:afterAutospacing (Word HTML auto = 14pt) */
  spaceBeforeAuto?: boolean
  spaceAfterAuto?: boolean
  /** rPrDefault w:lang w:val (BCP-47) — hyphenation/locale of the body text */
  lang?: string
  /** rPrDefault w:rtl: every run without its own flag is a complex-script run */
  rtl?: boolean
  /** pPrDefault w:bidi: paragraphs default to a right-to-left base direction */
  bidi?: boolean
  /** rPrDefault w:lang w:eastAsia (BCP-47) */
  eastAsiaLang?: string
  /** pPrDefault w:suppressAutoHyphens — every paragraph opts out of w:autoHyphenation */
  suppressAutoHyphens?: boolean
  /** pPrDefault w:adjustRightInd off */
  adjustRightInd?: boolean
  /** pPrDefault w:pBdr: the root of every paragraph style's border chain (display-only) */
  borderSides?: ParaBorderSides
}

/**
 * The custom kinsoku lists of settings.xml. They replace the standard lists
 * for text of `lang` only; text of another language keeps its own.
 */
export interface KinsokuCustom {
  lang: string
  /** characters that may not start a line (w:noLineBreaksBefore) */
  before: string
  /** characters that may not end a line (w:noLineBreaksAfter) */
  after: string
}

/**
 * The drawing grid of settings.xml, in twips. A field is absent when the file
 * has no element for it.
 */
export interface DrawingGrid {
  /** w:drawingGridHorizontalSpacing */
  horizontalSpacing?: number
  /** w:drawingGridVerticalSpacing */
  verticalSpacing?: number
  /** w:displayHorizontalDrawingGridEvery: a vertical gridline every n horizontal units, 0 for none */
  displayHorizontalEvery?: number
  /** w:displayVerticalDrawingGridEvery: a horizontal gridline every n vertical units, 0 for none */
  displayVerticalEvery?: number
  /** w:doNotUseMarginsForDrawingGridOrigin: the origin is measured from the page edge */
  ownOrigin?: boolean
  /** w:drawingGridHorizontalOrigin */
  horizontalOrigin?: number
  /** w:drawingGridVerticalOrigin */
  verticalOrigin?: number
}

/** word/settings.xml w:documentProtection (only the editing restriction subset). */
export interface DocProtection {
  /** w:edit value, e.g. "readOnly" | "comments" | "trackedChanges" | "forms" */
  edit: string
  /** w:enforcement="1" — restriction is active */
  enforced: boolean
  /** password hash (base64, Word 2013+ iterated SHA-512 scheme); absent when there is no password protection */
  hash?: string
  /** salt (base64) */
  salt?: string
  /** iteration count (w:cryptSpinCount), Word default 100000 */
  spinCount?: number
  /** w:cryptAlgorithmSid, 14 = SHA-512 (the only supported value) */
  algorithmSid?: number
}

/** word/settings.xml w:writeProtection (password to modify; honor-system, no encryption). */
export interface WriteProtection {
  /** w:recommended="1" — Word suggests opening read-only */
  recommended?: boolean
  /** password-to-modify hash (base64, same iterated-SHA-512 scheme as DocProtection); absent = no modify password */
  hash?: string
  /** salt (base64) */
  salt?: string
  /** iteration count (w:cryptSpinCount), Word default 100000 */
  spinCount?: number
  /** w:cryptAlgorithmSid, 14 = SHA-512 (the only supported value) */
  algorithmSid?: number
}

/** One bibliography source (subset of the Word b:Sources schema). */
export interface SourceInfo {
  /** unique tag (b:Tag), e.g. "Wang2024" */
  tag: string
  /** b:SourceType, e.g. "Book" | "JournalArticle" | "InternetSite" | "Report" */
  type: string
  /** display author string (b:Author/b:Author/b:NameList or b:Corporate) */
  author: string
  title: string
  year: string
  /** publisher / journal / site name, optional */
  publisher?: string
  /** url for internet sources, optional */
  url?: string
  /** b:City, read for the bibliography line */
  city?: string
}

/** Font pair from word/theme/theme1.xml (latin typefaces + east-asian). */
export interface ThemeFonts {
  /** a:fontScheme name; written when given, not read back */
  name?: string
  /** a:majorFont a:latin typeface (headings) */
  major: string
  /** a:minorFont a:latin typeface (body) */
  minor: string
  /** a:minorFont a:ea typeface (body east-asian), optional */
  eastAsia?: string
  /** a:majorFont a:ea typeface (heading east-asian), optional */
  majorEastAsia?: string
  /** a:majorFont / a:minorFont a:cs typefaces (complex script), optional */
  majorCs?: string
  minorCs?: string
  /** settings.xml w:themeFontLang w:eastAsia — picks Word's face for empty EA theme slots */
  eaLang?: string
  /** settings.xml w:themeFontLang w:bidi — picks Word's face for empty cs theme slots */
  bidiLang?: string
  /** per-script faces (<a:font script="Hang" typeface="…"/>) of each font group */
  majorScripts?: Record<string, string>
  minorScripts?: Record<string, string>
}

/** One word/fontTable.xml entry — Word's substitution hints for missing fonts. */
export interface FontTableEntry {
  name: string
  /** w:altName — the face Word substitutes when the font is missing */
  altName?: string
  /** w:panose1 hex digits (byte 2 = serif style: 02-0A serif, 0B-0F sans) */
  panose?: string
  /** w:family — roman / swiss / modern / script / decorative / auto */
  family?: string
  /** w:charset hex (81 = Hangul) */
  charset?: string
  /** w:sig csb0 hex: code pages the face covers (bit 6 = Arabic 1256) */
  csb0?: string
  /** w:pitch — fixed / variable / default */
  pitch?: string
  /** w:embedRegular / embedBold / embedItalic / embedBoldItalic parts */
  embedded?: Partial<Record<EmbeddedFontSlot, EmbeddedFontRef>>
}

export type EmbeddedFontSlot = 'regular' | 'bold' | 'italic' | 'boldItalic'

export interface EmbeddedFontRef {
  rId: string
  /** w:fontKey GUID that obfuscates the first 32 bytes of the part (ECMA-376 17.8.1) */
  fontKey?: string
}

/** hhea ascent / descent (positive) / lineGap in em: the line box Word lays the face with */
export interface EmbeddedFontLineMetrics {
  ascent: number
  descent: number
  lineGap: number
}

/** One de-obfuscated embedded face (word/fonts/*.odttf), ready for a FontFace. */
export interface EmbeddedFont {
  family: string
  bold: boolean
  italic: boolean
  data: Uint8Array
  lineMetrics?: EmbeddedFontLineMetrics
  /** inclusive code point ranges the face has glyphs for */
  codePoints?: Array<[number, number]>
}

/** Color scheme values (hex without '#') from a:clrScheme. */
export interface ThemeColors {
  name?: string
  /** read-only slots, populated by readThemeColors for w:themeColor resolution */
  dk1?: string
  lt1?: string
  hlink?: string
  folHlink?: string
  dk2?: string
  lt2?: string
  accent1?: string
  accent2?: string
  accent3?: string
  accent4?: string
  accent5?: string
  accent6?: string
}

export interface ParsedDoc {
  blocks: Block[]
  /** Zotero document preferences stored in Word custom properties */
  zoteroDocumentData: string
  /** the Customizations part (keyboard assignments the document carries), as written */
  keyCustomizations?: string
  /** the docProps parts of the package: core, extended (app) and custom properties */
  properties: DocumentProperties
  /** comments from word/comments.xml, in file order */
  comments: CommentInfo[]
  /** footnotes from word/footnotes.xml (separators excluded), file order */
  footnotes: NoteInfo[]
  /** endnotes from word/endnotes.xml (separators excluded), file order */
  endnotes: NoteInfo[]
  /** separator paragraphs of the notes parts (absent when a part has none) */
  footnoteSeparator?: NoteSeparator
  endnoteSeparator?: NoteSeparator
  /** the package has a glossary part: building blocks such as AutoText entries */
  hasGlossary?: true
  /** effective document-wide footnote properties (settings.xml overlaid by the final sectPr) */
  footnoteProps?: NoteProps
  /** effective document-wide endnote properties (settings.xml overlaid by the final sectPr) */
  endnoteProps?: NoteProps
  /** the document-wide note properties settings.xml states, before any section's own */
  settingsNoteProps?: { footnote?: NoteProps; endnote?: NoteProps }
  /** "footnote:<id>" / "endnote:<id>" -> display number (body reference order, each section's numStart / eachSect applied) */
  noteNumbers?: Record<string, number>
  /** "footnote:<id>" / "endnote:<id>" -> w:numFmt of the section holding its first reference, where one is stated */
  noteNumFmts?: Record<string, string>
  /** bibliography sources from the customXml b:Sources part */
  sources: SourceInfo[]
  /** the citation style the sources part names, when it is one the formatter knows */
  citationStyle?: 'apa' | 'mla' | 'chicago' | 'ieee' | 'harvard'
  /** aidocs-ink annotations (freehand strokes) found on body paragraphs, file order */
  inks: InkInfo[]
  /** theme font pair from word/theme/theme1.xml, null when the doc has no theme part */
  themeFonts?: ThemeFonts | null
  /** settings.xml w:themeFontLang, kept for a document with no theme part */
  themeFontLang?: Pick<ThemeFonts, 'eaLang' | 'bidiLang'>
  /** word/fontTable.xml entries (substitution hints), absent when the part is missing/empty */
  fontTable?: FontTableEntry[]
  /** faces embedded in the package (word/fonts), absent when none parse */
  embeddedFonts?: EmbeddedFont[]
  /** color scheme from word/theme/theme1.xml, null when the doc has no theme part */
  themeColors?: ThemeColors | null
  /** editing restriction from word/settings.xml, null when none */
  protection: DocProtection | null
  /** password-to-modify / read-only-recommended from word/settings.xml, null when none */
  writeProtection: WriteProtection | null
  /** settings.xml w:removePersonalInformation — remove author/organization metadata on save */
  removePersonalInfo: boolean
  /** settings.xml w:removeDateAndTime: comments and tracked changes are saved without dates */
  removeDateAndTime?: boolean
  /** plain text of the default page header, null when the document has none */
  headerText?: string | null
  /** rich paragraphs of the default header (PAGE fields appear as PAGE_MARK runs) */
  headerParas?: HfParagraph[] | null
  /** rich paragraphs of the default footer */
  footerParas?: HfParagraph[] | null
  /** display-only images (logos etc.) in the default header / footer */
  headerImages?: HfImage[] | null
  footerImages?: HfImage[] | null
  /** text watermark (VML textpath) in the default header, null when none */
  watermarkText?: string | null
  /** picture watermark (VML picture frame) in the default header, null when none */
  watermarkPicture?: PictureWatermarkInfo | null
  /** plain text of the default page footer (PAGE fields appear as PAGE_MARK) */
  footerText?: string | null
  /** the default footer contains an automatic page number field */
  footerHasPageNumber?: boolean
  /** the default header contains an automatic page number field */
  headerHasPageNumber?: boolean
  /** "different first page" (w:titlePg in a sectPr) */
  titlePg?: boolean
  /** "different odd & even pages" (settings.xml w:evenAndOddHeaders) */
  evenAndOddHeaders?: boolean
  /** settings.xml w:mirrorMargins: left/right margins are inside/outside on facing pages */
  mirrorMargins?: boolean
  /** settings.xml w:hideGrammaticalErrors: Hide Grammar Errors was on when the document was saved */
  hideGrammaticalErrors?: boolean
  /** settings.xml w:trackRevisions: the document was saved with Track Changes on */
  trackRevisions?: boolean
  /** settings.xml w:doNotTrackMoves: a tracked cut and paste is a deletion and an insertion, not a move */
  doNotTrackMoves?: boolean
  /** settings.xml w:gutterAtTop: section gutters widen the top margin, not the left */
  gutterAtTop?: boolean
  /** settings.xml w:mailMerge w:mainDocumentType: the kind of mail-merge main document this is */
  mailMergeMainType?: MailMergeMainType
  /** settings.xml compatSetting compatibilityMode (0 when absent; >=15 = Word 2013+ layout) */
  compatibilityMode?: number
  /** settings.xml <w:autoHyphenation/> — Word breaks words at line ends automatically */
  autoHyphenation?: boolean
  /** settings.xml w:hyphenationZone, twips (absent = Word's 360) */
  hyphenationZoneTwips?: number
  /** settings.xml <w:doNotHyphenateCaps/> — words in capitals stay whole */
  doNotHyphenateCaps?: boolean
  /** settings.xml w:consecutiveHyphenLimit: lines in a row that may end in a hyphen (absent or 0 = no limit) */
  consecutiveHyphenLimit?: number
  /** settings.xml <w:balanceSingleByteDoubleByteWidth/> — rPr w:spacing counts double on double-byte characters */
  balanceDbcsSpacing?: boolean
  /** settings.xml w:compat <w:useFELayout/> — with balanceDbcsSpacing, hangul-context spaces widen to 0.5em */
  useFELayout?: boolean
  /** settings.xml w:characterSpacingControl compressPunctuation* — justified CJK lines compress trailing-blank punctuation */
  compressPunctuation?: boolean
  /** w:characterSpacingControl compressPunctuationAndJapaneseKana: those lines compress kana as well */
  compressKana?: boolean
  /** settings.xml w:strictFirstAndLastChars: Word's Strict kinsoku level (changes Japanese text only) */
  strictFirstAndLastChars?: boolean
  /** settings.xml w:noLineBreaksBefore / w:noLineBreaksAfter: Word's Custom kinsoku level */
  kinsokuCustom?: KinsokuCustom
  /** settings.xml w:drawingGrid* / w:display*DrawingGridEvery: the grid shapes and pictures snap to */
  drawingGrid?: DrawingGrid
  /** settings.xml w:compat <w:adjustLineHeightInTable/> — table-cell lines snap to the typed docGrid like body lines */
  adjustLineHeightInTable?: boolean
  /** settings.xml w:compat <w:doNotUseIndentAsNumberingTabStop/> — the tab after a list marker runs to the next tab stop, never to the hanging indent */
  indentNotNumberingTabStop?: boolean
  /** settings.xml w:compat <w:doNotExpandShiftReturn/> — a justified line ending in a line break stays ragged (Word's default stretches it) */
  doNotExpandShiftReturn?: boolean
  /** settings.xml w:compat <w:doNotUseHTMLParagraphAutoSpacing/> — adjacent paragraphs' space-after and
   *  space-before add up instead of merging to the larger one, and HTML auto spacing counts as 0 */
  doNotUseHTMLParagraphAutoSpacing?: boolean
  /** settings.xml compatSetting overrideTableStyleFontSizeAndJustification (Word 2013+ documents):
   *  the default paragraph style's own font size and justification outrank the table style's */
  overrideTableStyleFontSizeAndJustification?: boolean
  /** the last line of a page or column never ends in an automatic hyphen (the line moves to
   *  the next page): compatSetting useWord2013TrackBottomHyphenation true or absent, and
   *  allowHyphenationAtTrackBottom not on ([MS-DOCX] 2.3.7, 2.3.8). Its false value moves only
   *  the hyphenated word, which the renderer does not reproduce (the line stays) */
  trackBottomHyphenation?: boolean
  /** settings.xml w:defaultTabStop in twips (absent = Word's 720); 0 = zero-width default tabs */
  defaultTabStopTwips?: number
  /** settings.xml m:mathPr (absent = Word's defaults, DEFAULT_MATH_PR) */
  mathPr?: MathPr
  /** first-page header/footer parts (w:type="first"), null when absent */
  headerFirst?: HfPartInfo | null
  footerFirst?: HfPartInfo | null
  /** even-page header/footer parts (w:type="even"), null when absent */
  headerEven?: HfPartInfo | null
  footerEven?: HfPartInfo | null
  /** rId → header/footer part content (multi-section docs look these up via each section's sectPr refs) */
  hfParts?: Record<string, HfPartInfo>
  /** styleId -> info, from word/styles.xml */
  styles: Map<string, StyleInfo>
  /** document-wide display defaults from styles.xml */
  docDefaults?: DocDefaults
  /** heading level -> styleId present in this document */
  headingStyleIds: Map<number, string>
  /** styleId used for list paragraphs, if the doc has one (usually "ListParagraph") */
  listParagraphStyleId?: string
  /** numId -> full numbering definition, from word/numbering.xml */
  numbering: Map<string, NumberingDef>
  /** named list styles of styles.xml, in file order */
  listStyles?: ListStyleInfo[]
  /** internal: everything needed to patch-save */
  internal: {
    originalBytes: Uint8Array
    documentXml: string
    /** inner body range [start, end) in documentXml covered by top-level elements */
    bodyInnerStart: number
    bodyInnerEnd: number
    bodyContentStart: number
    bodyContentEnd: number
  }
}

/** ST_MailMergeDocType: what a mail-merge main document produces */
export type MailMergeMainType =
  'catalog' | 'envelopes' | 'mailingLabels' | 'formLetters' | 'email' | 'fax'
