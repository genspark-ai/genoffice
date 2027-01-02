import type { NamedAction, SchemeColorSpec } from '@genoffice/pptx-engine'

// Edit payload types shared by the op layer and the slides app IPC surface.

/** One rich-text run (sent by the editor, with independent formatting). */
export interface EditRun {
  text: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  fontSize?: number
  fontFamily?: string
  color?: string
  /** A theme colour picked in the editor; `color` is the shade it shows */
  colorScheme?: SchemeColorSpec
  /** Strikethrough (DOM-authoritative boolean, like bold/italic/underline) */
  strike?: boolean
  /** Super/subscript baseline % (positive = superscript; 0 = none, used to disable explicitly) */
  baseline?: number
  /**
   * Marks the editor sets on a selection and reads back as stated, not as displayed. Absent =
   * keep the source run's value: casing ('none' states it off), character spacing (pt),
   * underline style (a:rPr u value) and colour ('' = the text's own), strike style, the exact
   * super/subscript offset in percent, and the East Asian face.
   */
  cap?: 'none' | 'small' | 'all'
  letterSpacing?: number
  /** kerning threshold in points (0 = off) */
  kern?: number
  underlineStyle?: string
  underlineColor?: string
  strikeStyle?: 'sngStrike' | 'dblStrike'
  baselinePct?: number
  eaFont?: string
  /** Proofing language (a:rPr lang) and whether the spelling check skips the run; absent = the source run's */
  lang?: string
  noProof?: boolean
  /** Text outline (for WordArt), width in EMU */
  outline?: { color: string; widthEmu: number }
  /**
   * Dynamic field (slidenum / datetime1…); text is the cached value. On a run traced to a
   * field of the same type the field is kept whole, with the text the file caches. null =
   * plain text, even when the run is traced to a field (typed next to one in the editor).
   */
  field?: string | null
  /** The `a:fld id` a field was copied with: kept when the field is pasted into other text */
  fieldId?: string
  /**
   * The run is an equation, given as LaTeX: a new one, or the new formula of the equation
   * the run is traced to. `text` is ignored; the run's text becomes the equation's reading.
   */
  equation?: string
  /**
   * The run is this equation, as its a14:m block: one copied or cut in the editor and
   * pasted here or elsewhere. A run traced to the same equation is left as it is.
   */
  equationXml?: string
  /** Source model run index (index into the original paragraph's runs); the main process uses it to backtrack unedited format fields */
  srcRun?: number
  /** Run hyperlink. undefined = keep the original run's link (programmatic paths that can't
   * express links); null = explicitly none (the editor DOM is authoritative, link removed) */
  link?: LinkTargetOp | null
  /**
   * Withheld from the model: the label is all a model ever sees in place of this
   * run's words, which stay in the deck. undefined = keep the original run's mark,
   * null = stop withholding (the editor DOM is authoritative), a string = withhold
   * under that name — the same three-state shape as `link`, because a run that
   * stops being withheld is a deliberate act and cannot be left to "absent".
   */
  redact?: string | null
}

/** One paragraph (with alignment). */
export interface EditParagraph {
  runs: EditRun[]
  align?: 'left' | 'center' | 'right' | 'justify'
  /** Indent level 0..8 (returned after editor Tab/⇧Tab adjustment; defaults to the original paragraph's) */
  level?: number
  /** Source model paragraph index; the main process uses it to inherit bullet/line spacing etc. (both halves of a split share a source) */
  srcPara?: number
  /** The editor was not used on this paragraph: the source stands as it is, whatever the runs say */
  untouched?: true
  /** Per-paragraph format explicitly changed during this edit session (absent = keep the original) */
  bullet?: 'char' | 'number' | 'blip' | 'none'
  bulletChar?: string
  bulletFont?: string
  /** buAutoNum scheme / first number (with bullet: 'number', or alone on a numbered paragraph) */
  numType?: string
  startAt?: number
  /** Picture bullet source (with bullet: 'blip'); the op layer lands it as a media part */
  bulletImage?: { base64: string; ext: string }
  lineSpacingPct?: number
  /** Exact line spacing (pt), indentation (EMU) set during this edit session */
  lineSpacingPt?: number
  marLEmu?: number
  indentEmu?: number
  spaceBeforePt?: number
  spaceAfterPt?: number
  /** Paragraph base direction toggled during this edit session (false = explicit LTR) */
  rtl?: boolean
}

/** One geometry primitive collected by the edit-script sandbox (px, viewport space). */
export interface ScriptBoxOp {
  id: string
  x: number
  y: number
  w: number
  h: number
  rotation: number
  /** Group child: converted to child-space EMU by the main-process shim */
  groupId?: string
}

/** setStyle's style-override fields (pass only what changes; align is paragraph-level, the rest override per run). */
export interface ScriptStylePatch {
  fontSize?: number
  color?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  fontFamily?: string
  align?: 'left' | 'center' | 'right'
}

/** One non-geometry primitive collected by the edit-script sandbox, in script call order. */
export type ScriptEditOp = (
  | { kind: 'text'; paragraphs: EditParagraph[] }
  | { kind: 'style'; style: ScriptStylePatch }
  | { kind: 'fill'; fill: string }
  | { kind: 'stroke'; stroke: { color: string; widthPt: number } | null }
) & { id: string; groupId?: string }

export interface ApplyEditScriptOp {
  slideIndex: number
  fitWidthPx: number
  boxes: ScriptBoxOp[]
  edits: ScriptEditOp[]
}

/** Element hyperlink target. */
export type LinkTargetOp =
  | { kind: 'url'; url: string }
  | { kind: 'slide'; slideIndex: number }
  | { kind: 'action'; action: NamedAction }

/**
 * What an Action Settings action follows: a link target, a custom show by its id, or a
 * file outside the deck (`target`: a file: URL or a path relative to the deck; `slide`
 * counts from 1, `slideId` is that slide's id in the other presentation).
 */
export type ActionTargetOp =
  | LinkTargetOp
  | { kind: 'customshow'; id: number; return?: boolean }
  | { kind: 'file'; target: string }
  | { kind: 'presentation'; target: string; slide?: number; title?: string; slideId?: number }
