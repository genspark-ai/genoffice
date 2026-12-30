import { blocksHaveCjkText, takesHangulFallbackHeight } from './text-layout/script-rules'
import { BALANCED_SPACE_CSS } from './text-layout/font-rules/face-classes'
import {
  paraCsFormat,
  readSections,
  styleRunFormat,
  tocLevelOf,
  type ParaBorderSides,
  type ParsedDocFull,
  type StyleDisplay,
  type StyleInfo,
  type ThemeColors,
  type ThemeFonts,
} from '@genoffice/docx-engine'
import {
  cssAutoLineMult,
  gridStrutMetricsPct,
  cssGridLineBase,
  cssGridLineExpr,
  cssGridObjectPadExpr,
  cssGridLineMaxExpr,
  cssGridSpacingPt,
  cssExactLineCap,
  cssLeadTop,
  cssLineHeight,
  docLatinBoxCss,
  fontBoxCss,
  autoSpacingPt,
  spaceBeforeProp,
  STYLE_SPACE_VAR,
  scaledLatinLineFactor,
} from './line-metrics'
import {
  cjkDeclaredLineFactor,
  cssDualFontFamily,
  cssEaOnlyFontFamily,
  cssFontFamily,
  docLatinChainCss,
  declaredFaceMissing,
  wordKernsFace,
  missingCjkFace,
  isEaLayoutFace,
  isKoreanLayoutFace,
  wordMetricAliasFace,
  krLineFactor,
  latinLineFactor,
  lineHeightFactor,
  wordSlotFaces,
} from './text-layout/font-rules'
import {
  documentTextContext,
  eaFaceForAutospace,
  eaFaceForCjkFactor,
  eaFaceForGridStrut,
  eaFaceForKrFactor,
} from './text-layout/document-context'
import { blankFontFaceSrc, GRID_STRUT_FAMILY } from './text-layout/strut-face'
import { sectionGridPitchPt } from './pagination'
import { DARK_PAPER_HEX, DK_SIDE, darkPageBorderCss, darkPageColor } from './editor/dark-page'
import { fillInk } from './editor/shading-ink'
import { styleTextFillDecls } from './editor/text-effects'
import { textOutlineDecl } from './editor/text-outline'
import { textAlignDecl } from './editor/text-effects'
import { underlineDecls } from './editor/run-typography'
import {
  paraBorderCss,
  paraBorderPadding,
  paraBorderPaddingDecls,
  paraBorderDropColor,
  paraBorderShadowDecls,
} from './editor/hf-dom'

/** lines laid out on list geometry: list items and the numbered stray line of a textbox anchor */
const LIST_LINES = '.doc-li, .doc-li-stray'
/** the blocks w:adjustRightInd reaches */
const BODY_PARAS = `p, h1, h2, h3, h4, h5, h6, ${LIST_LINES}`
const RIND_ON = 'var(--doc-rind-sect, 0pt)'
/**
 * Adds a body paragraph's --doc-rind to the right indent its style gives it
 * (--pind-e). An indent written on the element adds the share itself
 * (endIndentDecl), so those are left alone.
 */
export const GRID_RIGHT_INDENT_RULE = `.doc-page > :is(${BODY_PARAS}):not([style*="margin-inline-end"]) { margin-inline-end:calc(var(--pind-e) + var(--doc-rind, 0pt)) !important }`
const SHY_ON = '--doc-shy:"\\AD"'
const SHY_OFF = '--doc-shy:none'

/** appended to every dark-twin subject: filled text boxes keep their authored colors */
const DARK_TWIN_SUBJECT = ':where(:not(.doc-textbox-filled *))'

// Word suppresses HTML auto space-before on the document's first paragraph
// (prod_021: a 14pt lead Word does not render pushed a line per page and left
// a trailing blank page); the page-1 float host is a zero-height widget that
// may precede the first block
/** auto-colour ink on table-style shading (data-ink twin of styles.css). Dark
 * fills flip the ink; light fills reset it only where a dark fill would
 * otherwise reach them (a dark whole-table fill, or a dark data-ink ancestor),
 * so an inherited explicit colour on a plain light fill stays untouched. Cells
 * carrying their own fill (data-ink) are left to that attribute. */
const AUTO_INK: Record<'light' | 'dark', { paper: string; dark: string }> = {
  light: {
    paper: '--docs-paper-ink:#fff;color:var(--docs-paper-ink)',
    dark: `--docs-paper-ink:${DARK_PAPER_HEX}`,
  },
  dark: {
    paper: '--docs-paper-ink:#000;color:var(--docs-paper-ink)',
    dark: '--docs-paper-ink:#ffffff',
  },
}
const ownFill = (cellSel: string): string =>
  cellSel
    .split(',')
    .map((s) => `${s.trim()}:not([data-ink])`)
    .join(', ')
const underDarkInk = (sel: string): string =>
  sel
    .split(',')
    .map((s) =>
      s
        .trim()
        .replace(
          /^\.doc-page table\[/,
          ".doc-page :is([data-ink='light'] table, table[data-ink='light'])[",
        ),
    )
    .join(', ')
const insideCells = (sel: string): string =>
  sel
    .split(',')
    .map((s) => `${s.trim()} [data-ink='dark']`)
    .join(', ')

// the page-1 float host is the one widget that may stand ahead of it. Not
// :nth-child(1 of …): tried on a top-level block, a child-counting pseudo-class makes
// the page count its children, and every block inserted restyles all that follow
const DOC_FIRST_BLOCK = ':is(:first-child, .page-float-host:first-child + *)'
/** the first block's own line may sit inside an anchored-drawing wrapper */
const docFirstBlockSel = (qualifier: string, nested = qualifier): string =>
  `.doc-page > ${qualifier}${DOC_FIRST_BLOCK}, ` +
  `.doc-page > .doc-protected${DOC_FIRST_BLOCK} > :is(.doc-anchor-line, .doc-textbox-stray)${nested}`
// ...and on a cell's first paragraph; auto space-after goes on its last (styles.css
// sp-auto-*); .doc-cell-boxes is the zero-width anchored-shape strut ahead of it
const CELL_BLOCK = '.doc-table :is(td, th, .cell-clip, .cell-vert) > '
const CELL_FIRST = ':nth-child(1 of :not(.doc-cell-boxes))'
const CELL_LAST = ':nth-last-child(1 of :not(.doc-cell-boxes))'

/** what draws document text: the canvas, the preview sheets, the hidden row that measures notes */
const DOC_ROOTS = '.page-wrap, .note-measure, .doc-page, .pv-page'

/**
 * CSS for the document theme (Design ▸ Themes / Fonts / Colors). Kept separate from
 * docStyleCss so the page reflects a theme pick immediately instead of only after
 * save + reopen in Word: App re-renders this from live state, while
 * docStyleCss is regenerated only on parse.
 */
export function docThemeCss(
  fonts: ThemeFonts | null | undefined,
  colors: ThemeColors | null | undefined,
  bodyFontDeclared = false,
): string {
  const rules: string[] = []
  if (fonts?.minor && !bodyFontDeclared) {
    // Body font from the theme's minor latin face — only when neither Normal nor
    // docDefaults names one (a declared body font supersedes the theme, and
    // docStyleCss already resolved theme references into it)
    // .pv-page too: preview header/footer strips live outside the body clone
    // .page-wrap > .page-hf too: the first page's header and the last page's
    // footer are .doc-page siblings and would take the app's UI font
    rules.push(
      `.doc-page, .pv-page, .page-wrap > .page-hf { font-family:${cssFontFamily(fonts.minor)} }`,
    )
    // .page-wrap too: header/footer areas are .doc-page siblings inside it
    rules.push(`${DOC_ROOTS} { --doc-latin-chain:${docLatinChainCss(fonts.minor)} }`)
    rules.push(`${DOC_ROOTS} { ${docLatinBoxCss(fonts.minor).join(';')} }`)
  }
  // No blanket heading rule: Word gives a heading the theme major face only
  // through an asciiTheme/hAnsiTheme reference in its style chain, which
  // docStyleCss resolves per style; a heading style without rFonts inherits
  // Normal/docDefaults like any paragraph (Word probe 2026-09-23)
  if (colors?.accent1) {
    // Keep the live accent available to ribbon presets. Heading text itself must
    // come from its DOCX style; a theme palette alone does not make headings blue.
    rules.push(`.doc-page { --theme-accent:#${colors.accent1} }`)
  }
  return rules.join('\n')
}

/**
 * Per-document CSS generated from styles.xml, so paragraphs render with their
 * style's font size / color / spacing (display-only; the save
 * path never touches styles.xml).
 */
/** Body contains CJK text (drives the document-level line-height factor). */
export function docHasCjk(parsed: ParsedDocFull): boolean {
  return blocksHaveCjkText(parsed.blocks)
}

/**
 * Document-level line-height factor: bodies containing CJK use the Chinese font's
 * factor (Word takes the max of in-line fonts; the declared eastAsia default font
 * doesn't reflect actual content, and pure-English documents shouldn't get CJK
 * line height). Recomputed live while editing via App's liveDocCjk.
 */
export function docLineFactor(parsed: ParsedDocFull, hasCjk: boolean): number {
  return hasCjk ? docCjkFactor(parsed) : lineHeightFactor(docBodyFont(parsed) ?? 'Calibri')
}

/** the document's East Asian body face (Normal, then docDefaults) */
export function docBodyEaFont(parsed: ParsedDocFull): string | undefined {
  return documentTextContext(parsed).bodyEa ?? undefined
}

/** StyleDisplay.font is EA-first: a name shared with fontAscii is a Latin-only
 *  declaration, unless the shared name is itself a CJK face (Meiryo in every slot). */
function styleDeclaresEaFace(d: { font?: string; fontAscii?: string }): boolean {
  // inline-rules: allow
  return !!d.font && (d.font !== d.fontAscii || isEaLayoutFace(d.font))
}

/** CJK line-height factor of the document's East Asian face (feeds --doc-line-factor-cjk:
 *  per-paragraph script overrides resolve CJK paragraphs through this var). */
export function docCjkFactor(parsed: ParsedDocFull): number {
  // cjkDeclaredLineFactor first: missing Noto/Source Han variants take the
  // Word-probed substitution factor, same truth as per-paragraph overrides
  const factor = (f: string) => cjkDeclaredLineFactor(f) ?? lineHeightFactor(f)
  return factor(eaFaceForCjkFactor(documentTextContext(parsed)))
}

/**
 * Word turns autoSpaceDE/DN off document-wide when the document-default East
 * Asian face is declared but not installed (Word probe 2026-09-01: docDefaults
 * eastAsia "Noto Sans CJK KR" gets no hangul/kanji-digit gaps, swapping in an
 * installed face restores ~1/4em; run-level fonts don't rescue). Backfilled or
 * empty EA slots keep the pads. Scoped to the Noto CJK/Source Han superfamily
 * names: Word resolves its private DFonts (SimSun, MS Mincho, Batang...) that
 * a canvas probe cannot see, so a bare availability check would over-suppress;
 * the per-script Google names (Noto Sans KR...) are M365 cloud fonts Word
 * downloads and keeps the gaps for (SAS prod_098).
 */
const NOTO_HAN_SUPERFAMILY_RE = /^(?:noto (?:sans|serif) cjk|source han (?:sans|serif))\b/
export function docAutospaceOff(parsed: ParsedDocFull): boolean {
  // docDefaults w:lang w:val naming an East Asian language classifies the
  // Latin text itself as East Asian: no gaps anywhere (Word probe 2026-09-11,
  // ja-JP both ways; zh/ko assumed by the same mechanism)
  const ctx = documentTextContext(parsed)
  if (ctx.eastAsianLang) return true
  // docDefaults decides: a declared face gates on its own, a theme slot always
  // resolves (themeFontLang) and keeps the gaps even when the default paragraph
  // style names a missing superfamily (prod corpus 20261020 sample 023: Normal
  // "Noto Sans CJK KR" over an empty theme slot, Word pads every digit-hangul
  // seam). Only a bare docDefaults lets the Normal style gate.
  const declared = eaFaceForAutospace(ctx)
  if (!declared || !NOTO_HAN_SUPERFAMILY_RE.test(declared.toLowerCase())) return false
  // font-rules: allow — the availability answer, read for the autospace gate
  return declaredFaceMissing(declared)
}

/** the w:default="1" paragraph style's display (Word's baseline for un-styled paragraphs) */
export function defaultParaDisplay(parsed: ParsedDocFull): StyleDisplay | undefined {
  for (const info of parsed.styles.values()) {
    if (info.isDefault && info.type === 'paragraph' && info.display) return info.display
  }
  return undefined
}

/** Latin body font the document declares (Normal style or docDefaults, theme refs
 * resolved). Ascii slots first — StyleDisplay.font is eastAsia-first, and a Normal
 * declaring only an EA slot inherits its Latin face from docDefaults (Word lays
 * Latin lines by that face; the EA slot never sets their height). */
export function docBodyFont(parsed: ParsedDocFull): string | undefined {
  const normal = defaultParaDisplay(parsed)
  return normal?.fontAscii ?? parsed.docDefaults?.asciiFont ?? normal?.font
}

/** the Hyperlink character style: Word's id, or a localized id under the English name */
function isHyperlinkStyle(info: StyleInfo): boolean {
  return info.styleId === 'Hyperlink' || /^hyperlink$/i.test(info.name)
}

/** one selector per abstractNum: Word zeroes auto spacing only between items of
 *  the same list definition, numId and ilvl aside (probe 2026-09-24). Lists
 *  created after parse carry numIds this CSS never saw; they share one
 *  fallback group so adjacent items of a fresh list still collapse. */
function listGroupSelectors(parsed: ParsedDocFull): string[] {
  const groups = new Map<string, string[]>()
  for (const [numId, def] of parsed.numbering ?? []) {
    const g = groups.get(def.abstractNumId) ?? []
    g.push(`[data-num="${CSS.escape(numId)}"]`)
    groups.set(def.abstractNumId, g)
  }
  const known = [...groups.values()].flat()
  return [
    ...[...groups.values()].map((g) => (g.length === 1 ? g[0] : `:is(${g.join(',')})`)),
    known.length ? `:not(${known.join(',')})` : '',
  ]
}

/** a style's indent as the margin, and as `--pind-s/e` for a direct border that stands out from it */
function indentDecls(edge: 's' | 'e', twips: number): string[] {
  const pt = `${(twips / 20).toFixed(1)}pt`
  return [`margin-inline-${edge === 's' ? 'start' : 'end'}:${pt}`, `--pind-${edge}:${pt}`]
}

/**
 * Style-level paragraph shading and w:pBdr, same look as blockAttrs' direct
 * borders (which win as inline style); explicit pPr w:shd is inline and wins too.
 */
function styleBorderDecls(d: StyleDisplay): { decls: string[]; darkDecls: string[] } {
  const decls: string[] = []
  const darkDecls: string[] = []
  if (d.shadingFill && d.shadingFill !== 'auto') {
    decls.push(`background-color:#${d.shadingFill}`, `--pbdr-fill:#${d.shadingFill}`)
    darkDecls.push(
      `background-color:${darkPageColor(d.shadingFill)}`,
      `--pbdr-fill:${darkPageColor(d.shadingFill)}`,
    )
  }
  if (d.borderSides) {
    let drawn = ''
    for (const side of ['top', 'bottom', 'left', 'right'] as const) {
      const line = d.borderSides[DK_SIDE[side]]
      if (!line || line.none) continue
      drawn += DK_SIDE[side]
      const css = paraBorderCss(line)
      decls.push(`border-${side}:${css}`)
      darkDecls.push(`border-${side}:${darkPageBorderCss(css)}`)
    }
    decls.push(
      ...paraBorderPaddingDecls(paraBorderPadding(drawn, d.borderSides)),
      ...paraBorderShadowDecls(d.borderSides).filter((decl) => !decl.startsWith('--dk-drop:')),
    )
    const drop = paraBorderDropColor(d.borderSides)
    if (drop) darkDecls.push(`--pbdr-drop-c:${darkPageColor(drop)}`)
  }
  return { decls, darkDecls }
}

/**
 * Word does not pad table-cell paragraphs with the docDefaults none-side w:space
 * (production PDFs: row pitch = cell margins + line); a style's own pBdr side keeps it.
 */
function cellPadResetDecls(d: StyleDisplay | undefined, dd: ParaBorderSides | undefined): string[] {
  if (!dd) return []
  const out: string[] = []
  for (const [ch, prop] of [
    ['t', 'padding-top'],
    ['b', 'padding-bottom'],
  ] as const) {
    const side = dd[ch]
    const own = d?.borderSides?.[ch]
    if (side?.none && side.spacePt && own?.none && own.spacePt === side.spacePt) {
      out.push(`${prop}:0`)
    }
  }
  return out
}

/**
 * Word's contextualSpacing compares a paragraph with the next one in cell-flow
 * order (probe 2026-10-20): the paragraph before a table meets the first cell's
 * first paragraph, a cell's last paragraph meets the next cell's first one, and
 * the row's last cell meets the end-of-row mark, which carries the default
 * paragraph style. Each helper selects one side of such a pair.
 */
function cellParaPaths(cell: string, para: string): string[] {
  return [`${cell} > ${para}`, `${cell} > :is(.cell-clip, .cell-vert) > ${para}`]
}
function cellOpeningPaths(styleSel: string, cell = ':is(td, th)'): string[] {
  return cellParaPaths(cell, `${styleSel}${CELL_FIRST}`)
}
/** `:has()` for the paragraph before a table whose first cell opens with the style */
/** pagination widgets the canvas keeps between blocks: every sibling rule
 *  gets a twin that looks through one, so the canvas measures the gapless
 *  geometry the print preview clones (a page gap must not break contextual
 *  spacing; styles.css carries the twins of its static rules) */
const PAGE_WIDGET = ':is(.page-gap, .page-gap-cut, .page-float-host, .page-float-carry)'
const ANCHOR_HOLDER = '.doc-protected'
const acrossWidget = (prefix: string, next: string): string =>
  `${prefix} + ${PAGE_WIDGET} + ${next}`

function beforeTableOpening(styleSel: string, viaWidget = false): string {
  const cell = 'table.doc-table > tbody > tr:first-child > :is(td, th):first-child'
  return `:has(${cellOpeningPaths(styleSel, cell)
    .map((path) => (viaWidget ? acrossWidget('', path) : `+ ${path}`))
    .join(', ')})`
}
function cellClosingWith(closingSel: string, cell: string): string {
  return `.doc-page .doc-table :is(${cellParaPaths(cell, `${closingSel}${CELL_LAST}`).join(', ')})`
}
/** last paragraph of a cell followed by a cell that opens with the same style */
function cellClosingBefore(styleSel: string, closingSel: string): string {
  const next = cellOpeningPaths(styleSel)
    .map((path) => `+ ${path}`)
    .join(', ')
  return cellClosingWith(closingSel, `:is(td, th):has(${next})`)
}
/** last paragraph of a row's last cell */
function rowClosing(closingSel: string): string {
  return cellClosingWith(closingSel, ':is(td, th):last-child')
}

/**
 * `live.typedGrid`: whether a section has a typed line grid now, when the
 * Document dialog changed it since the file was read.
 */
/** text runs an exact line rule takes out of the line box (styles.css .doc-lh-exact):
 *  a run laid out as a box of its own and the rows of combined characters keep theirs */
const EXACT_RUN = "span[data-doc-style]:not([data-ea-vert], [style*='inline-block'])"
/** a w:position run on an exact or minimum line moves without its box (styles.css .doc-lh-fixed) */
const FLAT_SHIFT =
  "[style*='--doc-pos:'] { vertical-align:baseline !important;position:relative;top:calc(var(--doc-pos-base) - var(--doc-pos)) }"
/** an upright inline picture on the baseline (the node view sets --doc-pic-h only there) */
const EXACT_PIC = ".doc-inline-pic[style*='--doc-pic-h']"

export function docStyleCss(
  parsed: ParsedDocFull,
  live?: { typedGrid?: boolean; tableStyles?: ReadonlySet<string> },
): string {
  const rules: string[] = []
  const additive = parsed.doNotUseHTMLParagraphAutoSpacing === true
  const SB = spaceBeforeProp(additive)
  const autoPt = autoSpacingPt(additive)
  const listGroups = listGroupSelectors(parsed)
  // one rule for all the list definitions: a rule per definition and style ran to
  // tens of thousands in a document with many of both, each tried on every list item
  const liAny = (alt: (g: string) => string): string => `:is(${listGroups.map(alt).join(', ')})`
  const liCollapse = (item: string, side: 'before' | 'after', important = ''): void => {
    rules.push(
      side === 'after'
        ? `.doc-page .doc-li${item}${liAny((g) => `${g}:has(+ .doc-li${g})`)} { margin-bottom:0${important} }`
        : `.doc-page ${liAny((g) => `.doc-li${g} + .doc-li${g}`)}${item} { ${SB}:0${important} }`,
      side === 'after'
        ? `.doc-page .doc-li${item}${liAny((g) => `${g}:has(${acrossWidget('', `.doc-li${g}`)})`)} { margin-bottom:0${important} }`
        : `.doc-page ${liAny((g) => acrossWidget(`.doc-li${g}`, `.doc-li${g}`))}${item} { ${SB}:0${important} }`,
    )
  }
  // direct autospacing (sp-auto-*, inline 14pt margins): !important beats the inline margin
  liCollapse('.sp-auto-a', 'after', ' !important')
  liCollapse('.sp-auto-b', 'before', ' !important')
  // Dark-page twins of every color rule below (editor/dark-page.ts): same
  // selectors under `.page-dark`, remapped values, emitted in one screen-only
  // block at the end so printToPDF and the pagination preview keep the
  // authored colors. Filled text boxes are a light island (their text contrasts
  // with the box fill, not the paper): the twins skip everything inside them,
  // with :where() so the specificity stays that of the authored rule + .page-dark.
  const darkRules: string[] = []
  const darkTwin = (selectors: string, decls: string[]): void => {
    if (decls.length === 0) return
    const sel = selectors
      .split(',')
      .map((s) => `.page-dark ${s.trim()}${DARK_TWIN_SUBJECT}`)
      .join(', ')
    darkRules.push(`${sel} { ${decls.join(';')} }`)
  }
  const inkRule = (sel: string, ink: 'light' | 'dark'): void => {
    rules.push(`${sel} { ${AUTO_INK[ink].paper} }`)
    darkTwin(sel, [AUTO_INK[ink].dark])
  }
  const autoInk = (cellSel: string, fill: string, underDark: boolean): void => {
    const ink = fillInk(fill)
    if (!ink) return
    const own = ownFill(cellSel)
    if (ink === 'light') {
      inkRule(own, 'light')
      // light data-ink fills inside these dark cells take the paper ink back
      inkRule(insideCells(own), 'dark')
    } else if (underDark) inkRule(own, 'dark')
    else inkRule(underDarkInk(own), 'dark')
  }
  // typed line grid: auto/multiple line heights resolve --doc-line-grid to a
  // grid-snapped length instead of the unitless factor (cssGridLineBase).
  // Declared on every element so per-paragraph --doc-line-factor /
  // --doc-grid-pitch overrides re-substitute. Any typed section activates the
  // rules: App.tsx injects the .doc-page pitch (uniform docs) or per-block
  // pitches through the layout channel (mixed docs, sectionGridPitchSpecs).
  const textCtx = documentTextContext(parsed)
  const typedGrid =
    live?.typedGrid ?? readSections(parsed).some((s) => sectionGridPitchPt(s) != null)
  // set when the body strut alias (@font-face below) also leads inheriting CJK paragraphs
  let eaStrut = false
  const gridBlocks = `.doc-page :is(p, h1, h2, h3, h4, h5, h6, .doc-li, .doc-textbox-para):not(.doc-lh-fixed)`
  const gridSpanSnap = `line-height:var(--doc-line-max)`
  if (typedGrid) {
    // --doc-grid-single-mult keeps grid-aware expressions (SimSun lift) from
    // multiplying their snapped-single arm in typed-grid docs
    rules.push(
      `.doc-page, .doc-page * { --doc-line-grid:${cssGridLineExpr()}; ` +
        `--doc-line-max:${cssGridLineMaxExpr()}; --doc-grid-single-mult:1; --doc-lead-grid:1 }`,
    )
    // snapToGrid=0 paragraphs (blockAttrs .doc-nosnap) and untyped-section
    // blocks of mixed-grid docs (.doc-grid-nosnap, sectionGridPitchSpecs):
    // natural x mult on the paragraph and its spans — the pitch arm of
    // --doc-line-max vanishes with the ~0 pitch, which would otherwise drop
    // the multiple on spans
    rules.push(
      `.doc-page :is(.doc-nosnap, .doc-grid-nosnap), ` +
        `.doc-page :is(.doc-nosnap, .doc-grid-nosnap) * { ` +
        `--doc-line-max:calc(var(--doc-line-factor,1.2) * 1em * var(--doc-line-mult,1)); --doc-lead-grid:0 }`,
    )
    // off-grid lines (cells without adjustLineHeightInTable, hf strips) lay out
    // naturally, so their multiple's extra goes below the glyphs (Word probe
    // 2026-09-23: cell first baseline at the single position for 1.5 and 2.0)
    const offGrid = parsed.adjustLineHeightInTable
      ? ['.page-hf']
      : ['.doc-table :is(td, th)', '.page-hf']
    rules.push(
      `${offGrid.map((s) => `.doc-page ${s}, .doc-page ${s} *`).join(', ')} { --doc-lead-grid:0 }`,
    )
    // Word snaps by the tallest run per line: the paragraph's grid line-height
    // is a length computed from its own font size, so larger runs must
    // re-resolve the snap with their 1em (exact/atLeast lines never snap)
    rules.push(`${gridBlocks} span { ${gridSpanSnap} }`)
    // cells kill the pitch (restored below under adjustLineHeightInTable), so
    // the padding vanishes there with it; a chart pads its own plot so a
    // caption sharing the paragraph keeps its own grid lines below it
    rules.push(
      `.doc-page .doc-protected[style*="--doc-obj-h"]:not(.doc-protected-chart), ` +
        `.doc-page .doc-protected-chart[style*="--doc-obj-h"] > .doc-chart { padding-block:${cssGridObjectPadExpr()} }`,
      `${gridBlocks} img.doc-inline-img[style*="--doc-obj-h"] { vertical-align:bottom; margin-block:${cssGridObjectPadExpr()} }`,
    )
    // settings.xml w:compat w:adjustLineHeightInTable (Word probe 2026-09-02,
    // prod-sas 086 replicas): table-cell lines then follow the full body grid
    // semantics, so restore the pitch that styles.css kills in cells; `inherit`
    // walks up to the page/mixed-grid block pitch and keeps .page-hf's opt-out.
    if (parsed.adjustLineHeightInTable) {
      rules.push(`.doc-page .doc-table :is(td, th) { --doc-grid-pitch: inherit }`)
    }
  }
  const dd = parsed.docDefaults
  // Word applies the w:default="1" paragraph style (Normal) to every paragraph
  // without a w:pStyle, so its display merges into the document baseline here
  // ([data-style] rules only reach explicitly styled paragraphs).
  const normal = defaultParaDisplay(parsed)
  const docSizeHalf = normal?.sizeHalfPoints ?? dd?.sizeHalfPoints ?? 20
  const docKernHalf = normal?.kernHalfPoints ?? dd?.kernHalfPoints
  // w14 typography exists from Word 2010 layout on (compat 14)
  const otfLayout = (parsed.compatibilityMode ?? 0) >= 14
  const docFace = normal?.fontAscii ?? dd?.asciiFont
  const docOtf = dd?.otf || normal?.otf ? { ...dd?.otf, ...normal?.otf } : undefined
  const kernsIn = (
    kernHalf: number | undefined,
    sizeHalf: number,
    face: string | undefined,
    otf: typeof docOtf,
    bold?: boolean,
    italic?: boolean,
  ) => wordKernsFace(kernHalf, sizeHalf, face, otfLayout ? otf : undefined, bold, italic)
  const docKerns =
    kernsIn(docKernHalf, docSizeHalf, docFace, docOtf, normal?.bold, normal?.italic) === true
  // styles.css defaults document text to font-kerning:none (Word kerns only under w:kern)
  if (docKerns) {
    rules.push(`${DOC_ROOTS} { font-kerning:normal }`)
  }
  // settings.xml w:autoHyphenation: Word breaks words at line ends document-wide,
  // except paragraphs opted out via w:suppressAutoHyphens (pPrDefault/Normal decide
  // the baseline here; explicit style values override per style below). Chromium
  // hyphenates only under an explicit lang; file-actions sets it on the editor root
  // from docDefaults w:lang. --doc-shy follows the same cascade for the break points
  // we place ourselves (editor/hyphenation.ts): it draws them where words may break.
  // Word hyphenates no text that declares no language (editor/hyphenation.ts hyphenationLangOf);
  // without this gate Chromium would, under the interface language. Our own break points
  // are drawn either way: a run or a style may name a language the defaults do not
  const native = parsed.autoHyphenation && !!(normal?.lang ?? dd?.lang)
  const nativeAuto = native ? 'hyphens:auto; -webkit-hyphens:auto; ' : ''
  if (parsed.autoHyphenation && !(normal?.suppressAutoHyphens ?? dd?.suppressAutoHyphens)) {
    rules.push(`.doc-page { ${nativeAuto}${SHY_ON} }`)
    // the header and footer strips and the notes drawn beside the editor root
    if (native) rules.push(`.page-wrap, .pv-page { ${SHY_ON} }`)
  }
  if (parsed.autoHyphenation) {
    // a direct w:suppressAutoHyphens w:val="0" beats the paragraph style's opt-out
    rules.push(`.doc-page .doc-hyphens-on.doc-hyphens-on.doc-hyphens-on { ${nativeAuto}${SHY_ON} }`)
  }
  // w:adjustRightInd below compatibilityMode 15 (Word probes 2026-11-22): a body
  // paragraph's right indent grows by what its section's character grid leaves
  // over (--doc-rind-sect, set per page or per block; 0 without such a grid).
  // Cells, text boxes, notes and the header / footer strips keep their indent.
  // These rules only say which paragraphs take the share (--doc-rind);
  // GRID_RIGHT_INDENT_RULE applies it while a section has one to give.
  const legacyRightIndent = (parsed.compatibilityMode ?? 0) < 15
  if (legacyRightIndent) {
    const on = (normal?.adjustRightInd ?? dd?.adjustRightInd) !== false
    rules.push(
      `.doc-page > :where(${BODY_PARAS}) { --doc-rind:${on ? RIND_ON : '0pt'} }`,
      // the paragraph's own w:adjustRightInd beats its style
      `.doc-page .doc-rind-on.doc-rind-on.doc-rind-on { --doc-rind:${RIND_ON} }`,
      '.doc-page .doc-rind-off.doc-rind-off.doc-rind-off { --doc-rind:0pt }',
      `.doc-page .doc-table :is(${BODY_PARAS}) { --doc-rind:0pt !important }`,
    )
  }
  // kill both halves of the CJK-Latin gap (Chromium's native text-autospace and
  // the .doc-autospace-pad margins); .page-wrap/.pv-page reach the hf strips
  // and preview clones outside .doc-page
  if (docAutospaceOff(parsed)) {
    rules.push(`${DOC_ROOTS} { text-autospace:no-autospace; --doc-autospace-pad:0 }`)
  }
  {
    const decls: string[] = []
    // Paragraph level also overrides this variable per paragraph's text (blockAttrs
    // at parse time + live decorations in LineFactorExtension).
    const factor = docLineFactor(parsed, docHasCjk(parsed))
    decls.push(`--doc-line-factor:${factor}`)
    // CJK paragraphs resolve their per-paragraph factor through this var
    // (paraLineFactorCss); value follows the document's East Asian face
    // Latin factor for per-paragraph overrides (blockAttrs): pure-Western paragraphs
    // follow the body font's real single-line metric instead of a flat 1.2
    // Korean factor for hangul paragraphs (Batang-class 1.15 unless the EA face says otherwise)
    // an empty docDefaults EA slot resolved by themeFontLang (no w:lang backfill)
    // still decides the hangul fallback face: MS Mincho hands hangul to Malgun
    const scriptFactors = [
      `--doc-line-factor-cjk:${docCjkFactor(parsed)}`,
      `--doc-line-factor-latin:${latinLineFactor(docBodyFont(parsed) ?? 'Calibri')}`,
      `--doc-line-factor-latin-scaled:${scaledLatinLineFactor(docBodyFont(parsed) ?? 'Calibri')}`,
      `--doc-line-factor-kr:${krLineFactor(eaFaceForKrFactor(textCtx))}`,
    ]
    decls.push(...scriptFactors)
    // .page-wrap too: the first-page header/footer strips (.doc-page siblings)
    // size their lines by the same factors (and the document multiple below)
    const stripVars = [`--doc-line-factor:${factor}`, ...scriptFactors]
    // dual-slot baseline: Latin families first, then the East Asian chain
    const baseAscii = normal?.fontAscii ?? dd?.asciiFont
    const baseEa = textCtx.bodyEa ?? undefined
    const viaEa = textCtx.latinViaEaSlot
    const base = wordSlotFaces(baseAscii, baseEa, viaEa)
    // Latin glyphs never come from the eastAsia slot: a document without an
    // ascii face keeps Word's default Latin head, the East Asian face is the tail
    const baseLatin = base.ascii ?? 'Calibri'
    const baseFamily =
      base.eastAsia && baseLatin !== base.eastAsia
        ? cssDualFontFamily(baseLatin, base.eastAsia)
        : cssFontFamily(base.eastAsia ?? baseLatin)
    decls.push(`font-family:${baseFamily}`, ...fontBoxCss(baseFamily))
    if (base.eastAsia) decls.push(`--doc-east-asian-font:${cssFontFamily(base.eastAsia)}`)
    // Mixed declared/inherited-font paragraphs under a typed grid (blockAttrs
    // .doc-grid-strut): Chromium's line box unions the strut's and every inline
    // box's half-leading geometry, so a Latin-primary strut under EA-primary
    // run spans pads each line ~1px past its grid cell — enough to drop the
    // last grid row of most two-column pages (SAS prod_043, +1 page). Word
    // sizes lines by the runs alone. The paragraph family itself must not
    // change (inherited runs render through it), so a glyphless face (the
    // PUA-blank source) carrying the EA face's measured metrics leads the
    // chain: strut and inherited-run boxes take the EA geometry while every
    // glyph falls through to the unchanged tail.
    // Also outside a grid when the face the CJK spans render with (baseEa,
    // the --doc-east-asian-font value) is an Office-private one under a
    // metric alias: the stand-in's own geometry would otherwise pad every
    // CJK line by up to 1px against the Latin strut. The grid-only path keeps
    // to declared faces, plus an empty theme slot themeFontLang / w:lang
    // resolved (Word lays out with that face).
    const aliasFace = baseEa ? wordMetricAliasFace(baseEa) : null
    // an Office-private EA face (Yu Mincho, MS Mincho...) renders through a
    // stand-in whose box geometry differs from the Latin strut's: every CJK
    // line unions to ~0.17em above its line-height (11pt Yu Mincho 1.44 x 1.08
    // pitched 18.9pt for Word's 17.0), so it gets the strut too
    const standIn = !!baseEa && !aliasFace && missingCjkFace(baseEa)
    const eaFace = aliasFace ? baseEa : eaFaceForGridStrut(textCtx)
    if (eaFace && (typedGrid || aliasFace || standIn)) {
      const metrics = gridStrutMetricsPct(eaFace)
      const blankSrc = metrics ? blankFontFaceSrc() : null
      if (metrics && blankSrc) {
        eaStrut = !!aliasFace || standIn
        rules.push(
          `@font-face { font-family:'${GRID_STRUT_FAMILY}'; src:${blankSrc}; ` +
            `ascent-override:${metrics.ascentPct}%; descent-override:${metrics.descentPct}%; ` +
            `line-gap-override:0% }`,
        )
      }
    }
    decls.push(`--doc-grid-strut-tail:${baseFamily}`)
    // inherited ascii chain for eastAsia-only runs (cssEaOnlyFontFamily);
    // .page-wrap too: header/footer areas are .doc-page siblings inside it
    rules.push(`${DOC_ROOTS} { --doc-latin-chain:${docLatinChainCss(baseLatin)} }`)
    rules.push(`${DOC_ROOTS} { ${docLatinBoxCss(baseLatin).join(';')} }`)
    // no size anywhere (HWP exports): Word's built-in default is 10pt, not the editor's 11pt
    const sizeHalf = normal?.sizeHalfPoints ?? dd?.sizeHalfPoints ?? 20
    if (sizeHalf) {
      decls.push(`font-size:${sizeHalf / 2}pt`)
      // rule runs without w:sz size their line by this; .page-wrap too — the
      // first-page header/footer strips are .doc-page siblings
      rules.push(`${DOC_ROOTS} { --doc-base-fs:${sizeHalf / 2}pt }`)
      // Header/footer strips (.page-hf) resolve their default run size through
      // this var: Word's Header/Footer styles are based on Normal, so runs
      // without their own w:sz take the document default (a 12pt default wraps
      // a long header line one line earlier than the old 10.5pt guess).
      // .page-wrap too — the canvas strips are .doc-page siblings.
      rules.push(`${DOC_ROOTS} { --hf-default-fs:${sizeHalf / 2}pt }`)
    }
    const color = normal?.color ?? dd?.color
    // auto = the paper ink the page already uses
    if (color && color !== 'auto') {
      decls.push(`color:#${color}`)
      darkTwin('.doc-page', [`color:${darkPageColor(color)}`])
      // the box would otherwise inherit the remapped default from .doc-page
      // (styles.css re-sets the paper ink the same way when there is none)
      darkRules.push(`.page-dark .doc-textbox-filled { color:#${color} }`)
    }
    if (normal?.bold ?? dd?.bold) decls.push('font-weight:600')
    if (normal?.italic ?? dd?.italic) decls.push('font-style:italic')
    // default style's w:jc reaches unstyled paragraphs (explicit w:jc and
    // [data-style] alignment both override this inherited baseline)
    if (normal?.align && normal.align !== 'left') decls.push(`text-align:${normal.align}`)
    const normalLh = cssLineHeight(normal?.lineRule, normal?.lineRawTwips, normal?.lineSpacing)
    const ddLh = cssLineHeight(dd?.lineRule, dd?.lineRawTwips, dd?.lineSpacing)
    const lh = normalLh ?? ddLh
    // fallback references the var (not the resolved number) so per-paragraph
    // script factors and docGrid snapping re-evaluate on each block
    decls.push(`line-height:${lh ?? cssGridLineBase()}`)
    // grid span snapping scales by the document default multiple (inherits to runs)
    const lhSrc = normalLh ? normal : ddLh ? dd : undefined
    const docMult = cssAutoLineMult(lhSrc?.lineRule, lhSrc?.lineRawTwips, lhSrc?.lineSpacing)
    if (docMult) {
      decls.push(`--doc-line-mult:${docMult}`)
      stripVars.push(`--doc-line-mult:${docMult}`)
    }
    rules.push(`.page-wrap { ${stripVars.join(';')} }`)
    const docLeadTop = cssLeadTop(lhSrc?.lineRule, lhSrc?.lineRawTwips, lhSrc?.lineSpacing)
    if (docLeadTop && docLeadTop !== 'initial') decls.push(`--doc-lead-top:${docLeadTop}`)
    const docCap = cssExactLineCap(lhSrc?.lineRule, lhSrc?.lineRawTwips)
    if (docCap) decls.push(`--doc-lh-cap:${docCap}`)
    if (typedGrid && lhSrc && (lhSrc.lineRule === 'exact' || lhSrc.lineRule === 'atLeast')) {
      rules.push(`${gridBlocks} span { line-height:inherit }`)
      // paragraphs that declare their own auto spacing (inline --doc-line-mult)
      // keep tallest-run snapping despite the document-level fixed line
      rules.push(`${gridBlocks}[style*="--doc-line-mult"] span { ${gridSpanSnap} }`)
    }
    // CJK stretches of mixed-script paragraphs (lineFactorLive .doc-run-lf)
    // re-resolve the paragraph's line rule with their own factor: exact pins
    // them to the paragraph line, atLeast keeps its floor per stretch
    if (lhSrc && lhSrc.lineRule === 'exact') {
      rules.push(`.doc-page .doc-run-lf { line-height:inherit }`)
    } else if (lhSrc && lhSrc.lineRule === 'atLeast' && lh) {
      rules.push(`.doc-page .doc-run-lf { line-height:${lh} }`)
      // must outrank the typed-grid `span { line-height:inherit }` rule above
      if (typedGrid) rules.push(`${gridBlocks} span.doc-run-lf { line-height:${lh} }`)
    }
    // .pv-page too: preview header/footer strips must wrap with the same
    // document font/line-height the canvas strips inherit inside .doc-page
    rules.push(`.doc-page, .pv-page { ${decls.join(';')} }`)
    // the first page's header and the last page's footer sit beside .doc-page:
    // they take the document's face, not the app's UI font (their size and
    // line rules come from the --hf-* and .page-wrap variables above)
    rules.push(`.page-wrap > .page-hf { font-family:${baseFamily} }`)
    if (typedGrid) {
      // Word's typed line grid governs the body flow only: header/footer strip
      // lines keep their natural heights (prod-sas 003/004 Word baselines:
      // header pitch 13.5pt under a 21.9pt grid, body top at the raw margin).
      // Re-declared so the ~0 pitch re-substitutes the grid vars; the
      // --doc-line-max arm mirrors .doc-nosnap to keep auto multiples.
      rules.push(
        `.doc-page .page-hf { --doc-grid-pitch:0.0001px; ` +
          `--doc-line-max:calc(var(--doc-line-factor,1.2) * 1em * var(--doc-line-mult,1)); ` +
          `line-height:${lh ?? cssGridLineExpr()} }`,
      )
    }
    // Word's fallback when neither Normal nor docDefaults declares w:spacing is 0
    // (the static stylesheet's 8pt guess inflated undeclared docs, table cells worst);
    // declared per block so --doc-line-factor set inline on a paragraph re-evaluates
    // the line-height var (it wouldn't through inheritance)
    const blockSel =
      '.doc-page p, .doc-page .doc-li, .doc-page h1, .doc-page h2, .doc-page h3, .doc-page h4, .doc-page h5, .doc-page h6, .doc-page .doc-protected-field, .doc-page .doc-protected-formula-display, .doc-page .doc-img-para, .doc-page .doc-textbox-para, .doc-page .doc-cell-para'
    const beforePt =
      (normal?.spaceBeforeAuto ?? dd?.spaceBeforeAuto)
        ? autoPt
        : (normal?.spaceBeforeTwips ?? dd?.spaceBeforeTwips ?? 0) / 20
    const afterPt =
      (normal?.spaceAfterAuto ?? dd?.spaceAfterAuto)
        ? autoPt
        : (normal?.spaceAfterTwips ?? dd?.spaceAfterTwips ?? 0) / 20
    // additive mode zeroes the static margin-top the padding replaces
    const spacingDecls = [
      ...(additive ? ['margin-top:0'] : []),
      `${SB}:${cssGridSpacingPt(beforePt)}`,
      `margin-bottom:${cssGridSpacingPt(afterPt)}`,
    ]
    // what a paragraph that turns auto spacing off without a literal falls back to
    const literalDecls = [
      `${STYLE_SPACE_VAR.before}:${cssGridSpacingPt((normal?.spaceBeforeTwips ?? dd?.spaceBeforeTwips ?? 0) / 20)}`,
      `${STYLE_SPACE_VAR.after}:${cssGridSpacingPt((normal?.spaceAfterTwips ?? dd?.spaceAfterTwips ?? 0) / 20)}`,
    ]
    const blockDecls = [...spacingDecls, `line-height:${lh ?? cssGridLineBase()}`]
    rules.push(`${blockSel} { ${blockDecls.join(';')} }`)
    // .doc-textbox-stray: an anchor paragraph's own line copies its paragraph's spacing declarations
    rules.push(`${blockSel}, .doc-page .doc-textbox-stray { ${literalDecls.join(';')} }`)
    // a picture or chart paragraph spaces like any paragraph; the static 8pt
    // chip margin put every in-flow picture 8pt too low in documents whose
    // default after-spacing is 0 (their strut and line-height stay untouched)
    rules.push(
      `.doc-page :is(.doc-protected[data-doc-protected="image"], .doc-protected-chart):not(.doc-img-float) { ${spacingDecls.join(';')} }`,
    )
    if (additive) {
      // direct w:contextualSpacing between unstyled paragraphs (styles.css zeroes the margin)
      rules.push(
        `.doc-page :is(p, .doc-li, .doc-outline-only):not([data-style]) + :is(p, .doc-li, .doc-outline-only).ctx-sp:not([data-style]) { padding-top:0 !important }`,
        `${acrossWidget('.doc-page :is(p, .doc-li, .doc-outline-only):not([data-style])', ':is(p, .doc-li, .doc-outline-only).ctx-sp:not([data-style])')} { padding-top:0 !important }`,
      )
    }
    // default-level auto collapses to 0 between two list items like the direct/
    // per-style variants; scoped to unstyled items (styled ones resolve their
    // margins per style) and left un-!important so direct spacing still wins
    const unstyledBlock =
      ':is(p, .doc-li, h1, h2, h3, h4, h5, h6, .doc-protected-field, .doc-protected-formula-display, .doc-img-para, .doc-textbox-para, .doc-cell-para):not([data-style])'
    if (normal?.spaceAfterAuto ?? dd?.spaceAfterAuto) {
      liCollapse(':not([data-style])', 'after')
      rules.push(`${CELL_BLOCK}${unstyledBlock}${CELL_LAST} { margin-bottom:0 }`)
    }
    if (normal?.spaceBeforeAuto ?? dd?.spaceBeforeAuto) {
      liCollapse(':not([data-style])', 'before')
      rules.push(`${docFirstBlockSel(unstyledBlock, ':not([data-style])')} { ${SB}:0 }`)
      rules.push(`${CELL_BLOCK}${unstyledBlock}${CELL_FIRST} { ${SB}:0 }`)
    }
    // textbox paragraphs re-evaluate the line-height var per block too;
    // inheriting .doc-page's computed length forced the body's pixel strut
    // onto every textbox line regardless of the box's own runs/snapToGrid
    rules.push(`.doc-page .doc-textbox-para { line-height:${lh ?? cssGridLineBase()} }`)
    // Normal's first-line indent applies to plain body paragraphs (not lists —
    // their geometry runs on --li-left/--li-hang); docDefaults' is the base
    // under it (Google Docs exports carry the document's indent there)
    const firstLineTwips = normal?.indentFirstLineTwips ?? dd?.indentFirstLineTwips ?? 0
    if (firstLineTwips > 0) {
      rules.push(`.doc-page p { text-indent:${(firstLineTwips / 20).toFixed(1)}pt }`)
    }
    // Normal's left/right indents reach unstyled paragraphs only: styled ones
    // inherit through their basedOn chain (resolved into their own rule), and a
    // style not based on Normal does not indent in Word
    {
      const decls: string[] = []
      if (normal?.indentLeftTwips) decls.push(...indentDecls('s', normal.indentLeftTwips))
      if (normal?.indentRightTwips) decls.push(...indentDecls('e', normal.indentRightTwips))
      if (decls.length > 0) {
        rules.push(
          `.doc-page :is(p, h1, h2, h3, h4, h5, h6, .doc-protected-field, .doc-protected-formula-display):not([data-style]) { ${decls.join(';')} }`,
        )
      }
    }
    // Normal's w:pBdr / w:shd (docDefaults pPrDefault included) reach unstyled paragraphs the same way
    if (normal) {
      const sb = styleBorderDecls(normal)
      const sels = [
        'p',
        'h1',
        'h2',
        'h3',
        'h4',
        'h5',
        'h6',
        '.doc-protected-field',
        '.doc-protected-formula-display',
      ]
        .map((s) => `.doc-page ${s}:not([data-style])`)
        .join(', ')
      if (sb.decls.length > 0) rules.push(`${sels} { ${sb.decls.join(';')} }`)
      darkTwin(sels, sb.darkDecls)
      const cell = cellPadResetDecls(normal, parsed.docDefaults?.borderSides)
      if (cell.length > 0) {
        rules.push(
          `.doc-page :is(td, th) :is(p, h1, h2, h3, h4, h5, h6):not([data-style]) { ${cell.join(';')} }`,
        )
      }
    }
  }
  // table styles: tables carrying data-tbl-style are colored by style (explicit cell shading
  // is inline style and naturally overrides these rules; parse gives exact display after save)
  // paragraphs that take a line rule other than the document's own from a style
  // or a table style: a document-level exact rule must not reach their runs
  const ownLineScopes: string[] = []
  /** ':not(...)' naming the paragraph styles other than the default that declare a value */
  const stylesDeclaring = (own: (d: StyleDisplay) => boolean): string => {
    const ids: string[] = []
    for (const info of parsed.styles.values())
      if (info.type === 'paragraph' && !info.isDefault && info.display && own(info.display))
        ids.push(`[data-style="${CSS.escape(info.styleId)}"]`)
    // :where keeps the rule's weight what it is in a document with no such style
    return ids.length > 0 ? `:where(:not(${ids.join(', ')}))` : ''
  }
  for (const info of parsed.styles.values()) {
    const t = info.tableDisplay
    if (info.type !== 'table' || !t) continue
    if (live?.tableStyles && !live.tableStyles.has(info.styleId)) continue
    const sel = `.doc-page table[data-tbl-style="${CSS.escape(info.styleId)}"]`
    const tableDark = fillInk(t.fill) === 'light'
    if (t.fill) {
      rules.push(`${sel} td, ${sel} th { background:#${t.fill} }`)
      darkTwin(`${sel} td, ${sel} th`, [`background:${darkPageColor(t.fill)}`])
      autoInk(`${sel} td, ${sel} th`, t.fill, false)
    }
    // whole-table rPr beats the document baseline inside the table (Word's
    // table-style layer sits above docDefaults/Normal for unstyled cell text);
    // under overrideTableStyleFontSizeAndJustification Normal's own size wins
    {
      const decls: string[] = []
      const normalSizeWins =
        parsed.overrideTableStyleFontSizeAndJustification === true &&
        normal?.sizeHalfPoints !== undefined
      if (t.wholeTable?.sizeHalfPoints && !normalSizeWins) {
        const pt = `${t.wholeTable.sizeHalfPoints / 2}pt`
        decls.push(`font-size:${pt}`, `--doc-base-fs:${pt}`)
      }
      if (t.wholeTable?.italic) decls.push('font-style:italic')
      if (t.wholeTable?.kernHalfPoints !== undefined) {
        // the table style carries no face of its own: cell text is in the document's
        const on = kernsIn(
          t.wholeTable.kernHalfPoints,
          t.wholeTable.sizeHalfPoints ?? docSizeHalf,
          docFace,
          docOtf,
          t.wholeTable.bold ?? normal?.bold,
          t.wholeTable.italic ?? normal?.italic,
        )
        decls.push(`font-kerning:${on ? 'normal' : 'none'}`)
      }
      if (decls.length > 0) rules.push(`${sel} td, ${sel} th { ${decls.join(';')} }`)
    }
    // w:tblLook opts a table out of its style's bands / header row (data-tbl-* set
    // from tblLook); band1 = first data row after the header, or row 1 without one
    const banded = `${sel}:not([data-tbl-nohband])`
    const bandRules = (fill: string, withHeader: string, noHeader: string) => {
      const bandSel = [
        `${banded}:not([data-tbl-nofirstrow]) ${withHeader} td`,
        `${banded}[data-tbl-nofirstrow] ${noHeader} td`,
      ].join(', ')
      rules.push(`${bandSel} { background:#${fill} }`)
      darkTwin(bandSel, [`background:${darkPageColor(fill)}`])
      autoInk(bandSel, fill, tableDark)
    }
    if (t.band1Fill) bandRules(t.band1Fill, 'tr:nth-child(even)', 'tr:nth-child(odd)')
    if (t.band2Fill) {
      bandRules(t.band2Fill, 'tr:nth-child(odd):not(:first-child)', 'tr:nth-child(even)')
    }
    if (t.firstRow) {
      const decls: string[] = []
      const darkDecls: string[] = []
      if (t.firstRow.fill) {
        decls.push(`background:#${t.firstRow.fill}`)
        darkDecls.push(`background:${darkPageColor(t.firstRow.fill)}`)
      }
      if (t.firstRow.bold) decls.push('font-weight:600')
      if (t.firstRow.italic) decls.push('font-style:italic')
      if (t.firstRow.color) {
        decls.push(`color:#${t.firstRow.color}`)
        darkDecls.push(`color:${darkPageColor(t.firstRow.color)}`)
      }
      if (t.firstRow.sizeHalfPoints) {
        const pt = `${t.firstRow.sizeHalfPoints / 2}pt`
        decls.push(`font-size:${pt}`, `--doc-base-fs:${pt}`)
      }
      if (t.firstRow.fontAscii) decls.push(`font-family:${cssFontFamily(t.firstRow.fontAscii)}`)
      if (t.firstRow.charSpacingTwips !== undefined)
        decls.push(`letter-spacing:${t.firstRow.charSpacingTwips / 20}pt`)
      if (t.firstRow.caps === 'all') decls.push('text-transform:uppercase')
      else if (t.firstRow.caps === 'small') decls.push('font-variant-caps:small-caps')
      // Word extends header-row formatting over the leading w:tblHeader rows;
      // kept as a comma list because the ink helpers split on ','
      // "no row before it that is not a header": every row says which it is
      // (data-repeat-header 1 or 0, a gap row data-gap-row). Written as
      // tr:not([data-repeat-header="1"]) ~ tr the left side names nothing, and
      // each block inserted in the page then restyled every cell after it
      const headerTr =
        'tr[data-repeat-header="1"]:not(tr[data-repeat-header="0"] ~ tr):not(tr[data-gap-row] ~ tr)'
      const headed = `${sel}:not([data-tbl-nofirstrow])`
      const firstRowSel = [`${headed} tr:first-child`, `${headed} ${headerTr}`]
        .flatMap((tr) => [`${tr} td`, `${tr} th`])
        .join(', ')
      if (decls.length > 0) rules.push(`${firstRowSel} { ${decls.join(';')} }`)
      darkTwin(firstRowSel, darkDecls)
      if (t.firstRow.fill && !t.firstRow.color) autoInk(firstRowSel, t.firstRow.fill, tableDark)
    }
    {
      // Word precedence: paragraph style > table style pPr > docDefaults — emit only the
      // table-style values Normal doesn't declare itself, and keep each off the cell
      // paragraphs whose own style declares that value
      const ps = t.paraSpacing
      const byScope = new Map<string, string[]>()
      const put = (own: (d: StyleDisplay) => boolean, ...values: string[]) => {
        const scope = stylesDeclaring(own)
        byScope.set(scope, [...(byScope.get(scope) ?? []), ...values])
      }
      const decls: string[] = []
      if (ps?.beforeTwips !== undefined && normal?.spaceBeforeTwips === undefined)
        put(
          (d) => d.spaceBeforeTwips !== undefined || !!d.spaceBeforeAuto,
          `${SB}:${cssGridSpacingPt(ps.beforeTwips / 20)}`,
        )
      if (ps?.afterTwips !== undefined && normal?.spaceAfterTwips === undefined)
        put(
          (d) => d.spaceAfterTwips !== undefined || !!d.spaceAfterAuto,
          `margin-bottom:${cssGridSpacingPt(ps.afterTwips / 20)}`,
        )
      const psLh = cssLineHeight(ps?.lineRule, ps?.lineRawTwips, ps?.lineSpacing)
      const normalLh = cssLineHeight(normal?.lineRule, normal?.lineRawTwips, normal?.lineSpacing)
      if (psLh && !normalLh) {
        decls.push(`line-height:${psLh}`)
        if (ps?.lineRule !== 'exact') ownLineScopes.push(`${sel} :is(td, th) *`)
        // --doc-line-max reads the multiple from this var
        const psMult = cssAutoLineMult(ps?.lineRule, ps?.lineRawTwips, ps?.lineSpacing)
        if (psMult) decls.push(`--doc-line-mult:${psMult}`)
        const psLeadTop = cssLeadTop(ps?.lineRule, ps?.lineRawTwips, ps?.lineSpacing)
        if (psLeadTop) decls.push(`--doc-lead-top:${psLeadTop}`)
        const psCap = cssExactLineCap(ps?.lineRule, ps?.lineRawTwips)
        if (psCap) decls.push(`--doc-lh-cap:${psCap}`)
        if (ps?.lineRule === 'exact' || ps?.lineRule === 'atLeast') {
          const ownLine = stylesDeclaring(
            (d) => !!cssLineHeight(d.lineRule, d.lineRawTwips, d.lineSpacing),
          )
          const stretches = ['td p', 'th p', 'td .doc-li', 'th .doc-li']
            .map((c) => `${sel} ${c}${ownLine} .doc-run-lf`)
            .join(', ')
          rules.push(`${stretches} { line-height:${ps.lineRule === 'exact' ? 'inherit' : psLh} }`)
        }
      }
      if (decls.length > 0)
        put((d) => !!cssLineHeight(d.lineRule, d.lineRawTwips, d.lineSpacing), ...decls)
      if (t.paraJc && t.paraJc !== 'left' && t.paraJc !== 'start' && normal?.align === undefined) {
        const align =
          t.paraJc === 'center'
            ? 'center'
            : t.paraJc === 'right' || t.paraJc === 'end'
              ? 'right'
              : 'justify'
        put((d) => d.align !== undefined, `text-align:${align}`)
      }
      for (const [scope, values] of byScope) {
        const cells = ['td p', 'th p', 'td .doc-li', 'th .doc-li']
        rules.push(`${cells.map((c) => `${sel} ${c}${scope}`).join(', ')} { ${values.join(';')} }`)
      }
    }
  }
  const viaEa = textCtx.latinViaEaSlot
  const baseEa = textCtx.bodyEa ?? undefined
  for (const info of parsed.styles.values()) {
    const d = info.display
    if (!d) continue
    const decls: string[] = []
    const darkDecls: string[] = []
    // a paragraph style whose w:basedOn chain never reaches the default style
    // inherits docDefaults only: Normal's size, spacing and line (the .doc-page
    // base) must not leak into it (a No Spacing letterhead packs its lines in Word)
    const offNormalChain =
      info.type === 'paragraph' && !info.isDefault && !chainReachesDefault(parsed.styles, info)
    const dd = offNormalChain ? parsed.docDefaults : undefined
    if (d.sizeHalfPoints) {
      decls.push(`font-size:${d.sizeHalfPoints / 2}pt`, `--doc-base-fs:${d.sizeHalfPoints / 2}pt`)
    } else if (dd?.sizeHalfPoints) {
      decls.push(`font-size:${dd.sizeHalfPoints / 2}pt`, `--doc-base-fs:${dd.sizeHalfPoints / 2}pt`)
    } else if (info.headingLevel) {
      // a defined heading style without w:sz is body-sized, not the built-in 16pt
      decls.push('font-size:inherit')
    }
    if (d.color === 'auto') decls.push('color:var(--docs-paper-ink)')
    else if (d.color) {
      decls.push(`color:#${d.color}`)
      darkDecls.push(`color:${darkPageColor(d.color)}`)
    }
    // explicit off (w:val="0") must out-rule an inherited on from .doc-page defaults
    if (d.bold) decls.push('font-weight:600')
    else if (d.bold === false) decls.push('font-weight:400')
    if (d.italic) decls.push('font-style:italic')
    else if (d.italic === false) decls.push('font-style:normal')
    if (d.underline || d.strike) {
      decls.push(
        `text-decoration:${[d.underline && 'underline', d.strike && 'line-through'].filter(Boolean).join(' ')}`,
      )
      // one declaration styles every line of the rule: a struck style keeps plain lines
      if (d.underline && !d.strike)
        decls.push(...underlineDecls(d.underlineStyle, d.underlineColor))
    }
    // a Latin-only style (font === fontAscii) keeps the inherited East Asian
    // slot; a style without fonts inherits its paragraph's faces as before
    const styleSlot = wordSlotFaces(
      d.fontAscii,
      d.eastAsiaFont ?? (d.font !== d.fontAscii ? d.font : baseEa),
      viaEa && !!(d.font || d.fontAscii),
    )
    // off the Normal chain the Latin face is the docDefaults one, not Normal's
    const normalAscii = dd?.asciiFont ? defaultParaDisplay(parsed)?.fontAscii : undefined
    const ddLatin =
      !d.font && !d.fontAscii && normalAscii && normalAscii !== dd?.asciiFont
        ? dd?.asciiFont
        : undefined
    const styleLatin = styleSlot.ascii ?? ddLatin
    if (d.font) {
      // no ascii slot at all = a genuine eastAsia-only style: its Latin glyphs
      // keep the inherited ascii chain (Word resolves them there, probe 2026-08-23)
      const styleFamily = viaEa
        ? cssFontFamily(styleSlot.eastAsia ?? d.font)
        : d.fontAscii && d.fontAscii !== d.font
          ? cssDualFontFamily(d.fontAscii, d.font)
          : d.fontAscii
            ? cssFontFamily(d.font)
            : cssEaOnlyFontFamily(d.font)
      decls.push(`font-family:${styleFamily}`, ...fontBoxCss(styleFamily))
      if (!d.eaSlotEmpty && (d.eastAsiaFont || d.font !== d.fontAscii))
        decls.push(
          `--doc-east-asian-font:${cssFontFamily(styleSlot.eastAsia ?? d.eastAsiaFont ?? d.font)}`,
        )
      // the strut alias tail must follow the style's own chain, not the doc base
      decls.push(`--doc-grid-strut-tail:${styleFamily}`)
      if (d.fontAscii)
        decls.push(
          `--doc-latin-chain:${docLatinChainCss(styleLatin ?? d.fontAscii)}`,
          ...docLatinBoxCss(styleLatin ?? d.fontAscii),
        )
      // style-declared EA face re-anchors the CJK line factor for its paragraphs
      // (runs without their own fonts resolve --doc-line-factor-cjk through this);
      // an empty-theme-slot backfill is not a document choice and stays silent
      if (!d.eaSlotEmpty && styleDeclaresEaFace(d)) {
        decls.push(
          `--doc-line-factor-cjk:${cjkDeclaredLineFactor(d.font) ?? lineHeightFactor(d.font)}`,
        )
        if (isKoreanLayoutFace(d.font)) decls.push(`--doc-line-factor-kr:${krLineFactor(d.font)}`)
      } else if (d.eaSlotEmpty && takesHangulFallbackHeight(d.font)) {
        // hangul the themeFontLang face cannot draw takes Word's fallback face height
        decls.push(`--doc-line-factor-kr:${krLineFactor(d.font)}`)
      }
    } else if (styleLatin) {
      decls.push(
        `font-family:${cssFontFamily(styleLatin)}`,
        ...fontBoxCss(cssFontFamily(styleLatin)),
      )
      decls.push(`--doc-grid-strut-tail:${cssFontFamily(styleLatin)}`)
      decls.push(`--doc-latin-chain:${docLatinChainCss(styleLatin)}`, ...docLatinBoxCss(styleLatin))
    }
    // Latin lines of a paragraph style follow the style's own face, not the
    // body font (Cambria headings under a Calibri body: 1.172 vs 1.22)
    // (empty paragraphs and marks: the ascii face, also under an East Asian
    // docDefaults language — Word probe 2026-11-02)
    const lineLatin = d.fontAscii ?? ddLatin
    if (lineLatin && info.type === 'paragraph') {
      decls.push(`--doc-line-factor-latin:${latinLineFactor(lineLatin)}`)
      decls.push(`--doc-line-factor-latin-scaled:${scaledLatinLineFactor(lineLatin)}`)
    }
    if (d.charSpacingTwips !== undefined) decls.push(`letter-spacing:${d.charSpacingTwips / 20}pt`)
    // the inherited threshold is re-tested against the style's own size
    const kernHalf = d.kernHalfPoints ?? docKernHalf
    if (kernHalf !== undefined) {
      // a style's own face or w14 typography can take kerning on or off against the document's
      const on =
        kernsIn(
          kernHalf,
          d.sizeHalfPoints ?? docSizeHalf,
          d.fontAscii ?? docFace,
          d.otf ? { ...docOtf, ...d.otf } : docOtf,
          d.bold ?? normal?.bold,
          d.italic ?? normal?.italic,
        ) === true
      if (d.kernHalfPoints !== undefined || d.sizeHalfPoints || on !== docKerns)
        decls.push(`font-kerning:${on ? 'normal' : 'none'}`)
    }
    if (d.caps === 'all') decls.push('text-transform:uppercase')
    else if (d.caps === 'small') decls.push('font-variant-caps:small-caps')
    else if (d.caps === 'none') decls.push('text-transform:none', 'font-variant-caps:normal')
    if (d.textOutline) decls.push(textOutlineDecl(d.textOutline))
    if (d.textFill) {
      const fill = styleTextFillDecls(d.textFill, {
        outlined: !!d.textOutline,
        character: info.type === 'character',
      })
      decls.push(...fill.decls)
      darkDecls.push(...fill.darkDecls)
      // a run with a colour of its own (it carries the colour's dark-page twin) is filled with it
      if (fill.decls.length > 0)
        rules.push(
          `.doc-page [data-style="${CSS.escape(info.styleId)}"] [style*="--dk-c:"] { -webkit-text-fill-color:currentColor }`,
        )
    }
    // a paragraph style's rPr shading colours its runs, not the block; only
    // character styles map onto one span
    if (info.type === 'character' && d.shading) {
      decls.push(`background-color:#${d.shading}`)
      darkDecls.push(`background:${darkPageColor(d.shading)}`)
      if (!d.color && fillInk(d.shading) === 'light') {
        decls.push(AUTO_INK.light.paper)
        darkDecls.push(AUTO_INK.light.dark)
      }
    }
    const ownLh = cssLineHeight(d.lineRule, d.lineRawTwips, d.lineSpacing)
    const ddLh = offNormalChain
      ? cssLineHeight(dd?.lineRule, dd?.lineRawTwips, dd?.lineSpacing)
      : null
    const styleLh = ownLh ?? (offNormalChain ? (ddLh ?? cssGridLineBase()) : undefined)
    if (styleLh) decls.push(`line-height:${styleLh}`)
    // the glyph shift and the snapping multiple follow the rule the line-height
    // came from, so an off-Normal style laid out single/docDefaults does not
    // inherit Normal's multiple or atLeast lead from .doc-page
    const lineSrc = ownLh
      ? d
      : offNormalChain
        ? ddLh
          ? dd
          : { lineRule: undefined, lineRawTwips: undefined, lineSpacing: 1 }
        : undefined
    const styleLeadTop = lineSrc
      ? cssLeadTop(lineSrc.lineRule, lineSrc.lineRawTwips, lineSrc.lineSpacing)
      : null
    if (styleLeadTop) decls.push(`--doc-lead-top:${styleLeadTop}`)
    if (styleLh && lineSrc?.lineRule !== 'exact')
      ownLineScopes.push(`[data-style="${CSS.escape(info.styleId)}"]`)
    const styleCap = lineSrc ? cssExactLineCap(lineSrc.lineRule, lineSrc.lineRawTwips) : null
    if (styleCap) decls.push(`--doc-lh-cap:${styleCap}`)
    // grid span snapping scales by the style's multiple (an explicit single
    // still overrides an inherited document multiple); the extra rule keeps
    // tallest-run snapping when the document default line is exact/atLeast
    const styleMult = lineSrc
      ? cssAutoLineMult(lineSrc.lineRule, lineSrc.lineRawTwips, lineSrc.lineSpacing)
      : undefined
    if (styleMult) {
      decls.push(`--doc-line-mult:${styleMult}`)
      if (typedGrid) {
        rules.push(
          `.doc-page [data-style="${CSS.escape(info.styleId)}"]:not(.doc-lh-fixed) span { ${gridSpanSnap} }`,
        )
      }
    }
    // fixed-height style lines opt out of grid span snapping like doc-lh-fixed
    // (:not() bumps specificity above the grid span rule); --doc-line-fixed
    // marks them for measureBlocks, which must not divide an inherited document
    // auto multiple out of their full-height line box (breakOnlyLineH)
    // (atLeast includes the line="0" natural-height form, like extensions.ts)
    if (d.lineRule === 'exact' && d.lineRawTwips) {
      // An exact rule is a hard cap: no run or inline picture may grow the
      // line, the same as styles.css .doc-lh-exact (genoffice#2798). A direct
      // auto rule (inline --doc-line-mult) lets its runs grow the line again
      decls.push('--doc-line-fixed:1')
      const exactPara = `.doc-page [data-style="${CSS.escape(info.styleId)}"]:not(.doc-lh-fixed):not([style*="--doc-line-mult"])`
      rules.push(
        `.doc-page [data-style="${CSS.escape(info.styleId)}"]:not(.doc-lh-fixed) span { line-height:inherit }`,
        `${exactPara} ${EXACT_RUN} { line-height:0 }`,
        `${exactPara} ${FLAT_SHIFT}`,
        `${exactPara}:not(.doc-p-pic) ${EXACT_PIC} { margin-top:calc(-1 * var(--doc-pic-h)) }`,
        `${exactPara}:not(.doc-p-pic) ${EXACT_PIC} > img { clip-path:inset(max(0px, calc(100% - 0.8 * var(--doc-lh-cap, 9999px))) 0 0 0) }`,
      )
    } else if (d.lineRule === 'atLeast') {
      // A minimum rule is not a cap: let each run keep its natural font-relative
      // box (the same policy .doc-lh-fixed span uses for a direct atLeast rule)
      // so a large run still grows the line. Inheriting the paragraph's absolute
      // line-height here made a style-level 14pt minimum render shorter than the
      // identical rule declared directly (genoffice#2806).
      decls.push('--doc-line-fixed:1')
      if (!d.lineRawTwips) {
        // line="0" atLeast is the natural-height form: its spans must still be
        // pinned to the paragraph box so they do not re-snap to the grid.
        rules.push(
          `.doc-page [data-style="${CSS.escape(info.styleId)}"]:not(.doc-lh-fixed) span { line-height:inherit }`,
        )
      } else {
        rules.push(
          `.doc-page [data-style="${CSS.escape(info.styleId)}"]:not(.doc-lh-fixed) span { line-height:min(calc(var(--doc-line-factor, 1.2) * 1em), var(--doc-lh-cap, 9999px)) }`,
          `.doc-page [data-style="${CSS.escape(info.styleId)}"]:not(.doc-lh-fixed):not([style*="--doc-line-mult"]) ${FLAT_SHIFT}`,
        )
      }
    }
    // CJK stretches (.doc-run-lf) re-resolve the style's line rule with their
    // own factor; the style rule beats the document-level .doc-run-lf rule
    if (styleLh) {
      rules.push(
        `.doc-page [data-style="${CSS.escape(info.styleId)}"]:not(.doc-lh-fixed) .doc-run-lf { line-height:${
          d.lineRule === 'exact' ? 'inherit' : styleLh
        } }`,
      )
    }
    const beforeAuto = d.spaceBeforeAuto ?? dd?.spaceBeforeAuto
    const beforeTwips =
      d.spaceBeforeTwips ?? (offNormalChain ? (dd?.spaceBeforeTwips ?? 0) : undefined)
    if (beforeAuto) decls.push(`${SB}:${cssGridSpacingPt(autoPt)}`)
    else if (beforeTwips !== undefined) decls.push(`${SB}:${cssGridSpacingPt(beforeTwips / 20)}`)
    // what a paragraph of this style falls back to when it turns auto spacing off
    const literalDecls: string[] = []
    if (beforeTwips !== undefined)
      literalDecls.push(`${STYLE_SPACE_VAR.before}:${cssGridSpacingPt(beforeTwips / 20)}`)
    const afterAuto = d.spaceAfterAuto ?? dd?.spaceAfterAuto
    const afterTwips =
      d.spaceAfterTwips ?? (offNormalChain ? (dd?.spaceAfterTwips ?? 0) : undefined)
    if (afterAuto) decls.push(`margin-bottom:${cssGridSpacingPt(autoPt)}`)
    else if (afterTwips !== undefined)
      decls.push(`margin-bottom:${cssGridSpacingPt(afterTwips / 20)}`)
    if (afterTwips !== undefined)
      literalDecls.push(`${STYLE_SPACE_VAR.after}:${cssGridSpacingPt(afterTwips / 20)}`)
    // inside the flow-root holder a stray line's space after cannot collapse with the next space before
    if (!afterAuto && afterTwips && !d.contextualSpacing) {
      const id = CSS.escape(info.styleId)
      const stray = `[data-style="${id}"].doc-textbox-stray`
      const holder = `.doc-page > .doc-protected-floating-stray[data-line-style="${id}"]:has(> ${stray})`
      rules.push(
        `${holder} { margin-bottom:${cssGridSpacingPt(afterTwips / 20)} }`,
        `${holder} > ${stray} { margin-bottom:0 }`,
      )
    }
    // style-level auto spacing collapses to 0 between two list items (Word),
    // mirroring the .sp-auto-* rules for direct autospacing (styles.css);
    // un-!important so a direct explicit margin (inline, auto turned off) wins —
    // specificity already beats the style's own margin declaration
    if (d.spaceAfterAuto || d.spaceBeforeAuto) {
      const sa = `[data-style="${CSS.escape(info.styleId)}"]`
      if (d.spaceAfterAuto) {
        liCollapse(sa, 'after')
        rules.push(`${CELL_BLOCK}${sa}${CELL_LAST} { margin-bottom:0 }`)
      }
      if (d.spaceBeforeAuto) {
        liCollapse(sa, 'before')
        rules.push(`${docFirstBlockSel(sa)} { ${SB}:0 }`)
        rules.push(`${CELL_BLOCK}${sa}${CELL_FIRST} { ${SB}:0 }`)
      }
    }
    // explicit 0 emits too: a child style's w:ind 0 cancels its parent's indent
    if (d.indentRightTwips != null) decls.push(...indentDecls('e', d.indentRightTwips))
    // first-line indent must not hit list items (hanging is expressed by the
    // marker box; a style text-indent double-shifts the first line and leaks
    // into the ::before marker) — w:hanging feeds the fallback chain instead
    if (d.indentFirstLineTwips != null) {
      const s = `[data-style="${CSS.escape(info.styleId)}"]`
      rules.push(
        `.doc-page ${s}:not(${LIST_LINES}) { text-indent:${(d.indentFirstLineTwips / 20).toFixed(1)}pt }`,
      )
      if (d.indentFirstLineTwips < 0) {
        rules.push(
          `.doc-page :is(${LIST_LINES})${s} { --style-li-hang:${(-d.indentFirstLineTwips / 20).toFixed(1)}pt }`,
        )
      }
    }
    if (d.align) decls.push(textAlignDecl(d.align))
    if (
      parsed.autoHyphenation &&
      info.type === 'paragraph' &&
      d.suppressAutoHyphens !== undefined
    ) {
      const h = d.suppressAutoHyphens ? 'manual' : 'auto'
      decls.push(`hyphens:${h}`, `-webkit-hyphens:${h}`, d.suppressAutoHyphens ? SHY_OFF : SHY_ON)
    }
    if (legacyRightIndent && info.type === 'paragraph' && d.adjustRightInd !== undefined)
      decls.push(`--doc-rind:${d.adjustRightInd ? RIND_ON : '0pt'}`)
    {
      const sb = styleBorderDecls(d)
      decls.push(...sb.decls)
      darkDecls.push(...sb.darkDecls)
    }
    // the static sheet guesses italic for h4-h6 (Word's built-in defaults);
    // a real style definition without w:i means upright
    if (info.headingLevel && info.headingLevel >= 4 && !d.italic) decls.push('font-style:normal')
    if (decls.length > 0) {
      rules.push(`.doc-page [data-style="${CSS.escape(info.styleId)}"] { ${decls.join(';')} }`)
    }
    if (literalDecls.length > 0) {
      rules.push(
        `.doc-page [data-style="${CSS.escape(info.styleId)}"] { ${literalDecls.join(';')} }`,
      )
    }
    {
      const cell = cellPadResetDecls(d, parsed.docDefaults?.borderSides)
      if (cell.length > 0) {
        rules.push(
          `.doc-page :is(td, th) [data-style="${CSS.escape(info.styleId)}"] { ${cell.join(';')} }`,
        )
      }
    }
    darkTwin(`.doc-page [data-style="${CSS.escape(info.styleId)}"]`, darkDecls)
    // Word merges indents per property (direct ind > numbering level ind > style ind), never
    // adds them: list items run on --li-left geometry, so the style indent must not also apply
    // as a margin — it only feeds the --li-left fallback chain (styles.css)
    if (d.indentLeftTwips != null) {
      const s = `[data-style="${CSS.escape(info.styleId)}"]`
      const pt = (d.indentLeftTwips / 20).toFixed(1)
      rules.push(
        `.doc-page ${s}:not(${LIST_LINES}) { ${indentDecls('s', d.indentLeftTwips).join(';')} }`,
      )
      rules.push(`.doc-page :is(${LIST_LINES})${s} { --style-li-left:${pt}pt }`)
      // the toc level ladder (styles.css em padding) only stands in for a style without its own indent
      if (tocLevelOf(info.styleId, parsed.styles) !== null)
        rules.push(`.doc-page ${s} .doc-toc-line > .doc-toc-body { --doc-toc-indent:0px }`)
    }
    // w:contextualSpacing: consecutive same-style paragraphs swallow the spacing
    // between them (ListParagraph/ListBullet carry this — Word lists are tight)
    if (d.contextualSpacing) {
      const s = `[data-style="${CSS.escape(info.styleId)}"]`
      // !important so blockAttrs' inline margins (direct w:spacing) can't win:
      // Word swallows adjacent same-style spacing regardless of its source.
      // A direct w:contextualSpacing w:val="0" (.ctx-sp-off) re-enables the
      // paragraph's own spacing (Word honors the direct override).
      rules.push(`.doc-page ${s}:has(+ ${s}):not(.ctx-sp-off) { margin-bottom:0 !important }`)
      rules.push(`.doc-page ${s} + ${s}:not(.ctx-sp-off) { ${SB}:0 !important }`)
      rules.push(
        `.doc-page ${s}:has(${acrossWidget('', s)}):not(.ctx-sp-off) { margin-bottom:0 !important }`,
        `${acrossWidget(`.doc-page ${s}`, `${s}:not(.ctx-sp-off)`)} { ${SB}:0 !important }`,
      )
      rules.push(
        `.doc-page ${s}${beforeTableOpening(s)}:not(.ctx-sp-off) { margin-bottom:0 !important }`,
        `.doc-page ${s}${beforeTableOpening(s, true)}:not(.ctx-sp-off) { margin-bottom:0 !important }`,
      )
      // a paragraph holding only an anchored drawing is still a paragraph of its style
      const held = `${ANCHOR_HOLDER} > .doc-anchor-line${s}:not(.ctx-sp-off)`
      const holder = `${ANCHOR_HOLDER}[data-line-style="${CSS.escape(info.styleId)}"]`
      const either = `:is(${s}, ${holder})`
      for (const next of [(sel: string) => `+ ${sel}`, (sel: string) => acrossWidget('', sel)]) {
        rules.push(
          `.doc-page ${s}:has(${next(holder)}):not(.ctx-sp-off) { margin-bottom:0 !important }`,
          `.doc-page ${ANCHOR_HOLDER}:has(${next(either)}) > .doc-anchor-line${s}:not(.ctx-sp-off) { margin-bottom:0 !important }`,
          `.doc-page ${holder} ${next(`${s}:not(.ctx-sp-off)`)} { ${SB}:0 !important }`,
          `.doc-page ${either} ${next(held)} { ${SB}:0 !important }`,
        )
      }
      rules.push(`${cellClosingBefore(s, `${s}:not(.ctx-sp-off)`)} { margin-bottom:0 !important }`)
      if (info.isDefault) {
        rules.push(`${rowClosing(`${s}:not(.ctx-sp-off)`)} { margin-bottom:0 !important }`)
        rules.push(
          `${rowClosing(':is(p, .doc-li):not([data-style], .ctx-sp-off)')} { margin-bottom:0 !important }`,
        )
      }
    }
  }
  // an exact rule from Normal or docDefaults holds the same pitch as a direct or
  // style-level one (styles.css .doc-lh-exact, genoffice#2798) on every paragraph
  // that inherits it: not a direct rule (doc-lh-fixed, inline --doc-line-mult),
  // not a style or table style with a line rule of its own
  {
    const docLine = cssLineHeight(normal?.lineRule, normal?.lineRawTwips, normal?.lineSpacing)
      ? normal
      : cssLineHeight(dd?.lineRule, dd?.lineRawTwips, dd?.lineSpacing)
        ? dd
        : undefined
    if (docLine?.lineRule === 'exact' && docLine.lineRawTwips) {
      const own = ownLineScopes.length ? `:not(${ownLineScopes.join(', ')})` : ''
      const para = `.doc-page :is(p, h1, h2, h3, h4, h5, h6, .doc-li, .doc-textbox-para):not(.doc-lh-fixed):not([style*="--doc-line-mult"])${own}`
      rules.push(
        `${para} ${EXACT_RUN} { line-height:0 }`,
        `${para}:not(.doc-p-pic) ${EXACT_PIC} { margin-top:calc(-1 * var(--doc-pic-h)) }`,
        `${para}:not(.doc-p-pic) ${EXACT_PIC} > img { clip-path:inset(max(0px, calc(100% - 0.8 * var(--doc-lh-cap, 9999px))) 0 0 0) }`,
      )
    }
  }
  // .doc-cs gate: an rtl run reads the Cs size of its chain (w:szCs, paraCsFormat),
  // so the base w:sz the paragraph rules paint must not reach it. Paragraph-level
  // rules first, character styles after (same specificity, later wins). Weight
  // and style are not painted here: the engine resolves them through every layer
  // (table style included) and marks.ts carries them as doc-cs-(n)b / -(n)i.
  {
    rules.push(
      `.doc-page span.doc-cs { font-size:${paraCsFormat(normal, dd).sizeHalfPoints / 2}pt }`,
    )
    const charRules: string[] = []
    for (const info of parsed.styles.values()) {
      const d = info.display
      if (!d) continue
      const s = `[data-style="${CSS.escape(info.styleId)}"]`
      if (info.type === 'paragraph') {
        rules.push(
          `.doc-page ${s} .doc-cs { font-size:${paraCsFormat(d, dd).sizeHalfPoints / 2}pt }`,
        )
      } else if (info.type === 'character') {
        const own = styleRunFormat(d, true).sizeHalfPoints
        if (own) charRules.push(`.doc-page span${s}.doc-cs { font-size:${own / 2}pt }`)
      }
    }
    rules.push(...charRules)
  }
  // direct pPr w:contextualSpacing (.ctx-sp) without style-level backing: same
  // same-style suppression, keyed to the paragraph that carries it (unstyled
  // pairs are covered by a static rule in styles.css)
  for (const info of parsed.styles.values()) {
    if (info.type !== 'paragraph' || info.display?.contextualSpacing) continue
    const s = `[data-style="${CSS.escape(info.styleId)}"]`
    rules.push(`.doc-page ${s}.ctx-sp:has(+ ${s}) { margin-bottom:0 !important }`)
    rules.push(`.doc-page ${s} + ${s}.ctx-sp { margin-top:0 !important }`)
    rules.push(
      `.doc-page ${s}.ctx-sp:has(${acrossWidget('', s)}) { margin-bottom:0 !important }`,
      `${acrossWidget(`.doc-page ${s}`, `${s}.ctx-sp`)} { margin-top:0 !important }`,
    )
    rules.push(
      `.doc-page ${s}.ctx-sp${beforeTableOpening(s)} { margin-bottom:0 !important }`,
      `.doc-page ${s}.ctx-sp${beforeTableOpening(s, true)} { margin-bottom:0 !important }`,
    )
    rules.push(`${cellClosingBefore(s, `${s}.ctx-sp`)} { margin-bottom:0 !important }`)
    if (info.isDefault) rules.push(`${rowClosing(`${s}.ctx-sp`)} { margin-bottom:0 !important }`)
  }
  // a defined Hyperlink character style paints its links (colour, underline or
  // none); the .doc-link default only stands in when the document has none.
  // Word's print layout hides that style's colour and underline on TOC field
  // entries (TOC \h wraps them in w:hyperlink with the style): the entry keeps
  // the TOC paragraph's ink while the style's face/size still apply.
  const tocScopes = [
    '.doc-toc-line',
    ...[...parsed.styles.values()]
      .filter((s) => s.type === 'paragraph' && tocLevelOf(s.styleId, parsed.styles) !== null)
      .map((s) => `[data-style="${CSS.escape(s.styleId)}"]`),
  ].join(',')
  for (const info of parsed.styles.values()) {
    if (info.type !== 'character' || !isHyperlinkStyle(info)) continue
    const h = `[data-style="${CSS.escape(info.styleId)}"]`
    rules.push(`.doc-page .doc-link:has(${h}) { color:inherit;text-decoration:none }`)
    rules.push(`.doc-page :is(${tocScopes}) ${h} { color:inherit;text-decoration:none }`)
    darkRules.push(`.page-dark .doc-page :is(${tocScopes}) ${h} { color:inherit }`)
  }
  // a raised or lowered run never lifts its line in Word (an endnote reference
  // on an 18pt grid kept 18pt lines that grew to 21pt here). Both style
  // serialisations (the DOM rewrites `a:b` as `a: b`) and the run's inner
  // spans, whose own line-height rules would otherwise re-grow the line; last
  // so it wins every specificity tie with the grid span rules
  {
    const blocks =
      '.doc-page :is(p, h1, h2, h3, h4, h5, h6, .doc-li, .doc-textbox-para, .doc-textbox-stray, .doc-cell-para, .page-hf-cell-para, .doc-field-text)'
    const raised =
      ':is(sup.doc-note-ref, span[style*="vertical-align:super"], span[style*="vertical-align: super"], span[style*="vertical-align:sub"], span[style*="vertical-align: sub"])'
    // !important: the line-factor ranges inside the run carry the paragraph's
    // own line rule inline
    rules.push(
      `${blocks} ${raised}, ${blocks} ${raised} :is(span, .doc-run-lf) { line-height:0 !important }`,
    )
  }
  // after every [data-style] family rule so the strut face wins the cascade;
  // the tail keeps each context's own inherited chain rendering the glyphs.
  // A paragraph whose runs declare their own East Asian face carries that
  // face's strut in --doc-strut-face (para-line-box); without either face
  // registered the unknown family is skipped and the tail lays out as before.
  const head = `var(--doc-strut-face,'${GRID_STRUT_FAMILY}')`
  rules.push(
    // !important: a declared-face CJK paragraph carries its chain inline (blockAttrs)
    `.doc-page :is(${eaStrut ? '.doc-grid-strut,.doc-ea-strut' : '.doc-grid-strut'}) { font-family:${head},var(--doc-grid-strut-tail,serif) !important }`,
  )
  // declared-run and CJK-stretch spans keep their own primary face, whose box
  // sits offset from the strut's; Chromium unions the offset boxes and the
  // line outgrows its line-height (MS Mincho runs in a Noto JP doc: +2.3pt).
  // Leading them with the strut face too makes the line box the tallest
  // line-height, as in Word. !important beats the inline chains.
  // .doc-ea-strut spans too: their primary is the loaded range alias
  // while the strut measured the chain before it loaded, and the offset
  // boxes union to +3px per grid line (prod corpus 20261021 sample 004: 23
  // instead of 25 lines per page, +8 pages)
  const eaSpanBlocks = eaStrut ? ':is(.doc-grid-strut,.doc-ea-strut)' : '.doc-grid-strut'
  rules.push(
    `.doc-page ${eaSpanBlocks} span[style*='--doc-run-ff'] { font-family:${head},var(--doc-run-ff) !important }`,
    `.doc-page ${eaSpanBlocks} .doc-east-asian-font { font-family:${head},var(--doc-east-asian-font,var(--doc-grid-strut-tail,serif)) !important }`,
    // balanced-space spans too: their one-glyph face (0.8/0.2) is the primary
    // font of the span, and an inline box whose ascent-descent skew differs
    // from the strut's unions the line past its line-height (Gulim 12pt body
    // under a Malgun strut: 17.1pt for Word's 15.6). The strut face has no
    // U+0020, so the space glyph still comes from the balanced face.
    `.doc-page ${eaSpanBlocks} .doc-balanced-space { font-family:${head},${BALANCED_SPACE_CSS} !important }`,
  )
  // Word sizes a line by the faces on it: beside CJK text a declared run lays its
  // own face's box, not the paragraph's tallest (a 14pt Symbol bracket in a SimSun
  // line is 17.2pt, not 14 x 1.3). :where keeps it under the whitespace-run,
  // exact-line and mixed-script rules, which take the run's box away
  if (eaStrut && !typedGrid)
    rules.push(
      `.doc-page :where(.doc-ea-strut:not(.doc-lh-fixed)) span[style*='--doc-run-lh']:where(:not([style*='vertical-align:su'], [style*='vertical-align: su'])) { line-height:calc(var(--doc-run-lh) * 1em * var(--doc-line-mult,1)) }`,
    )
  if (darkRules.length > 0) rules.push(`@media screen {\n${darkRules.join('\n')}\n}`)
  return rules.join('\n')
}

/** the style's w:basedOn chain ends at the default paragraph style (it inherits Normal) */
function chainReachesDefault(styles: Map<string, StyleInfo>, info: StyleInfo): boolean {
  const seen = new Set<string>()
  let cur: StyleInfo | undefined = info
  while (cur && !seen.has(cur.styleId)) {
    if (cur.isDefault) return true
    seen.add(cur.styleId)
    cur = cur.basedOn ? styles.get(cur.basedOn) : undefined
  }
  return false
}
