// Field-code display (PAGE, TOC, REF, ...) and TOC entry numbering.
import { fieldInstructionOfXml, fieldSwitchArg, parseFieldInstruction } from './field-switches'
import { inlineEqFieldResults } from './eq-field'
import { computeListMarkers, type ListItemRef } from './list-markers'
import { decodeEntities, plainText } from './parse-xml-text'
import type { Block, FieldDisplay, NumberingDef, StyleInfo, TabStop } from './types'
import {
  resolveCtxOf,
  resolveParagraphPropsXml,
  resolveRunProps,
  type EffectivePPr,
  type EffectiveRPr,
  type ResolveCtx,
} from './resolve-props'
import { nameOf, xmlParser, type XNode } from './xml-utils'

/** resolver over nothing: callers without a document (tests, tools) */
let bareCtx: ResolveCtx | undefined
function resolverOrBare(resolver: ResolveCtx | undefined): ResolveCtx {
  return resolver ?? (bareCtx ??= resolveCtxOf({ styles: new Map(), numbering: new Map() }))
}

/** parse a <w:rPr> XML slice to a node (undefined when absent or malformed) */
export function rPrNodeOf(xml: string): XNode | undefined {
  const m = /<w:rPr(?:\s[^>]*)?>[\s\S]*?<\/w:rPr>/.exec(xml)
  if (!m) return undefined
  try {
    return (xmlParser.parse(m[0]) as XNode[]).find((n) => nameOf(n) === 'w:rPr')
  } catch {
    return undefined
  }
}

/**
 * Display-only rendering hint for protected field paragraphs. The visible
 * field *result* (w:t runs; instruction text lives in w:instrText and is
 * excluded) is shown instead of a generic chip. Original XML still saves
 * byte-identical.
 */
/** TOC entry level: styleId "TOC1" (Word) / "TOC 1" (Pages), or the style's
 *  name "toc 1" when the styleId is opaque (html2docx exports numeric ids) */
export function tocLevelOf(styleId: string, styles?: Map<string, StyleInfo>): number | null {
  const m =
    /^TOC ?([1-9])$/i.exec(styleId) ?? /^toc ?([1-9])$/i.exec(styles?.get(styleId)?.name ?? '')
  if (m) return parseInt(m[1], 10)
  const name = styles?.get(styleId)?.name ?? ''
  // table-of-figures entries (TOC \c field results) and a table of authorities'
  // heading (TOA field results) are level-1 toc lines
  if (
    /^(TableofFigures|TOAHeading)$/i.test(styleId) ||
    /^(table of figures|toa heading)$/i.test(name)
  )
    return 1
  // its entries sit one level in, under the heading
  if (/^TableofAuthorities$/i.test(styleId) || /^table of authorities$/i.test(name)) return 2
  return null
}

/** index entry level: styleId "Index1" (Word) / "Index 1", or the style's name "index 1" */
export function indexLevelOf(styleId: string, styles?: Map<string, StyleInfo>): number | null {
  const m =
    /^Index ?([1-9])$/i.exec(styleId) ?? /^index ([1-9])$/i.exec(styles?.get(styleId)?.name ?? '')
  return m ? parseInt(m[1], 10) : null
}

const RUN_TAB = /<w:tab\s*[/]>|<w:tab>\s*<[/]w:tab>/

/**
 * An entry of an index whose page number sits behind a tab (INDEX \e with a
 * tab): a table line like a TOC entry. Entries with the page after a comma,
 * run-in lines and letter headings have no tab and stay ordinary text.
 */
export function isIndexTabEntry(xml: string, styles?: Map<string, StyleInfo>): boolean {
  const styleId = tagAttr(xml, 'w:pStyle', 'w:val') ?? ''
  return indexLevelOf(styleId, styles) !== null && RUN_TAB.test(xml)
}

/**
 * Follows the document's top-level elements in order: the returned function
 * says whether the element it is given lies in the result of an INDEX field.
 */
export function indexFieldTracker(): (xml: string) => boolean {
  let open = false
  let depth = 0
  return (xml) => {
    if (!open) {
      if (!/<w:instrText[^>]*>\s*INDEX[\s\\<]/.test(xml)) return false
      open = true
      depth = 0
    }
    depth += (xml.match(/w:fldCharType="begin"/g) ?? []).length
    depth -= (xml.match(/w:fldCharType="end"/g) ?? []).length
    if (depth <= 0) open = false
    return true
  }
}

const TAB_LEADERS = ['none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'] as const

/** style (or inherited) stops minus the ones the paragraph's own w:tabs clear */
function styleStopsOf(pPr: string, style?: StyleInfo, inheritedStops: TabStop[] = []): TabStop[] {
  const tabsXml = /<w:tabs>[\s\S]*?<\/w:tabs>/.exec(pPr)?.[0]
  const cleared = new Set<number>()
  if (tabsXml)
    for (const m of tabsXml.matchAll(/<w:tab\s[^>]*\/>/g)) {
      if (!/\sw:val=(?:"clear"|'clear')/.test(m[0])) continue
      const pos = Number(/\sw:pos=(?:"([^"]+)"|'([^']+)')/.exec(m[0])?.slice(1, 3).find(Boolean))
      if (Number.isFinite(pos)) cleared.add(pos)
    }
  return (style?.display?.tabStops ?? inheritedStops).filter((t) => !cleared.has(t.pos))
}

/** the page number's right tab stop: the last direct right stop (a stop without
 *  w:leader is a bare tab), else the style's (or inherited) unless cleared */
function tocRightTabOf(
  pPr: string,
  style?: StyleInfo,
  inheritedStops: TabStop[] = [],
): { leader: TabStop['leader']; pos?: number } | undefined {
  const tabsXml = /<w:tabs>[\s\S]*?<\/w:tabs>/.exec(pPr)?.[0]
  if (tabsXml) {
    const rights = Array.from(tabsXml.matchAll(/<w:tab\s[^>]*\/>/g), (m) => m[0]).filter((t) =>
      /\sw:val=(?:"right"|'right')/.test(t),
    )
    const last = rights[rights.length - 1]
    if (last) {
      const v = /\sw:leader=(?:"([^"]+)"|'([^']+)')/.exec(last)?.slice(1, 3).find(Boolean) ?? 'none'
      const pos = Number(/\sw:pos=(?:"([^"]+)"|'([^']+)')/.exec(last)?.slice(1, 3).find(Boolean))
      return {
        leader: (TAB_LEADERS as readonly string[]).includes(v) ? (v as TabStop['leader']) : 'none',
        ...(Number.isFinite(pos) && pos > 0 ? { pos } : {}),
      }
    }
  }
  const stop = styleStopsOf(pPr, style, inheritedStops)
    .filter((t) => t.val === 'right')
    .pop()
  if (stop)
    return {
      leader: stop.leader ?? 'none',
      ...(stop.pos > 0 && !stop.rel ? { pos: stop.pos } : {}),
    }
  // a cleared right stop leaves the tab on Word's default stops: no leader
  const cleared = (style?.display?.tabStops ?? inheritedStops).some((t) => t.val === 'right')
  return cleared ? { leader: 'none' } : undefined
}

/** position (twips, from the column edge) of the first left tab stop the outline number's
 *  tab jumps to: direct w:tabs, else the style's. Word starts the title there */
function tocNumTabOf(
  pPr: string,
  style?: StyleInfo,
  inheritedStops: TabStop[] = [],
): number | undefined {
  const tabsXml = /<w:tabs>[\s\S]*?<\/w:tabs>/.exec(pPr)?.[0]
  if (tabsXml) {
    for (const m of tabsXml.matchAll(/<w:tab\s[^>]*\/>/g)) {
      if (!/\sw:val=(?:"left"|'left')/.test(m[0])) continue
      const pos = Number(/\sw:pos=(?:"([^"]+)"|'([^']+)')/.exec(m[0])?.slice(1, 3).find(Boolean))
      if (Number.isFinite(pos) && pos > 0) return pos
    }
  }
  const stop = styleStopsOf(pPr, style, inheritedStops).find((t) => t.val === 'left' && t.pos > 0)
  return stop?.pos
}

const CJK_INK_RE = /[\u2E80-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF\uFF00-\uFFEF]/

/** a face the run's own w:rFonts declares for the slot */
function directFont(r: EffectiveRPr, slot: 'ascii' | 'eastAsia'): string | undefined {
  return r.source[slot] === 'direct' ? r.fonts[slot] : undefined
}

/** direct face of a run for its script: eastAsia for CJK text, else ascii (hAnsi fallback) */
function leadingRunFont(r: EffectiveRPr, text: string): string | undefined {
  if (r.source.ascii !== 'direct' && r.source.eastAsia !== 'direct') return undefined
  const ea = CJK_INK_RE.test(text) ? directFont(r, 'eastAsia') : undefined
  return ea ?? directFont(r, 'ascii')
}

/** eastAsia face of a run that draws CJK ink */
function cjkRunFont(r: EffectiveRPr, text: string): string | undefined {
  return CJK_INK_RE.test(text) ? directFont(r, 'eastAsia') : undefined
}

/** a w:del run wrapper with its content (not the self-closing paragraph-mark w:del in pPr/rPr) */
const DEL_WRAPPER_RE = /<w:del(?:\s[^>]*)?(?<!\/)>[\s\S]*?<\/w:del>/g

/**
 * Attribute value of the first w: element that declares it. XML allows either
 * quote delimiter, so a double-quote-only pattern read a producer that wrote '
 * as if the attribute were absent.
 */
export function tagAttr(xml: string, tag: string, name: string): string | undefined {
  return new RegExp(`<${tag}\\b[^>]*\\s${name}=(["'])([^"']*)\\1`).exec(xml)?.[2]
}

/** direct paragraph geometry Word applies over the style: before/after spacing and w:ind
 *  (left/right, first-line; hanging is a negative first line, as Word merges them). Only
 *  direct-sourced values travel inline: the style chain reaches the wrapper through CSS */
export function directParaGeometry(
  eff: EffectivePPr,
): Pick<
  FieldDisplay,
  | 'spaceBeforeTwips'
  | 'spaceAfterTwips'
  | 'spaceBeforeAuto'
  | 'spaceAfterAuto'
  | 'indentLeftTwips'
  | 'indentRightTwips'
  | 'indentFirstLineTwips'
> {
  const direct = (k: string) => eff.source[k] === 'direct'
  return {
    ...(direct('spaceBefore') ? { spaceBeforeTwips: eff.spacing.before } : {}),
    ...(direct('spaceAfter') ? { spaceAfterTwips: eff.spacing.after } : {}),
    ...((direct('spaceBeforeAuto') || direct('spaceBefore')) && eff.spacing.beforeAuto
      ? { spaceBeforeAuto: true }
      : {}),
    ...((direct('spaceAfterAuto') || direct('spaceAfter')) && eff.spacing.afterAuto
      ? { spaceAfterAuto: true }
      : {}),
    ...(direct('indentLeft') ? { indentLeftTwips: eff.indent.left } : {}),
    ...(direct('indentRight') ? { indentRightTwips: eff.indent.right } : {}),
    ...(direct('indentFirstLine') ? { indentFirstLineTwips: eff.indent.firstLine } : {}),
  }
}

/** direct w:spacing line of the paragraph (OOXML defaults w:lineRule to auto) */
export function directLineOf(
  eff: EffectivePPr,
): Pick<FieldDisplay, 'lineRule' | 'lineRawTwips' | 'lineSpacing'> {
  const line = eff.spacing.line
  if (eff.source.line !== 'direct' || !line || line.raw <= 0) return {}
  return {
    lineRule: line.rule,
    lineRawTwips: line.raw,
    ...(line.rule === 'auto' ? { lineSpacing: Math.round((line.raw / 240) * 100) / 100 } : {}),
  }
}

/** direct line rule, else the paragraph style's fixed one (an auto multiple cascades via CSS) */
function tocLineOf(eff: EffectivePPr): ReturnType<typeof directLineOf> {
  const direct = directLineOf(eff)
  const line = eff.spacing.line
  if (direct.lineRule || eff.source.line !== 'paraStyle' || !line || line.rule === 'auto')
    return direct
  return { lineRule: line.rule, lineRawTwips: line.raw }
}

/** compat flag the renderer's spacing helper reads instead of its module global */
export function additiveSpacingOf(ctx: ResolveCtx): Pick<FieldDisplay, 'additiveSpacing'> {
  return ctx.compat.additiveParaSpacing ? { additiveSpacing: true } : {}
}

/** a TOC entry Word wrote without TOC styles: PAGEREF page number behind a right tab stop.
 *  The stop may come from a style that is not named "toc N" (custom or localized TOC
 *  styles); then a run-level tab must also be there, the one the page number sits behind. */
function unstyledTocEntry(xml: string, pPr: string, inheritedStops: TabStop[]): boolean {
  if (!/<w:instrText[^>]*>\s*PAGEREF\s/.test(xml)) return false
  if (/<w:tabs>[\s\S]*?<w:tab\s[^>]*w:val=(?:"right"|'right')/.test(pPr)) return true
  return (
    inheritedStops.some((t) => t.val === 'right') && /<w:tab\s*[/]>|<w:tab>\s*<[/]w:tab>/.test(xml)
  )
}

/** a visible result run resolved through the chain; its direct rPr decides what travels inline */
interface ResultRun {
  text: string
  run: EffectiveRPr
}

function directSize(r: EffectiveRPr): number {
  return r.source.sizeHalfPoints === 'direct' ? r.sizeHalfPoints : 0
}

/** visible result runs (w:t / w:delText; field machinery excluded) with their resolved rPr */
function resultRuns(
  xml: string,
  eff: EffectivePPr,
  ctx: ResolveCtx,
  opts: { deleted: boolean },
): ResultRun[] {
  const out: ResultRun[] = []
  const textRe = opts.deleted ? /<w:(?:t|delText)(?:\s|>)/ : /<w:t(?:\s|>)/
  const runRe = /<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g
  let run: RegExpExecArray | null
  while ((run = runRe.exec(xml)) !== null) {
    if (!textRe.test(run[1]) || run[1].includes('<w:instrText')) continue
    const text = decodeEntities(
      Array.from(
        run[1].matchAll(/<w:(?:t|delText)(?:\s[^>]*)?>([\s\S]*?)<\/w:(?:t|delText)>/g),
        (m) => m[1],
      ).join(''),
    )
    out.push({ text, run: resolveRunProps(rPrNodeOf(run[1]), eff, ctx) })
  }
  return out
}

/** the runs that make up a TOC line's page text, when one of them is directly bold or italic */
function tocPageRuns(runs: ResultRun[], right: string): FieldDisplay['rightRuns'] {
  const out: NonNullable<FieldDisplay['rightRuns']> = []
  let rest = right
  for (let i = runs.length - 1; i >= 0 && rest !== ''; i--) {
    const { text, run } = runs[i]
    if (text === '') continue
    if (!rest.endsWith(text)) return undefined
    rest = rest.slice(0, rest.length - text.length)
    out.unshift({
      text,
      ...(run.bold && run.source.bold === 'direct' ? { bold: true } : {}),
      ...(run.italic && run.source.italic === 'direct' ? { italic: true } : {}),
    })
  }
  return rest === '' && out.some((r) => r.bold || r.italic) ? out : undefined
}

/** first inked run after the outline number of a TOC line */
function tocTitleLead(runs: ResultRun[], num: string): ResultRun | undefined {
  let rest = num.replace(/\s/g, '').length
  for (const r of runs) {
    const ink = r.text.replace(/\s/g, '').length
    // a run holding the number and the title behind a tab is the title's run too
    if (ink > Math.max(rest, 0)) return r
    rest -= ink
  }
  return undefined
}

/** the runs that make up a TOC line's title, when one of them is directly bold, italic or underlined */
function tocTitleRuns(runs: ResultRun[], left: string): FieldDisplay['leftRuns'] {
  const out: NonNullable<FieldDisplay['leftRuns']> = []
  let rest = left
  for (const { text, run } of runs) {
    if (rest === '') break
    if (text === '') continue
    if (!rest.startsWith(text)) return undefined
    rest = rest.slice(text.length)
    out.push({
      text,
      ...(run.bold && run.source.bold === 'direct' ? { bold: true } : {}),
      ...(run.italic && run.source.italic === 'direct' ? { italic: true } : {}),
      ...(run.underline && run.source.underline === 'direct' ? { underline: true } : {}),
    })
  }
  return rest === '' && out.some((r) => r.bold || r.italic || r.underline) ? out : undefined
}

export function fieldDisplayOf(
  xml: string,
  styles?: Map<string, StyleInfo>,
  resolver?: ResolveCtx,
  /** the paragraph lies in the result of an INDEX field */
  inIndex = false,
): FieldDisplay | undefined {
  const ctx = resolverOrBare(resolver)
  const styleId = tagAttr(xml, 'w:pStyle', 'w:val') ?? ''
  const pPr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(xml)?.[0] ?? ''
  const eff = resolveParagraphPropsXml(xml, ctx)
  const geometry = directParaGeometry(eff)
  const line = directLineOf(eff)
  const additive = additiveSpacingOf(ctx)
  const styledLevel = tocLevelOf(styleId, styles)
  // unstyled entries indent through their own w:ind, styled ones through the level ladder;
  // a TOC-styled paragraph without a tab run (title, spacer) is a plain line with no leader
  const tabRun = /<w:tab\s*[/]>|<w:tab>\s*<[/]w:tab>|<w:delText(?:\s|>)/.test(xml)
  const indexLevel = inIndex && isIndexTabEntry(xml, styles) ? indexLevelOf(styleId, styles) : null
  const tocLevel =
    styledLevel !== null && tabRun
      ? styledLevel
      : (indexLevel ?? (unstyledTocEntry(xml, pPr, eff.tabStops) ? (styledLevel ?? 1) : null))
  if (indexLevel !== null) {
    // one source of indent: the wrapper paints what the Index style carries, the entry body
    // only what a direct w:ind adds to it, and the TOC level ladder never applies
    const styleLeft =
      resolveParagraphPropsXml(`<w:p><w:pPr><w:pStyle w:val="${styleId}"/></w:pPr></w:p>`, ctx)
        .indent.left ?? 0
    geometry.indentLeftTwips =
      eff.source.indentLeft === 'direct' ? Math.max(0, (eff.indent.left ?? 0) - styleLeft) : 0
  }
  if (styledLevel !== null) {
    delete geometry.indentLeftTwips
    delete geometry.indentRightTwips
    delete geometry.indentFirstLineTwips
  }
  if (tocLevel !== null) {
    // TOC entry: title <tab with dot leader> page number. The page number
    // follows the LAST tab — entries like "1.1.<tab>Title<tab>7" put a leading
    // outline number at the first tab stop, not the page number.
    // tracked deletions leave the result: an entry whose every run is deleted
    // shows its deleted text struck through (and vanishes in balloon view)
    const live = xml.replace(DEL_WRAPPER_RE, '')
    const deleted = !/<w:t(?:\s|>)/.test(live) && /<w:delText(?:\s|>)/.test(xml)
    const segs: string[] = ['']
    // run-level tab is attribute-less CT_Empty, but LO/Google converters emit
    // it spaced (<w:tab />) or paired (<w:tab></w:tab>): match those too, while
    // still excluding tab-stop definitions (<w:tab w:val=…/> in w:tabs).
    const re =
      /<w:(?:t|delText)(?:\s[^>]*)?>([\s\S]*?)<[/]w:(?:t|delText)>|<w:(noBreakHyphen|softHyphen)\s*[/]>|<w:tab\s*[/]>|<w:tab>\s*<[/]w:tab>/g
    let m: RegExpExecArray | null
    while ((m = re.exec(deleted ? xml : live)) !== null) {
      if (m[2] !== undefined)
        segs[segs.length - 1] += m[2] === 'noBreakHyphen' ? '\u2011' : '\u00ad'
      else if (m[1] === undefined) segs.push('')
      else segs[segs.length - 1] += m[1]
    }
    const right = segs.length > 1 ? segs.pop()! : ''
    const numTab = tocNumTabOf(pPr, styles?.get(styleId), eff.tabStops)
    // a short first segment (spaced too when a left stop exists for it) is the outline
    // number; it renders in the num cell so the title stays clean for heading matching
    let num: string | undefined
    if (segs.length > 1) {
      const first = decodeEntities(segs[0]).trim()
      if (
        /^\S{1,15}$/.test(first) ||
        (numTab !== undefined && /^\S(?:[^\t]{0,18}\S)?$/.test(first))
      ) {
        num = first
        segs.shift()
      }
    }
    const left = segs
      .map((s) => decodeEntities(s).trim())
      .filter(Boolean)
      .join(' ')
    const anchor = /<w:hyperlink [^>]*w:anchor="([^"]+)"/.exec(xml)?.[1]
    // direct pPr/run metrics: Word sizes TOC lines by them while the style
    // (html2docx exports) often carries nothing
    const rightTab = tocRightTabOf(pPr, styles?.get(styleId), eff.tabStops)
    const leader = rightTab?.leader
    const firstLine = eff.indent.firstLine ?? 0
    const firstLineStart = (eff.indent.left ?? 0) + firstLine
    // font size from visible result runs only: field-machinery runs
    // (fldChar/instrText) often carry the target heading's size and would
    // inflate the whole line
    const runs = resultRuns(xml, eff, ctx, { deleted: true })
    const sz = Math.max(0, ...runs.map((r) => directSize(r.run)))
    // face/weight of the leading visible run: Word draws the entry with the
    // result runs' rPr (a Times bold TOC under a Calibri body), the paragraph
    // style alone often says nothing
    const lead = runs[0]
    // a number run's own face draws the number only (Word: an Arial number before an
    // Aptos title leaves the title and the line pitch on Aptos)
    const titleLead = num ? tocTitleLead(runs, num) : lead
    const font = titleLead ? (leadingRunFont(titleLead.run, titleLead.text) ?? '') : undefined
    const numFont = num && lead ? leadingRunFont(lead.run, lead.text) : undefined
    const bold = lead?.run.source.bold === 'direct' && lead.run.bold
    const runStyleId = lead?.run.styleId
    let eaFont = runs.map((r) => cjkRunFont(r.run, r.text)).find((f) => f !== undefined)
    if (eaFont === font) eaFont = undefined
    // the page number's own (often inherited) face: a Calibri page under a
    // Century Gothic title deepens the line by Calibri's descent (Word probe)
    const pageFont = right && runs.length > 1 ? runs[runs.length - 1].run.fonts.ascii : undefined
    const rightRuns = tocPageRuns(runs, decodeEntities(right))
    const leftRuns = num ? undefined : tocTitleRuns(runs, left)
    return {
      kind: 'tocLine',
      left,
      right: decodeEntities(right).trim(),
      ...(leftRuns ? { leftRuns } : {}),
      ...(rightRuns ? { rightRuns } : {}),
      level: tocLevel,
      ...(num ? { num } : {}),
      // the number sits where the first line starts (left indent plus the first-line indent)
      ...(num && numTab ? { numTabTwips: Math.max(0, numTab - firstLineStart) } : {}),
      ...(firstLine ? { hangTwips: firstLine } : {}),
      ...(anchor ? { anchor } : {}),
      ...(deleted ? { deleted } : {}),
      ...(deleted && /<w:del\b[^>]*\/>/.test(pPr) ? { markDeleted: true } : {}),
      ...(sz > 0 ? { szHalfPoints: sz } : {}),
      ...(font ? { fontFamily: font } : {}),
      ...(font && eaFont ? { eaFontFamily: eaFont } : {}),
      ...(font && pageFont && pageFont !== font ? { pageFontFamily: pageFont } : {}),
      ...(numFont && numFont !== font ? { numFontFamily: numFont } : {}),
      ...(bold ? { bold } : {}),
      ...(runStyleId ? { runStyleId } : {}),
      ...(leader ? { leader } : {}),
      ...(rightTab?.pos ? { rightTabTwips: rightTab.pos } : {}),
      ...(eff.bidi ? { bidi: true } : {}),
      ...tocLineOf(eff),
      ...geometry,
      ...additive,
    }
  }
  xml = inlineEqFieldResults(xml)
  const visible = plainText(xml).trim()
  if (visible === '' && /<w:br\s[^>]*w:type="page"/.test(xml)) {
    return { kind: 'pageBreak' }
  }
  if (visible === '' && (loneFieldEnd(xml) || styledLevel !== null)) {
    // the paragraph mark's size sets the empty line (the end run's rPr does not)
    const sz = directSize(eff.mark)
    return {
      kind: 'text',
      left: '',
      emptyLine: true,
      ...(sz > 0 ? { szHalfPoints: sz } : {}),
      ...line,
      ...geometry,
      ...additive,
    }
  }
  if (visible !== '') {
    // face/size of the visible result runs (same rule as tocLine): without
    // them the passthrough div inherits the document default and a SimSun
    // field paragraph mis-snaps to a double cell on a typed line grid
    // dominant size = the size covering the most text: a manual drop-cap letter
    // (one 48pt "L" before 10pt body) must not inflate the whole field's strut
    // (real_run2/47 rendered the entire paragraph at 48pt, 10 -> 17 pages)
    let font: string | undefined
    const szWeights = new Map<number, number>()
    for (const { text, run } of resultRuns(xml, eff, ctx, { deleted: false })) {
      // unsized runs vote for the inherited default (key 0): one explicit
      // drop-cap letter must not out-vote a body of default-sized text
      const key = directSize(run)
      szWeights.set(key, (szWeights.get(key) ?? 0) + Math.max(text.length, 1))
      if (!font) font = directFont(run, 'eastAsia') ?? directFont(run, 'ascii')
    }
    let sz = 0
    let szWeight = -1
    for (const [v, w] of szWeights) {
      if (w > szWeight || (w === szWeight && v > sz)) {
        sz = v
        szWeight = w
      }
    }
    // explicit paragraph alignment: the passthrough div would inherit the
    // document default (justify in CJK docs) and stretch short lines
    const direct = eff.source.align === 'direct' ? eff.align : undefined
    const align = direct === 'distribute' ? 'justify' : direct
    return {
      kind: 'text',
      left: visible,
      ...(sz > 0 ? { szHalfPoints: sz } : {}),
      ...(font ? { fontFamily: font } : {}),
      ...(align ? { align } : {}),
      ...line,
      ...geometry,
      ...additive,
    }
  }
  return undefined
}

/**
 * TOC entries carry their outline number ("1.", "1.1.") as w:numPr numbering
 * (Pages exports one numId per entry with startOverride restarts). The field
 * result is a display-only cache, so the marker is computed once at parse time
 * and stored on the tocLine FieldDisplay. Counters run document-wide in block
 * order, shared with editable list items (same abstractNum semantics).
 */
export function applyTocEntryNumbers(blocks: Block[], numbering: Map<string, NumberingDef>): void {
  if (numbering.size === 0) return
  const items: ListItemRef[] = []
  const tocAt = new Map<number, FieldDisplay>()
  for (const block of blocks) {
    const list = block.list?.numId ? block.list : block.strayList
    if (list?.numId) {
      items.push({ numId: list.numId, ilvl: list.ilvl })
      continue
    }
    const fd = block.fieldDisplay
    if (block.type !== 'passthrough' || fd?.kind !== 'tocLine' || !block.originalXml) continue
    const numPr = /<w:numPr>[\s\S]*?<\/w:numPr>/.exec(block.originalXml)?.[0]
    if (!numPr) continue
    const numId = /<w:numId w:val="([^"]+)"/.exec(numPr)?.[1]
    if (!numId) continue
    const ilvl = parseInt(/<w:ilvl w:val="(\d+)"/.exec(numPr)?.[1] ?? '0', 10)
    tocAt.set(items.length, fd)
    items.push({ numId, ilvl })
  }
  if (tocAt.size === 0) return
  const markers = computeListMarkers(items, numbering)
  for (const [i, fd] of tocAt) {
    const marker = markers[i]
    // bullets make no sense in front of a TOC entry; only ordered markers show
    if (marker && !/^[•◦▪➢❖✓]$/.test(marker)) fd.num = marker
  }
}

const TABLE_FIELD_INSTR = /<w:instrText[^>]*>\s*(?:TOC|INDEX|TOA)[\s\\]/

/**
 * The lines of a table that is not linked to its targets (a TOC without \h,
 * an index, a table of authorities) are plain text in Word: they take noLink,
 * as the lines the editor generates for such a table do.
 */
export function applyTableLinkFlags(blocks: Block[]): void {
  let depth = 0
  let open: { noLink: boolean } | null = null
  for (const block of blocks) {
    const xml = block.originalXml
    if (!xml) continue
    if (!open) {
      if (!TABLE_FIELD_INSTR.test(xml)) continue
      const instr = parseFieldInstruction(fieldInstructionOfXml(xml))
      open = { noLink: instr.keyword !== 'TOC' || fieldSwitchArg(instr, 'h') === undefined }
      depth = 0
    }
    const fd = block.fieldDisplay
    if (open.noLink && block.type === 'passthrough' && fd?.kind === 'tocLine') fd.noLink = true
    depth += (xml.match(/w:fldCharType="begin"/g) ?? []).length
    depth -= (xml.match(/w:fldCharType="end"/g) ?? []).length
    if (depth <= 0) open = null
  }
}

/** Open fields after a paragraph's fldChars; an entry turns true past its separator. */
export function fieldStackAfter(xml: string, stack: readonly boolean[]): boolean[] {
  const next = [...stack]
  const re = /<w:fldChar\b[^>]*\bw:fldCharType=(?:"(begin|separate|end)"|'(begin|separate|end)')/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    const kind = m[1] ?? m[2]
    if (kind === 'begin') next.push(false)
    else if (kind === 'separate') {
      if (next.length > 0) next[next.length - 1] = true
    } else next.pop()
  }
  return next
}

/** Word hides a paragraph mark inside field code (begin..separate): the paragraphs join. */
export function markInsideFieldCode(stack: readonly boolean[]): boolean {
  return stack.length > 0 && !stack[stack.length - 1]
}

const FIELD_LABELS: Record<string, string> = {
  TOC: 'Auto TOC (updates when opened in Word)',
  PAGE: 'Page number field',
  NUMPAGES: 'Page count field',
  PAGEREF: 'Page reference field',
  REF: 'Cross-reference field',
  SEQ: 'Caption number field',
  HYPERLINK: 'Hyperlink field',
  DATE: 'Date field',
  TIME: 'Time field',
  INCLUDEPICTURE: 'Linked picture field',
  STYLEREF: 'Style reference field',
}

/** A paragraph whose only field machinery closes a field begun earlier (TOC end
 *  split off into its own paragraph); no run of its own, so Word lays an empty line. */
export function loneFieldEnd(xml: string): boolean {
  const ends = xml.match(/fldCharType=["']end["']/g)?.length ?? 0
  return (
    ends === 1 &&
    !/fldCharType=["'](?:begin|separate)["']/.test(xml) &&
    !xml.includes('<w:instrText') &&
    !xml.includes('<w:fldSimple') &&
    !xml.includes('<w:drawing') &&
    !xml.includes('<w:pict') &&
    !xml.includes('<w:object') &&
    !/<w:(?:tab|br|cr)\b/.test(xml.replace(/<w:tabs>[\s\S]*?<\/w:tabs>/g, ''))
  )
}

/** Human-readable label for a protected field paragraph, based on its field code. */
export function fieldLabel(xml: string): string {
  const instr =
    /<w:instrText[^>]*>([\s\S]*?)<\/w:instrText>/.exec(xml)?.[1] ??
    /<w:fldSimple[^>]*w:instr="([^"]*)"/.exec(xml)?.[1] ??
    ''
  const keyword = instr.trim().split(/\s+/)[0]?.toUpperCase() ?? ''
  if (keyword && FIELD_LABELS[keyword]) return FIELD_LABELS[keyword]
  if (keyword) return `Field (${keyword})`
  // No field code in this paragraph: it only closes a field started earlier
  // (e.g. the paragraph holding the TOC's fldChar end + page break).
  const hasEnd = xml.includes('fldCharType="end"') || xml.includes("fldCharType='end'")
  const hasBegin = xml.includes('fldCharType="begin"') || xml.includes("fldCharType='begin'")
  if (hasEnd && !hasBegin) {
    return xml.includes('w:type="page"') ? 'Field end marker + page break' : 'Field end marker'
  }
  return 'Field (TOC/page number/etc.)'
}
