// Field-code display (PAGE, TOC, REF, ...) and TOC entry numbering.
import { inlineEqFieldResults } from './eq-field'
import { computeListMarkers, type ListItemRef } from './list-markers'
import { fieldInstructions } from './parse-props'
import { decodeEntities, plainText } from './parse-xml-text'
import type { Block, FieldDisplay, FieldRun, NumberingDef, StyleInfo, TabStop } from './types'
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
  // table-of-figures entries (TOC \c field results) are level-1 toc lines
  if (
    /^TableofFigures$/i.test(styleId) ||
    /^table of figures$/i.test(styles?.get(styleId)?.name ?? '')
  )
    return 1
  return null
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
  const match = new RegExp(`<${tag}\\b[^>]*\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(xml)
  return match?.[1] ?? match?.[2]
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
    ...(direct('spaceBeforeAuto') && eff.spacing.beforeAuto ? { spaceBeforeAuto: true } : {}),
    ...(direct('spaceAfterAuto') && eff.spacing.afterAuto ? { spaceAfterAuto: true } : {}),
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
function resultRuns(xml: string, eff: EffectivePPr, ctx: ResolveCtx): ResultRun[] {
  const out: ResultRun[] = []
  const textRe = /<w:t(?:\s|>)/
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

function tocRun(text: string, r: EffectiveRPr): FieldRun {
  return {
    text,
    font: r.fonts.eastAsia ?? r.fonts.ascii,
    fontAscii: r.fonts.ascii,
    csFont: r.fonts.cs,
    sizeHalfPoints: r.sizeHalfPoints || undefined,
    bold: r.bold,
    italic: r.italic,
    color: r.color,
    underline: r.underline,
    styleId: r.styleId,
  }
}

/** Trim only the edges of a tab segment, retaining spaces between source runs. */
function trimTocSegment(runs: FieldRun[]): void {
  while (runs.length) {
    const first = runs[0]
    first.text = first.text.trimStart()
    if (first.text) break
    runs.shift()
  }
  while (runs.length) {
    const last = runs.at(-1)!
    last.text = last.text.trimEnd()
    if (last.text) break
    runs.pop()
  }
}

export function fieldDisplayOf(
  xml: string,
  styles?: Map<string, StyleInfo>,
  resolver?: ResolveCtx,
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
  const tocLevel =
    styledLevel !== null && tabRun
      ? styledLevel
      : unstyledTocEntry(xml, pPr, eff.tabStops)
        ? (styledLevel ?? 1)
        : null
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
    const source = deleted ? xml : live
    const segs: FieldRun[][] = [[]]
    const runs: ResultRun[] = []
    // TOC tabs delimit formatted result segments. Use the same runs for the
    // title, the leader and the page number so one script slot cannot style the row.
    const tokens =
      /<w:(?:t|delText)(?:\s[^>]*)?>([\s\S]*?)<[/]w:(?:t|delText)>|<w:tab\s*[/]>|<w:tab>\s*<[/]w:tab>/g
    let pageStart = 0
    let leaderRun: EffectiveRPr | undefined
    for (const match of source.matchAll(/<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g)) {
      const runXml = match[1]
      if (runXml.includes('<w:instrText')) continue
      const content = [...runXml.matchAll(tokens)]
      if (!content.length) continue
      const props = resolveRunProps(rPrNodeOf(runXml), eff, ctx)
      const runStart = match.index + match[0].indexOf('>') + 1
      let text = ''
      for (const token of content) {
        if (token[1] === undefined) {
          if (text) segs.at(-1)!.push(tocRun(text, props))
          text = ''
          segs.push([])
          pageStart = runStart + token.index + token[0].length
          leaderRun = props
        } else text += decodeEntities(token[1])
      }
      if (text) segs.at(-1)!.push(tocRun(text, props))
      const visible = content.map((token) => decodeEntities(token[1] ?? '')).join('')
      if (visible) runs.push({ text: visible, run: props })
    }
    segs.forEach(trimTocSegment)
    const pageRuns = segs.length > 1 ? segs.pop()! : []
    const textOf = (runs: FieldRun[]) => runs.map((r) => r.text).join('')
    const right = textOf(pageRuns)
    const numTab = tocNumTabOf(pPr, styles?.get(styleId), eff.tabStops)
    // A short first segment reaching its own tab is the outline number.
    let num: string | undefined
    let numRuns: FieldRun[] | undefined
    if (segs.length > 1) {
      const first = textOf(segs[0])
      if (
        /^\S{1,15}$/.test(first) ||
        (numTab !== undefined && /^\S(?:[^\t]{0,18}\S)?$/.test(first))
      ) {
        num = first
        numRuns = segs.shift()
      }
    }
    const titleRuns: FieldRun[] = []
    for (const segment of segs) {
      if (!segment.length) continue
      if (titleRuns.length) titleRuns.push({ text: ' ' })
      titleRuns.push(...segment)
    }
    const left = textOf(titleRuns)
    const anchor = decodeEntities(tagAttr(xml, 'w:hyperlink', 'w:anchor') ?? '')
    let pageRef: string | undefined
    if (pageStart && !anchor && !deleted) {
      const pageXml = live.slice(pageStart)
      const simple = tagAttr(pageXml, 'w:fldSimple', 'w:instr')
      const instructions = simple ? [decodeEntities(simple)] : fieldInstructions(pageXml)
      for (const instr of instructions) {
        const target =
          /^\s*PAGEREF\s+(?:"([^"]+)"|([^\s\\"]+))(?:\s+\\h|\s+\\\*\s+(?:MERGEFORMAT|CHARFORMAT))*\s*$/i.exec(
            instr,
          )
        if (target) pageRef = target[1] ?? target[2]
      }
    }
    // direct pPr/run metrics: Word sizes TOC lines by them while the style
    // (html2docx exports) often carries nothing
    const rightTab = tocRightTabOf(pPr, styles?.get(styleId), eff.tabStops)
    const leader = rightTab?.leader
    const firstLine = eff.indent.firstLine ?? 0
    const firstLineStart = (eff.indent.left ?? 0) + firstLine
    // font size from visible result runs only: field-machinery runs
    // (fldChar/instrText) often carry the target heading's size and would
    // inflate the whole line
    const sz = Math.max(0, ...runs.map((r) => directSize(r.run)))
    // face/weight of the leading visible run: Word draws the entry with the
    // result runs' rPr (a Times bold TOC under a Calibri body), the paragraph
    // style alone often says nothing
    const lead = runs[0]
    const font = lead ? (leadingRunFont(lead.run, lead.text) ?? '') : undefined
    const bold = lead?.run.source.bold === 'direct' && lead.run.bold
    const runStyleId = lead?.run.styleId
    let eaFont = runs.map((r) => cjkRunFont(r.run, r.text)).find((f) => f !== undefined)
    if (eaFont === font) eaFont = undefined
    return {
      kind: 'tocLine',
      left,
      right,
      level: tocLevel,
      ...(titleRuns.length ? { runs: titleRuns } : {}),
      ...(pageRuns[0] ? { pageRun: pageRuns[0] } : {}),
      ...(num ? { num, numRuns } : {}),
      // the number sits where the first line starts (left indent plus the first-line indent)
      ...(num && numTab ? { numTabTwips: Math.max(0, numTab - firstLineStart) } : {}),
      ...(firstLine ? { hangTwips: firstLine } : {}),
      ...(anchor ? { anchor } : {}),
      ...(pageRef ? { pageRef } : {}),
      ...(deleted ? { deleted } : {}),
      ...(deleted && /<w:del\b[^>]*\/>/.test(pPr) ? { markDeleted: true } : {}),
      ...(sz > 0 ? { szHalfPoints: sz } : {}),
      ...(font ? { fontFamily: font } : {}),
      ...(font && eaFont ? { eaFontFamily: eaFont } : {}),
      ...(bold ? { bold } : {}),
      ...(runStyleId ? { runStyleId } : {}),
      ...(leader ? { leader } : {}),
      ...(leaderRun && leader && leader !== 'none'
        ? {
            leaderFormat: {
              fontFamily: leaderRun.fonts.ascii,
              sizeHalfPoints: leaderRun.sizeHalfPoints,
              bold: leaderRun.bold,
            },
          }
        : {}),
      ...(rightTab?.pos ? { rightTabTwips: rightTab.pos } : {}),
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
    for (const { text, run } of resultRuns(xml, eff, ctx)) {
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

type FieldCharacter = 'begin' | 'separate' | 'end'

/** Field events that affect the displayed paragraph mark. */
export function* fieldCharacters(xml: string): Iterable<FieldCharacter> {
  const re = /<w:fldChar\b[^>]*\bw:fldCharType=(?:"(begin|separate|end)"|'(begin|separate|end)')/g
  let match: RegExpExecArray | null
  while ((match = re.exec(xml)) !== null) yield (match[1] ?? match[2]) as FieldCharacter
}

export function advanceFieldStack(stack: boolean[], kind: FieldCharacter): void {
  if (kind === 'begin') stack.push(false)
  else if (kind === 'separate') {
    if (stack.length > 0) stack[stack.length - 1] = true
  } else stack.pop()
}

/** Open fields after a paragraph's fldChars; an entry turns true past its separator. */
export function fieldStackAfter(xml: string, stack: readonly boolean[]): boolean[] {
  const next = [...stack]
  for (const kind of fieldCharacters(xml)) advanceFieldStack(next, kind)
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
