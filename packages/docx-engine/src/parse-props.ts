// Pure XML -> value readers for paragraph, run and table-cell properties
// (no document context, no recursion into block builders).
import { eqLayoutOf } from './eq-field'
import {
  attrsOf,
  childrenOf,
  findChild,
  findChildren,
  nameOf,
  textOf,
  xmlParser,
  type XNode,
} from './xml-utils'
import {
  EMU_PER_PX,
  decodeEntities,
  decodeNumericCharRefs,
  onOffOf,
  plainText,
  stripHash,
} from './parse-xml-text'
import type {
  Block,
  CellBorders,
  CellMargins,
  CharIndents,
  ParaBorderLine,
  ParaBorderSides,
  ParaFormat,
  RevisionInfo,
  Run,
  TableBorders,
  TableModel,
  ThemeColors,
  ThemeFonts,
} from './types'
import type { AutoSpace } from './types'
import { BUILT_IN_THEME_FONTS, resolveThemeColor } from './theme'

export { BUILT_IN_THEME_FONTS }
import { isOn } from './checkbox-control'

/** No run un-hides itself and nothing anchors here (bookmarks, comments, sectPr,
 *  drawings): safe to collapse a style-vanished paragraph entirely. Numbering is
 *  fine: the hidden item still advances the counter (see hiddenParagraph) */
export function staysVanished(xml: string): boolean {
  if (/<w:vanish\s[^>]*w:val=(?:"(?:0|false|none|off)"|'(?:0|false|none|off)')/i.test(xml))
    return false
  return !/<w:(?:drawing|pict|object|sectPr|bookmarkStart|commentRangeStart|commentRangeEnd)[\s/>]/.test(
    xml,
  )
}

/** Every run of the paragraph is w:vanish (not specVanish): with a hidden mark
 *  Word gives such a paragraph no height (probe 2026-10-22: after=120 ->
 *  hidden text paragraph -> before=120 pitches like no paragraph at all).
 *  Runs inside hyperlinks, fields and revisions count; w:pPr is skipped. */
export function allRunsVanished(node: XNode): boolean {
  for (const child of childrenOf(node)) {
    const name = nameOf(child)
    if (name === 'w:pPr' || name === 'w:rPr') continue
    if (name === 'w:r') {
      const rPr = findChild(child, 'w:rPr')
      if (!rPr || onOffOf(rPr, 'w:vanish') !== true || onOffOf(rPr, 'w:specVanish') === true)
        return false
      continue
    }
    if (!allRunsVanished(child)) return false
  }
  return true
}

/** Text-less run content that still affects layout (breaks, tabs, note marks,
 *  symbol chars): a "visually empty" paragraph carrying one must not collapse.
 *  w:pPr is skipped so tab-stop definitions (w:tabs > w:tab) don't count. */
const LAYOUT_RUN_CONTENT = /^w:(?:br|cr|tab|sym|footnoteReference|endnoteReference)$/

export function hasLayoutRunContent(node: XNode, pattern = LAYOUT_RUN_CONTENT): boolean {
  for (const child of childrenOf(node)) {
    const name = nameOf(child)
    if (name === 'w:pPr' || name === 'w:rPr') continue
    if (name !== undefined && pattern.test(name)) return true
    if (hasLayoutRunContent(child, pattern)) return true
  }
  return false
}

/** layout run content other than line/page/column breaks */
export const LAYOUT_RUN_CONTENT_BESIDES_BREAKS =
  /^w:(?:cr|tab|sym|footnoteReference|endnoteReference)$/

/**
 * Cross-paragraph comment range endpoints: comment ids where only one end falls in this
 * paragraph (the other end is in a different paragraph). Ranges fully within one
 * paragraph are handled by run.commentIds; this only catches cross-paragraph ones so a
 * paragraph rebuild does not leave orphaned commentRangeEnd/Start markers.
 */
export function crossParaCommentMarkers(
  xml: string,
  /** the ids the paragraph's runs carry; without it only cross-paragraph ends are returned */
  carriedByRuns?: ReadonlySet<string>,
): {
  commentStarts: string[] | undefined
  commentEnds: string[] | undefined
} {
  const ids = (re: RegExp) => [...xml.matchAll(re)].map((m) => m[1])
  const starts = ids(/<w:commentRangeStart\b[^>]*\bw:id\s*=\s*["']([^"']+)["']/g)
  const ends = ids(/<w:commentRangeEnd\b[^>]*\bw:id\s*=\s*["']([^"']+)["']/g)
  // a range around no run at all (a comment on an empty paragraph) has no run to ride on
  const around = carriedByRuns
    ? starts.filter((id) => ends.includes(id) && !carriedByRuns.has(id))
    : []
  const onlyStarts = [...starts.filter((id) => !ends.includes(id)), ...around]
  const onlyEnds = [...ends.filter((id) => !starts.includes(id)), ...around]
  return {
    commentStarts: onlyStarts.length ? onlyStarts : undefined,
    commentEnds: onlyEnds.length ? onlyEnds : undefined,
  }
}

// white space between the elements is allowed: a pretty-printed part has it
const NOTE_MARK_RANGE =
  /((?:<w:bookmarkStart\b[^>]*\/>\s*)+)<w:r\b[^>]*>(?:(?!<\/w:r>)[\s\S])*?<w:(footnote|endnote)Reference\b([^>]*)\/>(?:(?!<\/w:r>)[\s\S])*?<\/w:r>((?:\s*<w:bookmarkEnd\b[^>]*\/>)+)/g

const xmlAttr = (attrs: string, name: string): string | undefined => {
  const m = new RegExp(`\\b${name}=(?:"([^"]*)"|'([^']*)')`).exec(attrs)
  return m ? (m[1] ?? m[2]) : undefined
}

/**
 * The bookmarks of a paragraph that wrap one footnote / endnote reference mark
 * and nothing else (the target of a NOTEREF field), by "kind:id" of the note.
 */
export function noteMarkBookmarks(xml: string): Map<string, string[]> {
  const out = new Map<string, string[]>()
  if (!xml.includes('<w:bookmarkStart') || !/<w:(?:footnote|endnote)Reference\b/.test(xml))
    return out
  for (const m of xml.matchAll(NOTE_MARK_RANGE)) {
    const noteId = xmlAttr(m[3], 'w:id')
    if (noteId === undefined) continue
    const closed = new Set(
      [...m[4].matchAll(/<w:bookmarkEnd\b([^>]*)\/>/g)].map((e) => xmlAttr(e[1], 'w:id')),
    )
    const names: string[] = []
    for (const start of m[1].matchAll(/<w:bookmarkStart\b([^>]*)\/>/g)) {
      const name = xmlAttr(start[1], 'w:name')
      if (name && closed.has(xmlAttr(start[1], 'w:id'))) names.push(decodeEntities(name))
    }
    if (names.length > 0) out.set(`${m[2]}:${noteId}`, names)
  }
  return out
}

function* bookmarkStartsIn(xml: string): Iterable<string> {
  for (const m of xml.matchAll(/<w:bookmarkStart [^>]*w:name=(?:"([^"]+)"|'([^']+)')/g))
    yield decodeEntities(m[1] ?? m[2] ?? '')
}

/** Bookmarks carried inside the numbering field disappear with it when the field is deleted. */
export function mathTypeFieldBookmarkNames(runs: readonly Run[] = []): Set<string> {
  const names = new Set<string>()
  for (const run of runs) {
    if (!run.mathTypeFieldXml) continue
    for (const name of bookmarkStartsIn(run.mathTypeFieldXml)) names.add(name)
  }
  return names
}

/** user bookmark names starting in this paragraph; Word internals (_Toc/_Ref/_GoBack…) split out as hiddenBookmarks */
export function bookmarkNamesOf(
  xml: string,
  runs?: readonly Run[],
): {
  bookmarks: string[] | undefined
  hiddenBookmarks: string[] | undefined
} {
  if (!xml.includes('<w:bookmarkStart')) return { bookmarks: undefined, hiddenBookmarks: undefined }
  const names: string[] = []
  const hidden: string[] = []
  // a bookmark on a note mark, or in the result of a SET / ASK, stays there: the run carries it
  const onMarks = new Set([
    ...[...noteMarkBookmarks(xml).values()].flat(),
    ...ranRuleFields(xml).names,
    ...mathTypeFieldBookmarkNames(runs),
  ])
  for (const name of bookmarkStartsIn(xml)) {
    if (onMarks.has(name)) continue
    // A _ prefix marks Word internal bookmarks (_Ref/_Toc/_Hlk): hidden from the UI, but
    // they must be re-emitted when the paragraph rebuilds, otherwise REF cross-references
    // and TOC anchors pointing at them break
    const list = name.startsWith('_') ? hidden : names
    if (!list.includes(name)) list.push(name)
  }
  return {
    bookmarks: names.length > 0 ? names : undefined,
    hiddenBookmarks: hidden.length > 0 ? hidden : undefined,
  }
}

/**
 * Exact <w:pPr>...</w:pPr> slice of a paragraph (depth-aware: pPrChange nests
 * another w:pPr inside). undefined when the paragraph has no properties.
 */
export function rawPPrOf(xml: string): string | undefined {
  // the paragraph's own pPr must be the first child of w:p; a later match
  // would belong to nested content (textbox paragraphs)
  const openEnd = xml.indexOf('>') + 1
  if (openEnd === 0) return undefined
  // pretty-printed sources put whitespace between <w:p> and its pPr
  const start = openEnd + (/^\s*/.exec(xml.slice(openEnd))?.[0].length ?? 0)
  if (!xml.startsWith('<w:pPr', start)) return undefined
  const re = /<w:pPr(?=[\s/>])|<\/w:pPr>/g
  re.lastIndex = start
  let depth = 0
  let match: RegExpExecArray | null
  while ((match = re.exec(xml)) !== null) {
    if (match[0] === '</w:pPr>') {
      depth--
      if (depth === 0) return xml.slice(start, match.index + match[0].length)
    } else {
      // self-closing <w:pPr/> never opens
      const gt = xml.indexOf('>', match.index)
      if (xml[gt - 1] === '/') {
        if (depth === 0) return xml.slice(start, gt + 1)
        continue
      }
      depth++
    }
  }
  return undefined
}

/**
 * A text-less anchored shape no taller than ~10px is almost always a
 * decorative horizontal rule (heading underlines, dividers); render those as a
 * line instead of a drawing-object chip.
 */
export function isThinRule(xml: string): boolean {
  const m = /<wp:extent cx="(\d+)" cy="(\d+)"/.exec(xml)
  if (!m) return false
  const cx = parseInt(m[1], 10)
  const cy = parseInt(m[2], 10)
  // Word writes plain horizontal lines with cy="0"
  return cy <= 130000 && (cy > 0 || cx > 0)
}

/** stroke color/thickness (a:ln) + extent width of a decorative rule drawing */
export function ruleDisplayOf(
  xml: string,
): Pick<Block, 'ruleColorHex' | 'ruleThicknessPx' | 'ruleWidthPx'> {
  const out: Pick<Block, 'ruleColorHex' | 'ruleThicknessPx' | 'ruleWidthPx'> = {}
  const ln = /<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/.exec(xml)?.[0]
  if (ln) {
    const color = /<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(ln)?.[1]
    if (color) out.ruleColorHex = color.toUpperCase()
    const w = parseInt(/<a:ln\b[^>]*\bw="(\d+)"/.exec(ln)?.[1] ?? '', 10)
    if (Number.isFinite(w) && w > 0) out.ruleThicknessPx = Math.max(1, Math.round(w / EMU_PER_PX))
  }
  const cx = parseInt(/<wp:extent cx="(\d+)"/.exec(xml)?.[1] ?? '', 10)
  if (Number.isFinite(cx) && cx > 0) out.ruleWidthPx = Math.round(cx / EMU_PER_PX)
  return out
}

/**
 * Converter artifact: every shape explicitly declares noFill + noFill outline
 * and carries no picture, no text and no effects — Word renders nothing, so
 * the block renders as nothing too (still passthrough, bytes untouched).
 */
export function isInvisibleEmptyShape(xml: string): boolean {
  if (!xml.includes('<wps:wsp') || xml.includes('<a:blip') || plainText(xml).trim() !== '') {
    return false
  }
  let parsed: XNode[]
  try {
    parsed = xmlParser.parse(xml) as XNode[]
  } catch {
    return false
  }
  const shapes: XNode[] = []
  collectNodes(parsed, 'wps:wsp', shapes)
  if (shapes.length === 0) return false
  return shapes.every((shape) => {
    const spPr = findChild(shape, 'wps:spPr')
    if (!spPr || !findChild(spPr, 'a:noFill')) return false
    const ln = findChild(spPr, 'a:ln')
    if (!ln || !findChild(ln, 'a:noFill')) return false
    const effects = findChild(spPr, 'a:effectLst')
    return !effects || childrenOf(effects).length === 0
  })
}

/**
 * Legacy VML pict that draws nothing: only v:shapetype definitions (geometry
 * templates, not drawn), shapes hidden via style visibility:hidden, or white
 * strokeless placeholder rectangles (LO fixtures / converter watermark
 * furniture). Word renders nothing there — an "Embedded object" chip would
 * paint a box on an otherwise blank page.
 */
export function isInvisibleVmlPict(xml: string): boolean {
  if (!/<v:(?:shapetype|shape|rect|roundrect|oval|line|polyline)\b/.test(xml)) return false
  if (xml.includes('<v:imagedata') || xml.includes('<w:txbxContent')) return false
  const shapes = xml.match(/<v:(?:shape|rect|roundrect|oval|line|polyline)\b[^>]*>/g) ?? []
  // no drawable instances at all (shapetype-only pict) also renders nothing
  return shapes.every((tag) => {
    const style = /style="([^"]*)"/.exec(tag)?.[1] ?? ''
    if (/visibility:\s*hidden/.test(style)) return true
    const fill = /fillcolor="([^"]+)"/.exec(tag)?.[1]?.trim().toLowerCase()
    const unstroked = /\bstroked="(?:f|false|0)"/.test(tag)
    return unstroked && (fill === 'white' || fill === '#ffffff' || fill === '#fff')
  })
}

/** drop textbox content so "does the paragraph itself have text" checks work */
export function stripTextboxes(xml: string): string {
  return xml.includes('<w:txbxContent')
    ? xml.replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, '')
    : xml
}

/** page-type w:br carried by the anchor paragraph itself (not inside box content) */
export function hostPageBreak(xml: string): boolean {
  return /<w:br\s[^>]*w:type="page"/.test(stripTextboxes(xml))
}

/**
 * w:tbl or w:sdt among the txbxContent children: the display lines no longer
 * map 1:1 onto the w:p segments patch-save rewrites, so the box must stay
 * read-only (editing would drop the table / sdt shells).
 */
export function txbxHasStructuredContent(content: XNode): boolean {
  return childrenOf(content).some((c) => {
    const n = nameOf(c)
    return n === 'w:tbl' || n === 'w:sdt'
  })
}

export function collectNodes(nodes: XNode[], name: string, out: XNode[]): void {
  for (const node of nodes) {
    if (nameOf(node) === name) out.push(node)
    collectNodes(childrenOf(node), name, out)
  }
}

/** like collectNodes, but does not descend into a matched node — top-level
 *  matches only, the set xmlSegments counts on the save path */
export function collectTopNodes(nodes: XNode[], name: string, out: XNode[]): void {
  for (const node of nodes) {
    if (nameOf(node) === name) {
      out.push(node)
      continue
    }
    collectTopNodes(childrenOf(node), name, out)
  }
}

export const JC_ALIGN: Record<string, ParaFormat['align']> = {
  left: 'left',
  start: 'left',
  center: 'center',
  right: 'right',
  end: 'right',
  both: 'justify',
  // kashida/Thai justification variants: plain justify for non-Arabic/Thai text
  lowKashida: 'justify',
  mediumKashida: 'justify',
  highKashida: 'justify',
  thaiDistribute: 'justify',
  distribute: 'distribute',
}

/** w:autoSpaceDE (CJK/Latin letters) and w:autoSpaceDN (CJK/digits) as written, Word default on */
export function autoSpaceFlagsOf(pPr: XNode): { de?: boolean; dn?: boolean } {
  return { de: onOffOf(pPr, 'w:autoSpaceDE'), dn: onOffOf(pPr, 'w:autoSpaceDN') }
}

/** the two switches folded into the renderer's mode; undefined when neither is written */
export function autoSpaceMode(de?: boolean, dn?: boolean): AutoSpace | undefined {
  if (de === undefined && dn === undefined) return undefined
  if (de !== false && dn !== false) return true
  if (de === false && dn === false) return false
  return de === false ? 'digits' : 'latin'
}

/** pPr <w:tabs> → TabStop[] (shared by direct paragraph format and style display) */
export function tabStopsOf(pPr: XNode): import('./types').TabStop[] | undefined {
  const tabsEl = findChild(pPr, 'w:tabs')
  if (!tabsEl) return undefined
  const stops: import('./types').TabStop[] = []
  for (const tab of findChildren(tabsEl, 'w:tab')) {
    const attrs = attrsOf(tab)
    const pos = parseInt(attrs['w:pos'] ?? '', 10)
    const val = attrs['w:val'] ?? 'left'
    if (!Number.isFinite(pos)) continue
    const validVals = ['left', 'center', 'right', 'decimal', 'bar', 'clear'] as const
    const safeVal = validVals.includes(val as (typeof validVals)[number])
      ? (val as (typeof validVals)[number])
      : 'left'
    const stop: import('./types').TabStop = { pos, val: safeVal }
    const leader = attrs['w:leader']
    if (leader && leader !== 'none') {
      const validLeaders = ['dot', 'hyphen', 'underscore', 'heavy', 'middleDot'] as const
      if (validLeaders.includes(leader as (typeof validLeaders)[number])) {
        stop.leader = leader as (typeof validLeaders)[number]
      }
    }
    stops.push(stop)
  }
  return stops.length > 0 ? stops : undefined
}

/** display-only stops for the paragraph's w:ptab elements (left-aligned ones advance nothing) */
export function ptabDisplayStops(pNode: XNode): import('./types').TabStop[] {
  const out: import('./types').TabStop[] = []
  const walk = (n: XNode): void => {
    for (const c of childrenOf(n)) {
      const name = nameOf(c)
      if (name === 'w:pPr') continue
      if (name === 'w:ptab') {
        const a = attrsOf(c)
        const align = a['w:alignment']
        if (align !== 'center' && align !== 'right') continue
        const stop: import('./types').TabStop = {
          pos: align === 'center' ? 50 : 100,
          val: align,
          rel: 'margin',
        }
        const leader = a['w:leader']
        if (
          leader === 'dot' ||
          leader === 'hyphen' ||
          leader === 'underscore' ||
          leader === 'heavy' ||
          leader === 'middleDot'
        ) {
          stop.leader = leader
        }
        out.push(stop)
      } else walk(c)
    }
  }
  walk(pNode)
  return out
}

/**
 * True when every field in the paragraph is an XE (index entry) marker.
 * Multi-fragment instructions or fldSimple fields fail the check, so anything
 * unusual falls back to the protected-passthrough path.
 */
/** paragraphs whose only fields are XE / REF stay editable (extractRuns round-trips them) */
/** Simple instructions foldable into an editable inline-field run (the cached result is the display text) */
/**
 * How the two ends of a link field reach the run reader: each end is handed
 * over as a closed field of its own carrying this instruction, so a result
 * that runs across paragraphs reads as ordinary content between two markers.
 * It is never written to a file.
 */
export const LINK_MARK_INSTR_RE = /^\s*GENOFFICE\.LINK(BEGIN|END)(?: ([\s\S]*))?$/

export const SIMPLE_INLINE_FIELD_RE =
  /^\s*(DATE|TIME|CREATEDATE|SAVEDATE|NUMPAGES|FILENAME|AUTHOR|PAGEREF|NOTEREF|PAGE)\b/

/** Word's formula field (`=SUM(ABOVE)`): read where a paragraph's runs are, as in a table cell */
export const FORMULA_FIELD_RE = /^\s*=/

/** a citation of a source in the document's sources part: its cached result is the citation as styled */
export const CITATION_FIELD_RE = /^\s*CITATION\s+\S/

/**
 * What stands for a field Word keeps without a result (a NEXT, a SKIPIF): the
 * run needs a character to carry the field, and this one takes no room. It is
 * never written to the file.
 */
export const NO_FIELD_RESULT = '\u200b'

/** the mail-merge rule fields that carry no nested field: the merge works them out, the page shows no result */
export const MERGE_CONTROL_FIELD_RE = /^\s*(?:NEXT|MERGEREC|MERGESEQ|ASK|FILLIN|SET)(?=\s|$)/

/**
 * Mail-merge fields. Word resolves the result from a data source when the user
 * merges, so an unmerged main document usually caches nothing and the display
 * text falls back to the guillemet placeholder. The name is captured quoted
 * (a column header may contain spaces) or bare; switches follow it.
 */
export const MERGEFIELD_INSTR_RE = /^\s*MERGEFIELD\s+(?:"([^"]*)"|(\S+))/

/**
 * The column a nested MERGEFIELD names when it can stand as `«Name»` inside
 * an IF instruction: no switch but Word's own MERGEFORMAT, so writing it back
 * as a bare nested field loses nothing.
 */
export function bareMergeFieldName(instr: string): string | null {
  const m = /^\s*MERGEFIELD\s+(?:"([^"«»]*)"|([^\s"«»\\]+))\s*(?:\\\*\s*MERGEFORMAT\s*)?$/i.exec(
    instr,
  )
  return m ? (m[1] ?? m[2] ?? null) : null
}

/** a mail-merge IF as one instruction: its nested merge fields stand as `«Name»` */
export const MERGE_IF_INSTR_RE = /^\s*IF\s[^«]*«[^»]+»/

/**
 * The mail-merge fields whose `«Name»` operands are written as nested merge
 * fields: Word reads a data column no other way, in a SKIPIF or a NEXTIF as in
 * an IF.
 */
export const MERGE_RULE_INSTR_RE = /^\s*(?:IF|SKIPIF|NEXTIF)\s[^«]*«[^»]+»/

/**
 * True when every IF field of the paragraph is a mail-merge IF the editor can
 * carry as one instruction: top-level, its nested fields all bare MERGEFIELDs
 * sitting in the instruction (the way Word writes `IF «City» = "x" "a" "b"`).
 * Anything else (a PAGE operand, a field in the result) stays byte-preserved.
 */
export function mergeIfsFoldable(xml: string): boolean {
  return scanMergeRules(xml) !== null
}

/** the SET and ASK fields of a paragraph that Word has run */
export interface RanRuleFields {
  /** the bookmarks they hold in their results */
  names: Set<string>
  /** which they are among the paragraph's top-level rule fields, counted from 0 */
  fields: Set<number>
}

/**
 * The SET and ASK fields of the paragraph that hold a bookmark in their
 * result: Word writes the text it gave the bookmark there, under the bookmark
 * itself. Such a bookmark belongs to its field, not to the paragraph.
 */
export function ranRuleFields(xml: string): RanRuleFields {
  const none = { names: new Set<string>(), fields: new Set<number>() }
  if (!xml.includes('<w:bookmarkStart') || !/\b(?:SET|ASK)\s/.test(xml)) return none
  return scanMergeRules(xml) ?? none
}

/** the bookmark a SET or an ASK instruction names */
export const ruleBookmarkName = (instr: string): string | undefined =>
  /^\s*(?:SET|ASK)\s+(?:"([^"]+)"|([^\s"]+))/
    .exec(instr)
    ?.slice(1)
    .find((name) => name)

/** null when a mail-merge rule field of the paragraph cannot fold; else its SET / ASK fields that have run */
function scanMergeRules(xml: string): RanRuleFields | null {
  interface Frame {
    own: string
    inResult: boolean
    parent: Frame | null
    children: number
    ok: boolean
    /** bookmarks opened inside the field: `whole` when in its result, not among its instruction */
    bookmarks: Array<{ name: string; id: string; whole: boolean }>
    /** ids of the bookmarks closed inside the field */
    closed: Set<string>
  }
  const idOf = (tag: string) => /\bw:id="([^"]*)"/.exec(tag)?.[1] ?? ''
  // where Word last edited: it marks no content, and Word puts it anew on every save
  const marksNothing = (name: string) => name === '_GoBack'
  const ran: RanRuleFields = { names: new Set(), fields: new Set() }
  let rules = 0
  const stack: Frame[] = []
  const re =
    /<w:fldChar\b[^>]*>|<w:fldSimple\b|<w:bookmark(?:Start|End)\b[^>]*>|<w:instrText\b[^>]*>([\s\S]*?)<\/w:instrText>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    const top = stack[stack.length - 1]
    if (m[0].startsWith('<w:instrText')) {
      if (top && !top.inResult) top.own += decodeEntities(m[1]!)
      continue
    }
    if (m[0].startsWith('<w:fldSimple')) {
      for (const frame of stack) frame.ok = false
      continue
    }
    if (m[0].startsWith('<w:bookmarkStart')) {
      const name = decodeEntities(/\bw:name="([^"]*)"/.exec(m[0])?.[1] ?? '')
      if (top && !marksNothing(name))
        top.bookmarks.push({ name, id: idOf(m[0]), whole: top.inResult })
      continue
    }
    if (m[0].startsWith('<w:bookmarkEnd')) {
      if (top) top.closed.add(idOf(m[0]))
      continue
    }
    const type = /\bw:fldCharType\s*=\s*["'](begin|separate|end)["']/.exec(m[0])?.[1]
    if (type === 'begin') {
      if (top) {
        top.children++
        // a field in the IF's result, or one nested deeper than its operands
        if (top.inResult || top.parent) for (const frame of stack) frame.ok = false
      }
      stack.push({
        own: '',
        inResult: false,
        parent: top ?? null,
        children: 0,
        ok: true,
        bookmarks: [],
        closed: new Set(),
      })
    } else if (type === 'separate') {
      if (top) top.inResult = true
    } else if (type === 'end') {
      const frame = stack.pop()
      if (!frame) continue
      if (frame.parent) {
        if (bareMergeFieldName(frame.own) === null) frame.parent.ok = false
      } else if (/^\s*(?:IF|SKIPIF|NEXTIF)\b/.test(frame.own)) {
        if (!frame.ok || frame.children === 0 || /[«»]/.test(frame.own)) return null
      } else if (MERGE_CONTROL_FIELD_RE.test(frame.own)) {
        if (frame.children > 0) return null
        const nth = rules++
        if (frame.bookmarks.length === 0) continue
        // a SET or an ASK Word has run keeps its bookmark in the result: only the
        // one it names, opened there and closed with the result, is the field's own.
        // The end of a bookmark opened ahead of the field is no mark of the field's
        const [mark] = frame.bookmarks
        const own =
          frame.bookmarks.length === 1 && mark.whole && mark.name === ruleBookmarkName(frame.own)
        // closed right behind the field's last character: the same text is under it
        const closesBehind = () =>
          new RegExp(`^\\s*</w:r>\\s*<w:bookmarkEnd\\b[^>]*\\bw:id="${mark.id}"`).test(
            xml.slice(m!.index + m![0].length),
          )
        if (!own || !(frame.closed.has(mark.id) || closesBehind())) return null
        ran.names.add(mark.name)
        ran.fields.add(nth)
      }
    }
  }
  return ran
}

/** every fldChar closes inside the paragraph: a stray end (the last TOC entry
 *  carries the TOC field's end) or an unclosed begin must stay byte-preserved */
export function fieldCharsBalanced(xml: string): boolean {
  let depth = 0
  const re = /<w:fldChar\b[^>]*\bw:fldCharType=(?:"(begin|end)"|'(begin|end)')/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    if ((m[1] ?? m[2]) === 'begin') depth++
    else if (--depth < 0) return false
  }
  return depth === 0
}

/** Zotero (ZOTERO_ITEM/BIBL/TEMP) and Mendeley (CSL_CITATION/CSL_BIBLIOGRAPHY) Word fields.
 * Their cached result is the visible citation/bibliography text. */
export const ZOTERO_INLINE_FIELD_RE =
  /^\s*(?:ADDIN\s+)?(?:ZOTERO_(?:ITEM|BIBL|TEMP)|CSL_(?:ITEM|BIBL|TEMP|CITATION|BIBLIOGRAPHY))\b/i

/** HYPERLINK "url" (optional \o "tip"): the only field form folded into an editable link run;
 * any other switch (\l bookmark, \t frame...) keeps the protected-passthrough path */
export function convertibleHyperlink(instr: string): { href: string; tooltip?: string } | null {
  const m = /^\s*HYPERLINK\s+"([^"\\]+)"\s*(?:\\o\s+"([^"]*)"\s*)?$/.exec(
    decodeNumericCharRefs(instr),
  )
  if (!m) return null
  return { href: m[1], ...(m[2] ? { tooltip: m[2] } : {}) }
}

/** every field instruction is EMBED/LINK (the object-field forms of legacy OLE) */
export function onlyOleFields(xml: string): boolean {
  if (xml.includes('<w:fldSimple')) return false
  const instrs = fieldInstructions(xml)
  if (instrs.length === 0) return false
  return instrs.every((text) => /^\s*(EMBED|LINK)\b/.test(text))
}

function fieldsNested(xml: string): boolean {
  let depth = 0
  const re = /<w:fldChar\b[^>]*\bw:fldCharType=["'](begin|end)["']/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    if (m[1] === 'begin') {
      if (++depth > 1) return true
    } else depth--
  }
  return false
}

/** Complex-field instructions, one string per field: Word splits a long
 * instruction (Mendeley/Zotero JSON) over several w:instrText runs, so the
 * fragments must be joined before any instruction regex sees them. Nested
 * fields contribute their own entry. A tracked-deleted field carries its
 * instruction in w:delInstrText — the same string for classification. */
export function fieldInstructions(xml: string): string[] {
  const out: string[] = []
  const stack: { text: string; inResult: boolean }[] = []
  const re =
    /<w:fldChar\b[^>]*>|<w:(?:instrText|delInstrText)\b[^>]*>([\s\S]*?)<\/w:(?:instrText|delInstrText)>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    if (/^<w:(?:instrText|delInstrText)/.test(m[0])) {
      const top = stack[stack.length - 1]
      if (top && !top.inResult) top.text += decodeEntities(m[1])
      else if (!top) out.push(decodeEntities(m[1]))
      continue
    }
    const type = /\bw:fldCharType\s*=\s*["'](begin|separate|end)["']/.exec(m[0])?.[1]
    if (type === 'begin') stack.push({ text: '', inResult: false })
    else if (type === 'separate') {
      const top = stack[stack.length - 1]
      if (top) top.inResult = true
    } else if (type === 'end') {
      const top = stack.pop()
      if (top) out.push(top.text)
    }
  }
  for (const open of stack) out.push(open.text)
  return out
}

/** every w:del holding a deleted field instruction wraps the field's whole
 * begin..end span, as Word writes it (a field is deleted as one unit): a
 * partially deleted field — its end still live — cannot fold into one run and
 * must stay byte-preserved */
function deletedFieldsWhole(xml: string): boolean {
  for (const del of xml.match(/<w:del(?:\s[^>]*)?(?<!\/)>[\s\S]*?<\/w:del>/g) ?? []) {
    if (!del.includes('<w:delInstrText')) continue
    // a deletion holding part of an instruction but no field of its own is an edit
    // inside a live field code
    if (!/<w:fldChar\b[^>]*\bw:fldCharType\s*=\s*["']begin["']/.test(del)) return false
    if (!fieldCharsBalanced(del)) return false
  }
  return true
}

/** Folding a field into one run loses deletions of individual result runs.
 * Keep these paragraphs on the XML revision path until those deletions resolve. */
function hasDeletionInsideField(xml: string): boolean {
  if (!/<w:del(?=[\s/>])/.test(xml)) return false
  const tags =
    /<w:fldChar\b[^>]*\bw:fldCharType\s*=\s*["'](begin|end)["'][^>]*>|<(\/?w:fldSimple)(?=[\s/>])[^>]*>|<w:del(?=[\s/>])[^>]*>/g
  let complexDepth = 0
  let simpleDepth = 0
  for (const [tag, charType, simple] of xml.matchAll(tags)) {
    if (charType) complexDepth += charType === 'begin' ? 1 : -1
    else if (simple === '/w:fldSimple') simpleDepth--
    else if (simple) {
      if (!tag.endsWith('/>')) simpleDepth++
    } else if (!tag.endsWith('/>') && (complexDepth > 0 || simpleDepth > 0)) return true
  }
  return false
}

export function onlyXeFields(xml: string): boolean {
  // fldSimple instructions fold too (extractRuns turns XE / REF / simple
  // fields into the same runs as the fldChar form); one without w:instr can't
  const simple = [...xml.matchAll(/<w:fldSimple\b([^>]*)>/g)].map(
    (m) => /\bw:instr="([^"]*)"/.exec(m[1])?.[1],
  )
  if (simple.some((instr) => instr === undefined)) return false
  const instrs = fieldInstructions(xml)
  if (instrs.length === 0 && simple.length === 0) return false
  if (!fieldCharsBalanced(xml)) return false
  if (!deletedFieldsWhole(xml) || hasDeletionInsideField(xml)) return false
  // an instruction-less field stays editable unless it nests another field,
  // which the empty-instruction run could not carry through a save
  const nested = fieldsNested(xml)
  if (nested && instrs.some((text) => text.trim() === '')) return false
  const simpleOk = simple.every((raw) => {
    const text = decodeEntities(raw!)
    return (
      /^\s*(?:XE|TA|TC)[\s"\\]/.test(text) ||
      /^\s*REF\s/.test(text) ||
      SIMPLE_INLINE_FIELD_RE.test(text) ||
      MERGEFIELD_INSTR_RE.test(text)
    )
  })
  if (!simpleOk) return false
  let checkboxInstrs = 0
  const mergeIfs = mergeIfsFoldable(xml)
  const ok = instrs.every((text) => {
    if (/^\s*FORMCHECKBOX\s*$/.test(text)) {
      checkboxInstrs++
      return true
    }
    return (
      text.trim() === '' ||
      /^\s*(?:XE|TA|TC)[\s"\\]/.test(text) ||
      LINK_MARK_INSTR_RE.test(text) ||
      /^\s*REF\s/.test(text) ||
      ZOTERO_INLINE_FIELD_RE.test(text) ||
      SIMPLE_INLINE_FIELD_RE.test(text) ||
      (!nested && FORMULA_FIELD_RE.test(text)) ||
      MERGEFIELD_INSTR_RE.test(text) ||
      CITATION_FIELD_RE.test(text) ||
      (mergeIfs &&
        (/^\s*(?:IF|SKIPIF|NEXTIF)\b/.test(text) || MERGE_CONTROL_FIELD_RE.test(text))) ||
      convertibleHyperlink(text) !== null ||
      // enclosed and combined characters fold into one run that writes the field back
      eqLayoutOf(text) !== null
    )
  })
  if (!ok) return false
  // a FORMCHECKBOX without its w:checkBox definition can't fold into a glyph
  // run; keep the paragraph on the byte-preserving passthrough path instead
  // of silently dropping the field on save
  const checkBoxDefs = (xml.match(/<w:checkBox[\s/>]/g) ?? []).length
  return checkboxInstrs <= checkBoxDefs
}

/** Checked state of a FORMCHECKBOX begin run (w:fldChar/w:ffData/w:checkBox):
 * w:checked wins over w:default; either element without w:val means true */
export function checkboxStateOf(beginRun: XNode | null): { checked: boolean } | null {
  if (!beginRun) return null
  const ffData = findChild(findChild(beginRun, 'w:fldChar') ?? {}, 'w:ffData')
  const box = ffData ? findChild(ffData, 'w:checkBox') : undefined
  if (!box) return null
  const state = findChild(box, 'w:checked') ?? findChild(box, 'w:default')
  if (!state) return { checked: false }
  const val = attrsOf(state)['w:val']
  return { checked: isOn(val) }
}

/**
 * Twips attributes a w:ind specifies (hanging as a negative firstLine). Explicit
 * zeros are kept: in Word a direct or child-style 0 cancels that component's
 * inherited value (a style firstLine, a Normal left, a numbering-level left).
 */
export function indentTwipsOf(ind: XNode): { left?: number; right?: number; firstLine?: number } {
  const a = attrsOf(ind)
  const out: { left?: number; right?: number; firstLine?: number } = {}
  const left = parseInt(a['w:left'] ?? a['w:start'] ?? '', 10)
  if (Number.isFinite(left)) out.left = left
  const right = parseInt(a['w:right'] ?? a['w:end'] ?? '', 10)
  if (Number.isFinite(right)) out.right = right
  const firstLine = parseInt(a['w:firstLine'] ?? '', 10)
  const hanging = parseInt(a['w:hanging'] ?? '', 10)
  if (hanging > 0) out.firstLine = -hanging
  else if (firstLine > 0) out.firstLine = firstLine
  else if (Number.isFinite(firstLine) || Number.isFinite(hanging)) out.firstLine = 0
  return out
}

/**
 * Character-unit attributes a w:ind specifies. Zeros are kept: Word writes
 * `w:firstLineChars="0"` next to an absolute `w:firstLine` to say the indent is
 * NOT character-based, and such a zero also cancels a *Chars inherited from
 * the style chain (probed) — see mergeCharIndents / activeCharIndents.
 */
export function charIndentsOf(ind: XNode | undefined): CharIndents | undefined {
  if (!ind) return undefined
  const a = attrsOf(ind)
  const num = (v: string | undefined): number | undefined => {
    const n = parseInt(v ?? '', 10)
    return Number.isFinite(n) ? n : undefined
  }
  const chars: CharIndents = {}
  const left = num(a['w:leftChars'] ?? a['w:startChars'])
  if (left !== undefined) chars.left = left
  const right = num(a['w:rightChars'] ?? a['w:endChars'])
  if (right !== undefined) chars.right = right
  const firstLine = num(a['w:firstLineChars'])
  if (firstLine !== undefined && firstLine >= 0) chars.firstLine = firstLine
  const hanging = num(a['w:hangingChars'])
  if (hanging !== undefined && hanging >= 0) chars.hanging = hanging
  return Object.keys(chars).length > 0 ? chars : undefined
}

/**
 * Layer one w:ind's character-unit attributes over inherited ones the way Word
 * resolves a style chain and direct formatting (Word for Mac probe, 2026-09-02):
 * a *Chars attribute — zero included — replaces the inherited value of its
 * component, a twips attribute never does (a child style's or paragraph's
 * twips-only w:firstLine / w:left leaves an inherited firstLineChars /
 * leftChars in force). firstLineChars and hangingChars are one component, the
 * special indent: setting either replaces both.
 */
export function mergeCharIndents(
  base: CharIndents | undefined,
  over: CharIndents | undefined,
): CharIndents | undefined {
  if (!base) return over
  if (!over) return base
  const merged: CharIndents = { ...base }
  if (over.left !== undefined) merged.left = over.left
  if (over.right !== undefined) merged.right = over.right
  if (over.firstLine !== undefined || over.hanging !== undefined) {
    delete merged.firstLine
    delete merged.hanging
    if (over.firstLine !== undefined) merged.firstLine = over.firstLine
    if (over.hanging !== undefined) merged.hanging = over.hanging
  }
  return merged
}

/** the character indents that lay out: an explicit zero means "absolute" and drops out */
export function activeCharIndents(chars: CharIndents | undefined): CharIndents | undefined {
  if (!chars) return undefined
  const active: CharIndents = {}
  if (chars.left) active.left = chars.left
  if (chars.right) active.right = chars.right
  if (chars.firstLine) active.firstLine = chars.firstLine
  if (chars.hanging) active.hanging = chars.hanging
  return Object.keys(active).length > 0 ? active : undefined
}

/** twips of one "character" for each family of character-unit indents */
export interface CharUnits {
  /** w:firstLineChars / w:hangingChars: the paragraph's first text run — its font
   *  size plus its letter spacing (plus the section's character-grid pitch delta) */
  run: number
  /** w:leftChars / w:rightChars: the default paragraph style's (Normal) font size —
   *  whatever the paragraph's own style or runs say (plus the grid delta) */
  normal: number
}

/**
 * Fold character-unit indents into the twips fields of a paragraph format,
 * the way Word lays them out (Word for Mac probe, 2026-09-02):
 *
 * - a nonzero *Chars attribute supersedes its twips twin (firstLineChars over
 *   firstLine, leftChars over left, rightChars over right), and a character
 *   special indent beats a twips one of the other kind (firstLineChars over
 *   w:hanging); between two character specials hanging wins, as with twips;
 * - firstLineChars/hangingChars scale with the first text run's size (a 10pt
 *   first run in a 20pt paragraph gives a 10pt unit; the paragraph mark's size
 *   never counts), leftChars/rightChars with the Normal style's size;
 * - once leftChars or hangingChars is present the left edge is in "character
 *   mode": leftChars is the position of the first line (Word's dialog "Left"),
 *   the body lines sit `hanging` further in — hangingChars, else the twips
 *   w:hanging — and a twips w:left is ignored even when leftChars is absent.
 *   firstLineChars alone keeps a twips w:left as the body indent.
 */
export function resolveCharIndents(
  format: ParaFormat | undefined,
  chars: CharIndents,
  units: CharUnits,
): ParaFormat {
  const f: ParaFormat = { ...(format ?? {}) }
  const twips = (hundredths: number, unit: number) => Math.round((hundredths / 100) * unit)
  const twipsHanging =
    f.indentFirstLine !== undefined && f.indentFirstLine < 0 ? -f.indentFirstLine : 0
  const twipsFirst =
    f.indentFirstLine !== undefined && f.indentFirstLine > 0 ? f.indentFirstLine : 0
  const hanging =
    chars.hanging !== undefined
      ? twips(chars.hanging, units.run)
      : chars.firstLine !== undefined
        ? 0
        : twipsHanging
  const firstLine =
    hanging > 0 ? 0 : chars.firstLine !== undefined ? twips(chars.firstLine, units.run) : twipsFirst
  if (chars.left !== undefined || chars.hanging !== undefined) {
    const uiLeft = chars.left !== undefined ? twips(chars.left, units.normal) : 0
    f.indentLeft = uiLeft + hanging
  }
  if (hanging > 0) f.indentFirstLine = -hanging
  else if (firstLine > 0) f.indentFirstLine = firstLine
  else if (f.indentFirstLine) delete f.indentFirstLine
  if (chars.right !== undefined) f.indentRight = twips(chars.right, units.normal)
  return f
}

/**
 * w:sz governing a run-less paragraph's line height: the paragraph-mark rPr
 * (pPr/w:rPr), else the last break run's rPr. A run holding nothing (an empty
 * w:t, a page-break hint) never sizes the line (Word probe 2026-11-26: sz 40 / sz 4 empty
 * runs under an 11pt mark lay the 11pt line, in a cell too).
 */
function isEmptyRun(r: XNode): boolean {
  return childrenOf(r).every((c) => {
    const name = nameOf(c)
    return (
      name === 'w:rPr' || name === 'w:lastRenderedPageBreak' || (name === 'w:t' && textOf(c) === '')
    )
  })
}

export function emptyParaSizeHalfPoints(
  pNode: XNode,
  pPr: XNode | undefined,
  markOnly = false,
  csSizeHalfPoints?: number,
): number | undefined {
  // an rtl mark is sized by its Cs twin, the chain's szCs when it has none (Word:
  // a `<w:sz 36/><w:rtl/>` mark under a szCs=24 style lays a 12pt empty line)
  const bidi = pPr ? onOffOf(pPr, 'w:bidi') === true : false
  const sizeOf = (rPr: XNode | undefined, isMark = false): string | undefined => {
    if (!rPr) return undefined
    if ((isMark && bidi) || onOffOf(rPr, 'w:rtl') === true) {
      return (
        attrsOf(findChild(rPr, 'w:szCs') ?? {})['w:val'] ??
        (csSizeHalfPoints !== undefined ? String(csSizeHalfPoints) : undefined)
      )
    }
    return attrsOf(findChild(rPr, 'w:sz') ?? {})['w:val']
  }
  let sz = pPr ? sizeOf(findChild(pPr, 'w:rPr'), true) : undefined
  if (!sz && !markOnly) {
    for (const r of findChildren(pNode, 'w:r')) {
      if (isEmptyRun(r)) continue
      const v = sizeOf(findChild(r, 'w:rPr'))
      if (v) sz = v
    }
  }
  const n = sz ? parseInt(sz, 10) : NaN
  return Number.isFinite(n) && n > 0 ? n : undefined
}

/**
 * w:rFonts governing a run-less paragraph's line height: same sources as
 * emptyParaSizeHalfPoints — Word lays the empty line with the mark's face
 * metrics, not the document default face.
 */
export function emptyParaMarkFont(
  pNode: XNode,
  pPr: XNode | undefined,
  themeFonts?: ThemeFonts | null,
  markOnly = false,
): string | undefined {
  const pick = (rPr: XNode | undefined): string | undefined => {
    const a = attrsOf(findChild(rPr ?? {}, 'w:rFonts') ?? {})
    // Latin slots follow theme refs (an empty-cs majorBidi mark sizes the line in Times);
    // an East Asian slot alone leaves the inherited Latin face in charge (Word probe
    // 2026-09-05: a DengXian-only mark lays its line with the ascii face)
    const rf = themedRFonts(a, themeFonts)
    return rf.ascii
  }
  let font = pPr ? pick(findChild(pPr, 'w:rPr')) : undefined
  if (!font && !markOnly) {
    for (const r of findChildren(pNode, 'w:r')) {
      if (isEmptyRun(r)) continue
      const v = pick(findChild(r, 'w:rPr'))
      if (v) font = v
    }
  }
  return font
}

const SPACE_ONLY_RE = /^[ \u00a0\u3000]+$/

/**
 * Space-only runs never size a line (Word probe 2026-09-11: a 2pt/4pt/17pt
 * space paragraph lays out exactly like an 11pt text line, sized by the mark),
 * so such a paragraph takes the empty-paragraph mark rules, mark rPr only.
 */
export function spaceOnlyRuns(runs: ReadonlyArray<{ text: string }>): boolean {
  return runs.length > 0 && runs.every((r) => SPACE_ONLY_RE.test(r.text))
}

const BREAK_ONLY_RE = /^[\f\v \u00a0\u3000]*$/

/** every run is page/column breaks (\f / \v) or spaces, at least one break */
export function breakOnlyRuns(runs: ReadonlyArray<{ text: string }>): boolean {
  return runs.every((r) => BREAK_ONLY_RE.test(r.text)) && runs.some((r) => /[\f\v]/.test(r.text))
}

export const IMAGE_RUN_CHILDREN = new Set([
  'w:drawing',
  'w:pict',
  'w:object',
  'mc:AlternateContent',
])

/** synthetic single-picture runs (rPr copied into each) in document order */
export function splitImageRun(rNode: XNode): XNode[] {
  const attrs = rNode[':@']
  const rPr = findChild(rNode, 'w:rPr')
  const parts: XNode[][] = []
  let current: XNode[] = rPr ? [rPr] : []
  for (const child of childrenOf(rNode)) {
    if (nameOf(child) === 'w:rPr') continue
    current.push(child)
    if (IMAGE_RUN_CHILDREN.has(nameOf(child) ?? '')) {
      parts.push(current)
      current = rPr ? [rPr] : []
    }
  }
  if (current.length > (rPr ? 1 : 0)) parts.push(current)
  return parts.map((children) => ({ 'w:r': children, ...(attrs ? { ':@': attrs } : {}) }))
}

/**
 * A run mixing w:sym with other text keeps each symbol in a run of its own
 * (rPr copied), so the glyph renders in its symbol font: Run.sym is singular.
 */
export function splitSymRun(rNode: XNode): XNode[] {
  const kids = childrenOf(rNode).filter((c) => nameOf(c) !== 'w:rPr')
  if (kids.length < 2 || !kids.some((c) => nameOf(c) === 'w:sym')) return [rNode]
  const attrs = rNode[':@']
  const rPr = findChild(rNode, 'w:rPr')
  const parts: XNode[][] = []
  let current: XNode[] = []
  for (const child of kids) {
    if (nameOf(child) === 'w:sym') {
      if (current.length > 0) parts.push(current)
      parts.push([child])
      current = []
    } else current.push(child)
  }
  if (current.length > 0) parts.push(current)
  return parts.map((children) => ({
    'w:r': rPr ? [rPr, ...children] : children,
    ...(attrs ? { ':@': attrs } : {}),
  }))
}

/** exact <w:ruby> fragments in document order (w:ruby has no attributes and cannot nest) */
export function rubyFragmentsOf(xml: string): string[] {
  return xml.match(/<w:ruby>[\s\S]*?<\/w:ruby>/g) ?? []
}

/** concatenated w:t text of the runs inside a ruby part (w:rubyBase / w:rt) */
export function rubyPartText(rubyNode: XNode, part: 'w:rubyBase' | 'w:rt'): string {
  const partNode = findChild(rubyNode, part)
  if (!partNode) return ''
  let text = ''
  for (const r of childrenOf(partNode)) {
    if (nameOf(r) !== 'w:r') continue
    for (const c of childrenOf(r)) {
      if (nameOf(c) === 'w:t') text += decodeNumericCharRefs(textOf(c))
    }
  }
  return text
}

/** Word's face for an East Asian theme slot whose typeface is empty (<a:ea typeface=""/>) */
export const EMPTY_EA_THEME_FONT = 'DengXian'

/** empty EA slot faces by settings.xml w:themeFontLang w:eastAsia (zh-CN / missing → DengXian) */
const EMPTY_EA_SLOT_BY_LANG: Record<string, { major: string; minor: string }> = {
  ja: { major: 'Yu Gothic', minor: 'Yu Mincho' },
  // Word probe + fontTable: ko-KR empty EA slot substitutes Malgun Gothic
  ko: { major: 'Malgun Gothic', minor: 'Malgun Gothic' },
}

/** themeFontLang w:eastAsia → theme script-table tag (<a:font script=…>) */
const EA_LANG_SCRIPT: Record<string, string> = {
  ko: 'Hang',
  ja: 'Jpan',
  zh: 'Hans',
  'zh-cn': 'Hans',
  'zh-sg': 'Hans',
  'zh-tw': 'Hant',
  'zh-hk': 'Hant',
  'zh-mo': 'Hant',
}

/** themeFontLang w:bidi → theme script-table tag (<a:font script=…>) */
const BIDI_LANG_SCRIPT: Record<string, string> = {
  ar: 'Arab',
  fa: 'Arab',
  ur: 'Arab',
  ps: 'Arab',
  ug: 'Arab',
  he: 'Hebr',
  yi: 'Hebr',
  th: 'Thai',
  syr: 'Syrc',
  dv: 'Thaa',
  hi: 'Deva',
  mr: 'Deva',
  ne: 'Deva',
  bn: 'Beng',
  pa: 'Guru',
  gu: 'Gujr',
  ta: 'Taml',
  te: 'Telu',
  kn: 'Knda',
  ml: 'Mlym',
  si: 'Sinh',
  km: 'Khmr',
  lo: 'Laoo',
  bo: 'Tibt',
  my: 'Mymr',
  am: 'Ethi',
  ti: 'Ethi',
  ka: 'Geor',
  hy: 'Armn',
  mn: 'Mong',
}

/** Word's face for an empty complex-script theme slot (<a:cs typeface=""/>): the font
 * group's script-table entry for themeFontLang w:bidi, else Times New Roman (Word probe
 * 2026-09-03: majorBidi → Times New Roman with or without a bidi lang; minorBidi →
 * the minorFont Arab entry under bidi=ar-SA, Times New Roman without one) */
function emptyCsSlotFont(fonts: ThemeFonts, csRef: string): string {
  const lang = fonts.bidiLang?.toLowerCase().split('-')[0]
  const script = lang ? BIDI_LANG_SCRIPT[lang] : undefined
  const table = csRef === 'majorBidi' ? fonts.majorScripts : fonts.minorScripts
  return (script ? table?.[script] : undefined) ?? 'Times New Roman'
}

function emptyEaSlotFont(fonts: ThemeFonts, eaRef: string | undefined): string {
  return themeLangEaSlotFont(fonts, eaRef) ?? EMPTY_EA_THEME_FONT
}

/** theme script-table face (<a:font script=…>) of the font group for themeFontLang
 * w:eastAsia. Word lays an EA theme slot with this face whenever the table names one,
 * over the literal <a:ea> typeface (Word probe 2026-11-03: a:ea Batang + Hang Malgun
 * under ko-KR -> Malgun, the reverse -> Batang, no table -> the literal; a:ea MS Mincho
 * + Jpan Yu Mincho under ja-JP -> Yu Mincho). */
export function themeScriptEaFont(
  fonts: ThemeFonts,
  eaRef: string | undefined,
): string | undefined {
  const full = fonts.eaLang?.toLowerCase()
  if (!full || (eaRef !== 'majorEastAsia' && eaRef !== 'minorEastAsia')) return undefined
  const script = EA_LANG_SCRIPT[full] ?? EA_LANG_SCRIPT[full.split('-')[0]]
  const table = eaRef === 'majorEastAsia' ? fonts.majorScripts : fonts.minorScripts
  return (script ? table?.[script] : undefined) || undefined
}

/** empty-EA-slot face themeFontLang specifically resolves (theme script table first,
 * then the probed per-language defaults); undefined = only the generic DengXian applies */
export function themeLangEaSlotFont(
  fonts: ThemeFonts,
  eaRef: string | undefined,
): string | undefined {
  const fromScript = themeScriptEaFont(fonts, eaRef)
  if (fromScript) return fromScript
  const lang = fonts.eaLang?.toLowerCase().split('-')[0]
  const byLang = lang ? EMPTY_EA_SLOT_BY_LANG[lang] : undefined
  return byLang ? (eaRef === 'majorEastAsia' ? byLang.major : byLang.minor) : undefined
}

/** BUILT_IN_THEME_FONTS under the document's w:themeFontLang */
export function builtInThemeFonts(lang?: Pick<ThemeFonts, 'eaLang' | 'bidiLang'>): ThemeFonts {
  return {
    ...BUILT_IN_THEME_FONTS,
    ...(lang?.eaLang ? { eaLang: lang.eaLang } : {}),
    ...(lang?.bidiLang ? { bidiLang: lang.bidiLang } : {}),
  }
}

/** w:rFonts with theme references resolved: theme attrs supersede same-slot literal
 * values (ECMA-376 §17.3.2.26). Unresolvable references fall back to the literal,
 * except an empty eastAsia theme slot: Word keeps the theme's authority and renders
 * the theme language's default face, never the leftover literal name (eaSlotEmpty marks this).
 * A filled EA slot still yields to the script table's themeFontLang face (themeScriptEaFont). */
export function themedRFonts(
  attrs: Record<string, string | undefined>,
  docFonts: ThemeFonts | null | undefined,
): {
  ascii?: string
  hAnsi?: string
  eastAsia?: string
  cs?: string
  eaSlotEmpty?: boolean
  themed?: { ascii?: boolean; hAnsi?: boolean; eastAsia?: boolean }
} {
  const fonts = docFonts ?? BUILT_IN_THEME_FONTS
  const themeVal = (ref: string | undefined): string | undefined => {
    if (!ref || !fonts) return undefined
    switch (ref) {
      case 'majorAscii':
      case 'majorHAnsi':
        return fonts.major || undefined
      case 'minorAscii':
      case 'minorHAnsi':
        return fonts.minor || undefined
      case 'majorEastAsia':
        return fonts.majorEastAsia || undefined
      case 'minorEastAsia':
        return fonts.eastAsia || undefined
      case 'majorBidi':
        return fonts.majorCs || undefined
      case 'minorBidi':
        return fonts.minorCs || undefined
      default:
        return undefined
    }
  }
  const eaRef = attrs['w:eastAsiaTheme']
  const literalEa = themeVal(eaRef)
  const eaSlotEmpty =
    !literalEa && !!fonts && (eaRef === 'majorEastAsia' || eaRef === 'minorEastAsia')
  const themedEa = literalEa && fonts ? (themeScriptEaFont(fonts, eaRef) ?? literalEa) : literalEa
  // an empty cs or EA slot likewise keeps the theme's authority over the
  // literal: a Latin slot pointing at minorEastAsia renders the language
  // default EA face (Word probe 2026-09-17: MS Mincho digits under ja-JP)
  const themedOrEmptySlot = (ref: string | undefined): string | undefined => {
    const themed = themeVal(ref)
    if (!fonts) return themed
    if (themed) return themeScriptEaFont(fonts, ref) ?? themed
    if (ref === 'majorBidi' || ref === 'minorBidi') return emptyCsSlotFont(fonts, ref)
    if (ref === 'majorEastAsia' || ref === 'minorEastAsia') return emptyEaSlotFont(fonts, ref)
    return undefined
  }
  const themedAscii = themedOrEmptySlot(attrs['w:asciiTheme'])
  const themedHAnsi = themedOrEmptySlot(attrs['w:hAnsiTheme'])
  return {
    ascii: themedAscii ?? attrs['w:ascii'],
    hAnsi: themedHAnsi ?? attrs['w:hAnsi'],
    eastAsia: themedEa ?? (eaSlotEmpty ? emptyEaSlotFont(fonts!, eaRef) : attrs['w:eastAsia']),
    cs: themedOrEmptySlot(attrs['w:cstheme']) ?? attrs['w:cs'],
    ...(eaSlotEmpty ? { eaSlotEmpty } : {}),
    themed: {
      ascii: themedAscii !== undefined,
      hAnsi: themedHAnsi !== undefined,
      eastAsia: themedEa !== undefined || eaSlotEmpty,
    },
  }
}

/** xml:space="preserve" declared on the part's root element — an inherited XML
 *  scope covering every w:t below it (PDF-to-DOCX converters set it once on
 *  w:document/w:hdr instead of per element; Word honors the inheritance) */
export function partXmlSpacePreserve(partXml: string, rootTag: string): boolean {
  const open = new RegExp(`<${rootTag}(\\s[^>]*)?>`).exec(partXml)?.[1] ?? ''
  return /\sxml:space=(?:"preserve"|'preserve')/.test(open)
}

export function mergeRuns(runs: Run[]): Run[] {
  const merged: Run[] = []
  for (const run of runs) {
    const prev = merged[merged.length - 1]
    if (prev && sameStyle(prev, run)) prev.text += run.text
    else merged.push({ ...run })
  }
  return merged
}

function sameStyle(a: Run, b: Run): boolean {
  // reference markers, index entries, cross-references and inline math are atomic; never merge
  if (a.noteRef || b.noteRef || a.xeTerm !== undefined || b.xeTerm !== undefined) return false
  if (a.refField !== undefined || b.refField !== undefined) return false
  if (a.instrField !== undefined || b.instrField !== undefined) return false
  if (a.sdtCheckboxXml !== undefined || b.sdtCheckboxXml !== undefined) return false
  if (a.math || b.math) return false
  if (a.sym || b.sym) return false
  if (a.ruby || b.ruby) return false
  if (a.eqLayout || b.eqLayout) return false
  if (a.mathTypeFieldXml !== undefined || b.mathTypeFieldXml !== undefined) return false
  if (a.image || b.image) return false
  return (
    (a.rawRPr ?? '') === (b.rawRPr ?? '') &&
    a.styleId === b.styleId &&
    !!a.cs === !!b.cs &&
    !!a.bold === !!b.bold &&
    !!a.italic === !!b.italic &&
    !!a.underline === !!b.underline &&
    !!a.strike === !!b.strike &&
    a.color === b.color &&
    a.sizeHalfPoints === b.sizeHalfPoints &&
    a.font === b.font &&
    a.fontAscii === b.fontAscii &&
    a.metricFace === b.metricFace &&
    a.csFont === b.csFont &&
    a.highlight === b.highlight &&
    a.vertAlign === b.vertAlign &&
    (a.link?.href ?? '') === (b.link?.href ?? '') &&
    (a.link?.rId ?? '') === (b.link?.rId ?? '') &&
    a.link?.anchor === b.link?.anchor &&
    a.link?.history === b.link?.history &&
    a.link?.targetFrame === b.link?.targetFrame &&
    a.link?.docLocation === b.link?.docLocation &&
    (a.link?.plain ?? false) === (b.link?.plain ?? false) &&
    (a.commentIds ?? []).join(',') === (b.commentIds ?? []).join(',') &&
    sameRevision(a.ins, b.ins) &&
    sameRevision(a.del, b.del)
  )
}

function sameRevision(a: RevisionInfo | undefined, b: RevisionInfo | undefined): boolean {
  if (!a || !b) return !a === !b
  return a.author === b.author && a.date === b.date && a.dateUtc === b.dateUtc && a.id === b.id
}

/** ST_Shd pct values that are not the literal digits in the name */
const SHD_PCT_EXACT: Record<string, number> = { pct12: 12.5, pct37: 37.5, pct62: 62.5, pct87: 87.5 }

function blendHex(fg: string, bg: string, ratio: number): string {
  const ch = (hex: string, i: number) => parseInt(hex.slice(i, i + 2), 16)
  const mix = (i: number) =>
    Math.round(ch(fg, i) * ratio + ch(bg, i) * (1 - ratio))
      .toString(16)
      .padStart(2, '0')
  return (mix(0) + mix(2) + mix(4)).toUpperCase()
}

/**
 * w:shd → single display color. Patterns (pctNN, stripes, crosses) approximate
 * as the pattern color blended over the fill at the pattern's ink coverage —
 * Word's actual dot/stripe raster is out of scope for cell backgrounds.
 */
export function shdDisplayFill(
  shd: XNode | undefined,
  theme?: ThemeColors | null,
): string | undefined {
  if (!shd) return undefined
  const a = attrsOf(shd)
  const hex = (v: string | undefined) => {
    const s = v ? stripHash(v) : undefined
    return s && /^[0-9a-fA-F]{6}$/.test(s) ? s : undefined
  }
  // Word re-resolves w:themeFill against the theme; the w:fill hex is only a cache
  const themed = (slot: string, tint: string, shade: string): string | undefined =>
    theme && a[slot]
      ? (resolveThemeColor(a[slot], theme, a[tint], a[shade]) ?? undefined)
      : undefined
  const fill =
    themed('w:themeFill', 'w:themeFillTint', 'w:themeFillShade') ??
    (a['w:fill'] === 'auto' ? undefined : hex(a['w:fill']))
  const val = a['w:val'] ?? 'clear'
  if (val === 'clear' || val === 'nil') return fill
  const ink =
    themed('w:themeColor', 'w:themeTint', 'w:themeShade') ??
    (a['w:color'] === 'auto' ? undefined : hex(a['w:color']))
  return shdPatternDisplay(val, ink, fill)
}

/** the one colour a w:shd pattern shows as: its ink blended over the fill at the pattern's coverage */
export function shdPatternDisplay(
  val: string,
  ink: string | undefined,
  fill: string | undefined,
): string | undefined {
  if (val === 'clear' || val === 'nil') return fill
  if (val === 'solid') return ink ?? '000000'
  let ratio: number | undefined
  if (val.startsWith('pct')) {
    ratio = (SHD_PCT_EXACT[val] ?? Number(val.slice(3))) / 100
    if (!(ratio > 0 && ratio <= 1)) ratio = undefined
  } else if (/stripe|cross/i.test(val)) {
    ratio = val.startsWith('thin') ? 0.25 : 0.5
  }
  if (ratio === undefined) return fill
  return blendHex(ink ?? '000000', fill ?? 'FFFFFF', ratio)
}

/** the pattern of a w:shd and its own colour; undefined for a plain fill */
export function shdPatternOf(shd: XNode): { val: string; color?: string } | undefined {
  const a = attrsOf(shd)
  const val = a['w:val']
  if (!val || val === 'clear' || val === 'nil') return undefined
  const color = a['w:color'] && a['w:color'] !== 'auto' ? stripHash(a['w:color']) : undefined
  return { val, ...(color ? { color } : {}) }
}

/** w:tblStyleRowBandSize of a tblPr (instance or style level); undefined when absent or not positive */
export function rowBandSizeOf(tblPr: XNode | undefined): number | undefined {
  const n = parseInt(
    attrsOf(findChild(tblPr ?? {}, 'w:tblStyleRowBandSize') ?? {})['w:val'] ?? '',
    10,
  )
  return n > 0 ? n : undefined
}

export function tableLookOf(tblPr: XNode | undefined): NonNullable<TableModel['tableLook']> {
  const look = attrsOf(findChild(tblPr ?? {}, 'w:tblLook') ?? {})
  const bits = parseInt(look['w:val'] ?? '', 16)
  const flag = (attr: string, bit: number, dflt: boolean): boolean =>
    look[attr] !== undefined
      ? look[attr] !== '0' && look[attr] !== 'false'
      : Number.isFinite(bits)
        ? (bits & bit) !== 0
        : dflt
  return {
    firstRow: flag('w:firstRow', 0x20, true),
    lastRow: flag('w:lastRow', 0x40, false),
    firstColumn: flag('w:firstColumn', 0x80, true),
    lastColumn: flag('w:lastColumn', 0x100, false),
    bandedRows: !flag('w:noHBand', 0x200, false),
    bandedColumns: !flag('w:noVBand', 0x400, true),
  }
}

/**
 * A table colour's theme reference against the live palette. Word's cached hex
 * stands while it still says the same colour (the resolution here is off by a
 * rounding step at most), so a document on its own theme reads as it always did.
 */
function themedTableHex(
  resolved: string | null | undefined,
  cached: string | undefined,
): string | undefined {
  if (!resolved) return cached
  if (!cached || !/^[0-9a-fA-F]{6}$/.test(cached)) return resolved
  const near = [0, 2, 4].every(
    (i) =>
      Math.abs(parseInt(resolved.slice(i, i + 2), 16) - parseInt(cached.slice(i, i + 2), 16)) <= 2,
  )
  return near ? cached : resolved
}

/** shdDisplayFill for table, row and cell shading: a w:themeFill follows the theme */
export function tableShdFill(
  shd: XNode | undefined,
  theme?: ThemeColors | null,
): string | undefined {
  const cached = shdDisplayFill(shd)
  if (!shd || !theme) return cached
  const a = attrsOf(shd)
  if (!a['w:themeFill'] && !a['w:themeColor']) return cached
  return themedTableHex(shdDisplayFill(shd, theme), cached)
}

function borderLinesOf(
  node: XNode | undefined,
  withInside: true,
  theme?: ThemeColors | null,
): TableBorders | undefined

function borderLinesOf(
  node: XNode | undefined,
  withInside: false,
  theme?: ThemeColors | null,
): CellBorders | undefined

function borderLinesOf(
  node: XNode | undefined,
  withInside: boolean,
  theme?: ThemeColors | null,
): TableBorders | undefined {
  if (!node) return undefined
  const ALIAS: Record<string, keyof TableBorders> = {
    'w:top': 'top',
    'w:left': 'left',
    'w:bottom': 'bottom',
    'w:right': 'right',
    'w:start': 'left',
    'w:end': 'right',
    // the diagonals are cell-level only (CT_TblBorders has no tl2br/tr2bl child)
    ...(withInside
      ? { 'w:insideH': 'insideH', 'w:insideV': 'insideV' }
      : { 'w:tl2br': 'tl2br', 'w:tr2bl': 'tr2bl' }),
  }
  const borders: TableBorders = {}
  for (const [tag, side] of Object.entries(ALIAS)) {
    const child = findChild(node, tag)
    if (!child || borders[side]) continue
    const a = attrsOf(child)
    if (!a['w:val']) continue
    const cached = a['w:color'] ? stripHash(a['w:color']) : undefined
    const color =
      theme && a['w:themeColor']
        ? themedTableHex(
            resolveThemeColor(a['w:themeColor'], theme, a['w:themeTint'], a['w:themeShade']),
            cached,
          )
        : cached
    borders[side] = {
      style: a['w:val'],
      ...(a['w:sz'] ? { szEighths: Number(a['w:sz']) || undefined } : {}),
      ...(color ? { color } : {}),
    }
  }
  return Object.keys(borders).length > 0 ? borders : undefined
}

/**
 * w:pBdr sides of a pPr. Duplicated containers merge per side (later wins);
 * none/nil is an explicit reset (Word writes nil to cancel a style-level side).
 * Theme colors resolve only when a palette is passed (display-only consumers);
 * model consumers keep the literal so raw/model save comparisons still match.
 */
export function paraBorderSidesOf(
  pPr: XNode,
  theme?: ThemeColors | null,
): ParaBorderSides | undefined {
  const pBdrs = findChildren(pPr, 'w:pBdr')
  if (pBdrs.length === 0) return undefined
  const sides: ParaBorderSides = {}
  for (const [side, ch] of [
    ['top', 't'],
    ['bottom', 'b'],
    ['left', 'l'],
    ['right', 'r'],
  ] as const) {
    let el: XNode | undefined
    for (const pBdr of pBdrs) el = findChild(pBdr, `w:${side}`) ?? el
    if (!el) continue
    const a = attrsOf(el)
    const val = a['w:val']
    const line: ParaBorderLine = {}
    if (val === 'none' || val === 'nil') {
      const space = parseInt(a['w:space'] ?? '', 10)
      sides[ch] = Number.isFinite(space) && space > 0 ? { none: true, spacePt: space } : null
      continue
    }
    const themed =
      theme && a['w:themeColor']
        ? resolveThemeColor(a['w:themeColor'], theme, a['w:themeTint'], a['w:themeShade'])
        : undefined
    if (themed) line.color = themed
    else if (a['w:color'] && a['w:color'] !== 'auto') line.color = stripHash(a['w:color'])
    const sz = parseInt(a['w:sz'] ?? '', 10)
    if (Number.isFinite(sz) && sz > 0) line.szPt = sz / 8
    const space = parseInt(a['w:space'] ?? '', 10)
    if (Number.isFinite(space) && space > 0) line.spacePt = space
    if (val && val !== 'single') line.val = val
    if (a['w:shadow'] !== undefined && isOn(a['w:shadow'])) line.shadow = true
    if (a['w:frame'] !== undefined && isOn(a['w:frame'])) line.frame = true
    sides[ch] = line
  }
  return Object.keys(sides).length > 0 ? sides : undefined
}

/** model form of the sides: drawn "tblr" subset + declared look, reset sides apart */
export function paraBordersOf(sides: ParaBorderSides): ParaBorderModel {
  const out: ParaBorderModel = {}
  let borders = ''
  let reset = ''
  const lines: NonNullable<ParaFormat['borderLines']> = {}
  const pad: NonNullable<ParaFormat['borderPad']> = {}
  for (const ch of ['t', 'b', 'l', 'r'] as const) {
    const line = sides[ch]
    if (line === undefined) continue
    if (line === null || line.none) {
      reset += ch
      if (line?.spacePt) pad[ch] = line.spacePt
      continue
    }
    borders += ch
    if (
      line.color !== undefined ||
      line.szPt !== undefined ||
      line.spacePt !== undefined ||
      line.val !== undefined ||
      line.shadow ||
      line.frame
    )
      lines[ch] = line
  }
  if (borders) out.borders = borders
  if (borders && Object.keys(lines).length > 0) out.borderLines = lines
  if (reset) out.borderReset = reset
  if (Object.keys(pad).length > 0) out.borderPad = pad
  return out
}

export type ParaBorderModel = Pick<
  ParaFormat,
  'borders' | 'borderLines' | 'borderReset' | 'borderPad'
>

/**
 * Word merges pBdr per side: every side the direct pPr declares (drawn or reset)
 * wins, the style fills in the rest. Model form for consumers without a style
 * CSS layer (header/footer paragraphs).
 */
export function mergeStyleBorders(
  sides: ParaBorderSides,
  direct: ParaBorderModel | undefined,
): Pick<ParaFormat, 'borders' | 'borderLines' | 'borderPad'> {
  const declared = `${direct?.borders ?? ''}${direct?.borderReset ?? ''}`
  const merged: ParaBorderSides = {}
  for (const ch of ['t', 'b', 'l', 'r'] as const) {
    if (direct?.borders?.includes(ch)) merged[ch] = direct.borderLines?.[ch] ?? {}
    else if (direct?.borderPad?.[ch]) merged[ch] = { none: true, spacePt: direct.borderPad[ch] }
    else if (sides[ch] && !declared.includes(ch)) merged[ch] = sides[ch]
  }
  const { borders, borderLines, borderPad } = paraBordersOf(merged)
  return {
    ...(borders ? { borders } : {}),
    ...(borderLines ? { borderLines } : {}),
    ...(borderPad ? { borderPad } : {}),
  }
}

/** Duplicated border containers (two w:tcBorders in one tcPr etc.): Word merges per side, later wins */
export function mergedBorderLinesOf(
  parent: XNode | undefined,
  tag: string,
  withInside: true,
  theme?: ThemeColors | null,
): TableBorders | undefined

export function mergedBorderLinesOf(
  parent: XNode | undefined,
  tag: string,
  withInside: false,
  theme?: ThemeColors | null,
): CellBorders | undefined

export function mergedBorderLinesOf(
  parent: XNode | undefined,
  tag: string,
  withInside: boolean,
  theme?: ThemeColors | null,
): TableBorders | undefined {
  if (!parent) return undefined
  let merged: TableBorders | undefined
  for (const node of findChildren(parent, tag)) {
    const b = borderLinesOf(node, withInside as true, theme)
    if (b) merged = { ...merged, ...b }
  }
  return merged
}

export function cellMarginsOf(node: XNode | undefined): CellMargins | undefined {
  if (!node) return undefined
  const SIDES: Array<[string, keyof CellMargins]> = [
    ['w:top', 'top'],
    ['w:left', 'left'],
    ['w:bottom', 'bottom'],
    ['w:right', 'right'],
    ['w:start', 'left'],
    ['w:end', 'right'],
  ]
  const m: CellMargins = {}
  for (const [tag, side] of SIDES) {
    const a = attrsOf(findChild(node, tag) ?? {})
    if (a['w:type'] && a['w:type'] !== 'dxa') continue
    const v = Number(a['w:w'])
    if (Number.isFinite(v) && v >= 0 && m[side] === undefined) m[side] = v
  }
  return Object.keys(m).length > 0 ? m : undefined
}

/** Word's substitution face when the East Asian font slot is empty, by w:lang w:eastAsia */
export const EA_LANG_DEFAULT_FONT: Record<string, string> = {
  // Word probe + fontTable: ko-KR empty EA slot substitutes Malgun Gothic, not Batang
  ko: 'Malgun Gothic',
  'ko-kr': 'Malgun Gothic',
  ja: 'MS Mincho',
  'ja-jp': 'MS Mincho',
  'zh-cn': 'SimSun',
  'zh-tw': 'PMingLiU',
  'zh-hk': 'PMingLiU',
}
