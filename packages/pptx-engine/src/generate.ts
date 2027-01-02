/**
 * Phase 3.3 element-level patch generation — regenerating OOXML fragments for
 * dirty elements.
 *
 * Fidelity philosophy (aligned with docx-engine): **no wholesale parse→serialize**
 * (it loses unmodeled attributes: effects/custom geometry/extensions etc.).
 * Instead, **surgical in-place patches** of the original <p:sp> byte slice:
 *   - Text editing (the main scenario): replace each <a:r>'s <a:t> text content in
 *     order, and patch/inject <a:rPr> formatting attributes as needed
 *     (b/i/u/sz + solidFill color).
 *   - Untouched bytes (bodyPr/spPr/geometry/placeholder attributes…) are kept verbatim.
 *
 * Every paragraph is decided on its own: one whose runs still line up with the file's is
 * patched in place, one whose runs were added, removed or moved is written from the model.
 * What happens to one paragraph never costs its neighbours their bytes. Only a change in
 * the number or order of paragraphs rebuilds the whole txBody (outer bytes like spPr stay).
 */
import type {
  SlideElement,
  TextElement,
  TextBody,
  Paragraph,
  ParagraphDefaultRunProps,
  TextRun,
  Transform,
  PPrDirty,
} from './types'
import { escapeXmlText, escapeXmlAttr } from './xml-utils'
import { schemeClrWithAlpha } from './scheme-color'
import { ommlToText } from './omml-text'
import { hasRedactExtIn, redactExtXml, syncRedactExt } from './redaction-xml'
import { patchEffectLstInner, type EffectLstPatch } from './effects-xml'
import {
  MORPH_OPTIONS,
  TRANSITION_DEFAULT_MS,
  TRANSITION_RANDOM_MS,
  TRANSITION_SPEED_ONLY,
  readTransitionElement,
  transitionElement,
  transitionVariantsOf,
  type SlideTransitionKind,
  type SlideTransitionVariant,
} from './transition-kinds'

type BulletModel = NonNullable<Paragraph['bullet']>
/** buSzPts wins over buSzPct (both never round-trip together). */
function bulletSizeXml(b: BulletModel): string {
  if (b.sizePt != null) return `<a:buSzPts val="${clampInt(b.sizePt * 100, 100, 400000)}"/>`
  if (b.sizePct != null) return `<a:buSzPct val="${clampInt(b.sizePct * 1000, 25000, 400000)}"/>`
  return ''
}
/** The glyph element. A picture bullet inherited from the layout/master carries no slide-part
 *  relationship, so nothing is written and the paragraph keeps inheriting the picture. */
function bulletGlyphXml(b: BulletModel): string {
  if (b.type === 'number')
    return `<a:buAutoNum type="${escapeXmlAttr(b.numType ?? 'arabicPeriod')}"${b.startAt != null ? ` startAt="${b.startAt}"` : ''}/>`
  if (b.type === 'blip')
    return b.blipEmbedId
      ? `<a:buBlip><a:blip r:embed="${escapeXmlAttr(b.blipEmbedId)}"/></a:buBlip>`
      : ''
  return `<a:buChar char="${escapeXmlAttr(b.char ?? '•')}"/>`
}

/**
 * In-place patch of a text/shape element's original XML.
 * originalXml = the <p:sp>'s full original byte slice (anchor.originalXml).
 */
export function patchTextElementXml(el: TextElement, originalXml: string): string {
  if (!el.text || !el.text.paragraphs.length) return originalXml
  // a paragraph that moved, came or went: the one now at its position is another's
  const patched =
    !el.textMoved &&
    mapParagraphs(
      originalXml,
      el.text.paragraphs,
      (para, p) =>
        patchParagraph(para, p) ?? keepFieldParagraphProps(generateParagraphXml(p), para),
    )
  return patched || rebuildTxBody(el, originalXml)
}

/**
 * One paragraph with its runs patched in place, or null when the patch cannot write all that
 * the model says about it: the number, the kind or the words of its runs.
 */
function patchParagraph(para: string, p: Paragraph): string | null {
  if (p.keptRuns != null && p.keptRuns < p.runs.length) return null
  const spans = findRunSpans(para)
  const blank = p.runs.every((r) => !r.text && !r.field && !r.rawXml)
  let out = ''
  // an empty run may stand before the mark; what is typed goes into it, the height stays the mark's
  const inMark = blank ? !spans.some((s) => hasWords(para, s)) : !spans.length
  if (p.runs[0]?.paraMark && inMark) {
    const marked = patchParagraphMark(para, p.runs)
    if (marked == null) return null
    out = marked
  } else {
    const pieces = spans.length === p.runs.length ? spans : joinLines(para, spans)
    if (pieces.length !== p.runs.length) return null
    let cursor = 0
    for (const [i, span] of pieces.entries()) {
      const { start, end } = span.first ?? span
      const run = patchRunSpan(para.slice(start, end), span, p.runs[i]!)
      if (run == null) return null
      out += para.slice(cursor, span.start) + run
      cursor = span.end
    }
    out += para.slice(cursor)
    // PowerPoint gives an empty line the height of its mark: that of the text it had
    if (blank && !p.runs.length && /<a:endParaRPr(?:\s+\w|>\s*<a:)/.test(para)) return null
    if (blank && out !== para) {
      const mark = runProps(out).replace(/(<\/?)a:rPr\b/g, '$1a:endParaRPr')
      out = out.replace(/(?:<a:endParaRPr\b[\s\S]*)?(?=<\/a:p>$)/, () => mark)
    }
  }
  // a level the file does not have, with the indent that goes with it
  if (levelOf(para) !== (p.level ?? 0))
    out = patchParagraphPPrXml(out, p, { level: true, indents: !!p.pPrExplicit?.marL })
  // The run patch leaves pPr alone: an explicit model alignment the file does not have (a
  // change made in the editor) goes into algn. Inherited alignments and values the model
  // cannot hold (dist…) are never written.
  const want = p.align && (!p.pPrExplicit || p.pPrExplicit.align) && ALGN_VALUES[p.align]
  return (want && alignParagraph(out, want)) || out
}

/** Whether a run of the file is more than an empty one before the mark of a blank line */
function hasWords(para: string, span: Span): boolean {
  const xml = para.slice(span.start, span.end)
  return span.kind !== 'r' || !!span.raw || /<a:t(?:\s[^>]*)?>[^<]/.test(xml)
}

/** One run patched in place, or null when it is of another kind or its words do not fit in */
function patchRunSpan(xml: string, span: Pick<Span, 'kind' | 'newlineOnly' | 'raw'>, run: TextRun) {
  // sentinel ⇔ <a:br>
  const isBreak = span.kind === 'br' || !!span.newlineOnly
  if (isBreak !== isSoftBreakRun(run) || !!span.raw !== !!run.rawXml) return null
  if (span.kind === 'fld' ? !isSameField(xml, run) : run.field) return null
  // no properties to write the mark into
  if (run.redact && !/<a:rPr\b/.test(xml)) return null
  if (isBreak) return xml
  if (span.raw) return generateRunXml(run)
  // the words need an element to stand in
  if (run.text && !/<a:t[\s/>]/.test(xml)) return null
  const out = patchRun(xml, run)
  if (run.field || !run.text.includes('\n') || out === xml) return out
  // a line break is an element of its own: each line is this run with its own words
  const lines = run.text.split('\n').map((text) => text && patchRun(xml, { ...run, text }))
  return lines.join(`<a:br>${runProps(out)}</a:br>`)
}

/** The <a:rPr> of a run, as it is written */
function runProps(runXml: string): string {
  return /<a:rPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:rPr>)/.exec(runXml)?.[0] ?? ''
}

/** The spans with the lines of one run, as patchRunSpan writes them, taken together again */
function joinLines(para: string, spans: Span[]): Span[] {
  const look = (s: Span) => runProps(para.slice(s.start, s.end))
  const out: Span[] = []
  for (const [i, s] of spans.entries()) {
    const last = out[out.length - 1]
    const text = s.kind === 'r' && !s.raw && !s.newlineOnly
    const afterBreak = text && spans[i - 1]?.kind === 'br'
    if (last && s.kind === 'br' && (last.first || last.kind === 'br')) last.end = s.end
    else if (last && afterBreak && last.kind === 'br')
      out[out.length - 1] = { ...s, start: last.start, first: s }
    else if (last?.first && afterBreak && look(last.first) === look(s)) last.end = s.end
    else out.push({ ...s, ...(text ? { first: s } : {}) })
  }
  return out
}

/** The indent level the paragraph has in the file, as it is read */
function levelOf(para: string): number {
  const pPr = hasOwnPPr(para) ? /<a:pPr\b[^>]*>/.exec(para)![0] : ''
  return Math.min(8, Number(/\slvl\s*=\s*["'](\d+)/.exec(pPr)?.[1] ?? 0))
}

/** Whether a field of the file is still the one the model has at its place */
function isSameField(fldXml: string, run: TextRun): boolean {
  const open = /^<a:fld\b[^>]*>/.exec(fldXml)![0]
  const attr = (name: string) => new RegExp(`\\s${name}="([^"]*)"`).exec(open)?.[1]
  if (open.endsWith('/>')) return false
  return !!run.field && attr('type') === run.field && attr('id') === run.fieldId
}

/**
 * An empty paragraph has no run in the file, only its mark (<a:endParaRPr>), which sets its
 * height. Formatting goes into the mark; typed text becomes a run with the mark's look.
 */
function patchParagraphMark(para: string, runs: TextRun[]): string | null {
  const run = runs[0]!
  const at = para.lastIndexOf('<a:endParaRPr')
  const end = para.lastIndexOf('</a:p>')
  if (at < 0 || runs.length > 1) return null
  const asRun = para.slice(at, end).replace(/(<\/?)a:endParaRPr\b/g, '$1a:rPr')
  if (run.text || run.field || run.rawXml) {
    const typed = patchRunSpan(`<a:r>${asRun.trim()}<a:t></a:t></a:r>`, { kind: 'r' }, run)
    return typed && para.slice(0, at) + typed + para.slice(at)
  }
  const rPr = patchRunProps(`<a:r>${asRun}</a:r>`, run).slice('<a:r>'.length, -'</a:r>'.length)
  return para.slice(0, at) + rPr.replace(/(<\/?)a:rPr\b/g, '$1a:endParaRPr') + para.slice(end)
}

const ALGN_VALUES: Record<string, string> = {
  left: 'l',
  center: 'ctr',
  right: 'r',
  justify: 'just',
}

/** Whether the paragraph has a pPr of its own; one that comes after a field's tag is that field's copy */
function hasOwnPPr(para: string): boolean {
  return /<a:(pPr|fld)\b/.exec(para)?.[1] === 'pPr'
}

/** The paragraph with its pPr algn set to want, or null to leave it as it is */
function alignParagraph(para: string, want: string): string | null {
  // pPr is the first child; whitespace and comments may come before it
  const at = /^<a:p>(?:\s|<!--[\s\S]*?-->)*/.exec(para)![0].length + '<a:pPr'.length
  // the opening tag as name="value" pairs, so a quoted value can hold any character
  const tag = /^<a:pPr((?:\s+[\w:]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*\/?>/.exec(para.slice(at - 6))
  if (!tag) return hasOwnPPr(para) ? null : `<a:p><a:pPr algn="${want}"/>${para.slice(5)}`
  for (const m of tag[1]!.matchAll(/(\s+([\w:]+)\s*=\s*)("[^"]*"|'[^']*')/g)) {
    if (m[2] !== 'algn') continue
    if (m[3]!.slice(1, -1) === want) return null
    const v = at + m.index + m[1]!.length
    return `${para.slice(0, v)}"${want}"${para.slice(v + m[3]!.length)}`
  }
  return `${para.slice(0, at)} algn="${want}"${para.slice(at)}`
}

/** pPr children we model (extracted and reordered by group during surgical patches; others like defRPr/tabLst untouched). */
const PPR_CHILD_RE: Record<'lnSpc' | 'spcBef' | 'spcAft' | 'bullet', RegExp> = {
  lnSpc: /<a:lnSpc\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:lnSpc>)/g,
  spcBef: /<a:spcBef\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:spcBef>)/g,
  spcAft: /<a:spcAft\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:spcAft>)/g,
  bullet:
    /<a:bu(?:ClrTx|Clr|SzTx|SzPct|SzPts|FontTx|Font|None|AutoNum|Char|Blip)\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:bu(?:ClrTx|Clr|SzTx|SzPct|SzPts|FontTx|Font|None|AutoNum|Char|Blip)>)/g,
}

/** Generate one group of pPr children from the model paragraph (for surgical patches). */
function buildPPrGroup(p: Paragraph, group: 'lnSpc' | 'spcBef' | 'spcAft' | 'bullet'): string {
  switch (group) {
    case 'lnSpc':
      if (p.lineExact != null) return `<a:lnSpc>${spcPtsXml(p.lineExact)}</a:lnSpc>`
      if (p.lineHeight != null) return `<a:lnSpc>${spcPctXml(p.lineHeight)}</a:lnSpc>`
      return ''
    case 'spcBef':
      if (p.spaceBefore != null) return `<a:spcBef>${spcPtsXml(p.spaceBefore)}</a:spcBef>`
      if (p.spaceBeforePct != null) return `<a:spcBef>${spcPctXml(p.spaceBeforePct)}</a:spcBef>`
      return ''
    case 'spcAft':
      if (p.spaceAfter != null) return `<a:spcAft>${spcPtsXml(p.spaceAfter)}</a:spcAft>`
      if (p.spaceAfterPct != null) return `<a:spcAft>${spcPctXml(p.spaceAfterPct)}</a:spcAft>`
      return ''
    case 'bullet': {
      const b = p.bullet
      if (!b) return ''
      if (b.type === 'none') return '<a:buNone/>'
      let s = ''
      if (b.colorNodeXml) s += `<a:buClr>${b.colorNodeXml}</a:buClr>`
      else if (b.color) s += `<a:buClr><a:srgbClr val="${hex6(b.color)}"/></a:buClr>`
      s += bulletSizeXml(b)
      if (b.font) s += `<a:buFont typeface="${escapeXmlAttr(b.font)}"/>`
      s += bulletGlyphXml(b)
      return s
    }
  }
}

/**
 * Surgically patch the <a:pPr> of one <a:p>…</a:p> slice: only reorder groups we
 * model that are flagged dirty (lnSpc/spcBef/spcAft/bu*); non-dirty groups keep
 * their original bytes and join the reorder in schema order; unmodeled children
 * like defRPr/tabLst stay in place (schema order puts them after these groups, so
 * still valid). Attrs (algn/marL/indent) are set in place.
 */
export function patchParagraphPPrXml(paraXml: string, p: Paragraph, which: PPrDirty): string {
  const ALIGN_MAP: Record<string, string> = {
    left: 'l',
    center: 'ctr',
    right: 'r',
    justify: 'just',
  }

  // Locate/create pPr (self-closing expanded to a pair for uniform handling)
  if (!hasOwnPPr(paraXml)) paraXml = paraXml.replace(/^<a:p>/, '<a:p><a:pPr></a:pPr>')
  let m = /<a:pPr\b([^>]*?)(\/?)>/.exec(paraXml)!
  if (m[2] === '/') {
    paraXml =
      paraXml.slice(0, m.index) + `<a:pPr${m[1]}></a:pPr>` + paraXml.slice(m.index + m[0].length)
    m = /<a:pPr\b([^>]*?)(\/?)>/.exec(paraXml)!
  }
  const openEnd = m.index + m[0].length
  const closeAt = paraXml.indexOf('</a:pPr>', openEnd)
  if (closeAt < 0) return paraXml
  let openTag = paraXml.slice(m.index, openEnd)
  let inner = paraXml.slice(openEnd, closeAt)

  // Attribute patch
  const setPPrAttr = (name: string, value: string | undefined) => {
    const re = new RegExp(`\\s${name}\\s*=\\s*(?:"[^"]*"|'[^']*')`)
    if (value === undefined) {
      openTag = openTag.replace(re, '')
      return
    }
    if (re.test(openTag)) openTag = openTag.replace(re, ` ${name}="${escapeXmlAttr(value)}"`)
    else openTag = openTag.replace(/^<a:pPr/, `<a:pPr ${name}="${escapeXmlAttr(value)}"`)
  }
  if (which.align) setPPrAttr('algn', p.align ? ALIGN_MAP[p.align] : undefined)
  if (which.rtl) setPPrAttr('rtl', p.rtl != null ? (p.rtl ? '1' : '0') : undefined)
  if (which.level) setPPrAttr('lvl', p.level ? String(p.level) : undefined)
  if (which.indents) {
    setPPrAttr('marL', p.marL != null ? String(clampInt(p.marL, 0, 51206400)) : undefined)
    setPPrAttr(
      'indent',
      p.indent != null ? String(clampInt(p.indent, -51206400, 51206400)) : undefined,
    )
  }

  // Child groups: extract all (keeping original bytes), regenerate dirty groups from the model, then splice back at the start in schema order
  const groups: Array<'lnSpc' | 'spcBef' | 'spcAft' | 'bullet'> = [
    'lnSpc',
    'spcBef',
    'spcAft',
    'bullet',
  ]
  const kept: Record<string, string> = {}
  for (const g of groups) {
    const re = PPR_CHILD_RE[g]
    re.lastIndex = 0
    kept[g] = (inner.match(re) ?? []).join('')
    inner = inner.replace(re, '')
  }
  const block = groups.map((g) => (which[g] ? buildPPrGroup(p, g) : kept[g])).join('')

  return paraXml.slice(0, m.index) + openTag + block + inner + paraXml.slice(closeAt)
}

/** The xml with each paragraph as `write` returns it, or null when it does not hold one for each of the model */
function mapParagraphs(
  xml: string,
  paragraphs: Paragraph[],
  write: (para: string, p: Paragraph, i: number) => string,
): string | null {
  const re = /<a:p(?=[\s/>])(?:"[^"]*"|'[^']*'|[^"'>])*>/g
  let out = ''
  let cursor = 0
  let i = 0
  for (let m = re.exec(xml); m; m = re.exec(xml), i++) {
    const open = m[0]
    const closed = open.endsWith('/>')
    const end = closed ? re.lastIndex : xml.indexOf('</a:p>', re.lastIndex) + '</a:p>'.length
    if (end < re.lastIndex || i >= paragraphs.length) return null
    // whichever way the file opens it (<a:p/>, <a:p …>), `write` gets <a:p>…</a:p>
    const para = closed ? '<a:p></a:p>' : '<a:p>' + xml.slice(re.lastIndex, end)
    const written = write(para, paragraphs[i]!, i)
    out += xml.slice(cursor, m.index)
    out +=
      written === para
        ? xml.slice(m.index, end)
        : open.replace(/\s*\/>$/, '>') + written.slice('<a:p>'.length)
    cursor = re.lastIndex = end
  }
  return i && i === paragraphs.length ? out + xml.slice(cursor) : null
}

/**
 * Element-level paragraph formatting patch: surgically patch pPr per <a:p> (run
 * bytes untouched). Returns null when the paragraph count doesn't match the model
 * (the caller falls back to rebuild).
 */
export function patchElementPPr(el: TextElement, xml: string, which: PPrDirty): string | null {
  return mapParagraphs(xml, el.text?.paragraphs ?? [], (para, p, i) =>
    which.paraIndices && !which.paraIndices.includes(i)
      ? para
      : patchParagraphPPrXml(para, p, which),
  )
}

/** Soft-break sentinel run (parse rewrites <a:br/> as a run with text="\n"). */
function isSoftBreakRun(r: TextRun): boolean {
  return r.text === '\n' && !r.field
}

interface Span {
  start: number
  end: number
  kind: 'r' | 'br' | 'fld'
  newlineOnly?: boolean
  /** an equation (a14:m, or the block wrapping one) standing in the run sequence */
  raw?: boolean
  /** of a run over several lines: its first one */
  first?: Span
}

/** Locate all top-level <a:r>…</a:r>, <a:fld> and <a:br/> (incl. paired form) spans in document order. */
function findRunSpans(xml: string): Span[] {
  const spans: Span[] = []
  const re =
    /<a:r>|<a:r\s[^>]*>|<a:fld\b[^>]*>|<a:br\b[^>]*\/>|<a:br\b[^>]*>|<mc:AlternateContent\b[^>]*>|<a14:m\b[^>]*>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    const start = m.index
    if (m[0].startsWith('<a14:m')) {
      // the equation as PowerPoint writes it: a paragraph child with no wrapper of its own
      const close = m[0].endsWith('/>') ? start : xml.indexOf('</a14:m>', re.lastIndex)
      if (close < 0) break
      const end = m[0].endsWith('/>') ? re.lastIndex : close + '</a14:m>'.length
      spans.push({ start, end, kind: 'r', raw: true })
      re.lastIndex = end
      continue
    }
    if (m[0].startsWith('<mc:AlternateContent')) {
      // Only a paragraph-level math block is a run; a shape-level AC anchor is scanned through
      const head = xml.slice(re.lastIndex, re.lastIndex + 400)
      if (!/^\s*<mc:Choice\b[^>]*>\s*<a14:m\b/.test(head)) continue
      const close = xml.indexOf('</mc:AlternateContent>', re.lastIndex)
      if (close < 0) break
      const end = close + '</mc:AlternateContent>'.length
      spans.push({ start, end, kind: 'r', raw: true })
      re.lastIndex = end
      continue
    }
    if (m[0].startsWith('<a:br')) {
      if (m[0].endsWith('/>')) {
        spans.push({ start, end: re.lastIndex, kind: 'br' })
      } else {
        const close = xml.indexOf('</a:br>', re.lastIndex)
        if (close < 0) break
        const end = close + '</a:br>'.length
        spans.push({ start, end, kind: 'br' })
        re.lastIndex = end
      }
      continue
    }
    if (m[0].startsWith('<a:fld')) {
      const close = m[0].endsWith('/>') ? start : xml.indexOf('</a:fld>', re.lastIndex)
      if (close < 0) break
      const end = m[0].endsWith('/>') ? re.lastIndex : close + '</a:fld>'.length
      spans.push({ start, end, kind: 'fld' })
      re.lastIndex = end
      continue
    }
    const close = xml.indexOf('</a:r>', re.lastIndex)
    if (close < 0) break
    const end = close + '</a:r>'.length
    // A run whose text is only a line break parses as a soft-break sentinel (XML folds
    // CRLF to LF); keeping its bytes preserves the formatting a bare <a:br/> would drop
    const newlineOnly = /<a:t(?:\s[^>]*)?>\r?\n<\/a:t>/.test(xml.slice(start, end))
    spans.push({ start, end, kind: 'r', ...(newlineOnly ? { newlineOnly: true } : {}) })
    re.lastIndex = end
  }
  return spans
}

/** Points → ST_TextFontSize hundredths, clamped to the schema range (1pt..4000pt).
 *  Non-finite inputs land on the lower bound (Math.max/min propagate NaN). */
const MIN_FONT_SIZE_PT = 1
const MAX_FONT_SIZE_PT = 4000
export function szAttr(pt: number): string {
  const safe = Number.isFinite(pt) ? pt : MIN_FONT_SIZE_PT
  return String(Math.round(Math.min(MAX_FONT_SIZE_PT, Math.max(MIN_FONT_SIZE_PT, safe)) * 100))
}

/** Integer attribute value inside a schema range; NaN/Infinity land on the lower bound. */
export function clampInt(v: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, Math.round(Number.isFinite(v) ? v : min)))
}
/** ST_Coordinate / ST_PositiveCoordinate ceiling (EMU). Exported so the read path
 *  (parse.ts) can bound a group's child-to-parent scale by the same range the write
 *  path emits coordinates in. */
export const COORD_MAX = 27273042316900
// The numeric clamps are exported so the insert builders size their grids from
// the same bounds their a:off/a:ext attributes are written with.
export const clampEmu = (v: number): number => clampInt(v, -COORD_MAX, COORD_MAX)
export const clampPosEmu = (v: number): number => clampInt(v, 0, COORD_MAX)
const emuAttr = (v: number) => String(clampEmu(v))
const posEmuAttr = (v: number) => String(clampPosEmu(v))
const angleAttr = (v: number) => String(clampInt(v, -2147483648, 2147483647))
const spcPtsXml = (pt: number) => `<a:spcPts val="${clampInt(pt * 100, 0, 158400)}"/>`
const spcPctXml = (pct: number) => `<a:spcPct val="${clampInt(pct * 1000, 0, 13200000)}"/>`
/** Replacement-string form of a fragment: String.replace expands $& / $1 in the replacement. */
const literal = (s: string) => s.replace(/\$/g, '$$$$')

/** Patch a single <a:r>: replace the <a:t> text + adjust <a:rPr> formatting as needed. */
function patchRun(runXml: string, run: TextRun): string {
  let out = runXml

  // 1. Replace the <a:t> text content (keeping attributes like xml:space); a self-closing
  // <a:t/> (empty run) opens up when text is typed into it
  const selfClosingT = /<a:t(\s[^>]*?)?\/>/
  if (run.text && selfClosingT.test(out)) {
    out = out.replace(selfClosingT, (_all, attrs: string | undefined) => {
      return `<a:t${attrs ?? ''}>${escapeXmlText(run.text)}</a:t>`
    })
  }
  out = out.replace(
    /(<a:t(?:\s[^>]*)?>)([\s\S]*?)(<\/a:t>)/,
    (all, open: string, text: string, close: string) => {
      const words = escapeXmlText(run.text)
      // the file may write the same words another way
      const same = text.replace(/&apos;/g, "'").replace(/&quot;/g, '"') === words
      return same ? all : `${open}${words}${close}`
    },
  )
  // If the original run has no <a:t> (rare), leave it alone; a field no one opened yet has none
  if (!run.field && !/<a:t/.test(runXml)) return out
  // Still-empty paragraph-mark run: its props are <a:endParaRPr>'s, not the empty run's.
  // Once text is typed into it the run is real and takes the mark's props as its rPr.
  if (run.paraMark && !run.text) return out

  // 2. Patch <a:rPr> boolean/size attributes + solidFill color (only when the model has explicit values)
  out = patchRunProps(out, run)
  return out
}

/** Patch or inject the b/i/u/sz attributes and color on <a:rPr>. */
function patchRunProps(runXml: string, run: TextRun): string {
  const attrPatch = (rprOpen: string): string => {
    let tag = rprOpen
    tag = setBoolAttr(tag, 'b', run.boldImplicit ? undefined : run.bold)
    tag = setBoolAttr(tag, 'i', run.italicImplicit ? undefined : run.italic)
    // Underline: keep the original style (dbl/wavy… not collapsed to sng); on removal
    // an existing u becomes none, and no u is injected when there was none (keeping bytes)
    // unless the model asks for an explicit none (a still-linked run un-underlined: without
    // u="none" the reparse re-derives the link underline).
    // underlineImplicit (hlink styling) is display-only — never bake it into a u attr
    const uVal = run.underline
      ? run.underlineImplicit
        ? undefined
        : (run.underlineStyle ?? 'sng')
      : /\su="[^"]*"/.test(tag) || run.underlineExplicitNone
        ? 'none'
        : undefined
    tag = setAttr(tag, 'u', uVal, /\su="[^"]*"/)
    // Strikethrough: same semantics as underline — on removal an existing strike becomes noStrike, none injected when absent
    const strikeVal = run.strike
      ? (run.strikeStyle ?? 'sngStrike')
      : /\sstrike="[^"]*"/.test(tag)
        ? 'noStrike'
        : undefined
    tag = setAttr(tag, 'strike', strikeVal, /\sstrike="[^"]*"/)
    // Superscript/subscript: 0 = none (with an existing attribute write an explicit 0 to disable; none injected when absent)
    const blVal = run.baseline
      ? String(Math.round(run.baseline * 1000))
      : /\sbaseline="[^"]*"/.test(tag)
        ? '0'
        : undefined
    tag = setAttr(tag, 'baseline', blVal, /\sbaseline="[^"]*"/)
    // Casing and character spacing: the model carries them only when the run states them
    if (run.capExplicit != null) tag = setAttr(tag, 'cap', run.capExplicit, /\scap="[^"]*"/)
    if (run.letterSpacing != null)
      tag = setAttr(tag, 'spc', String(Math.round(run.letterSpacing * 100)), /\sspc="[^"]*"/)
    if (run.kern != null)
      tag = setAttr(tag, 'kern', String(Math.round(run.kern * 100)), /\skern="[^"]*"/)
    if (run.lang != null && run.lang !== /\slang="([^"]*)"/.exec(tag)?.[1])
      tag = setAttr(tag, 'lang', run.lang, /\slang="[^"]*"/)
    const proofOff = /\snoProof="(?:1|true)"/.test(tag)
    if (run.noProof != null && run.noProof !== proofOff)
      tag = setBoolAttr(tag, 'noProof', run.noProof)
    tag = setAttr(
      tag,
      'sz',
      run.fontSize != null && !run.fontSizeImplicit ? szAttr(run.fontSize) : undefined,
      /\ssz="[^"]*"/,
    )
    return tag
  }

  const hasRPr = /<a:rPr\b/.test(runXml)
  if (hasRPr) {
    // Handle self-closing <a:rPr .../> and paired <a:rPr ...>…</a:rPr>
    runXml = runXml.replace(/<a:rPr\b([^>]*?)(\/?)>/, (_all, attrs: string, selfClose: string) => {
      const patched = attrPatch(`<a:rPr${attrs}`)
      return `${patched}${selfClose ? '/>' : '>'}`
    })
    // Color: patch or inject solidFill (child nodes can only be injected inside the paired form).
    // colorFollowsTheme = the display value comes from schemeClr/inheritance and the
    // user hasn't changed it → don't write, keep the original bytes (schemeClr with
    // lumMod/alpha modifiers stays linked to the theme); colorInherited = the rPr has
    // no solidFill at all → same deal, don't bake the resolved color in
    // before the color: a fill injected below goes after a:ln
    if (run.outlineDirty) runXml = patchRunOutline(runXml, run.outline)
    if (run.color && !run.colorFollowsTheme && !run.colorInherited) {
      runXml = patchRunColor(runXml, run.color, run.colorNodeXml)
    }
    // Font: patch/inject <a:latin>/<a:ea> only when the user actually changed it.
    // latinFont/eaFont/fontImplicit present = font untouched → keep original bytes
    // (dual fonts and theme references stay intact)
    if (run.fontFamily && !run.latinFont && !run.eaFont && !run.fontImplicit) {
      runXml = patchRunFont(runXml, run.fontFamily)
    }
    if (run.eaFontDirty && run.eaFont) {
      if (run.latinFontDirty && run.latinFont) runXml = patchRunFont(runXml, run.latinFont)
      runXml = patchRunEaFont(runXml, run.eaFont)
    }
    if (run.underlineColorDirty) runXml = patchRunUnderlineFill(runXml, run.underlineColor)
    if (run.effectsPatch) runXml = patchRunEffects(runXml, run.effectsPatch)
    runXml = patchRunHlink(runXml, run)
    // "Withheld from the model" is not one of the attributes patched above, so an
    // existing mark would be left alone here — which is right for an untouched
    // run. Apply or clear it when the model disagrees, otherwise clearing a mark
    // in the editor would silently keep withholding the words on disk.
    if (run.redact) {
      runXml = syncRedactExt(runXml, 'a:rPr', run.redact)
    } else if (hasRedactExtIn(runXml)) {
      runXml = syncRedactExt(runXml, 'a:rPr')
    }
  } else {
    // No rPr: inject a minimal rPr after <a:r> (no font slots injected when the font is untouched,
    // so inheritance applies)
    const attrs = buildRPrAttrs(run)
    const color = run.colorNodeXml
      ? `<a:solidFill>${run.colorNodeXml}</a:solidFill>`
      : run.color && !run.colorFollowsTheme && !run.colorInherited
        ? `<a:solidFill><a:srgbClr val="${hex6(run.color)}"/></a:solidFill>`
        : ''
    const font =
      run.fontFamily && !run.fontImplicit && !run.latinFont && !run.eaFont
        ? fontSlotsXml(escapeXmlAttr(run.fontFamily))
        : run.eaFontDirty && run.eaFont
          ? `<a:ea typeface="${escapeXmlAttr(run.eaFont)}"/>`
          : ''
    const ln = run.outlineDirty && run.outline ? runOutlineXml(run.outline) : ''
    const fxInner = run.effectsPatch ? patchEffectLstInner(undefined, run.effectsPatch) : ''
    const fx = fxInner ? `<a:effectLst>${fxInner}</a:effectLst>` : ''
    // schema order: line, fill, effects, uFill, the font slots, hlinkClick
    const inner = ln + color + fx + underlineFillXml(run) + font + hlinkXml(run)
    if (!attrs && !inner) return runXml
    const rpr = inner ? `<a:rPr${attrs}>${inner}</a:rPr>` : `<a:rPr${attrs}/>`
    runXml = runXml.replace(/(<a:(?:r|fld)(?:\s[^>]*)?>)/, `$1${rpr}`)
  }
  return runXml
}

/** <a:hlinkClick> for the model's rId (empty when none). */
function hlinkXml(run: TextRun): string {
  // Named show actions carry an empty r:id, so presence (not truthiness) decides
  if (run.hyperlinkRId === undefined || (!run.hyperlinkRId && !run.hyperlinkAction)) return ''
  return (
    `<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${escapeXmlAttr(run.hyperlinkRId)}"` +
    (run.hyperlinkAction ? ` action="${escapeXmlAttr(run.hyperlinkAction)}"` : '') +
    (run.hyperlinkTooltip ? ` tooltip="${escapeXmlAttr(run.hyperlinkTooltip)}"` : '') +
    '/>'
  )
}

/**
 * The run's own <a:rPr> (a direct child, not an a:rPr inside an extension payload) with the
 * range of its content; null when it cannot be located structurally.
 */
function ownRPr(runXml: string) {
  const runOpen = /^<[^\s/>]+(?:"[^"]*"|'[^']*'|[^"'>])*?>/.exec(runXml)?.[0]
  const rPr = runOpen
    ? topLevelChildren(runXml, runOpen.length, runXml.length).find((c) => c.name === 'a:rPr')
    : undefined
  if (!rPr) return null
  const el = runXml.slice(rPr.start, rPr.end)
  const selfAttrs = /^<a:rPr\b((?:"[^"]*"|'[^']*'|[^"'>])*?)\/>$/.exec(el)?.[1]
  if (selfAttrs !== undefined) {
    return { ...rPr, attrs: selfAttrs, selfClosing: true, innerStart: rPr.end, innerEnd: rPr.end }
  }
  const open = /^<a:rPr\b(?:"[^"]*"|'[^']*'|[^"'>])*?>/.exec(el)?.[0]
  if (!open) return null
  const innerEnd = rPr.start + el.lastIndexOf('</')
  return { ...rPr, attrs: '', selfClosing: false, innerStart: rPr.start + open.length, innerEnd }
}

/** Sync <a:hlinkClick> in the rPr with the model: no-op when the rId already matches (keeping bytes). */
function patchRunHlink(runXml: string, run: TextRun): string {
  const existing = /<a:hlinkClick\b[^>]*>/.exec(runXml)?.[0]
  const existingRId = existing
    ? (/\br:id=(?:"([^"]*)"|'([^']*)')/.exec(existing)?.slice(1, 3).find(Boolean) ?? undefined)
    : undefined
  const existingAction = existing
    ? (/\baction=(?:"([^"]*)"|'([^']*)')/.exec(existing)?.slice(1, 3).find(Boolean) ?? undefined)
    : undefined
  if (existingRId === run.hyperlinkRId && existingAction === run.hyperlinkAction) return runXml
  // Strip the old one (self-closing or paired)
  runXml = runXml.replace(
    /<a:hlinkClick\b[^>]*\/>|<a:hlinkClick\b[^>]*>[\s\S]*?<\/a:hlinkClick>/,
    '',
  )
  const hlink = hlinkXml(run)
  if (!hlink) return runXml
  const rPr = ownRPr(runXml)
  if (!rPr) return runXml
  if (rPr.selfClosing) {
    return (
      runXml.slice(0, rPr.start) + `<a:rPr${rPr.attrs}>${hlink}</a:rPr>` + runXml.slice(rPr.end)
    )
  }
  // hlinkClick sits after latin/ea/cs/sym but before rtl/extLst — among the rPr's OWN children
  // (an a:ln or extension payload may carry an extLst of its own)
  const at =
    topLevelChildren(runXml, rPr.innerStart, rPr.innerEnd).find(
      (c) => c.name === 'a:rtl' || c.name === 'a:extLst',
    )?.start ?? rPr.innerEnd
  return runXml.slice(0, at) + hlink + runXml.slice(at)
}

/** The three script slots written together: with a:latin alone PowerPoint still renders CJK from
 *  the theme ea font and Arabic/Hebrew/Indic from the theme cs font, so a font change appears to
 *  do nothing to that text. Takes an already-escaped typeface. */
function fontSlotsXml(esc: string): string {
  return `<a:latin typeface="${esc}"/><a:ea typeface="${esc}"/><a:cs typeface="${esc}"/>`
}

/** The font slots, in CT_TextCharacterProperties order. */
const FONT_SLOTS = ['a:latin', 'a:ea', 'a:cs']
const IS_FONT_SLOT = new Set(FONT_SLOTS)
/** The rPr children that follow the font slots, so the group is inserted ahead of the first one. */
const AFTER_FONT_SLOTS = new Set(['a:sym', 'a:hlinkClick', 'a:hlinkMouseOver', 'a:rtl', 'a:extLst'])

/**
 * Point an element's own typeface attribute at a new value. Only the start tag's own attributes
 * are considered, so a payload nested inside a paired element keeps whatever it declared, and the
 * attribute name is read as a whole token so one merely ending in "typeface" is left alone.
 */
function setTypeface(el: string, esc: string): string {
  const tag = /^<[^\s/>]+(?:"[^"]*"|'[^']*'|[^"'>])*>/.exec(el)?.[0]
  if (!tag) return el
  // sliced rather than grouped: an attribute pattern permissive enough for unquoted values also
  // swallows the '/' of a self-closing tag, which then reappears in front of whatever is added
  const name = /^<[^\s/>]+/.exec(tag)![0]
  const close = tag.endsWith('/>') ? '/>' : '>'
  let had = false
  const attrs = tag
    .slice(name.length, tag.length - close.length)
    .replace(/\s([^\s=/>]+)\s*=\s*("[^"]*"|'[^']*')/g, (whole, attr: string) => {
      if (attr !== 'typeface') return whole
      had = true
      return ` typeface="${esc}"`
    })
  // added here rather than letting a caller infer absence from an unchanged string: setting a slot
  // to the typeface it already carries returns the element untouched, which is not the same as it
  // having no typeface at all
  return name + (had ? attrs : `${attrs} typeface="${esc}"`) + close + el.slice(tag.length)
}

/** CT_TextCharacterProperties children. Anything else means the scan below cannot be trusted. */
const RPR_KNOWN_CHILDREN = new Set([
  'a:ln',
  'a:noFill',
  'a:solidFill',
  'a:gradFill',
  'a:blipFill',
  'a:pattFill',
  'a:grpFill',
  'a:effectLst',
  'a:effectDag',
  'a:highlight',
  'a:uLnTx',
  'a:uLn',
  'a:uFillTx',
  'a:uFill',
  'a:latin',
  'a:ea',
  'a:cs',
  'a:sym',
  'a:hlinkClick',
  'a:hlinkMouseOver',
  'a:rtl',
  'a:extLst',
])

/**
 * The font patch as it stood before complex-script support, kept verbatim for any run this file
 * cannot scan structurally. Markup compatibility branches, comments, CDATA and processing
 * instructions can all make element-looking text appear where a child is not, so rather than
 * guess, such a run gets exactly the previous behaviour and a:cs is left untouched.
 */
function patchRunFontUnscannable(runXml: string, escaped: string): string {
  const esc = literal(escaped)
  if (/<a:latin\b/.test(runXml)) {
    runXml = runXml.replace(/(<a:latin\b[^>]*?\btypeface=")[^"]*(")/, `$1${esc}$2`)
    if (/<a:ea\b/.test(runXml)) {
      runXml = runXml.replace(/(<a:ea\b[^>]*?\btypeface=")[^"]*(")/, `$1${esc}$2`)
    } else {
      runXml = runXml.replace(
        /(<a:latin\b[^>]*\/>|<a:latin\b[^>]*>[\s\S]*?<\/a:latin>)/,
        `$1<a:ea typeface="${esc}"/>`,
      )
    }
    return runXml
  }
  const fonts = `<a:latin typeface="${esc}"/><a:ea typeface="${esc}"/>`
  if (/<a:rPr\b[^>]*\/>/.test(runXml)) {
    return runXml.replace(/<a:rPr\b([^>]*?)\/>/, `<a:rPr$1>${fonts}</a:rPr>`)
  }
  return runXml.replace(/<\/a:rPr>/, `${fonts}</a:rPr>`)
}

/**
 * Patch or inject the run font: <a:latin>/<a:ea>/<a:cs> typeface, kept in sync per fontSlotsXml.
 * Works on the direct children of the run's own <a:rPr>, so a typeface nested inside a:ln, an
 * a:extLst extension payload or any other subtree stays with whatever owns it.
 */
function patchRunFont(runXml: string, family: string): string {
  const esc = escapeXmlAttr(family)
  // Comments, CDATA and processing instructions can all carry element-looking text, so the scan
  // below would read structure that is not there
  if (/<!--|<!\[CDATA\[|<\?/.test(runXml)) return patchRunFontUnscannable(runXml, esc)
  // topLevelChildren reads a name as [a-zA-Z][\w:]*, while XML allows a leading underscore, a
  // non-ASCII character and an interior middle dot among others. A name outside what it reads
  // would be taken short and the element mistaken for a different one, so refuse the run rather
  // than widen a scanner five other callers share.
  for (const [, name] of runXml.matchAll(/<\/?([^\s/>!?][^\s/>]*)/g)) {
    if (!/^[a-zA-Z][\w:]*$/.test(name!)) return patchRunFontUnscannable(runXml, esc)
  }
  // The run's OWN properties, taken as a direct child rather than as the first a:rPr in the text:
  // an extension payload may carry one of its own, and filling that one in would leave the real
  // slots untouched.
  const runOpen = /^<[^\s/>]+(?:"[^"]*"|'[^']*'|[^"'>])*?>/.exec(runXml)?.[0]
  if (!runOpen) return patchRunFontUnscannable(runXml, esc)
  const rPr = topLevelChildren(runXml, runOpen.length, runXml.length).find(
    (c) => c.name === 'a:rPr',
  )
  // could not be located structurally, so hand it to the previous behaviour rather than
  // silently doing nothing: a payload's own closing tag can truncate the slice this is given
  if (!rPr) return patchRunFontUnscannable(runXml, esc)
  const el = runXml.slice(rPr.start, rPr.end)
  // Self-closing rPr → expand to a pair around the slots. Checked before the open-tag match:
  // that pattern's [^"'>] accepts '/', so it would swallow a self-closing tag whole and this
  // branch could never run.
  const selfAttrs = /^<a:rPr\b((?:"[^"]*"|'[^']*'|[^"'>])*?)\/>$/.exec(el)?.[1]
  if (selfAttrs !== undefined) {
    return (
      runXml.slice(0, rPr.start) +
      `<a:rPr${selfAttrs}>${fontSlotsXml(esc)}</a:rPr>` +
      runXml.slice(rPr.end)
    )
  }
  const rPrOpen = /^<a:rPr\b(?:"[^"]*"|'[^']*'|[^"'>])*?>/.exec(el)?.[0]
  if (!rPrOpen) return patchRunFontUnscannable(runXml, esc)
  const innerStart = rPr.start + rPrOpen.length
  // the closing tag's own start, since a valid one may carry whitespace before its '>'
  const innerEnd = rPr.start + el.lastIndexOf('</')
  if (innerEnd <= innerStart) return patchRunFontUnscannable(runXml, esc)
  const children = topLevelChildren(runXml, innerStart, innerEnd)
  // An unrecognised child is a markup-compatibility wrapper or something else that supplies the
  // real children indirectly, whatever prefix it was bound to. Recognising the whole list is the
  // only way to know the slots found here are the run's own.
  if (children.some((c) => !RPR_KNOWN_CHILDREN.has(c.name))) {
    return patchRunFontUnscannable(runXml, esc)
  }
  const slots = children.filter((c) => IS_FONT_SLOT.has(c.name))
  // A repeated slot is not something to reason about: the group is rebuilt from one of them and
  // the others would be dropped along with their attributes. The schema allows one of each.
  if (new Set(slots.map((c) => c.name)).size !== slots.length) {
    return patchRunFontUnscannable(runXml, esc)
  }
  // Rebuild the group whole so it comes out as latin, ea, cs however few of the three the run
  // arrived with, keeping each existing element's other attributes (pitchFamily, charset, panose)
  const block = FONT_SLOTS.map((tag) => {
    const found = slots.find((s) => s.name === tag)
    if (!found) return `<${tag} typeface="${esc}"/>`
    return setTypeface(runXml.slice(found.start, found.end), esc)
  }).join('')
  // Every removal below sits at or after this point, so the index stays valid through them
  const at = slots.length
    ? slots[0]!.start
    : (children.find((c) => AFTER_FONT_SLOTS.has(c.name))?.start ?? innerEnd)
  let out = runXml
  for (const c of [...slots].reverse()) out = out.slice(0, c.start) + out.slice(c.end)
  return out.slice(0, at) + block + out.slice(at)
}

/** <a:uFill> for the model's underline colour (empty when the underline follows the text). */
function underlineFillXml(run: TextRun): string {
  return run.underline && run.underlineColor
    ? `<a:uFill><a:solidFill><a:srgbClr val="${hex6(run.underlineColor)}"/></a:solidFill></a:uFill>`
    : ''
}

const U_FILL_TAGS = new Set(['a:uFillTx', 'a:uFill'])
const AFTER_U_FILL = new Set(['a:latin', 'a:ea', 'a:cs', ...AFTER_FONT_SLOTS])

/** Set, replace or drop the rPr's own <a:uFill>; a run whose rPr cannot be scanned is left as it is. */
function patchRunUnderlineFill(runXml: string, color: string | undefined): string {
  const fill = color
    ? `<a:uFill><a:solidFill><a:srgbClr val="${hex6(color)}"/></a:solidFill></a:uFill>`
    : ''
  const rPr = ownRPr(runXml)
  if (!rPr) return runXml
  if (rPr.selfClosing) {
    return fill
      ? runXml.slice(0, rPr.start) + `<a:rPr${rPr.attrs}>${fill}</a:rPr>` + runXml.slice(rPr.end)
      : runXml
  }
  const children = topLevelChildren(runXml, rPr.innerStart, rPr.innerEnd)
  if (children.some((c) => !RPR_KNOWN_CHILDREN.has(c.name))) return runXml
  const old = children.filter((c) => U_FILL_TAGS.has(c.name))
  const at = old[0]?.start ?? children.find((c) => AFTER_U_FILL.has(c.name))?.start ?? rPr.innerEnd
  let out = runXml
  for (const c of [...old].reverse()) out = out.slice(0, c.start) + out.slice(c.end)
  return out.slice(0, at) + fill + out.slice(at)
}

/** Set the rPr's own <a:ea> typeface, leaving a:latin and a:cs as the file has them. */
function patchRunEaFont(runXml: string, family: string): string {
  const esc = escapeXmlAttr(family)
  const slot = `<a:ea typeface="${esc}"/>`
  const rPr = ownRPr(runXml)
  if (!rPr) return runXml
  if (rPr.selfClosing) {
    return runXml.slice(0, rPr.start) + `<a:rPr${rPr.attrs}>${slot}</a:rPr>` + runXml.slice(rPr.end)
  }
  const children = topLevelChildren(runXml, rPr.innerStart, rPr.innerEnd)
  if (children.some((c) => !RPR_KNOWN_CHILDREN.has(c.name))) return runXml
  const ea = children.find((c) => c.name === 'a:ea')
  if (ea) {
    return (
      runXml.slice(0, ea.start) +
      setTypeface(runXml.slice(ea.start, ea.end), esc) +
      runXml.slice(ea.end)
    )
  }
  const latin = children.find((c) => c.name === 'a:latin')
  const at =
    latin?.end ??
    children.find((c) => c.name === 'a:cs' || AFTER_FONT_SLOTS.has(c.name))?.start ??
    rPr.innerEnd
  return runXml.slice(0, at) + slot + runXml.slice(at)
}

/** a:ln is the first child of CT_TextCharacterProperties: replace the run's own, or put one there */
const runOutlineXml = (outline: NonNullable<TextRun['outline']>): string =>
  `<a:ln${outline.noWidth ? '' : ` w="${Math.round(outline.widthEmu)}"`}><a:solidFill><a:srgbClr val="${hex6(outline.color)}"/></a:solidFill></a:ln>`

function patchRunOutline(runXml: string, outline: TextRun['outline']): string {
  const ln = outline ? runOutlineXml(outline) : ''
  const rPr = ownRPr(runXml)
  if (!rPr) return runXml
  if (rPr.selfClosing) {
    return ln
      ? runXml.slice(0, rPr.start) + `<a:rPr${rPr.attrs}>${ln}</a:rPr>` + runXml.slice(rPr.end)
      : runXml
  }
  const existing = topLevelChildren(runXml, rPr.innerStart, rPr.innerEnd).find(
    (c) => c.name === 'a:ln',
  )
  return existing
    ? runXml.slice(0, existing.start) + ln + runXml.slice(existing.end)
    : runXml.slice(0, rPr.innerStart) + ln + runXml.slice(rPr.innerStart)
}

/** The run's <a:effectLst> after an effects edit: after the line and fill, ahead of everything else. */
function patchRunEffects(runXml: string, patch: EffectLstPatch): string {
  const rPr = ownRPr(runXml)
  if (!rPr) return runXml
  const wrap = (inner: string) => (inner ? `<a:effectLst>${inner}</a:effectLst>` : '')
  if (rPr.selfClosing) {
    const lst = wrap(patchEffectLstInner(undefined, patch))
    return lst
      ? runXml.slice(0, rPr.start) + `<a:rPr${rPr.attrs}>${lst}</a:rPr>` + runXml.slice(rPr.end)
      : runXml
  }
  const children = topLevelChildren(runXml, rPr.innerStart, rPr.innerEnd)
  const existing = children.find((c) => c.name === 'a:effectLst' || c.name === 'a:effectDag')
  if (existing) {
    if (existing.name !== 'a:effectLst') return runXml
    const cur = runXml.slice(existing.start, existing.end)
    const inner = /^<a:effectLst\b[^>]*>([\s\S]*)<\/a:effectLst>$/.exec(cur)?.[1]
    return (
      runXml.slice(0, existing.start) +
      wrap(patchEffectLstInner(inner, patch)) +
      runXml.slice(existing.end)
    )
  }
  const before = children.filter((c) => c.name === 'a:ln' || FILL_TAGS.has(c.name)).at(-1)
  const at = before?.end ?? rPr.innerStart
  return runXml.slice(0, at) + wrap(patchEffectLstInner(undefined, patch)) + runXml.slice(at)
}

function patchRunColor(runXml: string, color: string, nodeXml?: string): string {
  const hex = hex6(color)
  // A theme pick replaces the fill with its schemeClr node, keeping the alpha of an existing solid run colour.
  const linked = nodeXml?.startsWith('<a:schemeClr') ? nodeXml : undefined
  const fill = linked
    ? `<a:solidFill>${linked}</a:solidFill>`
    : `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`
  const rPr = ownRPr(runXml)
  if (!rPr) return runXml
  if (rPr.selfClosing) {
    return runXml.slice(0, rPr.start) + `<a:rPr${rPr.attrs}>${fill}</a:rPr>` + runXml.slice(rPr.end)
  }
  const { innerStart } = rPr
  const children = topLevelChildren(runXml, innerStart, rPr.innerEnd)
  // CT_TextCharacterProperties takes one fill child, after a:ln. The text fill is the rPr's own
  // direct child: the solidFill inside a:ln is the outline and must not be recolored instead.
  const existing = children.find((c) => FILL_TAGS.has(c.name))
  if (existing) {
    const existingXml = runXml.slice(existing.start, existing.end)
    // solidFill/srgbClr keeps its modifiers (alpha…) and only changes val
    const patched =
      !linked && /^<a:solidFill>\s*<a:srgbClr\b/.test(existingXml)
        ? existingXml.replace(/(<a:srgbClr\b[^>]*?\bval=")[^"]*(")/, `$1${hex}$2`)
        : linked
          ? `<a:solidFill>${schemeClrWithAlpha(linked, existing.name === 'a:solidFill' ? /<a:alpha\b[^>]*\/>/.exec(existingXml)?.[0] : undefined)}</a:solidFill>`
          : fill
    return runXml.slice(0, existing.start) + patched + runXml.slice(existing.end)
  }
  const at = children.find((c) => c.name === 'a:ln')?.end ?? innerStart
  return runXml.slice(0, at) + fill + runXml.slice(at)
}

function buildRPrAttrs(run: TextRun): string {
  // Explicit "off" values (b="0", u="none", strike="noStrike", spc="0"…) are
  // overrides of inherited styling, not defaults — dropping them on a rebuild
  // flips the run to whatever the placeholder/master says (fld bodies always
  // rebuild, so slide-number placeholders were losing these).
  let s = ''
  // The language tag picks the run's line-breaking rules: a rebuild must keep it
  if (run.lang != null) s += ` lang="${escapeXmlAttr(run.lang)}"`
  if (run.altLang != null) s += ` altLang="${escapeXmlAttr(run.altLang)}"`
  if (run.noProof != null) s += ` noProof="${run.noProof ? '1' : '0'}"`
  if (run.fontSize != null && !run.fontSizeImplicit) s += ` sz="${szAttr(run.fontSize)}"`
  if (run.bold != null && !run.boldImplicit) s += ` b="${run.bold ? '1' : '0'}"`
  if (run.italic != null && !run.italicImplicit) s += ` i="${run.italic ? '1' : '0'}"`
  if (run.underline && !run.underlineImplicit)
    s += ` u="${escapeXmlAttr(run.underlineStyle ?? 'sng')}"`
  else if (run.underlineExplicitNone) s += ' u="none"'
  if (run.strike) s += ` strike="${escapeXmlAttr(run.strikeStyle ?? 'sngStrike')}"`
  else if (run.strikeExplicitNone) s += ' strike="noStrike"'
  if (run.kern != null) s += ` kern="${Math.round(run.kern * 100)}"`
  if (run.capExplicit) s += ` cap="${escapeXmlAttr(run.capExplicit)}"`
  if (run.letterSpacing != null) s += ` spc="${Math.round(run.letterSpacing * 100)}"`
  if (run.baseline != null) s += ` baseline="${Math.round(run.baseline * 1000)}"`
  return s
}

/** Set a boolean attribute (true→="1", false→explicit ="0" overriding inheritance, undefined→untouched). */
function setBoolAttr(tag: string, name: string, val: boolean | undefined): string {
  if (val === undefined) return tag
  return setAttr(tag, name, val ? '1' : '0', new RegExp(`\\s${name}="[^"]*"`))
}

/** Set/replace/delete an attribute. value=undefined means untouched (keep the original value). */
function setAttr(tag: string, name: string, value: string | undefined, existingRe: RegExp): string {
  if (value === undefined) return tag
  if (existingRe.test(tag)) {
    return tag.replace(existingRe, ` ${name}="${escapeXmlAttr(value)}"`)
  }
  // Inject after the tag name (after <a:rPr)
  return tag.replace(/^<a:rPr/, `<a:rPr ${name}="${escapeXmlAttr(value)}"`)
}

/**
 * Bytes of a <p:cxnSp>. CT_Connector's sequence is nvCxnSpPr/spPr/style/extLst —
 * there is no txBody child, so a connector can never gain text (PowerPoint offers no
 * text editing on a line either).
 */
export function isConnectorXml(xml: string): boolean {
  return /^\s*<p:cxnSp[\s/>]/.test(xml)
}

/**
 * A shape that never carried text gains a whole <p:txBody>. CT_Shape's sequence is
 * nvSpPr/spPr/style?/txBody?/extLst?, so the element belongs after </p:style> whenever
 * the shape references a theme style — landing it right after </p:spPr> would order
 * txBody ahead of style, and PowerPoint refuses to open the deck.
 */
function injectTxBody(body: TextBody, originalXml: string, paras: string): string {
  if (isConnectorXml(originalXml)) return originalXml
  const anchor =
    body.anchor === 'middle' ? ' anchor="ctr"' : body.anchor === 'bottom' ? ' anchor="b"' : ''
  const txBody = `<p:txBody><a:bodyPr${anchor}/><a:lstStyle/>${paras}</p:txBody>`
  // Placeholders inherit their geometry, so a self-closing <p:spPr/> is routine
  for (const re of [/<\/p:style>/, /<\/p:spPr>/, /<p:spPr\b[^>]*\/>/]) {
    const at = re.exec(originalXml)
    if (!at) continue
    const end = at.index + at[0].length
    return originalXml.slice(0, end) + txBody + originalXml.slice(end)
  }
  // Nothing recognizable to anchor against: appending still beats dropping the text
  const close = originalXml.lastIndexOf('</p:sp>')
  return close < 0 ? originalXml : originalXml.slice(0, close) + txBody + originalXml.slice(close)
}

/** Rebuild the <p:txBody>'s paragraph content on structural change, keeping the txBody wrapper and <a:bodyPr>. */
export function rebuildTxBody(el: TextElement, originalXml: string): string {
  const body = el.text!
  // CT_TextBody requires at least one <a:p>
  const paras = body.paragraphs.map((p) => generateParagraphXml(p)).join('') || '<a:p/>'

  // Keep the original txBody's bodyPr / lstStyle prefix verbatim; only the <a:p>… after it is replaced
  const txOpen = /<p:txBody\b[^>]*>/.exec(originalXml)
  if (!txOpen) return injectTxBody(body, originalXml, paras)
  const txStart = txOpen.index
  const txContentStart = txStart + txOpen[0].length
  const txEnd = originalXml.lastIndexOf('</p:txBody>')
  const inner = originalXml.slice(txContentStart, txEnd)

  // Keep bodyPr + lstStyle, discard the old <a:p>
  const bodyPr =
    /<a:bodyPr\b(?:[^>]*?)(?:\/>|>[\s\S]*?<\/a:bodyPr>)/.exec(inner)?.[0] ?? '<a:bodyPr/>'
  const lstStyle = /<a:lstStyle\b(?:[^>]*?)(?:\/>|>[\s\S]*?<\/a:lstStyle>)/.exec(inner)?.[0] ?? ''

  return (
    originalXml.slice(0, txContentStart) +
    bodyPr +
    lstStyle +
    keepFieldParagraphProps(paras, inner) +
    originalXml.slice(txEnd)
  )
}

const FLD_PPR = /<a:pPr\b(?:[^>]*\/>|[\s\S]*?<\/a:pPr>)/

/**
 * A field carries a copy of its paragraph's properties (<a:pPr> between its rPr and its
 * text) that the model does not hold: a field written again with the id it had takes
 * the copy the old text gave it.
 */
export function keepFieldParagraphProps(paras: string, oldXml: string): string {
  if (!oldXml.includes('<a:fld')) return paras
  const kept = new Map<string, string>()
  for (const m of oldXml.matchAll(/<a:fld\b[^>]*?\bid="([^"]*)"[^>]*>([\s\S]*?)<\/a:fld>/g)) {
    const pPr = FLD_PPR.exec(m[2]!)?.[0]
    if (pPr && !kept.has(m[1]!)) kept.set(m[1]!, pPr)
  }
  if (kept.size === 0) return paras
  return paras.replace(
    /(<a:fld\b[^>]*?\bid="([^"]*)"[^>]*>)([\s\S]*?)(<a:t>[\s\S]*?<\/a:fld>)/g,
    (all, open: string, id: string, head: string, tail: string) => {
      const pPr = kept.get(id)
      return pPr && !FLD_PPR.test(head) ? open + head + pPr + tail : all
    },
  )
}

/**
 * Generate <a:p> from a model paragraph (for the rebuild path).
 * Paragraph properties write only explicit items (per the pPrExplicit flags; no
 * flags = a newly created element, all model values treated as explicit); display
 * values inherited from lstStyle/placeholder/master are not baked in — the rebuild
 * keeps lstStyle and placeholder attributes, so inheritance still resolves along
 * the original chain in PowerPoint.
 */
export function generateParagraphXml(p: Paragraph): string {
  const alignMap: Record<string, string> = { left: 'l', center: 'ctr', right: 'r', justify: 'just' }
  const ex = p.pPrExplicit
  const want = (k: keyof NonNullable<Paragraph['pPrExplicit']>) => !ex || !!ex[k]

  const pPrAttrs: string[] = []
  if (p.marL != null && want('marL')) pPrAttrs.push(`marL="${clampInt(p.marL, 0, 51206400)}"`)
  if (p.marR != null && want('marR')) pPrAttrs.push(`marR="${Math.round(p.marR)}"`)
  if (p.defTabSz != null && want('defTabSz')) pPrAttrs.push(`defTabSz="${Math.round(p.defTabSz)}"`)
  if (p.indent != null && want('indent'))
    pPrAttrs.push(`indent="${clampInt(p.indent, -51206400, 51206400)}"`)
  if (p.align && want('align')) pPrAttrs.push(`algn="${alignMap[p.align]}"`)
  if (p.rtl != null) pPrAttrs.push(`rtl="${p.rtl ? 1 : 0}"`)
  if (p.eaLnBrk != null && want('eaLnBrk')) pPrAttrs.push(`eaLnBrk="${p.eaLnBrk ? 1 : 0}"`)
  if (p.latinLnBrk != null && want('latinLnBrk'))
    pPrAttrs.push(`latinLnBrk="${p.latinLnBrk ? 1 : 0}"`)
  if (p.hangingPunct != null && want('hangingPunct'))
    pPrAttrs.push(`hangingPunct="${p.hangingPunct ? 1 : 0}"`)
  if (p.level) pPrAttrs.push(`lvl="${p.level}"`)

  // CT_TextParagraphProperties child order: lnSpc → spcBef → spcAft → buClr → buSzPct → buFont → bu*
  let kids = ''
  if (want('lnSpc')) {
    if (p.lineExact != null) kids += `<a:lnSpc>${spcPtsXml(p.lineExact)}</a:lnSpc>`
    else if (p.lineHeight != null) kids += `<a:lnSpc>${spcPctXml(p.lineHeight)}</a:lnSpc>`
  }
  if (want('spcBef')) {
    if (p.spaceBefore != null) kids += `<a:spcBef>${spcPtsXml(p.spaceBefore)}</a:spcBef>`
    else if (p.spaceBeforePct != null) kids += `<a:spcBef>${spcPctXml(p.spaceBeforePct)}</a:spcBef>`
  }
  if (want('spcAft')) {
    if (p.spaceAfter != null) kids += `<a:spcAft>${spcPtsXml(p.spaceAfter)}</a:spcAft>`
    else if (p.spaceAfterPct != null) kids += `<a:spcAft>${spcPctXml(p.spaceAfterPct)}</a:spcAft>`
  }
  if (p.bullet && want('bullet')) {
    const b = p.bullet
    if (b.type === 'none') kids += '<a:buNone/>'
    else {
      if (b.colorNodeXml) kids += `<a:buClr>${b.colorNodeXml}</a:buClr>`
      else if (b.color) kids += `<a:buClr><a:srgbClr val="${hex6(b.color)}"/></a:buClr>`
      kids += bulletSizeXml(b)
      if (b.font) kids += `<a:buFont typeface="${escapeXmlAttr(b.font)}"/>`
      kids += bulletGlyphXml(b)
    }
  }
  if (p.tabStops?.length && want('tabLst')) {
    kids += `<a:tabLst>${p.tabStops
      .map(
        (t) =>
          `<a:tab pos="${Math.round(t.pos)}"${t.algn ? ` algn="${escapeXmlAttr(t.algn)}"` : ''}/>`,
      )
      .join('')}</a:tabLst>`
  }
  // Paragraph default run properties come last (schema: … → tabLst → defRPr); the runs
  // that inherit sz/b/fill from it write no attribute of their own, so dropping it here
  // would grow them to the master default after a structural edit.
  if (p.defRPr) kids += defRPrXml(p.defRPr)

  const attrStr = pPrAttrs.length ? ` ${pPrAttrs.join(' ')}` : ''
  const pPr = kids
    ? `<a:pPr${attrStr}>${kids}</a:pPr>`
    : pPrAttrs.length
      ? `<a:pPr${attrStr}/>`
      : ''
  const runs = p.runs.map((r) => generateRunXml(r)).join('')
  return `<a:p>${pPr}${runs}</a:p>`
}

/** <a:defRPr> from the modeled paragraph defaults (CT_TextCharacterProperties order: fill → latin → ea → cs). */
function defRPrXml(d: ParagraphDefaultRunProps): string {
  let attrs = ''
  if (d.fontSize != null) attrs += ` sz="${szAttr(d.fontSize)}"`
  if (d.bold != null) attrs += ` b="${d.bold ? 1 : 0}"`
  if (d.italic != null) attrs += ` i="${d.italic ? 1 : 0}"`
  if (d.cap) attrs += ` cap="${escapeXmlAttr(d.cap)}"`
  if (d.letterSpacing != null) attrs += ` spc="${Math.round(d.letterSpacing * 100)}"`
  let inner = ''
  if (d.colorNodeXml) inner += `<a:solidFill>${d.colorNodeXml}</a:solidFill>`
  else if (d.color) inner += `<a:solidFill><a:srgbClr val="${hex6(d.color)}"/></a:solidFill>`
  if (d.latinFont) inner += `<a:latin typeface="${escapeXmlAttr(d.latinFont)}"/>`
  if (d.eaFont) inner += `<a:ea typeface="${escapeXmlAttr(d.eaFont)}"/>`
  if (d.csFont) inner += `<a:cs typeface="${escapeXmlAttr(d.csFont)}"/>`
  if (!attrs && !inner) return ''
  return inner ? `<a:defRPr${attrs}>${inner}</a:defRPr>` : `<a:defRPr${attrs}/>`
}

const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main'
const MATH_FALLBACK_LOCKS =
  '<a:spLocks noRot="1" noChangeAspect="1" noMove="1" noResize="1" noEditPoints="1" ' +
  'noAdjustHandles="1" noChangeArrowheads="1" noChangeShapeType="1" noTextEdit="1"/>'

/**
 * A shape or table that has come to hold an equation, wrapped the way PowerPoint
 * wraps one: the object itself as the a14 Choice, and for readers without a14 a
 * locked copy as the Fallback. PowerPoint fills that copy with a picture of the
 * object; drawing one needs a rasteriser this layer does not have, so the copy
 * keeps the text and shows each equation as its one-line reading.
 */
export function wrapMathAnchor(xml: string): string {
  if (!/^<p:(?:sp|graphicFrame)\b/.test(xml)) return xml
  const bare = /<a14:m\b[^>]*(?:\/>|>[\s\S]*?<\/a14:m>)/g
  // an equation in a block of its own inside the paragraph (earlier files of this app) needs no wrapper
  const own =
    /<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<a14:m\b[\s\S]*?<\/mc:AlternateContent>/g
  if (!bare.test(xml.replace(own, ''))) return xml
  const fallback = xml
    .replace(own, (block) => /<mc:Fallback\b[^>]*>([\s\S]*?)<\/mc:Fallback>/.exec(block)?.[1] ?? '')
    .replace(
      bare,
      (m) => `<a:r><a:rPr lang="en-US"/><a:t>${escapeXmlText(ommlToText(m))}</a:t></a:r>`,
    )
    .replace(/<p:cNvSpPr((?:"[^"]*"|[^">])*)\/>/, `<p:cNvSpPr$1>${MATH_FALLBACK_LOCKS}</p:cNvSpPr>`)
  return (
    `<mc:AlternateContent xmlns:mc="${MC_NS}"><mc:Choice xmlns:a14="${A14_NS}" Requires="a14">` +
    `${xml}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`
  )
}

/**
 * An equation's bytes, with the size and colour the run was given since it was read:
 * every a:rPr inside the math states them, as PowerPoint writes a restyled equation.
 */
function equationXml(r: TextRun): string {
  const raw = r.rawXml!
  const math = /<a14:m\b[\s\S]*<\/a14:m>/.exec(raw)
  if (!math) return raw
  let out = math[0]
  const sz = r.fontSize != null ? String(Math.round(r.fontSize * 100)) : undefined
  const statedSz = /<a:rPr\b[^>]*?\ssz="(\d+)"/.exec(out)?.[1]
  if (sz && (statedSz ? statedSz !== sz : !r.fontSizeImplicit)) {
    out = out.replace(/<a:rPr\b[^>]*?(\/?)>/g, (tag) =>
      /\ssz="\d+"/.test(tag)
        ? tag.replace(/\ssz="\d+"/, ` sz="${sz}"`)
        : tag.replace(/^<a:rPr/, `<a:rPr sz="${sz}"`),
    )
  }
  // A theme pick keeps its link: the math is coloured by the same schemeClr node
  const linked = r.colorNodeXml?.startsWith('<a:schemeClr') ? r.colorNodeXml : undefined
  const color = r.color && !r.colorInherited && !r.colorFollowsTheme ? hex6(r.color) : undefined
  const statedColor = /<a:rPr\b[^>]*>\s*<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"\/>/.exec(
    out,
  )?.[1]
  if (color && (linked || statedColor?.toUpperCase() !== color.toUpperCase())) {
    const plainFill = `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`
    out = out
      .replace(/<a:rPr\b([^>]*?)\/>/g, '<a:rPr$1></a:rPr>')
      .replace(
        /(<a:rPr\b[^>]*>)([\s\S]*?)(<\/a:rPr>)/g,
        (_, open: string, inner: string, close: string) => {
          // CT_TextCharacterProperties: the outline, then the fill, then the rest. The outline
          // is lifted out first so its own solidFill is not taken for the text fill.
          const ln = /<a:ln\b(?:[^>]*\/>|[\s\S]*?<\/a:ln>)/.exec(inner)?.[0] ?? ''
          const noLn = ln ? inner.replace(ln, '') : inner
          const oldFill =
            /<a:(?:solidFill|noFill|gradFill|pattFill|blipFill)\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:(?:solidFill|noFill|gradFill|pattFill|blipFill)>)/.exec(
              noLn,
            )?.[0]
          const rest = oldFill ? noLn.replace(oldFill, '') : noLn
          // A theme pick keeps the transparency of a solid fill it replaces, as the plain runs do
          const alpha = oldFill?.startsWith('<a:solidFill')
            ? /<a:alpha\b[^>]*\/>/.exec(oldFill)?.[0]
            : undefined
          const fill = linked
            ? `<a:solidFill>${schemeClrWithAlpha(linked, alpha)}</a:solidFill>`
            : plainFill
          return `${open}${ln}${fill}${rest}${close}`
        },
      )
  }
  return out === math[0]
    ? raw
    : raw.slice(0, math.index) + out + raw.slice(math.index + math[0].length)
}

function generateRunXml(r: TextRun): string {
  if (r.rawXml) return equationXml(r)
  // Soft-break sentinel → <a:br/>; embedded "\n" in text (new editor Shift+Enter input) splits into alternating run+br
  if (isSoftBreakRun(r)) return '<a:br/>'
  if (r.text.includes('\n') && !r.field) {
    return r.text
      .split('\n')
      .map((part) => (part ? generateRunXml({ ...r, text: part }) : ''))
      .join('<a:br/>')
  }
  const attrs = buildRPrAttrs(r)
  // Text outline (WordArt): the CT_TextCharacterProperties child order requires ln before fill
  const ln = r.outline && !r.outlineInherited ? runOutlineXml(r.outline) : ''
  // Color purely inherited (rPr has no solidFill) → don't write; the inheritance chain still resolves in PowerPoint.
  // A non-plain-srgb original (schemeClr/prstClr/srgbClr+mods) restores its captured node verbatim
  // so theme linkage and modifiers survive the rebuild; only a truly changed color bakes an srgbClr.
  const color = r.colorNodeXml
    ? `<a:solidFill>${r.colorNodeXml}</a:solidFill>`
    : r.color && !r.colorInherited
      ? `<a:solidFill><a:srgbClr val="${hex6(r.color)}"/></a:solidFill>`
      : r.gradient
        ? buildFillXml(r.gradient)
        : ''
  // Text highlight (CT_TextCharacterProperties order: after the fill group, before the font slots)
  const highlight = r.highlight
    ? `<a:highlight><a:srgbClr val="${hex6(r.highlight)}"/></a:highlight>`
    : ''
  // Original dual fonts/theme references restored first; no declaration (inherited) writes nothing;
  // a user-changed font writes all three slots, so a rebuilt run keeps the typeface the user picked
  const font =
    r.latinFont || r.eaFont || r.csFont
      ? (r.latinFont ? `<a:latin typeface="${escapeXmlAttr(r.latinFont)}"/>` : '') +
        (r.eaFont ? `<a:ea typeface="${escapeXmlAttr(r.eaFont)}"/>` : '') +
        (r.csFont ? `<a:cs typeface="${escapeXmlAttr(r.csFont)}"/>` : '')
      : r.fontFamily && !r.fontImplicit
        ? fontSlotsXml(escapeXmlAttr(r.fontFamily))
        : ''
  // Run-level hyperlink: rId written back (allocated by ensureRunLinkRels for links set this session)
  const hlink = hlinkXml(r)
  // "Withheld from the model" rides in the OOXML extension list, which the schema
  // requires to be the last child. rebuildTxBody regenerates rPr from the model
  // alone, so this is the only place the mark can come back on that path.
  const redact = r.redact ? redactExtXml(r.redact) : ''
  const rprInner = ln + color + highlight + underlineFillXml(r) + font + hlink
  const rPr = redact
    ? `<a:rPr${attrs}>${rprInner}<a:extLst>${redact}</a:extLst></a:rPr>`
    : rprInner
      ? `<a:rPr${attrs}>${rprInner}</a:rPr>`
      : attrs
        ? `<a:rPr${attrs}/>`
        : '<a:rPr/>'
  // Dynamic fields (slide number/date): <a:fld> has the same structure as <a:r>, text is the cached value, refreshed when PowerPoint opens
  if (r.field) {
    return (
      `<a:fld id="${escapeXmlAttr(r.fieldId ?? `{${fieldGuid()}}`)}" type="${escapeXmlAttr(r.field)}">` +
      `${rPr}${r.fieldCopied ? '<a:pPr/>' : ''}<a:t>${escapeXmlText(r.text)}</a:t></a:fld>`
    )
  }
  return `<a:r>${rPr}<a:t>${escapeXmlText(r.text)}</a:t></a:r>`
}

/** <a:fld> requires a unique GUID id. */
function fieldGuid(): string {
  const hex = () =>
    Math.floor(Math.random() * 0x10000)
      .toString(16)
      .toUpperCase()
      .padStart(4, '0')
  return `${hex()}${hex()}-${hex()}-${hex()}-${hex()}-${hex()}${hex()}${hex()}`
}

/** Normalize to 6-digit uppercase hex (dropping # and alpha). */
export function hex6(color: string): string {
  let c = color.replace(/^#/, '').toUpperCase()
  if (c.length === 3 || c.length === 4) c = [...c.slice(0, 3)].map((ch) => ch + ch).join('')
  if (c.length >= 6) c = c.slice(0, 6)
  // ST_HexColorRGB; anything else is a repair prompt, black is the least surprising stand-in
  return /^[0-9A-F]{6}$/.test(c) ? c : '000000'
}

/** <a:alpha> child for an #RRGGBBAA color; '' when opaque or 6-digit. */
function alphaXml(color: string): string {
  const c = color.replace(/^#/, '')
  if (c.length < 8) return ''
  const a = parseInt(c.slice(6, 8), 16)
  if (!Number.isFinite(a) || a >= 255) return ''
  return `<a:alpha val="${Math.round((a / 255) * 100000)}"/>`
}

function srgbClrXml(color: string): string {
  const alpha = alphaXml(color)
  return alpha
    ? `<a:srgbClr val="${hex6(color)}">${alpha}</a:srgbClr>`
    : `<a:srgbClr val="${hex6(color)}"/>`
}

// ── Fill patch (dirtyFill) ──────────────────────────────────────────────

const FILL_TAGS = new Set([
  'a:noFill',
  'a:solidFill',
  'a:gradFill',
  'a:blipFill',
  'a:pattFill',
  'a:grpFill',
])

export interface AlternateContentBranch {
  /** Byte range of the branch root (the p:sp / p:pic / p:graphicFrame inside the wrapper) */
  start: number
  end: number
  tag: string
  fallback: boolean
}

/**
 * Branch roots of an element anchored to a whole <mc:AlternateContent> block, or null for any
 * other anchor. The model reads one branch, so a patch has to land inside that branch: scanning
 * the block as one shape would count the runs/paragraphs of every branch and splice across the
 * Choice/Fallback boundary.
 */
export function alternateContentBranches(xml: string): AlternateContentBranch[] | null {
  const open = /^<mc:AlternateContent\b(?:"[^"]*"|'[^']*'|[^"'>])*>/.exec(xml)
  if (!open) return null
  const end = xml.lastIndexOf('</mc:AlternateContent>')
  if (end < 0) return null
  const out: AlternateContentBranch[] = []
  for (const w of topLevelChildren(xml, open[0].length, end)) {
    if (w.name !== 'mc:Choice' && w.name !== 'mc:Fallback') continue
    const wOpen = /^<[^\s/>]+(?:"[^"]*"|'[^']*'|[^"'>])*?>/.exec(xml.slice(w.start, w.end))?.[0]
    if (!wOpen || wOpen.endsWith('/>')) continue
    const close = xml.lastIndexOf('</', w.end)
    const root = topLevelChildren(xml, w.start + wOpen.length, close)[0]
    if (root) out.push({ ...root, tag: root.name, fallback: w.name === 'mc:Fallback' })
  }
  return out.length ? out : null
}

/** Scan top-level children (depth 1) in the [from,to) range of an xml fragment, returning {name,start,end}. */
export function topLevelChildren(
  xml: string,
  from: number,
  to: number,
): Array<{ name: string; start: number; end: number }> {
  const out: Array<{ name: string; start: number; end: number }> = []
  const re = /<(\/?)([a-zA-Z][\w:]*)((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/g
  re.lastIndex = from
  let depth = 0
  let curStart = -1
  let curName = ''
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null && m.index < to) {
    const closing = m[1] === '/'
    const selfClose = m[4] === '/'
    if (!closing && !selfClose) {
      if (depth === 0) {
        curStart = m.index
        curName = m[2]!
      }
      depth++
    } else if (closing) {
      depth--
      if (depth === 0) out.push({ name: curName, start: curStart, end: re.lastIndex })
    } else if (selfClose && depth === 0) {
      out.push({ name: m[2]!, start: m.index, end: re.lastIndex })
    }
  }
  return out
}

/** Expand a self-closing <p:spPr/> (common on placeholders, geometry/fill fully inherited) into a pair for child injection. */
function expandEmptySpPr(xml: string): string {
  return xml.replace(
    /<p:spPr(\s[^>]*?)?\/>/,
    (_all, attrs: string | undefined) => `<p:spPr${attrs ?? ''}></p:spPr>`,
  )
}

/** Gradient fill write-back parameters (subset of the model's Fill gradient). */
export interface GradientFillPatch {
  stops: Array<{ pos: number; color: string }>
  /** 1/60000 degree (for linear) */
  angle?: number
  /** Radial (alias for path: 'circle') */
  radial?: boolean
  /** <a:path path> kind (PPT: radial/rectangular/path); linear when absent */
  path?: 'circle' | 'rect' | 'shape'
  /** <a:fillToRect> focus insets as fractions (default: centered 0.5 each) */
  fillTo?: { l: number; t: number; r: number; b: number }
}

export type FillPatch =
  'none' | string | GradientFillPatch | { rawFillXml: string } | { schemeClrXml: string }

function gsLstXml(stops: GradientFillPatch['stops']): string {
  // srgbClrXml keeps an #RRGGBBAA stop's alpha as <a:alpha>
  return `<a:gsLst>${stops
    .map(
      (s) =>
        `<a:gs pos="${Math.round(Math.max(0, Math.min(1, s.pos)) * 100000)}">${srgbClrXml(s.color)}</a:gs>`,
    )
    .join('')}</a:gsLst>`
}

/** Path gradient (circle/rect/shape) focused on fillTo (default: centered) */
function gradPathXml(
  kind: 'circle' | 'rect' | 'shape',
  fillTo?: { l: number; t: number; r: number; b: number },
): string {
  const pct = (v: number) => Math.round(v * 100000)
  const ftr = fillTo ?? { l: 0.5, t: 0.5, r: 0.5, b: 0.5 }
  return `<a:path path="${kind}"><a:fillToRect l="${pct(ftr.l)}" t="${pct(ftr.t)}" r="${pct(ftr.r)}" b="${pct(ftr.b)}"/></a:path>`
}

/** Requested path kind of a gradient patch (radial is a legacy alias for circle). */
function gradPathKind(patch: GradientFillPatch): 'circle' | 'rect' | 'shape' | undefined {
  return patch.path ?? (patch.radial ? 'circle' : undefined)
}

function buildFillXml(fill: FillPatch): string {
  if (typeof fill === 'object' && 'rawFillXml' in fill) return fill.rawFillXml
  if (typeof fill === 'object' && 'schemeClrXml' in fill) {
    return `<a:solidFill>${fill.schemeClrXml}</a:solidFill>`
  }
  if (typeof fill === 'object') {
    const kind = gradPathKind(fill)
    return `<a:gradFill rotWithShape="1">${gsLstXml(fill.stops)}${
      kind
        ? gradPathXml(kind, fill.fillTo)
        : `<a:lin ang="${Math.round(fill.angle ?? 0)}" scaled="1"/>`
    }</a:gradFill>`
  }
  if (fill === 'none') return '<a:noFill/>'
  return `<a:solidFill>${srgbClrXml(fill)}</a:solidFill>`
}

/**
 * In-place patch between fills of the same kind, preserving unmodeled parameters:
 * solid->solid keeps the original color's alpha; grad->grad keeps gradFill attributes
 * (rotWithShape/flip), child nodes like tileRect, the original radial path (off-center
 * fillToRect), and a:lin's scaled. A cross-type replacement reflects user intent, so
 * the whole block is swapped.
 */
function patchFillNodeXml(existingXml: string, existingName: string, fill: FillPatch): string {
  if (typeof fill === 'string' && fill !== 'none' && existingName === 'a:solidFill') {
    // An 8-digit color carries an explicit alpha (FF = explicitly opaque); a 6-digit
    // color is a plain color change and keeps the original alpha.
    if (fill.replace(/^#/, '').length >= 8) return `<a:solidFill>${srgbClrXml(fill)}</a:solidFill>`
    const alpha = /<a:alpha\b[^>]*\/>/.exec(existingXml)?.[0]
    return alpha
      ? `<a:solidFill><a:srgbClr val="${hex6(fill)}">${alpha}</a:srgbClr></a:solidFill>`
      : `<a:solidFill><a:srgbClr val="${hex6(fill)}"/></a:solidFill>`
  }
  if (typeof fill === 'object' && 'schemeClrXml' in fill) {
    // A theme pick on a solid fill keeps its transparency, as a hex pick does
    const alpha =
      existingName === 'a:solidFill' ? /<a:alpha\b[^>]*\/>/.exec(existingXml)?.[0] : undefined
    return `<a:solidFill>${schemeClrWithAlpha(fill.schemeClrXml, alpha)}</a:solidFill>`
  }
  if (typeof fill === 'object' && !('rawFillXml' in fill) && existingName === 'a:gradFill') {
    return patchGradFillXml(existingXml, fill)
  }
  return buildFillXml(fill)
}

function patchGradFillXml(gradXml: string, patch: GradientFillPatch): string {
  const open = /^<a:gradFill((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/.exec(gradXml)
  if (!open || open[2] === '/') return buildFillXml(patch)
  const innerStart = open[0].length
  const innerEnd = gradXml.lastIndexOf('</a:gradFill>')
  if (innerEnd < 0) return buildFillXml(patch)
  const children = topLevelChildren(gradXml, innerStart, innerEnd)

  const parts: string[] = []
  let gsIdx = -1
  let hasShade = false
  for (const c of children) {
    const seg = gradXml.slice(c.start, c.end)
    if (c.name === 'a:gsLst') {
      gsIdx = parts.length
      parts.push(gsLstXml(patch.stops))
    } else if (c.name === 'a:lin' || c.name === 'a:path') {
      const kind = gradPathKind(patch)
      if (kind) {
        if (c.name === 'a:path') {
          const existingKind = /path="([^"]*)"/.exec(seg)?.[1]
          // The same (or legacy radial's unspecified) path kind keeps the original node
          // (off-center fillToRect etc.); an explicit kind change or focus change replaces it.
          const keep = patch.path ? existingKind === patch.path && !patch.fillTo : !patch.fillTo
          parts.push(keep ? seg : gradPathXml(patch.path ?? kind, patch.fillTo))
          hasShade = true
        }
      } else if (c.name === 'a:lin') {
        const scaled = /\sscaled="([^"]*)"/.exec(seg)?.[1] ?? '1'
        parts.push(`<a:lin ang="${Math.round(patch.angle ?? 0)}" scaled="${scaled}"/>`)
        hasShade = true
      }
    } else {
      parts.push(seg)
    }
  }
  if (gsIdx < 0) return buildFillXml(patch)
  if (!hasShade) {
    const kind = gradPathKind(patch)
    const shade = kind
      ? gradPathXml(kind, patch.fillTo)
      : `<a:lin ang="${Math.round(patch.angle ?? 0)}" scaled="1"/>`
    parts.splice(gsIdx + 1, 0, shade) // in the lin/path sequence it immediately follows gsLst
  }
  return `<a:gradFill${open[1] ?? ''}>${parts.join('')}</a:gradFill>`
}

/**
 * In-place patch of an element's shape fill (the fill node that is a direct child of spPr):
 * fill='none' -> <a:noFill/>; hex -> <a:solidFill>. When a direct fill child exists, patch
 * in place for the same kind and replace the whole block across kinds (never touching the
 * solidFill inside a:ln); otherwise insert after the geometry (prstGeom/custGeom) or xfrm.
 */
export function patchElementFill(originalXml: string, fill: FillPatch): string {
  originalXml = expandEmptySpPr(originalXml)
  const spPrOpen = /<p:spPr(\s[^>]*)?>/.exec(originalXml)
  if (!spPrOpen) return originalXml
  const innerStart = spPrOpen.index + spPrOpen[0].length
  const spPrClose = originalXml.indexOf('</p:spPr>', innerStart)
  if (spPrClose < 0) return originalXml

  const children = topLevelChildren(originalXml, innerStart, spPrClose)
  const existing = children.find((c) => FILL_TAGS.has(c.name))
  if (existing) {
    const fillXml = patchFillNodeXml(
      originalXml.slice(existing.start, existing.end),
      existing.name,
      fill,
    )
    return originalXml.slice(0, existing.start) + fillXml + originalXml.slice(existing.end)
  }
  const fillXml = buildFillXml(fill)
  // Insert after the geometry (OOXML order: xfrm → geom → fill → ln)
  const anchor =
    children.find((c) => c.name === 'a:prstGeom' || c.name === 'a:custGeom') ??
    children.find((c) => c.name === 'a:xfrm')
  const at = anchor ? anchor.end : innerStart
  return originalXml.slice(0, at) + fillXml + originalXml.slice(at)
}

// ── Stroke patch (dirtyStroke) ──────────────────────────────────────────

export interface StrokePatch {
  color: string
  widthEmu: number
  /** prstDash preset name; 'solid' removes the prstDash node; undefined keeps the original bytes */
  dash?: string
  /** Line cap attribute (undefined keeps the original bytes) */
  cap?: 'flat' | 'rnd' | 'sq'
  /** Compound type attribute ('sng' removes it; undefined keeps the original bytes) */
  compound?: 'sng' | 'dbl' | 'thickThin' | 'thinThick' | 'tri'
  /** Join child element (undefined keeps the original bytes) */
  join?: 'round' | 'bevel' | 'miter'
  /** Gradient line: replaces the fill child (color then only feeds callers' fallbacks); angle in 1/60000° */
  gradient?: { stops: Array<{ pos: number; color: string }>; angle: number }
}

const JOIN_XML: Record<NonNullable<StrokePatch['join']>, string> = {
  round: '<a:round/>',
  bevel: '<a:bevel/>',
  // PowerPoint's default miter limit (8×)
  miter: '<a:miter lim="800000"/>',
}

/** The <a:ln> fill child for a stroke patch: gradient line, solid color (alpha kept), or noFill. */
function strokeFillXml(stroke: StrokePatch | null): string {
  if (!stroke) return '<a:noFill/>'
  if (stroke.gradient)
    return buildFillXml({ stops: stroke.gradient.stops, angle: stroke.gradient.angle })
  return `<a:solidFill>${srgbClrXml(stroke.color)}</a:solidFill>`
}

/** Set/replace/remove one attribute inside an <a:ln> attribute string. */
function setLnAttr(attrs: string, name: string, value: string | null): string {
  const re = new RegExp(`\\s${name}="[^"]*"`)
  if (value === null) return attrs.replace(re, '')
  const decl = `${name}="${value}"`
  return re.test(attrs) ? attrs.replace(re, ` ${decl}`) : ` ${decl}${attrs}`
}

/** In-place patch of <a:ln>: change the w/cap/cmpd attributes, replace the fill child and
 * (when requested) the prstDash / join children; all other bytes are kept. */
function patchLnXml(lnXml: string, stroke: StrokePatch | null): string {
  const open = /^<a:ln((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/.exec(lnXml)
  if (!open) return lnXml
  let attrs = open[1] ?? ''
  if (stroke) {
    attrs = setLnAttr(attrs, 'w', String(clampInt(stroke.widthEmu, 0, 20116800)))
    if (stroke.cap !== undefined) attrs = setLnAttr(attrs, 'cap', stroke.cap)
    if (stroke.compound !== undefined)
      attrs = setLnAttr(attrs, 'cmpd', stroke.compound === 'sng' ? null : stroke.compound)
  }
  const fillXml = strokeFillXml(stroke)
  const dashXml =
    stroke?.dash && stroke.dash !== 'solid'
      ? `<a:prstDash val="${escapeXmlAttr(stroke.dash)}"/>`
      : ''
  const joinXml = stroke?.join ? JOIN_XML[stroke.join] : ''
  if (open[2] === '/') return `<a:ln${attrs}>${fillXml}${dashXml}${joinXml}</a:ln>`
  const innerStart = open[0].length
  const innerEnd = lnXml.lastIndexOf('</a:ln>')
  if (innerEnd < 0) return lnXml
  const children = topLevelChildren(lnXml, innerStart, innerEnd)
  const fill = children.find((c) => FILL_TAGS.has(c.name))
  // fill is the first child in the CT_LineProperties sequence; insert at the front when missing
  let inner = fill
    ? lnXml.slice(innerStart, fill.start) + fillXml + lnXml.slice(fill.end, innerEnd)
    : fillXml + lnXml.slice(innerStart, innerEnd)
  if (stroke && stroke.dash !== undefined) {
    inner = inner.replace(/<a:prstDash\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:prstDash>)/, '')
    if (dashXml) {
      // CT_LineProperties order: fill → prstDash → join → headEnd → tailEnd
      const fillEnd = inner.indexOf(fillXml) + fillXml.length
      inner = inner.slice(0, fillEnd) + dashXml + inner.slice(fillEnd)
    }
  }
  if (stroke && stroke.join !== undefined) {
    inner = inner.replace(
      /<a:(?:round|bevel|miter)\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:(?:round|bevel|miter)>)/,
      '',
    )
    // join sits after prstDash (when present), otherwise right after the fill
    const dashEl = /<a:prstDash\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/a:prstDash>)/.exec(inner)
    const at = dashEl ? dashEl.index + dashEl[0].length : inner.indexOf(fillXml) + fillXml.length
    inner = inner.slice(0, at) + joinXml + inner.slice(at)
  }
  return `<a:ln${attrs}>${inner}</a:ln>`
}

/**
 * In-place patch of an element's stroke (the <a:ln> direct child of spPr):
 * stroke=null -> replace the fill child with <a:noFill/> (explicit no stroke, overriding
 * theme inheritance); otherwise change the w attribute and replace the fill child with a
 * solid color. With an existing a:ln only these spots are touched; other attributes
 * (cap/cmpd/algn) and children (headEnd/tailEnd/join) keep their original bytes; the
 * prstDash child is only rewritten when stroke.dash is set; without an a:ln, insert
 * after the fill/geometry.
 */
export function patchElementStroke(originalXml: string, stroke: StrokePatch | null): string {
  originalXml = expandEmptySpPr(originalXml)
  const spPrOpen = /<p:spPr(\s[^>]*)?>/.exec(originalXml)
  if (!spPrOpen) return originalXml
  const innerStart = spPrOpen.index + spPrOpen[0].length
  const spPrClose = originalXml.indexOf('</p:spPr>', innerStart)
  if (spPrClose < 0) return originalXml

  const children = topLevelChildren(originalXml, innerStart, spPrClose)
  const existing = children.find((c) => c.name === 'a:ln')
  if (existing) {
    const patched = patchLnXml(originalXml.slice(existing.start, existing.end), stroke)
    return originalXml.slice(0, existing.start) + patched + originalXml.slice(existing.end)
  }

  const lnXml = stroke
    ? `<a:ln w="${clampInt(stroke.widthEmu, 0, 20116800)}"${stroke.cap ? ` cap="${stroke.cap}"` : ''}${
        stroke.compound && stroke.compound !== 'sng' ? ` cmpd="${stroke.compound}"` : ''
      }>${strokeFillXml(stroke)}${
        stroke.dash && stroke.dash !== 'solid'
          ? `<a:prstDash val="${escapeXmlAttr(stroke.dash)}"/>`
          : ''
      }${stroke.join ? JOIN_XML[stroke.join] : ''}</a:ln>`
    : '<a:ln><a:noFill/></a:ln>'
  // Insert after fill / geometry / xfrm (OOXML order: xfrm → geom → fill → ln)
  const anchor =
    children.find((c) => FILL_TAGS.has(c.name)) ??
    children.find((c) => c.name === 'a:prstGeom' || c.name === 'a:custGeom') ??
    children.find((c) => c.name === 'a:xfrm')
  // without any of them a:ln still precedes effectLst/scene3d/sp3d/extLst
  const at = anchor ? anchor.end : innerStart
  return originalXml.slice(0, at) + lnXml + originalXml.slice(at)
}

// ── Slide background patch ──────────────────────────────────────────────

// ── Picture crop patch (dirtySrcRect) ───────────────────────────────────

/** The largest crop fraction <a:srcRect> can hold (its sides are 32-bit integers of 1/1000 %) */
export const SRC_RECT_LIMIT = 21474

/**
 * In-place patch of the <a:srcRect> inside a <p:pic>'s <p:blipFill>:
 * srcRect=null removes the srcRect (show the full image); otherwise writes the
 * l/t/r/b attributes (1/1000 %). Crop values are 0..1 fractions, converted to
 * OOXML's 0..100000 integers.
 */
export function patchPictureSrcRect(
  originalXml: string,
  srcRect: { l: number; t: number; r: number; b: number } | null,
): string {
  // Locate the <p:blipFill> range
  const blipFillOpen = /<p:blipFill(\s[^>]*)?>/.exec(originalXml)
  if (!blipFillOpen) return originalXml
  const innerStart = blipFillOpen.index + blipFillOpen[0].length
  const blipFillClose = originalXml.indexOf('</p:blipFill>', innerStart)
  if (blipFillClose < 0) return originalXml

  // Remove the old srcRect (self-closing)
  const existing = /<a:srcRect[^/]*\/>|<a:srcRect[^>]*>[\s\S]*?<\/a:srcRect>/.exec(
    originalXml.slice(blipFillOpen.index, blipFillClose + '</p:blipFill>'.length),
  )
  let xmlInner = originalXml
  if (existing) {
    const absStart = blipFillOpen.index + existing.index
    xmlInner = originalXml.slice(0, absStart) + originalXml.slice(absStart + existing[0].length)
  }

  if (!srcRect) return xmlInner

  // Build the new srcRect (write only non-zero attributes; omitting 0 values follows OOXML minimalism)
  // a negative side leaves the frame empty past that edge of the image (Crop > Fit); a frame
  // wholly past the image has a side above 1. The file holds what a 32-bit integer does.
  const to5 = (v: number) =>
    Math.round(Math.max(-SRC_RECT_LIMIT, Math.min(SRC_RECT_LIMIT, v)) * 100000)
  const l = to5(srcRect.l)
  const t = to5(srcRect.t)
  const r = to5(srcRect.r)
  const b = to5(srcRect.b)
  const attrs =
    (l ? ` l="${l}"` : '') +
    (t ? ` t="${t}"` : '') +
    (r ? ` r="${r}"` : '') +
    (b ? ` b="${b}"` : '')
  const srcRectXml = `<a:srcRect${attrs}/>`

  // Insert after <a:blip> (OOXML blipFill order: blip → srcRect → fillMode)
  const blipFillOpenNew = /<p:blipFill(\s[^>]*)?>/.exec(xmlInner)
  if (!blipFillOpenNew) return xmlInner
  const innerStartNew = blipFillOpenNew.index + blipFillOpenNew[0].length
  const blipFillCloseNew = xmlInner.indexOf('</p:blipFill>', innerStartNew)
  if (blipFillCloseNew < 0) return xmlInner

  const children = topLevelChildren(xmlInner, innerStartNew, blipFillCloseNew)
  const blipChild = children.find((c) => c.name === 'a:blip')
  const insertAt = blipChild ? blipChild.end : innerStartNew
  return xmlInner.slice(0, insertAt) + srcRectXml + xmlInner.slice(insertAt)
}

/** Slide background image write-back parameters (the rel must already exist in the slide's rels). */
export interface BackgroundImagePatch {
  imageRid: string
  /** Tile instead of stretch */
  tile?: boolean
}

export type BackgroundFillPatch = string | GradientFillPatch | BackgroundImagePatch

/**
 * In-place patch of a slide's bodyPrefix: replace/inject the <p:bg> under <p:cSld>
 * with a solid color, gradient, or picture fill. Returns the new bodyPrefix (the
 * caller writes it back to slide.bodyPrefix and flags a rebuild).
 */
export function patchSlideBackgroundXml(bodyPrefix: string, fill: BackgroundFillPatch): string {
  const fillXml =
    typeof fill === 'object' && 'imageRid' in fill
      ? `<a:blipFill><a:blip r:embed="${fill.imageRid}"/>` +
        (fill.tile
          ? '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>'
          : '<a:stretch><a:fillRect/></a:stretch>') +
        '</a:blipFill>'
      : buildFillXml(fill)
  const bgXml = `<p:bg><p:bgPr>${fillXml}<a:effectLst/></p:bgPr></p:bg>`
  const existing = /<p:bg>[\s\S]*?<\/p:bg>|<p:bg\s[^>]*\/>/.exec(bodyPrefix)
  if (existing) {
    return (
      bodyPrefix.slice(0, existing.index) +
      bgXml +
      bodyPrefix.slice(existing.index + existing[0].length)
    )
  }
  const cSld = /<p:cSld(\s[^>]*)?>/.exec(bodyPrefix)
  if (!cSld) return bodyPrefix
  const at = cSld.index + cSld[0].length
  return bodyPrefix.slice(0, at) + bgXml + bodyPrefix.slice(at)
}

/** Remove the slide's own <p:bg> override (background falls back to layout/master). */
export function removeSlideBackgroundXml(bodyPrefix: string): string {
  const existing = /<p:bg>[\s\S]*?<\/p:bg>|<p:bg\s[^>]*\/>/.exec(bodyPrefix)
  if (!existing) return bodyPrefix
  return bodyPrefix.slice(0, existing.index) + bodyPrefix.slice(existing.index + existing[0].length)
}

/**
 * Toggle showMasterSp on the <p:sld> root ("hide background graphics").
 * hidden=true writes showMasterSp="0"; hidden=false removes the attribute
 * (default is shown).
 */
export function patchSlideShowMasterSpXml(bodyPrefix: string, hidden: boolean): string {
  const open = /<p:sld((?:\s(?:"[^"]*"|'[^']*'|[^"'>])*?)?)>/.exec(bodyPrefix)
  if (!open) return bodyPrefix
  let attrs = (open[1] ?? '').replace(/\s+showMasterSp=(?:"[^"]*"|'[^']*')/, '')
  if (hidden) attrs += ' showMasterSp="0"'
  return (
    bodyPrefix.slice(0, open.index) +
    `<p:sld${attrs}>` +
    bodyPrefix.slice(open.index + open[0].length)
  )
}

// ── Slide transition patch ──────────────────────────────────────────────

export {
  TRANSITION_KINDS,
  transitionVariantsOf,
  type SlideTransitionKind,
  type SlideTransitionVariant,
} from './transition-kinds'

/**
 * Morph transition: PowerPoint 2019+'s <p159:morph> (2015/09/main namespace), wrapped
 * in mc:AlternateContent — older PowerPoint uses the Fallback fade without erroring.
 */
const morphTransitionXml = (option: SlideTransitionVariant | undefined): string =>
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">' +
  `<p:transition spd="slow" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" p14:dur="${TRANSITION_DEFAULT_MS.morph}">` +
  `<p159:morph option="${option && MORPH_OPTIONS.includes(option) ? option : 'byObject'}"/></p:transition></mc:Choice>` +
  '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>' +
  '</mc:AlternateContent>'

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const P14_NS = 'http://schemas.microsoft.com/office/powerpoint/2010/main'
const P15_NS = 'http://schemas.microsoft.com/office/powerpoint/2012/main'

/**
 * A new transition as PowerPoint writes it: the 2006 effects bare, the 2010 and 2012
 * ones in an AlternateContent Choice with their duration, a fade as the Fallback.
 */
function transitionXml(
  kind: Exclude<SlideTransitionKind, 'none' | 'morph'>,
  variant?: SlideTransitionVariant | null,
): string {
  const { ns, xml } = transitionElement(kind, variant)
  const speedOnly = TRANSITION_SPEED_ONLY[kind]
  if (ns === 'p' && speedOnly) return `<p:transition spd="${speedOnly}">${xml}</p:transition>`
  const dur = speedOnly
    ? null
    : kind === 'random'
      ? TRANSITION_RANDOM_MS
      : TRANSITION_DEFAULT_MS[kind]
  const speed = speedOnly ?? speedOf(dur!)
  // fast is the schema default, which PowerPoint leaves out
  const spd = speed === 'fast' ? '' : ` spd="${speed}"`
  const p14dur = dur == null ? '' : ` p14:dur="${dur}"`
  const open =
    ns === 'p15'
      ? `<mc:Choice xmlns:p15="${P15_NS}" Requires="p15"><p:transition${spd} xmlns:p14="${P14_NS}"${p14dur}>`
      : `<mc:Choice xmlns:p14="${P14_NS}" Requires="p14"><p:transition${spd}${p14dur}>`
  // a reader without the 2010 duration plays an effect of its own time: the same one when
  // it is a 2006 effect, a fade otherwise
  const fallback = ns === 'p' ? xml : '<p:fade/>'
  return (
    `<mc:AlternateContent xmlns:mc="${MC_NS}">${open}${xml}</p:transition></mc:Choice>` +
    `<mc:Fallback><p:transition${spd}>${fallback}</p:transition></mc:Fallback></mc:AlternateContent>`
  )
}

const TRANSITION_RE = /<p:transition\b[^>]*\/>|<p:transition\b[^>]*>[\s\S]*?<\/p:transition>/
/** AlternateContent-wrapped transition (only counts when Choice is immediately followed by p:transition, avoiding other AC blocks). */
const AC_TRANSITION_RE =
  /<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<p:transition\b[\s\S]*?<\/mc:AlternateContent>/

/** <p:transition>'s schema insertion point: after clrMapOvr, else after </p:cSld> (before timing); -1 when not found. */
function transitionInsertPos(body: string): number {
  const clrMap = /<p:clrMapOvr\b[^>]*\/>|<p:clrMapOvr\b[^>]*>[\s\S]*?<\/p:clrMapOvr>/.exec(body)
  if (clrMap) return clrMap.index + clrMap[0].length
  const cSldEnd = body.indexOf('</p:cSld>')
  return cSldEnd >= 0 ? cSldEnd + '</p:cSld>'.length : -1
}

/**
 * In-place patch of the bodySuffix's <p:transition> (schema order: after clrMapOvr,
 * before timing). kind='none' only removes the effect; 'morph' writes an
 * AlternateContent-wrapped p159:morph. A configured auto-advance time (advTm) is
 * kept when switching effects. Returns
 * the new bodySuffix.
 */
export function patchSlideTransitionXml(
  bodySuffix: string,
  kind: SlideTransitionKind,
  variant?: SlideTransitionVariant,
): string {
  const advTm = readSlideAdvanceTimeXml(bodySuffix)
  const onClick = readSlideAdvanceOnClickXml(bodySuffix)
  const keepAdvance = (body: string): string => {
    const timed = advTm == null ? body : patchSlideAdvanceTimeXml(body, advTm)
    return onClick ? timed : patchSlideAdvanceOnClickXml(timed, false)
  }
  // the sound belongs to the slide change, whatever effect draws it
  const sound = SND_AC_RE.exec(
    (AC_TRANSITION_RE.exec(bodySuffix) ?? TRANSITION_RE.exec(bodySuffix))?.[0] ?? '',
  )?.[0]
  const keepSound = (body: string): string =>
    sound ? patchSlideTransitionSoundXml(body, sound) : body
  const stripped = bodySuffix.replace(AC_TRANSITION_RE, '').replace(TRANSITION_RE, '')
  if (kind === 'none') return keepSound(keepAdvance(stripped))
  const xml = kind === 'morph' ? morphTransitionXml(variant) : transitionXml(kind, variant)
  const at = transitionInsertPos(stripped)
  if (at < 0) return stripped
  return keepSound(keepAdvance(stripped.slice(0, at) + xml + stripped.slice(at)))
}

// ── Transition sound (<p:sndAc> inside <p:transition>) ──────────────────

const SND_AC_RE = /<p:sndAc\s*\/>|<p:sndAc\b[^>]*>[\s\S]*?<\/p:sndAc>/

export type SlideTransitionSound =
  { kind: 'none' } | { kind: 'stop' } | { kind: 'file'; name: string; loop: boolean; rId: string }

/** The sound the slide's transition starts, or its "stop previous sound". */
export function readSlideTransitionSoundXml(bodySuffix: string): SlideTransitionSound {
  const block = (AC_TRANSITION_RE.exec(bodySuffix) ?? TRANSITION_RE.exec(bodySuffix))?.[0] ?? ''
  const snd = SND_AC_RE.exec(block)?.[0] ?? ''
  if (/<p:endSnd\b/.test(snd)) return { kind: 'stop' }
  const start = /<p:stSnd\b([^>]*)>\s*<p:snd\b([^>]*)\/?>/.exec(snd)
  const rId = start && /\br:embed="([^"]*)"/.exec(start[2]!)?.[1]
  if (!start || !rId) return { kind: 'none' }
  const name = /\bname="([^"]*)"/.exec(start[2]!)?.[1] ?? ''
  return {
    kind: 'file',
    name: name
      .replace(/&quot;/g, '"')
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&amp;/g, '&'),
    loop: /\bloop="(?:1|true)"/.test(start[1]!),
    rId,
  }
}

/**
 * Put `sndAc` (a whole <p:sndAc> element, or null for no sound) into every
 * <p:transition> of the slide: after the effect, ahead of an extLst. A slide
 * without a transition gets one that carries the sound alone, as PowerPoint
 * writes it; one left with nothing in it is removed.
 */
export function patchSlideTransitionSoundXml(bodySuffix: string, sndAc: string | null): string {
  const m = AC_TRANSITION_RE.exec(bodySuffix) ?? TRANSITION_RE.exec(bodySuffix)
  if (!m) {
    const at = transitionInsertPos(bodySuffix)
    if (!sndAc || at < 0) return bodySuffix
    return `${bodySuffix.slice(0, at)}<p:transition>${sndAc}</p:transition>${bodySuffix.slice(at)}`
  }
  const block = m[0].replace(
    /<p:transition\b([^>]*?)(?:\/>|>([\s\S]*?)<\/p:transition>)/g,
    (_all, attrs: string, inner: string | undefined) => {
      const rest = (inner ?? '').replace(SND_AC_RE, '')
      const ext = rest.indexOf('<p:extLst')
      const at = ext >= 0 ? ext : rest.length
      const next = rest.slice(0, at) + (sndAc ?? '') + rest.slice(at)
      return next ? `<p:transition${attrs}>${next}</p:transition>` : `<p:transition${attrs}/>`
    },
  )
  const bare = block === '<p:transition/>'
  return (
    bodySuffix.slice(0, m.index) + (bare ? '' : block) + bodySuffix.slice(m.index + m[0].length)
  )
}

const EFFECT_RE = /<([\w.]+):(?!transition\b|sndAc\b|extLst\b)(\w+)\b([^>]*?)\/?>/

/** The effect element of the slide's transition (the Choice's, when it is wrapped). */
function readEffect(bodySuffix: string): ReturnType<typeof readTransitionElement> {
  const m = AC_TRANSITION_RE.exec(bodySuffix) ?? TRANSITION_RE.exec(bodySuffix)
  const open = m && /<p:transition\b[^>]*>/.exec(m[0])
  if (!m || !open || open[0].endsWith('/>')) return null
  const inner = m[0].slice(open.index + open[0].length)
  const el = EFFECT_RE.exec(inner.slice(0, inner.indexOf('</p:transition>')))
  if (!el) return null
  const attrs: Record<string, string> = {}
  for (const a of el[3]!.matchAll(/([\w:]+)="([^"]*)"/g)) attrs[a[1]!] = a[2]!
  return readTransitionElement(el[2]!, attrs)
}

/** Read the current transition from the bodySuffix (for UI echo; unmodeled effects map to 'none'). */
export function readSlideTransitionXml(bodySuffix: string): SlideTransitionKind {
  return readEffect(bodySuffix)?.kind ?? 'none'
}

/** The variant the slide's transition is set to; null when it has none or one the model does not list. */
export function readSlideTransitionVariantXml(bodySuffix: string): SlideTransitionVariant | null {
  return readEffect(bodySuffix)?.variant ?? null
}

/** Change only the choice of the transition already set, keeping how long it runs; other kinds are left as they are. */
export function patchSlideTransitionVariantXml(
  bodySuffix: string,
  variant: SlideTransitionVariant,
): string {
  const kind = readSlideTransitionXml(bodySuffix)
  if (!transitionVariantsOf(kind).includes(variant)) return bodySuffix
  const dur = readSlideTransitionDurationXml(bodySuffix)
  const next = patchSlideTransitionXml(bodySuffix, kind, variant)
  return dur == null ? next : patchSlideTransitionDurationXml(next, dur)
}

/**
 * Give one slide the transition of another exactly as the file has it: effect,
 * direction (listed or not), duration and advance settings. A source without a
 * transition clears the target's.
 */
export function copySlideTransitionXml(fromSuffix: string, toSuffix: string): string {
  const block = AC_TRANSITION_RE.exec(fromSuffix) ?? TRANSITION_RE.exec(fromSuffix)
  // a sound names a part through the slide's own relationships: each slide keeps its own
  const own = SND_AC_RE.exec(
    (AC_TRANSITION_RE.exec(toSuffix) ?? TRANSITION_RE.exec(toSuffix))?.[0] ?? '',
  )?.[0]
  const stripped = toSuffix.replace(AC_TRANSITION_RE, '').replace(TRANSITION_RE, '')
  const at = transitionInsertPos(stripped)
  if (at < 0) return stripped
  const copied = block ? stripped.slice(0, at) + block[0] + stripped.slice(at) : stripped
  return patchSlideTransitionSoundXml(copied, own ?? null)
}

// ── Transition duration (<p:transition spd p14:dur>) and click advance (advClick) ────

const SPEED_MS = { fast: 500, med: 750, slow: 1000 } as const

function speedOf(ms: number): keyof typeof SPEED_MS {
  return ms <= SPEED_MS.fast ? 'fast' : ms <= SPEED_MS.med ? 'med' : 'slow'
}

/** Duration in ms: the exact p14:dur when the file has one, else what spd stands for; null when neither is set. */
export function readSlideTransitionDurationXml(bodySuffix: string): number | null {
  const m = AC_TRANSITION_RE.exec(bodySuffix) ?? TRANSITION_RE.exec(bodySuffix)
  if (!m) return null
  const dur = /\bp14:dur="(\d+)"/.exec(m[0])
  if (dur) return Number(dur[1])
  const spd = /\bspd="(fast|med|slow)"/.exec(m[0])
  return spd ? SPEED_MS[spd[1] as keyof typeof SPEED_MS] : null
}

/**
 * Set how long the transition runs. The exact time is a PowerPoint 2010 attribute,
 * so it goes in an AlternateContent Choice; the Fallback keeps the nearest spd.
 * A slide with no effect has nothing to time and is returned unchanged.
 */
export function patchSlideTransitionDurationXml(bodySuffix: string, ms: number): string {
  if (readSlideTransitionXml(bodySuffix) === 'none') return bodySuffix
  const dur = clampInt(ms, 0, 4294967295)
  const withSpeed = (tag: string) =>
    tag
      .replace(/\s+spd="[^"]*"/, '')
      .replace(/\s+p14:dur="[^"]*"/, '')
      .replace(/^<p:transition/, `<p:transition spd="${speedOf(dur)}"`)
  const ac = AC_TRANSITION_RE.exec(bodySuffix)
  if (ac) {
    let seen = 0
    const block = ac[0].replace(/<p:transition\b[^>]*>/g, (tag, at: number) => {
      const out = withSpeed(tag)
      if (seen++ > 0) return out
      const declared = /xmlns:p14=/.test(ac[0].slice(0, at) + tag)
      return out.replace(
        /^<p:transition/,
        `<p:transition${declared ? '' : ` xmlns:p14="${P14_NS}"`} p14:dur="${dur}"`,
      )
    })
    return bodySuffix.slice(0, ac.index) + block + bodySuffix.slice(ac.index + ac[0].length)
  }
  const bare = TRANSITION_RE.exec(bodySuffix)
  if (!bare) return bodySuffix
  const open = /^<p:transition\b[^>]*>/.exec(bare[0])![0]
  const rest = bare[0].slice(open.length)
  const fallback = withSpeed(open) + rest
  const choice = withSpeed(open).replace(/^<p:transition/, `<p:transition p14:dur="${dur}"`) + rest
  const block =
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
    `<mc:Choice xmlns:p14="${P14_NS}" Requires="p14">${choice}</mc:Choice>` +
    `<mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`
  return bodySuffix.slice(0, bare.index) + block + bodySuffix.slice(bare.index + bare[0].length)
}

/** Whether a mouse click moves on from this slide (advClick, true when unset). */
export function readSlideAdvanceOnClickXml(bodySuffix: string): boolean {
  const m = AC_TRANSITION_RE.exec(bodySuffix) ?? TRANSITION_RE.exec(bodySuffix)
  return !(m && /\badvClick="(0|false)"/.test(m[0]))
}

/** Turn click advance off (advClick="0") or back on (attribute removed). */
export function patchSlideAdvanceOnClickXml(bodySuffix: string, onClick: boolean): string {
  const setAttr = (block: string) =>
    block.replace(/<p:transition\b[^>]*>/g, (tag) => {
      const cleaned = tag.replace(/\s+advClick="[^"]*"/, '')
      return onClick ? cleaned : cleaned.replace(/^<p:transition/, '<p:transition advClick="0"')
    })
  const m = AC_TRANSITION_RE.exec(bodySuffix) ?? TRANSITION_RE.exec(bodySuffix)
  if (m)
    return bodySuffix.slice(0, m.index) + setAttr(m[0]) + bodySuffix.slice(m.index + m[0].length)
  if (onClick) return bodySuffix
  const at = transitionInsertPos(bodySuffix)
  if (at < 0) return bodySuffix
  return bodySuffix.slice(0, at) + '<p:transition advClick="0"/>' + bodySuffix.slice(at)
}

// ── Auto-advance time patch (<p:transition advTm="ms">, for saving rehearsed timings) ────

/** Set/remove advTm on every <p:transition> open tag in the block (both Choice/Fallback in morph's AC wrapper). */
function patchAdvTmAttr(block: string, ms: number | null): string {
  return block.replace(/<p:transition\b[^>]*>/g, (tag) => {
    const cleaned = tag.replace(/\s+advTm="[^"]*"/, '')
    if (ms == null) return cleaned
    return cleaned.replace(
      /(\s*\/)?>$/,
      (_m, close: string | undefined) => ` advTm="${clampInt(ms, 0, 4294967295)}"${close ?? ''}>`,
    )
  })
}

/**
 * In-place patch of the bodySuffix's auto-advance time (PowerPoint's "advance slide
 * after / rehearse timings"). ms=null removes it; when the slide has no transition,
 * a new empty <p:transition> carrying only advTm is created. Returns the new bodySuffix.
 */
export function patchSlideAdvanceTimeXml(bodySuffix: string, ms: number | null): string {
  const m = AC_TRANSITION_RE.exec(bodySuffix) ?? TRANSITION_RE.exec(bodySuffix)
  if (m)
    return (
      bodySuffix.slice(0, m.index) +
      patchAdvTmAttr(m[0], ms) +
      bodySuffix.slice(m.index + m[0].length)
    )
  if (ms == null) return bodySuffix
  const at = transitionInsertPos(bodySuffix)
  if (at < 0) return bodySuffix
  return (
    bodySuffix.slice(0, at) +
    `<p:transition advTm="${clampInt(ms, 0, 4294967295)}"/>` +
    bodySuffix.slice(at)
  )
}

/** Read the auto-advance time from the bodySuffix (ms; null when unset). */
export function readSlideAdvanceTimeXml(bodySuffix: string): number | null {
  const m = AC_TRANSITION_RE.exec(bodySuffix) ?? TRANSITION_RE.exec(bodySuffix)
  const adv = m && /\badvTm="(\d+)"/.exec(m[0])
  return adv ? Number(adv[1]) : null
}

// ── Hidden slide patch (<p:sld show="0">, skipped during slideshow) ─────

const SLD_OPEN_RE = /<p:sld\b[^>]*>/

/** In-place patch of the show attribute on the bodyPrefix root element; hidden=false removes it. Returns the new bodyPrefix. */
export function patchSlideHiddenXml(bodyPrefix: string, hidden: boolean): string {
  const m = SLD_OPEN_RE.exec(bodyPrefix)
  if (!m) return bodyPrefix
  let tag = m[0].replace(/\s+show="[^"]*"/, '')
  if (hidden) tag = `${tag.slice(0, -1)} show="0">`
  return bodyPrefix.slice(0, m.index) + tag + bodyPrefix.slice(m.index + m[0].length)
}

/** Read whether the bodyPrefix marks the slide as hidden. */
export function readSlideHiddenXml(bodyPrefix: string): boolean {
  const m = SLD_OPEN_RE.exec(bodyPrefix)
  return !!m && /\sshow="0"/.test(m[0])
}

// ── Geometry patch (dirtyTransform) ─────────────────────────────────────

export function generateXfrmXml(t: Transform, tag = 'a:xfrm'): string {
  const attrs =
    (t.rot ? ` rot="${angleAttr(t.rot)}"` : '') +
    (t.flipH ? ' flipH="1"' : '') +
    (t.flipV ? ' flipV="1"' : '')
  const o = t.offset
  return `<${tag}${attrs}><a:off x="${emuAttr(o.x)}" y="${emuAttr(o.y)}"/><a:ext cx="${posEmuAttr(o.cx)}" cy="${posEmuAttr(o.cy)}"/></${tag}>`
}

/**
 * In-place patch of an element's xfrm (off/ext/rot/flip all taken from the model):
 * - sp/pic/grpSp: the first <a:xfrm> inside spPr/grpSpPr; when absent (placeholder
 *   inheriting geometry), inject a full <a:xfrm> after the spPr open tag.
 * - graphicFrame (table/chart/smartart/ole passthrough): <p:xfrm> (directly
 *   containing a:off/a:ext, required by the schema). Embedded content (OLE preview
 *   pictures etc.) may carry its own a:xfrm, so p:xfrm must be matched.
 *   Non-graphicFrame passthroughs have no p:xfrm and are returned unchanged.
 * - Existing xfrm: replace the whole block, but keep children other than off/ext
 *   (a group's chOff/chExt untouched).
 */
export function patchElementXfrm(el: SlideElement, originalXml: string): string {
  const t = el.transform
  const isFrame = el.type === 'table' || el.type === 'chart' || el.type === 'passthrough'
  const xfrmTag = isFrame ? 'p:xfrm' : 'a:xfrm'
  const open = new RegExp(`<${xfrmTag}(\\s[^>]*)?>`).exec(originalXml)
  if (open) {
    const start = open.index
    const close = originalXml.indexOf(`</${xfrmTag}>`, start)
    if (close < 0) return originalXml
    const end = close + `</${xfrmTag}>`.length
    const inner = originalXml.slice(start + open[0].length, close)
    // Keep children other than off/ext (chOff/chExt…)
    const rest = inner.replace(/<a:off\s[^>]*\/>|<a:ext\s[^>]*\/>/g, '')
    const attrs =
      (t.rot ? ` rot="${angleAttr(t.rot)}"` : '') +
      (t.flipH ? ' flipH="1"' : '') +
      (t.flipV ? ' flipV="1"' : '')
    const o = t.offset
    const replaced =
      `<${xfrmTag}${attrs}>` +
      `<a:off x="${emuAttr(o.x)}" y="${emuAttr(o.y)}"/><a:ext cx="${posEmuAttr(o.cx)}" cy="${posEmuAttr(o.cy)}"/>` +
      rest +
      `</${xfrmTag}>`
    return originalXml.slice(0, start) + replaced + originalXml.slice(end)
  }
  if (isFrame) return originalXml
  // No xfrm: inject after the spPr / grpSpPr open tag (self-closing <p:spPr/> expanded first)
  const spPr = /<(p:spPr|p:grpSpPr|pic:spPr)(\s[^>]*?)?(\/?)>/.exec(originalXml)
  if (!spPr) return originalXml
  const tag = spPr[1]!
  if (spPr[3] === '/') {
    const openTag = `<${tag}${spPr[2] ?? ''}>`
    return (
      originalXml.slice(0, spPr.index) +
      openTag +
      generateXfrmXml(t) +
      `</${tag}>` +
      originalXml.slice(spPr.index + spPr[0].length)
    )
  }
  const insertAt = spPr.index + spPr[0].length
  return originalXml.slice(0, insertAt) + generateXfrmXml(t) + originalXml.slice(insertAt)
}

/**
 * Write back <a:normAutofit>'s fontScale/lnSpcReduction (thousandths of a percent,
 * 62500 = 62.5%). Clears the attribute when the ratio ≈1 / no reduction
 * (defaults are not written). Only effective when bodyPr already has
 * normAutofit (elements with autofit=shrink always do).
 */
export function patchBodyPrAutofit(
  xml: string,
  fontScale: number,
  lnSpcReduction?: number,
): string {
  const attrs =
    (fontScale < 0.999 ? ` fontScale="${clampInt(fontScale * 100000, 1000, 100000)}"` : '') +
    (lnSpcReduction ? ` lnSpcReduction="${clampInt(lnSpcReduction * 100000, 0, 13200000)}"` : '')
  return xml.replace(
    /<a:normAutofit\b[^>]*?(?:\/>|>\s*<\/a:normAutofit>)/,
    `<a:normAutofit${attrs}/>`,
  )
}
