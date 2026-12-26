/**
 * Plain-text view of a header/footer part, shared by the on-canvas editing
 * surface and the AI set_header_footer tool: paragraphs edit as lines, the
 * invisible PAGE / NUMPAGES / SECTIONPAGES field sentinels as visible {PAGE} /
 * {NUMPAGES} / {SECTIONPAGES} tokens. Layout-table rows (cells), text boxes and
 * images stay out of the text flow and keep their original content.
 */
import {
  BUILT_IN_HF_TAB_STOPS,
  PAGE_MARK,
  SECTION_PAGES_MARK,
  TOTAL_PAGES_MARK,
  type HeaderFooter,
  type HfImage,
  type HfParagraph,
  type Run,
  type StyleInfo,
} from '@genoffice/docx-engine'

export const PAGE_TOKEN = '{PAGE}'
export const TOTAL_TOKEN = '{NUMPAGES}'
export const SECTION_TOKEN = '{SECTIONPAGES}'

/** effective paragraphs: rich paras when present, else the legacy single line */
export function hfParasOf(value: HeaderFooter, images?: HfImage[] | null): HfParagraph[] {
  if (value.paras?.length) return value.paras
  const runs: Run[] = value.text ? [{ text: value.text }] : []
  if (value.pageNumber && !value.text.includes('#') && !value.text.includes(PAGE_MARK)) {
    runs.push({ text: runs.length > 0 ? ` ${PAGE_MARK}` : PAGE_MARK })
  }
  // Word reserves exactly the picture height for a picture-only part: no text line
  if (runs.length === 0 && images?.some((im) => !im.floating)) return []
  return [{ align: 'center', runs }]
}

/**
 * The line a new header or footer starts with in Word: one paragraph in the
 * document's Header / Footer style, left-aligned with a center and a right tab
 * stop, or in Word's built-in definition when the document has none (the save
 * adds it). Its properties are resolved here like a parsed strip paragraph's.
 */
export function hfBlankPara(
  kind: 'header' | 'footer',
  styles?: ReadonlyMap<string, StyleInfo>,
): HfParagraph {
  const id = kind === 'header' ? 'Header' : 'Footer'
  const own =
    styles?.get(id) ??
    [...(styles?.values() ?? [])].find((s) => s.type === 'paragraph' && s.name === kind)
  if (!own)
    return {
      styleId: id,
      tabStops: [...BUILT_IN_HF_TAB_STOPS],
      spaceAfter: 0,
      lineSpacing: 1,
      lineRule: 'auto',
      lineRawTwips: 240,
      runs: [],
    }
  const d = own.display ?? {}
  return {
    styleId: own.styleId,
    ...(d.align ? { align: d.align } : {}),
    ...(d.tabStops ? { tabStops: d.tabStops } : {}),
    ...(d.spaceAfterTwips !== undefined ? { spaceAfter: d.spaceAfterTwips } : {}),
    ...(d.lineSpacing !== undefined ? { lineSpacing: d.lineSpacing } : {}),
    ...(d.lineRule ? { lineRule: d.lineRule } : {}),
    ...(d.lineRawTwips !== undefined ? { lineRawTwips: d.lineRawTwips } : {}),
    runs: [],
  }
}

/** a part with nothing in it yet: no paragraph, text or page number */
export function hfIsBlank(value: HeaderFooter): boolean {
  return !value.paras?.length && !value.text && !value.pageNumber
}

/** Pictures are not editable: they leave the text runs and return to the
 *  same side of the text they came from (a logo before the title stays first). */
export function hfPictureRuns(runs: Run[]): { leading: Run[]; text: Run[]; trailing: Run[] } {
  const leading: Run[] = []
  const text: Run[] = []
  const trailing: Run[] = []
  for (const run of runs) {
    if (run.image) {
      ;(text.length > 0 ? trailing : leading).push({ ...run, text: '' })
      if (run.text === '') continue
    }
    const { image: _image, ...rest } = run
    text.push(rest)
  }
  return { leading, text, trailing }
}

const shownOnly = (p: HfParagraph) => !!(p.box || p.boxAnchored || p.source?.box || p.source?.bound)

/** one line each; the line of a drawing or box is a blank one; rows, box text and
 *  the text of a bound control are not listed */
export function hfTextLines(paras: readonly HfParagraph[]): HfParagraph[] {
  return paras.filter((p) => !p.cells && !shownOnly(p))
}

const lineText = (p: HfParagraph) =>
  p.runs
    .filter((r) => !r.del)
    .map((r) => r.text)
    .join('')

const withTokens = (text: string) =>
  text
    .replaceAll(PAGE_MARK, PAGE_TOKEN)
    .replaceAll(TOTAL_PAGES_MARK, TOTAL_TOKEN)
    .replaceAll(SECTION_PAGES_MARK, SECTION_TOKEN)

/** the text the part shows and hfEditText leaves out: of its text boxes and bound controls */
export function hfShownOnlyText(value: HeaderFooter): string {
  return withTokens(
    hfParasOf(value)
      .filter((p) => !p.cells && shownOnly(p))
      .map(lineText)
      .join('\n'),
  )
}

export function hfNewLike(para: HfParagraph): HfParagraph {
  const { lineOnly: _line, source: _source, samePlace: _place, ...own } = para
  return own
}

/** the content for another part than the one its paragraphs were read from */
export function hfDetached(value: HeaderFooter): HeaderFooter {
  const { sourcePlaces: _places, ...rest } = value
  if (!value.paras) return rest
  return { ...rest, paras: value.paras.map(({ source: _source, ...para }) => para) }
}

/** editable text of the part: one line per paragraph, field sentinels as tokens */
export function hfEditText(value: HeaderFooter): string {
  return withTokens(hfTextLines(hfParasOf(value)).map(lineText).join('\n'))
}

const hasPageMark = (paras: readonly HfParagraph[]) =>
  paras.some((p) =>
    [p.runs, ...(p.cells?.flatMap((c) => c.paras) ?? [])].some((runs) =>
      runs.some((r) => r.text.includes(PAGE_MARK)),
    ),
  )

/**
 * Map edited lines back onto hfTextLines, each keeping its paragraph's format,
 * first-run styling and place. The line of a drawing takes a blank line only
 * and is never dropped; lines left over follow the last paragraph that took
 * one. So a text set twice, or again after save and reopen, changes nothing.
 */
export function applyHfText(value: HeaderFooter | null, text: string): HeaderFooter {
  const base = value ?? { text: '' }
  const paras = hfParasOf(base)
  const lines = text
    .replace(/\n+$/, '')
    .replaceAll(PAGE_TOKEN, PAGE_MARK)
    .replaceAll(TOTAL_TOKEN, TOTAL_PAGES_MARK)
    .replaceAll(SECTION_TOKEN, SECTION_PAGES_MARK)
    .split('\n')
  const listed = hfTextLines(paras)
  const isListed = new Set(listed)
  const lineOf = (template: HfParagraph, line: string): HfParagraph => {
    const { leading, text: textRuns, trailing } = hfPictureRuns(template.runs)
    // the rewritten line is the accepted text: it must not inherit a tracked wrapper
    const { ins: _ins, del: _del, ...style } = textRuns.find((r) => !r.del) ?? textRuns[0] ?? {}
    return {
      ...template,
      runs: [...leading, ...(line === '' ? [] : [{ ...style, text: line }]), ...trailing],
    }
  }
  const drawingLine = (p: HfParagraph) => !!p.lineOnly && p.runs.length === 0
  const last = listed[listed.length - 1]
  const pattern = [...listed].reverse().find((p) => !p.lineOnly) ?? last
  const taken = new Map<HfParagraph, string>()
  let li = 0
  let anchor: HfParagraph | undefined
  for (const p of listed) {
    if (li >= lines.length) break
    if (drawingLine(p) && lines[li] !== '') continue
    taken.set(p, lines[li++])
    anchor = p
  }
  // nothing is added to a part of only boxes, rows and drawings by a blank text
  const rest = last || lines.some((line) => line !== '') ? lines.slice(li) : []
  const added = rest.map((line) =>
    pattern
      ? { ...lineOf(hfNewLike(pattern), line), samePlace: true as const }
      : lineOf({ align: 'center', runs: [] }, line),
  )
  anchor ??= last
  const edited: HfParagraph[] = []
  const nextParas: HfParagraph[] = []
  for (const p of paras) {
    if (!isListed.has(p) || drawingLine(p)) nextParas.push(p)
    else if (taken.has(p)) {
      // a line set to the text it has is the part's own paragraph still
      edited.push(taken.get(p) === lineText(p) ? p : lineOf(p, taken.get(p)!))
      nextParas.push(edited[edited.length - 1])
    }
    if (p === anchor) nextParas.push(...added)
  }
  if (!anchor) nextParas.push(...added)
  edited.push(...added)
  const nextText = edited.map((p) => p.runs.map((r) => r.text).join('')).join('')
  // a number that stands for a typed '#' stays while the '#' does
  const pageNumber =
    hasPageMark(nextParas) || (!!base.pageNumber && !hasPageMark(paras) && nextText.includes('#'))
  const placed = paras.some((p) => p.source)
  return {
    ...base,
    text: nextText,
    paras: nextParas,
    ...(base.pageNumber !== undefined || pageNumber ? { pageNumber } : {}),
    ...(placed ? { sourcePlaces: true } : {}),
  }
}
