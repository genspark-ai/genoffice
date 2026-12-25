import { PPR_CHILD_ORDER, RPR_CHILD_ORDER, splitXmlChildren } from './generate'
import { escapeXmlAttr } from './xml-utils'
import type { TabStop } from './types'

/** Run properties of a style definition; a present key sets, null clears, absent keeps. */
export interface StyleRunProps {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  caps?: boolean
  smallCaps?: boolean
  /** hex without '#' */
  color?: string | null
  /** w:highlight color name (yellow, green, ...) */
  highlight?: string | null
  sizeHalfPoints?: number | null
  /** Latin face (w:ascii / w:hAnsi); theme font attributes are dropped so it takes effect */
  font?: string | null
  /** East Asian face (w:eastAsia) */
  eastAsiaFont?: string | null
}

/** Paragraph properties of a style definition; same patch semantics as StyleRunProps. */
export interface StyleParaProps {
  /** written to w:jc as is: beside w:bidi, Word reads left / right as start / end */
  align?: 'left' | 'center' | 'right' | 'justify' | null
  /** w:bidi: paragraphs of the style run right to left */
  bidi?: boolean
  spaceBeforeTwips?: number | null
  spaceAfterTwips?: number | null
  /** line spacing as a multiple (auto) */
  lineSpacing?: number | null
  /** exact / at-least line height in twips; wins over lineSpacing */
  lineFixed?: { rule: 'exact' | 'atLeast'; twips: number }
  indentLeftTwips?: number | null
  indentRightTwips?: number | null
  /** positive = first-line indent, negative = hanging indent */
  firstLineTwips?: number | null
  keepNext?: boolean
  keepLines?: boolean
  pageBreakBefore?: boolean
  widowControl?: boolean
  suppressLineNumbers?: boolean
  contextualSpacing?: boolean
  suppressAutoHyphens?: boolean
  adjustRightInd?: boolean
  /** 1-9 (w:outlineLvl val + 1) */
  outlineLevel?: number | null
  /** list level linked to the style (w:numPr); null removes it */
  numPr?: { numId: string; ilvl: number } | null
  /** w:tabs of the style; [] or null removes the element */
  tabStops?: TabStop[] | null
}

/**
 * Create or modify one style in word/styles.xml. An existing definition is
 * patched property by property: children the patch does not name (link,
 * uiPriority, rsid, tblPr, ...) keep their bytes, and w:spacing / w:ind /
 * w:rFonts keep the attributes the patch does not set.
 */
export interface StyleHeadingInfo {
  name?: string
  basedOn?: string
  headingLevel?: number
  headingLevelInherited?: boolean
  /** own w:outlineLvl 9 (body text); kept by a patch that does not set outlineLevel */
  headingOutlineOff?: boolean
}

/** parse-styles reads "heading N" names and HeadingN ids as that level, before any w:outlineLvl */
function headingLevelByName(name: string | undefined, styleId: string): number | undefined {
  const m = (name && /^heading\s*([1-9])$/i.exec(name)) || /^Heading([1-9])$/.exec(styleId)
  return m ? parseInt(m[1], 10) : undefined
}

/**
 * Heading level a pending paragraph style resolves to once saved, mirroring parse-styles on
 * reopen: heading name or id, else its own outline level (`null` or an existing w:outlineLvl 9
 * = body text), else the nearest basedOn ancestor's. An existing style keeps what it has unless the upsert moves
 * an inherited level to a new parent.
 */
export function pendingHeadingLevel(
  styleId: string,
  pending: (id: string) => StyleUpsert | undefined,
  existing: (id: string) => StyleHeadingInfo | undefined,
  seen: Set<string> = new Set(),
): number | undefined {
  if (seen.has(styleId)) return undefined
  seen.add(styleId)
  const up = pending(styleId)
  const cur = existing(styleId)
  if (!up) return cur?.headingLevel
  const named = headingLevelByName(up.name ?? cur?.name, styleId)
  if (named) return named
  const outline = up.pPr?.outlineLevel
  if (outline !== undefined) return outline ?? undefined
  if (cur?.headingOutlineOff) return undefined
  if (cur && (up.basedOn === undefined || (cur.headingLevel && !cur.headingLevelInherited)))
    return cur.headingLevel
  const parent = up.basedOn === undefined ? cur?.basedOn : (up.basedOn ?? undefined)
  return parent ? pendingHeadingLevel(parent, pending, existing, seen) : undefined
}

export interface StyleUpsert {
  styleId: string
  /** used when creating (default paragraph); an existing style keeps its type */
  type?: 'paragraph' | 'character' | 'table'
  /** display name; defaults to styleId when creating */
  name?: string
  /** null removes w:basedOn */
  basedOn?: string | null
  /** style of the following paragraph; null removes w:next */
  next?: string | null
  /** w:qFormat (quick style gallery); new styles default to true */
  quickFormat?: boolean
  /** one of Word's built-in styles (by name): created without w:customStyle */
  builtIn?: boolean
  /** takes the style (and its linked character twin) out of styles.xml */
  remove?: true
  /** the file's own definition is ignored: the style is built from scratch */
  replace?: true
  /** a whole w:style element to start from instead of the file's own (copied from another file) */
  sourceXml?: string
  rPr?: StyleRunProps
  pPr?: StyleParaProps
}

/** half-point sizes of the built-in headings, as the blank template defines them */
const BUILT_IN_HEADING_SIZES: Readonly<Record<number, number>> = {
  1: 32,
  2: 28,
  3: 26,
  4: 24,
  5: 22,
  6: 22,
}

/**
 * Word's built-in "heading N" for a document that defines none: the same
 * definition the blank template ships (bold, keep-with-next, outline level,
 * quick-style), based on the document's default paragraph style so its fonts
 * show through. The id is HeadingN — parse-styles reads that id as the level
 * even without the name, so the saved heading survives reopen.
 */
export function builtInHeadingStyleUpsert(
  level: number,
  defaultParagraphStyleId: string | undefined,
): StyleUpsert {
  const lvl = Math.min(Math.max(Math.round(level) || 1, 1), 9)
  return {
    styleId: `Heading${lvl}`,
    type: 'paragraph',
    name: `heading ${lvl}`,
    ...(defaultParagraphStyleId
      ? { basedOn: defaultParagraphStyleId, next: defaultParagraphStyleId }
      : {}),
    quickFormat: true,
    builtIn: true,
    pPr: {
      keepNext: true,
      spaceBeforeTwips: lvl <= 2 ? 240 : 160,
      spaceAfterTwips: 120,
      outlineLevel: lvl,
    },
    rPr: { bold: true, sizeHalfPoints: BUILT_IN_HEADING_SIZES[lvl] ?? 22 },
  }
}

/**
 * Word's built-in "header" / "footer" for a document that defines none, as Word
 * for Mac 16 writes it the first time a header is used (probe 2026-11-20): based
 * on the default paragraph style, a center stop at 4680 and a right stop at 9360
 * twips whatever the page width, no space after and single line spacing. Not a
 * quick style.
 */
export function builtInHfStyleUpsert(
  kind: 'header' | 'footer',
  defaultParagraphStyleId: string | undefined,
): StyleUpsert {
  return {
    styleId: kind === 'header' ? 'Header' : 'Footer',
    type: 'paragraph',
    name: kind,
    ...(defaultParagraphStyleId ? { basedOn: defaultParagraphStyleId } : {}),
    quickFormat: false,
    builtIn: true,
    pPr: {
      tabStops: [...BUILT_IN_HF_TAB_STOPS],
      spaceAfterTwips: 0,
      lineSpacing: 1,
    },
  }
}

/** the stops Word's built-in Header and Footer styles carry */
export const BUILT_IN_HF_TAB_STOPS: readonly TabStop[] = [
  { pos: 4680, val: 'center' },
  { pos: 9360, val: 'right' },
]

const STYLE_CHILD_ORDER = [
  'w:name',
  'w:aliases',
  'w:basedOn',
  'w:next',
  'w:link',
  'w:autoRedefine',
  'w:hidden',
  'w:uiPriority',
  'w:semiHidden',
  'w:unhideWhenUsed',
  'w:qFormat',
  'w:locked',
  'w:personal',
  'w:personalCompose',
  'w:personalReply',
  'w:rsid',
  'w:pPr',
  'w:rPr',
  'w:tblPr',
  'w:trPr',
  'w:tcPr',
  'w:tblStylePr',
]

interface Child {
  name: string
  xml: string
}

type Attrs = Map<string, string>

function parseTag(xml: string): { name: string; attrs: Attrs; selfClosing: boolean } {
  const m = /^<([A-Za-z0-9:._-]+)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/.exec(xml)
  if (!m) throw new Error(`style-upsert: not an element: ${xml.slice(0, 40)}`)
  const attrs: Attrs = new Map()
  for (const a of m[2]!.matchAll(/([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
    const value = a[2] !== undefined ? a[2]! : a[3]!.replace(/"/g, '&quot;')
    attrs.set(a[1]!, value)
  }
  return { name: m[1]!, attrs, selfClosing: m[3] === '/' }
}

function tag(name: string, attrs: Attrs, inner?: string): string {
  const a = [...attrs].map(([k, v]) => ` ${k}="${v}"`).join('')
  return inner === undefined ? `<${name}${a}/>` : `<${name}${a}>${inner}</${name}>`
}

function innerOf(xml: string): string {
  const { selfClosing } = parseTag(xml)
  if (selfClosing) return ''
  return xml.slice(xml.indexOf('>') + 1, xml.lastIndexOf('</'))
}

/** ordered child list with single-instance replace/remove */
class Children {
  constructor(
    private items: Child[],
    private order: readonly string[],
  ) {}

  get(name: string): Child | undefined {
    return this.items.find((c) => c.name === name)
  }

  set(name: string, xml: string | null): void {
    const at = this.items.findIndex((c) => c.name === name)
    if (xml === null) {
      if (at >= 0) this.items.splice(at, 1)
    } else if (at >= 0) this.items[at] = { name, xml }
    else this.items.push({ name, xml })
  }

  /** self-closing on/off element: true = present, false = w:val="0" */
  flag(name: string, on: boolean | undefined): void {
    if (on === undefined) return
    this.set(name, on ? `<${name}/>` : `<${name} w:val="0"/>`)
  }

  /** merge attributes into a self-closing element; null attribute values remove */
  attrs(name: string, patch: Record<string, string | null>): void {
    const cur = this.get(name)
    const attrs = cur ? parseTag(cur.xml).attrs : new Map<string, string>()
    for (const [k, v] of Object.entries(patch)) {
      if (v === null) attrs.delete(k)
      else attrs.set(k, v)
    }
    this.set(name, attrs.size === 0 ? null : tag(name, attrs))
  }

  toXml(): string {
    const rank = (n: string) => {
      const i = this.order.indexOf(n)
      return i < 0 ? this.order.length : i
    }
    return [...this.items]
      .sort((a, b) => rank(a.name) - rank(b.name))
      .map((c) => c.xml)
      .join('')
  }

  get size(): number {
    return this.items.length
  }
}

const num = (n: number) => {
  if (!Number.isFinite(n)) throw new Error(`Invalid numeric value: ${String(n)}`)
  return String(Math.round(n))
}

/** Word's size range is 1..1638 pt (2..3276 half-points); NaN/Infinity land on the floor. */
function clampFontSizeHalfPoints(v: number): number {
  if (Number.isNaN(v)) return 2
  return Math.min(3276, Math.max(2, Math.round(v)))
}

function patchRun(children: Children, rp: StyleRunProps): void {
  children.flag('w:b', rp.bold)
  children.flag('w:bCs', rp.bold)
  children.flag('w:i', rp.italic)
  children.flag('w:iCs', rp.italic)
  children.flag('w:strike', rp.strike)
  children.flag('w:caps', rp.caps)
  children.flag('w:smallCaps', rp.smallCaps)
  if (rp.underline !== undefined)
    children.set('w:u', `<w:u w:val="${rp.underline ? 'single' : 'none'}"/>`)
  if (rp.color !== undefined) {
    children.set(
      'w:color',
      rp.color === null ? null : `<w:color w:val="${escapeXmlAttr(rp.color)}"/>`,
    )
  }
  if (rp.highlight !== undefined) {
    children.set(
      'w:highlight',
      rp.highlight === null ? null : `<w:highlight w:val="${escapeXmlAttr(rp.highlight)}"/>`,
    )
  }
  if (rp.sizeHalfPoints !== undefined) {
    const sz = rp.sizeHalfPoints === null ? null : clampFontSizeHalfPoints(rp.sizeHalfPoints)
    children.set('w:sz', sz === null ? null : `<w:sz w:val="${sz}"/>`)
    children.set('w:szCs', sz === null ? null : `<w:szCs w:val="${sz}"/>`)
  }
  const fonts: Record<string, string | null> = {}
  if (rp.font !== undefined) {
    const f = rp.font === null ? null : escapeXmlAttr(rp.font)
    Object.assign(fonts, {
      'w:ascii': f,
      'w:hAnsi': f,
      'w:asciiTheme': null,
      'w:hAnsiTheme': null,
    })
  }
  if (rp.eastAsiaFont !== undefined) {
    fonts['w:eastAsia'] = rp.eastAsiaFont === null ? null : escapeXmlAttr(rp.eastAsiaFont)
    fonts['w:eastAsiaTheme'] = null
  }
  if (Object.keys(fonts).length > 0) children.attrs('w:rFonts', fonts)
}

function patchPara(children: Children, pp: StyleParaProps): void {
  if (pp.numPr !== undefined) {
    children.set(
      'w:numPr',
      pp.numPr === null
        ? null
        : `<w:numPr><w:ilvl w:val="${pp.numPr.ilvl}"/><w:numId w:val="${pp.numPr.numId}"/></w:numPr>`,
    )
  }
  if (pp.align !== undefined) {
    children.set(
      'w:jc',
      pp.align === null ? null : `<w:jc w:val="${pp.align === 'justify' ? 'both' : pp.align}"/>`,
    )
  }
  const spacing: Record<string, string | null> = {}
  if (pp.spaceBeforeTwips !== undefined)
    spacing['w:before'] = pp.spaceBeforeTwips === null ? null : num(pp.spaceBeforeTwips)
  if (pp.spaceAfterTwips !== undefined)
    spacing['w:after'] = pp.spaceAfterTwips === null ? null : num(pp.spaceAfterTwips)
  if (pp.lineSpacing !== undefined) {
    spacing['w:line'] = pp.lineSpacing === null ? null : num(pp.lineSpacing * 240)
    spacing['w:lineRule'] = pp.lineSpacing === null ? null : 'auto'
  }
  if (pp.lineFixed) {
    spacing['w:line'] = num(pp.lineFixed.twips)
    spacing['w:lineRule'] = pp.lineFixed.rule
  }
  if (Object.keys(spacing).length > 0) children.attrs('w:spacing', spacing)
  const ind: Record<string, string | null> = {}
  if (pp.indentLeftTwips !== undefined) {
    ind['w:left'] = pp.indentLeftTwips === null ? null : num(pp.indentLeftTwips)
    ind['w:start'] = null
  }
  if (pp.indentRightTwips !== undefined) {
    ind['w:right'] = pp.indentRightTwips === null ? null : num(pp.indentRightTwips)
    ind['w:end'] = null
  }
  if (pp.firstLineTwips !== undefined) {
    const v = pp.firstLineTwips
    ind['w:firstLine'] = v !== null && v > 0 ? num(v) : null
    ind['w:hanging'] = v !== null && v < 0 ? num(-v) : null
  }
  if (Object.keys(ind).length > 0) children.attrs('w:ind', ind)
  children.flag('w:bidi', pp.bidi)
  children.flag('w:keepNext', pp.keepNext)
  children.flag('w:keepLines', pp.keepLines)
  children.flag('w:pageBreakBefore', pp.pageBreakBefore)
  children.flag('w:widowControl', pp.widowControl)
  children.flag('w:suppressLineNumbers', pp.suppressLineNumbers)
  children.flag('w:contextualSpacing', pp.contextualSpacing)
  children.flag('w:suppressAutoHyphens', pp.suppressAutoHyphens)
  children.flag('w:adjustRightInd', pp.adjustRightInd)
  if (pp.outlineLevel !== undefined) {
    children.set(
      'w:outlineLvl',
      pp.outlineLevel === null ? null : `<w:outlineLvl w:val="${num(pp.outlineLevel - 1)}"/>`,
    )
  }
  if (pp.tabStops !== undefined) {
    const stops = pp.tabStops ?? []
    children.set(
      'w:tabs',
      stops.length === 0 ? null : `<w:tabs>${stops.map(tabXml).join('')}</w:tabs>`,
    )
  }
}

function tabXml(ts: TabStop): string {
  let xml = `<w:tab w:val="${escapeXmlAttr(ts.val)}" w:pos="${num(ts.pos)}"`
  if (ts.leader && ts.leader !== 'none') xml += ` w:leader="${escapeXmlAttr(ts.leader)}"`
  return xml + '/>'
}

/** The w:style element after applying `up` to `existing` (null = create). */
export function mergeStyleXml(existing: string | null, up: StyleUpsert): string {
  const creating = existing === null
  const attrs: Attrs = creating
    ? new Map([
        ['w:type', up.type ?? 'paragraph'],
        ['w:styleId', escapeXmlAttr(up.styleId)],
        ...(up.builtIn ? [] : [['w:customStyle', '1'] as const]),
      ])
    : parseTag(existing).attrs
  const children = new Children(
    creating ? [] : splitXmlChildren(innerOf(existing)),
    STYLE_CHILD_ORDER,
  )
  const name = up.name ?? (creating ? up.styleId : undefined)
  if (name !== undefined) children.set('w:name', `<w:name w:val="${escapeXmlAttr(name)}"/>`)
  if (up.basedOn !== undefined) {
    children.set(
      'w:basedOn',
      up.basedOn === null ? null : `<w:basedOn w:val="${escapeXmlAttr(up.basedOn)}"/>`,
    )
  }
  if (up.next !== undefined) {
    children.set('w:next', up.next === null ? null : `<w:next w:val="${escapeXmlAttr(up.next)}"/>`)
  }
  const quick = up.quickFormat ?? (creating ? true : undefined)
  if (quick !== undefined) children.set('w:qFormat', quick ? '<w:qFormat/>' : null)
  if (up.pPr) {
    const cur = children.get('w:pPr')
    const inner = new Children(cur ? splitXmlChildren(innerOf(cur.xml)) : [], PPR_CHILD_ORDER)
    patchPara(inner, up.pPr)
    children.set('w:pPr', inner.size ? `<w:pPr>${inner.toXml()}</w:pPr>` : null)
  }
  if (up.rPr) {
    const cur = children.get('w:rPr')
    const inner = new Children(cur ? splitXmlChildren(innerOf(cur.xml)) : [], RPR_CHILD_ORDER)
    patchRun(inner, up.rPr)
    children.set('w:rPr', inner.size ? `<w:rPr>${inner.toXml()}</w:rPr>` : null)
  }
  return tag('w:style', attrs, children.toXml())
}

const styleElementRe = (styleId: string): RegExp => {
  const escapedId = styleId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  return new RegExp(
    `<w:style\\b[^>]*\\bw:styleId=(["'])${escapedId}\\1[^>]*(?:\\/>|>[\\s\\S]*?<\\/w:style>)`,
  )
}

const styleRefOf = (styleXml: string, child: string): string | undefined =>
  new RegExp(`<${child}\\b[^>]*\\bw:val=(["'])([^"']*)\\1`).exec(styleXml)?.[2]

/** styles.xml without the style: its children move to its parent, w:next / w:link to it go */
function removeStyleXml(xml: string, styleId: string, seen: Set<string> = new Set()): string {
  const match = styleElementRe(styleId).exec(xml)
  if (!match || seen.has(styleId)) return xml
  seen.add(styleId)
  const parent = styleRefOf(match[0], 'w:basedOn')
  const linked = styleRefOf(match[0], 'w:link')
  const id = escapeXmlAttr(styleId).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  let out = xml.replace(match[0], '')
  out = out.replace(new RegExp(`<w:basedOn\\s+w:val=(["'])${id}\\1\\s*/>`, 'g'), () =>
    parent ? `<w:basedOn w:val="${parent}"/>` : '',
  )
  out = out.replace(new RegExp(`<w:(?:next|link)\\s+w:val=(["'])${id}\\1\\s*/>`, 'g'), '')
  // the character half of a linked pair has no life of its own
  const twin = linked ? styleElementRe(linked).exec(out)?.[0] : undefined
  if (linked && twin && /\bw:type=(["'])character\1/.test(twin))
    out = removeStyleXml(out, linked, seen)
  return out
}

/** the ids a removal takes out of styles.xml: the style and its linked character twin */
export function styleRemovalIds(xml: string, styleId: string): string[] {
  const own = styleElementRe(styleId).exec(xml)?.[0]
  if (!own) return []
  const linked = styleRefOf(own, 'w:link')
  const twin = linked ? styleElementRe(linked).exec(xml)?.[0] : undefined
  return linked && twin && /\bw:type=(["'])character\1/.test(twin) ? [styleId, linked] : [styleId]
}

/** a story part without references to the removed styles: the text falls back to the default style */
export function dropStyleRefsXml(xml: string, styleIds: readonly string[]): string {
  if (styleIds.length === 0) return xml
  const ids = styleIds.map((id) => escapeXmlAttr(id).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))
  return xml.replace(
    new RegExp(`<w:(?:pStyle|rStyle|tblStyle)\\s+w:val=(["'])(?:${ids.join('|')})\\1\\s*/>`, 'g'),
    '',
  )
}

export function upsertStyleXml(xml: string, up: StyleUpsert): string {
  if (up.remove) return removeStyleXml(xml, up.styleId)
  const existing = styleElementRe(up.styleId)
  const match = existing.exec(xml)
  const base =
    up.sourceXml !== undefined
      ? up.sourceXml.replace(
          /(<w:style\b[^>]*\bw:styleId=)(["'])[^"']*\2/,
          (_, head: string) => `${head}"${escapeXmlAttr(up.styleId)}"`,
        )
      : up.replace
        ? null
        : (match?.[0] ?? null)
  const styleXml = mergeStyleXml(base, up)
  return match
    ? xml.replace(existing, () => styleXml)
    : xml.replace('</w:styles>', () => `${styleXml}</w:styles>`)
}

/** a w:style with the run and paragraph properties of `rPr` / `pPr` (inner XML) it does not state itself */
export function withDefaultPropsXml(styleXml: string, rPr: string, pPr: string): string {
  const children = new Children(splitXmlChildren(innerOf(styleXml)), STYLE_CHILD_ORDER)
  const fold = (name: 'w:rPr' | 'w:pPr', defaults: string, order: readonly string[]) => {
    const own = new Children(
      splitXmlChildren(innerOf(children.get(name)?.xml ?? `<${name}/>`)),
      order,
    )
    for (const child of splitXmlChildren(defaults))
      if (!own.get(child.name)) own.set(child.name, child.xml)
    if (own.size) children.set(name, `<${name}>${own.toXml()}</${name}>`)
  }
  fold('w:pPr', pPr, PPR_CHILD_ORDER)
  fold('w:rPr', rPr, RPR_CHILD_ORDER)
  return tag('w:style', parseTag(styleXml).attrs, children.toXml())
}

export function hasStyleXml(xml: string, styleId: string): boolean {
  const escapedId = styleId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  return new RegExp(`<w:style\\b[^>]*\\bw:styleId=(["'])${escapedId}\\1`).test(xml)
}

/** Patch only the requested default font slots, preserving all other defaults. */
export type DefaultFonts = Pick<StyleRunProps, 'font' | 'eastAsiaFont'>
export function mergeDefaultFontsXml(xml: string, fonts: DefaultFonts): string {
  const declaration = xml.slice(0, xml.indexOf('<w:styles'))
  const root = xml.slice(xml.indexOf('<w:styles'))
  const styles = new Children(splitXmlChildren(innerOf(root)), [
    'w:docDefaults',
    'w:latentStyles',
    'w:style',
  ])
  const defaults = new Children(
    splitXmlChildren(innerOf(styles.get('w:docDefaults')?.xml ?? '<w:docDefaults/>')),
    ['w:rPrDefault', 'w:pPrDefault'],
  )
  const runDefault = new Children(
    splitXmlChildren(innerOf(defaults.get('w:rPrDefault')?.xml ?? '<w:rPrDefault/>')),
    ['w:rPr'],
  )
  const run = new Children(
    splitXmlChildren(innerOf(runDefault.get('w:rPr')?.xml ?? '<w:rPr/>')),
    RPR_CHILD_ORDER,
  )
  patchRun(run, fonts)
  runDefault.set('w:rPr', `<w:rPr>${run.toXml()}</w:rPr>`)
  defaults.set('w:rPrDefault', `<w:rPrDefault>${runDefault.toXml()}</w:rPrDefault>`)
  styles.set('w:docDefaults', `<w:docDefaults>${defaults.toXml()}</w:docDefaults>`)
  return declaration + tag('w:styles', parseTag(root).attrs, styles.toXml())
}
