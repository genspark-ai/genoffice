/**
 * Theme reading (read-only, never written back).
 * Provides color scheme and font scheme lookups so inheritance resolution can turn
 * schemeClr / theme fonts into final values.
 */
import { XMLParser } from 'fast-xml-parser'
import { asXmlNode, srgbHexValue, xmlArray, type XmlNode } from './xml-utils'

const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: '@_' })

export interface Theme {
  /** clrScheme: dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink → #RRGGBB */
  colors: Record<string, string>
  /**
   * Master p:clrMap (or slide/layout a:overrideClrMapping): schemeClr name → clrScheme key.
   * Dark masters invert it (bg1="dk1" tx1="lt1" …); absent → standard mapping.
   */
  clrMap?: Record<string, string>
  /** fontScheme: major / minor Latin fonts */
  majorFont?: string
  minorFont?: string
  /** fontScheme: major / minor East Asian fonts */
  majorEaFont?: string
  minorEaFont?: string
  /** fontScheme per-script fonts (<a:font script="Jpan" typeface=…/>), keyed by script tag */
  majorScriptFonts?: Record<string, string>
  minorScriptFonts?: Record<string, string>
  /** fontScheme: major / minor Complex Script fonts (Arabic/Hebrew/Thai/Hindi etc.) */
  majorCsFont?: string
  minorCsFont?: string
  /**
   * fmtScheme templates (referenced by style refs: fillRef/lnRef/effectRef; phClr is
   * substituted by the referencing side). Each entry is a parsed node (e.g.
   * { 'a:gradFill': {...} } / { 'a:ln': {...} } / { 'a:effectStyle': {...} }), mapping
   * to idx 1..3 in original XML order; bgFills map to idx 1001..1003.
   */
  fillStyles?: XmlNode[]
  lnStyles?: XmlNode[]
  effectStyles?: XmlNode[]
  bgFillStyles?: XmlNode[]
}

/** Scan the top-level children (depth 1) of an xml fragment and return each child's full fragment (order preserved). */
function topLevelFragments(xml: string): string[] {
  const out: string[] = []
  const re = /<(\/?)([a-zA-Z][\w:]*)((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/g
  let depth = 0
  let curStart = -1
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    const closing = m[1] === '/'
    const selfClose = m[4] === '/'
    if (!closing && !selfClose) {
      if (depth === 0) curStart = m.index
      depth++
    } else if (closing) {
      depth--
      if (depth === 0 && curStart >= 0) out.push(xml.slice(curStart, re.lastIndex))
    } else if (selfClose && depth === 0) {
      out.push(xml.slice(m.index, re.lastIndex))
    }
  }
  return out
}

/** Get the list of inner fragments of <tag>...</tag> and parse each into a regular node (preserving idx order). */
function parseStyleList(themeXml: string, tag: string): XmlNode[] | undefined {
  const m = new RegExp(`<a:${tag}\\b[^>]*>([\\s\\S]*?)</a:${tag}>`).exec(themeXml)
  if (!m) return undefined
  const items = topLevelFragments(m[1]!).map((frag) => asXmlNode(parser.parse(frag)))
  return items.length ? items : undefined
}

function readColorNode(node: unknown): string | undefined {
  if (!node) return undefined
  const n = asXmlNode(node)
  const srgb = asXmlNode(n['a:srgbClr'])
  if (n['a:srgbClr']) return srgbHexValue(srgb['@_val'])
  const sys = asXmlNode(n['a:sysClr'])
  if (n['a:sysClr']) return sysColorHex(sys['@_val'], sys['@_lastClr'])
  return undefined
}

/**
 * PowerPoint paints `window`/`windowText` as the live system colors (white/black on every
 * modern desktop) and ignores a stale `lastClr`; other system colors keep the cached value.
 */
export function sysColorHex(val: unknown, lastClr: unknown): string {
  if (val === 'window') return '#FFFFFF'
  if (val === 'windowText') return '#000000'
  return '#' + String(lastClr ?? '000000').toUpperCase()
}

/** Font typeface attribute of e.g. fontScheme['a:majorFont']['a:latin'] (undefined when absent). */
function typeface(scheme: XmlNode, font: string, script: string): string | undefined {
  const v = asXmlNode(asXmlNode(scheme[font])[script])['@_typeface']
  return typeof v === 'string' && v ? v : undefined
}

function scriptFonts(scheme: XmlNode, font: string): Record<string, string> | undefined {
  const out: Record<string, string> = {}
  for (const f of xmlArray(asXmlNode(scheme[font])['a:font'])) {
    const n = asXmlNode(f)
    const script = n['@_script']
    const face = n['@_typeface']
    if (typeof script === 'string' && typeof face === 'string' && face) out[script] = face
  }
  return Object.keys(out).length ? out : undefined
}

export function parseTheme(themeXml: string): Theme {
  const doc = asXmlNode(parser.parse(themeXml))
  const themeEl = asXmlNode(doc['a:theme'] ?? doc.theme)
  const elements = asXmlNode(themeEl['a:themeElements'])
  const clrScheme = asXmlNode(elements['a:clrScheme'])
  const colors: Record<string, string> = {}
  for (const key of [
    'dk1',
    'lt1',
    'dk2',
    'lt2',
    'accent1',
    'accent2',
    'accent3',
    'accent4',
    'accent5',
    'accent6',
    'hlink',
    'folHlink',
  ]) {
    const c = readColorNode(clrScheme['a:' + key])
    if (c) colors[key] = c
  }
  const fontScheme = asXmlNode(elements['a:fontScheme'])
  const majorFont = typeface(fontScheme, 'a:majorFont', 'a:latin')
  const minorFont = typeface(fontScheme, 'a:minorFont', 'a:latin')
  const majorEaFont = typeface(fontScheme, 'a:majorFont', 'a:ea')
  const minorEaFont = typeface(fontScheme, 'a:minorFont', 'a:ea')
  const majorCsFont = typeface(fontScheme, 'a:majorFont', 'a:cs')
  const minorCsFont = typeface(fontScheme, 'a:minorFont', 'a:cs')
  const majorScriptFonts = scriptFonts(fontScheme, 'a:majorFont')
  const minorScriptFonts = scriptFonts(fontScheme, 'a:minorFont')
  // fmtScheme templates are parsed in order from raw-text slices (fillStyleLst children mix element types; regular parsing would lose the idx order)
  const fmtM = /<a:fmtScheme\b[^>]*>[\s\S]*?<\/a:fmtScheme>/.exec(themeXml)
  const fmt = fmtM?.[0] ?? ''
  const fillStyles = parseStyleList(fmt, 'fillStyleLst')
  const lnStyles = parseStyleList(fmt, 'lnStyleLst')
  const effectStyles = parseStyleList(fmt, 'effectStyleLst')
  const bgFillStyles = parseStyleList(fmt, 'bgFillStyleLst')
  return {
    colors,
    majorFont,
    minorFont,
    majorEaFont,
    minorEaFont,
    majorCsFont,
    minorCsFont,
    ...(majorScriptFonts ? { majorScriptFonts } : {}),
    ...(minorScriptFonts ? { minorScriptFonts } : {}),
    ...(fillStyles ? { fillStyles } : {}),
    ...(lnStyles ? { lnStyles } : {}),
    ...(effectStyles ? { effectStyles } : {}),
    ...(bgFillStyles ? { bgFillStyles } : {}),
  }
}

/**
 * Chart-part theme override (<a:themeOverride>, referenced from the chart's own
 * rels): the chart's schemeClr refs and default palette resolve against ITS
 * clrScheme/fontScheme, not the deck theme's — decks legitimately remap accents
 * per chart. Wrapping the override's themeElements as a full theme reuses
 * parseTheme; fields the override omits fall back to the base theme.
 */
export function themeWithOverride(base: Theme | undefined, overrideXml: string): Theme {
  const inner = /<a:themeOverride\b[^>]*>([\s\S]*)<\/a:themeOverride>/.exec(overrideXml)?.[1]
  if (!inner) return base ?? { colors: {} }
  const parsed = parseTheme(`<a:theme><a:themeElements>${inner}</a:themeElements></a:theme>`)
  // Per-field merge: parseTheme lists absent fonts as undefined, which a plain
  // spread would clobber the base values with. clrMap is a master concern and
  // never part of the override.
  const merged: Theme = { ...base, colors: { ...base?.colors, ...parsed.colors } }
  for (const [k, v] of Object.entries(parsed)) {
    if (k !== 'colors' && k !== 'clrMap' && v !== undefined) {
      ;(merged as unknown as Record<string, unknown>)[k] = v
    }
  }
  return merged
}

/**
 * Theme font reference ("+mj-lt" / "+mn-ea" etc.) → final font name.
 * Values not starting with "+" are returned as-is; returns undefined when the theme has no match.
 */
/** 'han': ideographs without a language — resolves only when the theme names a single Han script */
export type EaScript = 'ja' | 'ko' | 'sc' | 'tc' | 'han'
const EA_SCRIPT_TAG: Record<Exclude<EaScript, 'han'>, string> = {
  ja: 'Jpan',
  ko: 'Hang',
  sc: 'Hans',
  tc: 'Hant',
}
const HAN_SCRIPT_TAGS = ['Jpan', 'Hans', 'Hant']

const CS_SCRIPT_RANGES: [RegExp, string][] = [
  [/[\u0600-\u06ff\u0750-\u077f\u08a0-\u08ff\ufb50-\ufdff\ufe70-\ufeff]/, 'Arab'],
  [/[\u0590-\u05ff\ufb1d-\ufb4f]/, 'Hebr'],
  [/[\u0e00-\u0e7f]/, 'Thai'],
  [/[\u0900-\u097f]/, 'Deva'],
  [/[\u0980-\u09ff]/, 'Beng'],
  [/[\u0a00-\u0a7f]/, 'Guru'],
  [/[\u0a80-\u0aff]/, 'Gujr'],
  [/[\u0b00-\u0b7f]/, 'Orya'],
  [/[\u0b80-\u0bff]/, 'Taml'],
  [/[\u0c00-\u0c7f]/, 'Telu'],
  [/[\u0c80-\u0cff]/, 'Knda'],
  [/[\u0d00-\u0d7f]/, 'Mlym'],
  [/[\u0d80-\u0dff]/, 'Sinh'],
  [/[\u0e80-\u0eff]/, 'Laoo'],
  [/[\u1000-\u109f]/, 'Mymr'],
  [/[\u1780-\u17ff]/, 'Khmr'],
  [/[\u0700-\u074f]/, 'Syrc'],
  [/[\u0780-\u07bf]/, 'Thaa'],
]

/** fontScheme script tag (Arab/Hebr/Thai…) of the first complex-script character in the text. */
export function csScriptOfText(text: string): string | undefined {
  let best: { at: number; tag: string } | undefined
  for (const [re, tag] of CS_SCRIPT_RANGES) {
    const at = text.search(re)
    if (at >= 0 && (!best || at < best.at)) best = { at, tag }
  }
  return best?.tag
}

/** East Asian script of a BCP-47 lang/altLang tag (ja-JP → ja, zh-TW → tc, zh-CN → sc). */
export function eaScriptOfLang(tag: unknown): Exclude<EaScript, 'han'> | undefined {
  const t = String(tag ?? '').toLowerCase()
  if (t.startsWith('ja')) return 'ja'
  if (t.startsWith('ko')) return 'ko'
  if (/^zh(-(tw|hk|mo|hant))/.test(t)) return 'tc'
  if (t.startsWith('zh')) return 'sc'
  return undefined
}

export function resolveFontRef(
  typeface: string | undefined,
  theme: Theme | undefined,
  /** Script of the text using an ea theme ref: with an empty <a:ea typeface=""/> PowerPoint
   *  takes the fontScheme's per-script entry (Jpan/Hang/Hans/Hant) before the Latin font. */
  eaScript?: EaScript,
  /** Script of the text using a cs theme ref: an empty <a:cs typeface=""/> takes the
   *  fontScheme's per-script entry (Arab/Hebr/Thai…) before the Latin font. */
  csScript?: string,
): string | undefined {
  if (!typeface) return undefined
  if (!typeface.startsWith('+')) return typeface
  const scriptFont = (fonts: Record<string, string> | undefined): string | undefined => {
    if (!eaScript || !fonts) return undefined
    if (eaScript !== 'han') return fonts[EA_SCRIPT_TAG[eaScript]]
    const han = HAN_SCRIPT_TAGS.filter((t) => fonts[t])
    return han.length === 1 ? fonts[han[0]!] : undefined
  }
  const csScriptFont = (fonts: Record<string, string> | undefined): string | undefined =>
    csScript ? fonts?.[csScript] : undefined
  switch (typeface) {
    case '+mj-lt':
      return theme?.majorFont
    case '+mn-lt':
      return theme?.minorFont
    case '+mj-ea':
      return theme?.majorEaFont ?? scriptFont(theme?.majorScriptFonts) ?? theme?.majorFont
    case '+mn-ea':
      return theme?.minorEaFont ?? scriptFont(theme?.minorScriptFonts) ?? theme?.minorFont
    case '+mj-cs':
      return theme?.majorCsFont ?? csScriptFont(theme?.majorScriptFonts) ?? theme?.majorFont
    case '+mn-cs':
      return theme?.minorCsFont ?? csScriptFont(theme?.minorScriptFonts) ?? theme?.minorFont
    default:
      return theme?.minorFont
  }
}

/** schemeClr name (e.g. 'tx1','bg1','accent1','phClr') → final #RRGGBB. */
export function resolveSchemeColor(
  name: string,
  theme: Theme | undefined,
  phClr?: string,
): string | undefined {
  if (name === 'phClr') return phClr
  // Standard mapping: tx1→dk1, bg1→lt1, tx2→dk2, bg2→lt2
  const standard: Record<string, string> = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' }
  const key = theme?.clrMap?.[name] ?? standard[name] ?? name
  return theme?.colors[key]
}

const CLR_MAP_NAMES = [
  'bg1',
  'tx1',
  'bg2',
  'tx2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
]

function clrMapFromTag(tag: string): Record<string, string> | undefined {
  const out: Record<string, string> = {}
  for (const name of CLR_MAP_NAMES) {
    // OPC allows single quotes, so match the attribute value either way round
    const v = new RegExp(`\\b${name}\\s*=\\s*(["'])(.*?)\\1`).exec(tag)?.[2]
    if (v) out[name] = v
  }
  return Object.keys(out).length ? out : undefined
}

/**
 * Effective color mapping for a slide: slide/layout <a:overrideClrMapping> wins over the
 * master's <p:clrMap> (<a:masterClrMapping/> just inherits). Undefined → standard mapping.
 */
export function parseClrMap(
  masterXml?: string,
  layoutXml?: string,
  slideXml?: string,
): Record<string, string> | undefined {
  for (const xml of [slideXml, layoutXml]) {
    const tag = xml ? /<a:overrideClrMapping\b[^>]*\/?>/.exec(xml)?.[0] : undefined
    const map = tag ? clrMapFromTag(tag) : undefined
    if (map) return map
  }
  const tag = masterXml ? /<p:clrMap\b[^>]*\/?>/.exec(masterXml)?.[0] : undefined
  return tag ? clrMapFromTag(tag) : undefined
}
