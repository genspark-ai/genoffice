import JSZip from 'jszip'
import {
  APP_PROPERTIES_CONTENT_TYPE,
  APP_PROPERTIES_PATH,
  APP_PROPERTIES_REL_TYPE,
  CORE_PROPERTIES_CONTENT_TYPE,
  CORE_PROPERTIES_PATH,
  CORE_PROPERTIES_REL_TYPE,
  newDocumentAppPropertiesXml,
  newDocumentCorePropertiesXml,
} from './doc-properties'
import { builtInQuickStyleXml } from './builtin-quick-styles'
import { PPR_CHILD_ORDER } from './generate'
import { THEME_CONTENT_TYPE, THEME_PART_PATH, THEME_REL_TYPE, buildThemeXml } from './theme'
import { escapeXmlAttr } from './xml-utils'
import type { NumberingLevel, ThemeColors, ThemeFonts } from './types'

/**
 * Blank document template for "new document" and AI from-scratch generation.
 *
 * The generate layer only references styles / numbering that already exist in
 * the package, so a fresh document must ship with the standard set: Normal,
 * Heading1-6, ListParagraph, Hyperlink, TOC1-9 (for generated TOC fields),
 * plus bullet (numId 1) and decimal (numId 2) numbering definitions.
 */

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'

const DOC_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'

/** numId of the template's bullet list definition */
export const BLANK_BULLET_NUM_ID = '1'
/** numId of the template's ordered (decimal) list definition */
export const BLANK_ORDERED_NUM_ID = '2'

/** TOC entry styles referenced by generateTocFieldXml (indent grows per level) */
function tocStyle(level: number): string {
  const ind = level > 1 ? `<w:ind w:left="${220 * (level - 1)}"/>` : ''
  return (
    `<w:style w:type="paragraph" w:styleId="TOC${level}"><w:name w:val="toc ${level}"/>` +
    '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/>' +
    `<w:pPr><w:spacing w:after="100"/>${ind}</w:pPr></w:style>`
  )
}

/** the styles list shows Heading 3+ only once the document uses them */
const hiddenUntilUsed = (level: number): string =>
  level >= 3 ? '<w:semiHidden/><w:unhideWhenUsed/>' : ''

/** black, bold headings: what a file converted from another word processor is laid over */
function plainHeadingStyle(level: number, sizeHalfPoints: number): string {
  return (
    `<w:style w:type="paragraph" w:styleId="Heading${level}"><w:name w:val="heading ${level}"/>` +
    `<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/>${hiddenUntilUsed(level)}<w:qFormat/>` +
    `<w:pPr><w:keepNext/><w:spacing w:before="${level <= 2 ? 240 : 160}" w:after="120"/><w:outlineLvl w:val="${level - 1}"/></w:pPr>` +
    `<w:rPr><w:b/><w:sz w:val="${sizeHalfPoints}"/><w:szCs w:val="${sizeHalfPoints}"/></w:rPr></w:style>`
  )
}

/** accent1 (4472C4) shade BF / text1 tints of the Office theme, as Word caches them in w:val */
const ACCENT_DARK = 'w:val="2F5496" w:themeColor="accent1" w:themeShade="BF"'
const TEXT_BF = 'w:val="404040" w:themeColor="text1" w:themeTint="BF"'
const TEXT_A6 = 'w:val="595959" w:themeColor="text1" w:themeTint="A6"'
const TEXT_A5 = 'w:val="5A5A5A" w:themeColor="text1" w:themeTint="A5"'

function paraStyle(id: string, name: string, priority: number, pPr: string, rPr = ''): string {
  return (
    `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/>` +
    `<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="${priority}"/><w:qFormat/>` +
    `<w:pPr>${pPr}</w:pPr>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}</w:style>`
  )
}

function charStyle(id: string, name: string, priority: number, rPr: string): string {
  return (
    `<w:style w:type="character" w:styleId="${id}"><w:name w:val="${name}"/>` +
    `<w:uiPriority w:val="${priority}"/><w:qFormat/><w:rPr>${rPr}</w:rPr></w:style>`
  )
}

const PLAIN_TITLE_STYLES_XML =
  paraStyle(
    'Title',
    'Title',
    10,
    '<w:spacing w:after="80" w:line="240" w:lineRule="auto"/><w:contextualSpacing/>',
    '<w:spacing w:val="-10"/><w:kern w:val="28"/><w:sz w:val="56"/><w:szCs w:val="56"/>',
  ) +
  paraStyle(
    'Subtitle',
    'Subtitle',
    11,
    '<w:spacing w:after="160"/>',
    `<w:color ${TEXT_A6}/><w:spacing w:val="15"/><w:sz w:val="28"/><w:szCs w:val="28"/>`,
  )

/** headings, Title and Subtitle as the Styles pane and a first use define them */
const builtInTitleStyles = (themed: boolean) => ({
  headings: [1, 2, 3, 4, 5, 6]
    .map((level) =>
      builtInQuickStyleXml(`Heading${level}`, themed)!.replace(
        '<w:qFormat/>',
        `${hiddenUntilUsed(level)}<w:qFormat/>`,
      ),
    )
    .join(''),
  titles: builtInQuickStyleXml('Title', themed)! + builtInQuickStyleXml('Subtitle', themed)!,
})

const PLAIN_HEADING_SIZES = [32, 28, 26, 24, 22, 22]
const plainTitleStyles = () => ({
  headings: PLAIN_HEADING_SIZES.map((size, i) => plainHeadingStyle(i + 1, size)).join(''),
  titles: PLAIN_TITLE_STYLES_XML,
})

const NO_SPACING_XML =
  '<w:style w:type="paragraph" w:styleId="NoSpacing"><w:name w:val="No Spacing"/><w:uiPriority w:val="1"/><w:qFormat/>' +
  '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style>'

/** the rest of the quick styles, in gallery order */
const QUICK_STYLES_XML =
  charStyle('SubtleEmphasis', 'Subtle Emphasis', 19, `<w:i/><w:iCs/><w:color ${TEXT_BF}/>`) +
  charStyle('Emphasis', 'Emphasis', 20, '<w:i/><w:iCs/>') +
  charStyle('IntenseEmphasis', 'Intense Emphasis', 21, `<w:i/><w:iCs/><w:color ${ACCENT_DARK}/>`) +
  charStyle('Strong', 'Strong', 22, '<w:b/><w:bCs/>') +
  paraStyle(
    'Quote',
    'Quote',
    29,
    '<w:spacing w:before="200" w:after="480"/><w:jc w:val="center"/>',
    `<w:i/><w:iCs/><w:color ${TEXT_BF}/>`,
  ) +
  paraStyle(
    'IntenseQuote',
    'Intense Quote',
    30,
    `<w:pBdr><w:top w:val="single" w:sz="4" w:space="10" w:color="2F5496" w:themeColor="accent1" w:themeShade="BF"/>` +
      `<w:bottom w:val="single" w:sz="4" w:space="10" w:color="2F5496" w:themeColor="accent1" w:themeShade="BF"/></w:pBdr>` +
      '<w:spacing w:before="360" w:after="440"/><w:ind w:left="864" w:right="864"/><w:jc w:val="center"/>',
    `<w:i/><w:iCs/><w:color ${ACCENT_DARK}/>`,
  ) +
  charStyle('SubtleReference', 'Subtle Reference', 31, `<w:smallCaps/><w:color ${TEXT_A5}/>`) +
  charStyle(
    'IntenseReference',
    'Intense Reference',
    32,
    `<w:b/><w:bCs/><w:smallCaps/><w:color ${ACCENT_DARK}/><w:spacing w:val="5"/>`,
  ) +
  charStyle('BookTitle', 'Book Title', 33, '<w:b/><w:bCs/><w:i/><w:iCs/><w:spacing w:val="5"/>') +
  '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/>' +
  '<w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style>'

// A document without w:compat is laid out in Word's oldest table mode: a table's
// indent is measured to its cell text, so its border hangs into the left margin.
// New documents start in the current mode, as Word's own do.
const SETTINGS_XML =
  XML_DECL +
  '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:defaultTabStop w:val="720"/><w:compat>' +
  '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>' +
  '</w:compat></w:settings>'

// Word's default table style: without it Word gives a table no cell margins, so
// text in a table inserted here touched its borders (probe 2026-11-23)
const TABLE_NORMAL_XML =
  '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/>' +
  '<w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>' +
  '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>' +
  '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'

// Word for Mac 16 lays a document without a theme part out in the current
// Office theme: the colors it caches for a built-in table style's accents are
// these (probe 2026-11-23, Grid Table 4 Accent 1 -> 156082, Accent 2 -> E97132).
// New documents carry the theme, so Docs reads the same colors instead of
// falling back to its older palette.
export const WORD_THEME_COLORS: Readonly<ThemeColors> = {
  name: 'Office',
  dk1: '000000',
  lt1: 'FFFFFF',
  dk2: '0E2841',
  lt2: 'E8E8E8',
  accent1: '156082',
  accent2: 'E97132',
  accent3: '196B24',
  accent4: '0F9ED5',
  accent5: 'A02B93',
  accent6: '4EA72E',
  hlink: '467886',
  folHlink: '96607D',
}

export const WORD_THEME_FONTS: Readonly<ThemeFonts> = { major: 'Aptos Display', minor: 'Aptos' }

const escapeAttr = (value: string): string =>
  value.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')

const stylesXml = (
  eastAsiaFont?: string,
  lang?: string,
  wordDefaults = false,
  defaults: Pick<
    BlankDocxOptions,
    'spacingDefault' | 'fontDefault' | 'widowControlDefault' | 'plainHeadings'
  > = {},
): string => {
  const font = defaults.fontDefault?.name ? escapeAttr(defaults.fontDefault.name) : 'Calibri'
  const halfPoints = defaults.fontDefault?.halfPoints ?? 22
  const spacing = defaults.spacingDefault ?? { after: 120, line: 276 }
  // wordDefaults is what brings the theme part
  const titleStyles = defaults.plainHeadings ? plainTitleStyles() : builtInTitleStyles(wordDefaults)
  return (
    XML_DECL +
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:docDefaults><w:rPrDefault><w:rPr>' +
    `<w:rFonts w:ascii="${font}"${eastAsiaFont ? ` w:eastAsia="${eastAsiaFont}"` : ''} w:hAnsi="${font}"/><w:sz w:val="${halfPoints}"/><w:szCs w:val="${halfPoints}"/>` +
    (lang ? `<w:lang w:val="${lang}"/>` : '') +
    '</w:rPr></w:rPrDefault>' +
    `<w:pPrDefault><w:pPr>${defaults.widowControlDefault === undefined ? '' : `<w:widowControl w:val="${defaults.widowControlDefault ? 1 : 0}"/>`}<w:spacing w:after="${spacing.after}" w:line="${spacing.line}" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    (wordDefaults ? TABLE_NORMAL_XML : '') +
    titleStyles.headings +
    NO_SPACING_XML +
    titleStyles.titles +
    QUICK_STYLES_XML +
    '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/>' +
    '<w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>' +
    Array.from({ length: 9 }, (_, i) => tocStyle(i + 1)).join('') +
    '</w:styles>'
  )
}

// what a legacy document is laid over; its converter asks for the same template
const PLAIN_STYLES_XML = stylesXml(undefined, undefined, false, { plainHeadings: true })

/** name -> style id and kind for every style the blank template defines: a
    legacy document's built-in style of the same name maps onto it instead of
    being emitted beside it (two styles under one name is a Word repair). */
export const BLANK_STYLES_BY_NAME: ReadonlyMap<
  string,
  { id: string; kind: 'paragraph' | 'character' }
> = new Map(
  [
    ...PLAIN_STYLES_XML.matchAll(
      /<w:style w:type="(\w+)"[^>]*w:styleId="([^"]+)"><w:name w:val="([^"]+)"/g,
    ),
  ].map((m) => {
    const kind = m[1] === 'character' ? ('character' as const) : ('paragraph' as const)
    return [m[3]!, { id: m[2]!, kind }] as const
  }),
)

/** the boolean toggles the template's own rPr / pPr can carry, per layer */
const BLANK_RUN_TOGGLES = [
  'w:b',
  'w:bCs',
  'w:i',
  'w:iCs',
  'w:strike',
  'w:caps',
  'w:smallCaps',
  'w:vanish',
] as const
const BLANK_PARAGRAPH_TOGGLES = [
  'w:keepNext',
  'w:keepLines',
  'w:widowControl',
  'w:contextualSpacing',
] as const

/** is the tag present in this XML fragment switched on (no explicit off)? */
const blankToggleOn = (xml: string, tag: string): boolean => {
  const m = new RegExp(`<${tag.replace(':', '\\:')}((?:\\s[^>]*)?)/>`).exec(xml)
  if (!m) return false
  return !/w:val="(?:0|false|off)"/.test(m[1] ?? '')
}

export interface BlankStyleToggles {
  /** rPr toggles the template chain turns ON (w:b, w:i, …) */
  run: readonly string[]
  /** pPr toggles the template chain turns ON (w:keepNext, w:contextualSpacing, …) */
  paragraph: readonly string[]
}

/** styleId -> the toggles the template style chain turns ON. A legacy document
    whose style maps onto a template style inherits these silently once it
    carries the template's w:styleId — so a property its own chain leaves
    silent must be stated explicitly off instead (a plain-heading document
    mapped onto the bold template headings would otherwise come out bold). */
export const BLANK_STYLE_ON_TOGGLES_BY_ID: ReadonlyMap<string, BlankStyleToggles> = (() => {
  const own = new Map<string, { basedOn?: string; run: string[]; paragraph: string[] }>()
  for (const m of PLAIN_STYLES_XML.matchAll(
    /<w:style [^>]*w:styleId="([^"]+)"[^>]*>([\s\S]*?)<\/w:style>/g,
  )) {
    const id = m[1]!
    const body = m[2] ?? ''
    const rPr = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(body)?.[1] ?? ''
    const pPr = /<w:pPr>([\s\S]*?)<\/w:pPr>/.exec(body)?.[1] ?? ''
    own.set(id, {
      basedOn: /<w:basedOn w:val="([^"]+)"/.exec(body)?.[1],
      run: BLANK_RUN_TOGGLES.filter((tag) => blankToggleOn(rPr, tag)),
      paragraph: BLANK_PARAGRAPH_TOGGLES.filter((tag) => blankToggleOn(pPr, tag)),
    })
  }
  const folded = new Map<string, BlankStyleToggles>()
  const fold = (id: string, seen = new Set<string>()): BlankStyleToggles => {
    const cached = folded.get(id)
    if (cached) return cached
    const def = own.get(id)
    if (!def || seen.has(id)) return { run: [], paragraph: [] }
    seen.add(id)
    const base = def.basedOn ? fold(def.basedOn, seen) : { run: [], paragraph: [] }
    const toggles: BlankStyleToggles = {
      run: [...new Set([...base.run, ...def.run])],
      paragraph: [...new Set([...base.paragraph, ...def.paragraph])],
    }
    folded.set(id, toggles)
    return toggles
  }
  for (const id of own.keys()) fold(id)
  return folded
})()

function bulletLevels(): string {
  let xml = ''
  for (let ilvl = 0; ilvl < 5; ilvl++) {
    xml +=
      `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#61623;"/>` +
      `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (ilvl + 1)}" w:hanging="360"/></w:pPr>` +
      '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/></w:rPr></w:lvl>'
  }
  return xml
}

function decimalLevels(): string {
  let xml = ''
  for (let ilvl = 0; ilvl < 5; ilvl++) {
    xml +=
      `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%${ilvl + 1}."/>` +
      `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (ilvl + 1)}" w:hanging="360"/></w:pPr></w:lvl>`
  }
  return xml
}

/** Custom numbering level (one level of a multilevel list / bullet library / numbering library definition) */
export interface CustomNumberingLevel {
  /** w:numFmt:decimal/bullet/lowerLetter/upperRoman/chineseCountingThousand… */
  numFmt: string
  /** w14 enumeration behind numFmt "custom" ("Za prvé, Za druhé, …"), written as mc:AlternateContent */
  customFormat?: string
  /** w:lvlText: a pattern like "%1." or a literal bullet symbol */
  lvlText: string
  /** w:ind w:left(twips) */
  indentLeft: number
  /** w:ind w:hanging (twips, default 360) */
  hanging?: number
  /** w:start (default 1) */
  start?: number
  /** w:suff (default tab) */
  suff?: 'tab' | 'space' | 'nothing'
  /** w:lvlJc (default left) */
  lvlJc?: 'left' | 'center' | 'right'
  /** w:pPr/w:tabs: an explicit tab stop after the marker (twips) */
  tabStop?: number
  /** w:rPr of the marker: font family, size (half-points), color (hex), weight */
  font?: string
  szHalfPoints?: number
  color?: string
  bold?: boolean
  italic?: boolean
  /** w:pStyle: paragraphs in this style take the level's numbering */
  pStyle?: string
  /** w:isLgl: legal-style numbering (every placeholder shows as decimal) */
  isLgl?: boolean
  /** w:lvlRestart: restart this level after the given (higher) level; 0 = never */
  lvlRestart?: number
  /** w:lvlPicBulletId: draw a w:numPicBullet image instead of lvlText */
  picBulletId?: number
}

/** A parsed level in the shape the define/adjust dialogs edit */
export function customLevelFromNumberingLevel(level: NumberingLevel): CustomNumberingLevel {
  const out: CustomNumberingLevel = {
    numFmt: level.numFmt,
    lvlText: level.lvlText,
    indentLeft: level.indentLeft ?? 0,
    hanging: level.hanging ?? (level.indentLeft === undefined ? 360 : 0),
    start: level.start,
  }
  if (level.customFormat) out.customFormat = level.customFormat
  if (level.suff) out.suff = level.suff
  if (level.lvlJc) out.lvlJc = level.lvlJc
  if (level.font) out.font = level.font
  if (level.szHalfPoints) out.szHalfPoints = level.szHalfPoints
  if (level.color) out.color = level.color
  if (level.isLgl) out.isLgl = true
  if (level.picBulletId !== undefined) out.picBulletId = level.picBulletId
  if (level.bold) out.bold = true
  if (level.italic) out.italic = true
  if (level.tabStop !== undefined) out.tabStop = level.tabStop
  if (level.pStyle) out.pStyle = level.pStyle
  if (level.lvlRestart !== undefined) out.lvlRestart = level.lvlRestart
  return out
}

/** The renderer's overlay shape for a level the dialogs produced (display before save) */
export function numberingLevelFromCustom(
  l: CustomNumberingLevel,
  picBulletSrc?: string,
): NumberingLevel {
  const out: NumberingLevel = {
    numFmt: l.numFmt,
    lvlText: l.lvlText,
    start: l.start ?? 1,
    indentLeft: l.indentLeft,
    hanging: l.hanging ?? 360,
  }
  if (l.customFormat) out.customFormat = l.customFormat
  if (l.suff) out.suff = l.suff
  if (l.lvlJc) out.lvlJc = l.lvlJc
  if (l.font) out.font = l.font
  if (l.szHalfPoints) out.szHalfPoints = l.szHalfPoints
  if (l.color) out.color = l.color
  if (l.isLgl) out.isLgl = true
  if (l.picBulletId !== undefined) out.picBulletId = l.picBulletId
  if (picBulletSrc) out.picBulletSrc = picBulletSrc
  if (l.bold) out.bold = true
  if (l.italic) out.italic = true
  if (l.tabStop !== undefined) out.tabStop = l.tabStop
  if (l.pStyle) out.pStyle = l.pStyle
  if (l.lvlRestart !== undefined) out.lvlRestart = l.lvlRestart
  return out
}

const LVL_CHILD_ORDER = [
  'w:start',
  'w:numFmt',
  'w:lvlRestart',
  'w:pStyle',
  'w:isLgl',
  'w:suff',
  'w:lvlText',
  'w:lvlPicBulletId',
  'w:legacy',
  'w:lvlJc',
  'w:pPr',
  'w:rPr',
]

/**
 * Top-level children of a small element as [name, xml] pairs (no same-name
 * nesting inside a w:lvl). Any element name is matched, not just the w: ones:
 * matching w: alone dropped the w14 extension children of a level's rPr, and an
 * rPr holding nothing but those was deleted with them.
 */
function splitChildren(inner: string): Array<[string, string]> {
  const out: Array<[string, string]> = []
  const re = /<([\w:]+)\b(?:[^>]*?\/>|[^>]*>[\s\S]*?<\/\1>)/g
  for (const m of inner.matchAll(re)) out.push([m[1], m[0]])
  return out
}

function innerOf(xml: string): string {
  const open = xml.indexOf('>')
  const close = xml.lastIndexOf('</')
  return xml.endsWith('/>') || close < 0 ? '' : xml.slice(open + 1, close)
}

/**
 * Merge a dialog-produced level into an existing w:lvl: the fields the level
 * carries replace their elements, everything else in the original (legacy,
 * w14 extensions, rPr children the dialogs do not know) keeps its bytes.
 */
export function mergeLevelXml(existing: string, l: CustomNumberingLevel, ilvl: number): string {
  const children = new Map(splitChildren(innerOf(existing)))
  const set = (name: string, xml: string | null) => {
    if (xml === null) children.delete(name)
    else children.set(name, xml)
  }
  set('w:start', `<w:start w:val="${l.start ?? 1}"/>`)
  // a w14 custom format lives in mc:AlternateContent in the numFmt slot; the
  // dialog's numFmt replaces whichever form the file had
  for (const [name, xml] of children)
    if (name.endsWith(':AlternateContent') && /<w:numFmt\b/.test(xml)) children.delete(name)
  set('w:numFmt', numFmtXml(l))
  if (l.lvlRestart !== undefined) set('w:lvlRestart', `<w:lvlRestart w:val="${l.lvlRestart}"/>`)
  if (l.pStyle !== undefined)
    set('w:pStyle', l.pStyle ? `<w:pStyle w:val="${escAttr(l.pStyle)}"/>` : null)
  if (l.isLgl !== undefined) set('w:isLgl', l.isLgl ? '<w:isLgl/>' : null)
  if (l.suff !== undefined) set('w:suff', l.suff === 'tab' ? null : `<w:suff w:val="${l.suff}"/>`)
  set('w:lvlText', `<w:lvlText w:val="${escAttr(l.lvlText)}"/>`)
  if (l.picBulletId !== undefined)
    set('w:lvlPicBulletId', `<w:lvlPicBulletId w:val="${l.picBulletId}"/>`)
  set('w:lvlJc', `<w:lvlJc w:val="${l.lvlJc ?? 'left'}"/>`)

  const pPr = new Map(splitChildren(innerOf(children.get('w:pPr') ?? '')))
  const hanging = Math.round(l.hanging ?? 360)
  pPr.set('w:ind', `<w:ind w:left="${Math.round(l.indentLeft)}" w:hanging="${hanging}"/>`)
  if (l.tabStop !== undefined)
    pPr.set('w:tabs', `<w:tabs><w:tab w:val="num" w:pos="${Math.round(l.tabStop)}"/></w:tabs>`)
  // CT_PPrGeneral sequence, the same table generate.ts and style-upsert.ts
  // assemble and merge with. A w:lvl's pPr can carry any paragraph child a
  // producer saw fit to write (w:spacing, w:keepNext, w:jc, …), so the full
  // order matters, not just the two children this function writes. Anything
  // unlisted sorts last rather than first — indexOf returns -1, which would
  // hoist it to the front of w:pPr and, since Word validates the child order
  // strictly, make the saved document unreadable.
  const rank = (tag: string): number => {
    const i = PPR_CHILD_ORDER.indexOf(tag)
    return i < 0 ? PPR_CHILD_ORDER.length : i
  }
  const pPrXml = [...pPr.entries()]
    .sort((a, b) => rank(a[0]) - rank(b[0]))
    .map(([, xml]) => xml)
    .join('')
  set('w:pPr', `<w:pPr>${pPrXml}</w:pPr>`)

  const rPr = new Map(splitChildren(innerOf(children.get('w:rPr') ?? '')))
  if (l.font !== undefined) {
    const f = escAttr(l.font)
    if (l.font)
      rPr.set(
        'w:rFonts',
        `<w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:eastAsia="${f}" w:cs="${f}" w:hint="default"/>`,
      )
    else rPr.delete('w:rFonts')
  }
  const toggle = (name: string, on: boolean | undefined, xml: string) => {
    if (on === undefined) return
    if (on) rPr.set(name, xml)
    else rPr.delete(name)
  }
  toggle('w:b', l.bold, '<w:b/>')
  toggle('w:i', l.italic, '<w:i/>')
  if (l.color !== undefined) {
    if (l.color) rPr.set('w:color', `<w:color w:val="${escAttr(l.color)}"/>`)
    else rPr.delete('w:color')
  }
  if (l.szHalfPoints !== undefined) {
    if (l.szHalfPoints) {
      rPr.set('w:sz', `<w:sz w:val="${l.szHalfPoints}"/>`)
      rPr.set('w:szCs', `<w:szCs w:val="${l.szHalfPoints}"/>`)
    } else {
      rPr.delete('w:sz')
      rPr.delete('w:szCs')
    }
  }
  const rPrOrder = ['w:rFonts', 'w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:color', 'w:sz', 'w:szCs']
  const rPrXml = [...rPr.entries()]
    .sort((a, b) => {
      const ia = rPrOrder.indexOf(a[0])
      const ib = rPrOrder.indexOf(b[0])
      return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib)
    })
    .map(([, xml]) => xml)
    .join('')
  set('w:rPr', rPrXml ? `<w:rPr>${rPrXml}</w:rPr>` : null)

  const body = [...children.entries()]
    .sort((a, b) => {
      const ia = LVL_CHILD_ORDER.indexOf(a[0])
      const ib = LVL_CHILD_ORDER.indexOf(b[0])
      return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib)
    })
    .map(([, xml]) => xml)
    .join('')
  const openTag = /<w:lvl\b[^>]*>/.exec(existing)?.[0] ?? `<w:lvl w:ilvl="${ilvl}">`
  return `${openTag.replace(/\/>$/, '>')}${body}</w:lvl>`
}

const escAttr = (s: string): string =>
  s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

/** Word's shape for a w14 enumeration: the format in mc:Choice, decimal for older readers.
 *  Namespaces are declared on the element so the part's root needs no edit. */
function numFmtXml(l: CustomNumberingLevel): string {
  if (l.numFmt !== 'custom' || !l.customFormat) return `<w:numFmt w:val="${escAttr(l.numFmt)}"/>`
  return (
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' +
    ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">' +
    `<mc:Choice Requires="w14"><w:numFmt w:val="custom" w:format="${escAttr(l.customFormat)}"/></mc:Choice>` +
    '<mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>'
  )
}

/** One w:lvl in CT_Lvl child order */
export function customLevelXml(l: CustomNumberingLevel, ilvl: number): string {
  const parts = [`<w:start w:val="${l.start ?? 1}"/>`, numFmtXml(l)]
  if (l.lvlRestart !== undefined) parts.push(`<w:lvlRestart w:val="${l.lvlRestart}"/>`)
  if (l.pStyle) parts.push(`<w:pStyle w:val="${escAttr(l.pStyle)}"/>`)
  if (l.isLgl) parts.push('<w:isLgl/>')
  if (l.suff && l.suff !== 'tab') parts.push(`<w:suff w:val="${l.suff}"/>`)
  parts.push(`<w:lvlText w:val="${escAttr(l.lvlText)}"/>`)
  if (l.picBulletId !== undefined) parts.push(`<w:lvlPicBulletId w:val="${l.picBulletId}"/>`)
  parts.push(`<w:lvlJc w:val="${l.lvlJc ?? 'left'}"/>`)
  const tabs =
    l.tabStop !== undefined
      ? `<w:tabs><w:tab w:val="num" w:pos="${Math.round(l.tabStop)}"/></w:tabs>`
      : ''
  const hanging = Math.round(l.hanging ?? 360)
  parts.push(
    `<w:pPr>${tabs}<w:ind w:left="${Math.round(l.indentLeft)}" w:hanging="${hanging}"/></w:pPr>`,
  )
  const rPr: string[] = []
  if (l.font) {
    const f = escAttr(l.font)
    rPr.push(
      `<w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:eastAsia="${f}" w:cs="${f}" w:hint="default"/>`,
    )
  }
  if (l.bold) rPr.push('<w:b/>')
  if (l.italic) rPr.push('<w:i/>')
  if (l.color) rPr.push(`<w:color w:val="${escAttr(l.color)}"/>`)
  if (l.szHalfPoints)
    rPr.push(`<w:sz w:val="${l.szHalfPoints}"/><w:szCs w:val="${l.szHalfPoints}"/>`)
  if (rPr.length) parts.push(`<w:rPr>${rPr.join('')}</w:rPr>`)
  return `<w:lvl w:ilvl="${ilvl}">${parts.join('')}</w:lvl>`
}

function customLevels(levels: CustomNumberingLevel[]): string {
  return levels.map((l, ilvl) => customLevelXml(l, ilvl)).join('')
}

/** w:numPicBullet with a DrawingML picture; the image relationship lives in numbering.xml.rels */
export function numPicBulletXml(id: number, rId: string): string {
  return (
    `<w:numPicBullet w:numPicBulletId="${id}"><w:drawing>` +
    `<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="152400" cy="152400"/><wp:docPr id="${id}" name="Picture bullet ${id}"/>` +
    `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
    `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:nvPicPr><pic:cNvPr id="${id}" name="Picture bullet ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="152400" cy="152400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:numPicBullet>`
  )
}

/** One abstractNum definition; uses custom levels when provided, otherwise the blank-template style (5 levels) */
export function abstractNumXml(
  abstractNumId: string,
  kind: 'bullet' | 'ordered',
  levels?: CustomNumberingLevel[],
): string {
  const body = levels?.length
    ? customLevels(levels)
    : kind === 'bullet'
      ? bulletLevels()
      : decimalLevels()
  return `<w:abstractNum w:abstractNumId="${abstractNumId}">${body}</w:abstractNum>`
}

/** An abstractNum of a named list style: the defining one (w:styleLink + levels) or a reference to it (w:numStyleLink) */
export function listStyleAbstractNumXml(
  abstractNumId: string,
  link: { styleLink: string } | { numStyleLink: string },
  levels: CustomNumberingLevel[] = [],
): string {
  const linkXml =
    'styleLink' in link
      ? `<w:styleLink w:val="${escapeXmlAttr(link.styleLink)}"/>`
      : `<w:numStyleLink w:val="${escapeXmlAttr(link.numStyleLink)}"/>`
  return (
    `<w:abstractNum w:abstractNumId="${abstractNumId}"><w:multiLevelType w:val="multilevel"/>` +
    `${linkXml}${customLevels(levels)}</w:abstractNum>`
  )
}

/** A w:style of type "numbering" whose w:numPr names the w:num over its defining abstractNum */
export function listStyleXml(
  styleId: string,
  def: { name: string; numId: string; custom?: boolean },
): string {
  return (
    `<w:style w:type="numbering"${def.custom ? ' w:customStyle="1"' : ''} w:styleId="${escapeXmlAttr(styleId)}">` +
    `<w:name w:val="${escapeXmlAttr(def.name)}"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/>` +
    `<w:pPr><w:numPr><w:numId w:val="${def.numId}"/></w:numPr></w:pPr></w:style>`
  )
}

/** The blank template's numbering.xml (bullet numId 1 / decimal numId 2);
 *  base content used when the document has no such part */
export const BLANK_NUMBERING_XML =
  XML_DECL +
  '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  `<w:abstractNum w:abstractNumId="0">${bulletLevels()}</w:abstractNum>` +
  `<w:abstractNum w:abstractNumId="1">${decimalLevels()}</w:abstractNum>` +
  `<w:num w:numId="${BLANK_BULLET_NUM_ID}"><w:abstractNumId w:val="0"/></w:num>` +
  `<w:num w:numId="${BLANK_ORDERED_NUM_ID}"><w:abstractNumId w:val="1"/></w:num>` +
  '</w:numbering>'

const NUMBERING_XML = BLANK_NUMBERING_XML

export type BlankPaperSize = 'A4' | 'Letter'

/** Word starts new documents on Letter in these OS regions and on A4 everywhere else. */
const LETTER_REGIONS = new Set([
  'US',
  'CA',
  'MX',
  'PH',
  'LR',
  'MM',
  'PR',
  'CL',
  'CO',
  'VE',
  'GT',
  'CR',
  'PA',
  'DO',
])

export function paperSizeForRegion(region: string | null | undefined): BlankPaperSize {
  return region && LETTER_REGIONS.has(region.toUpperCase()) ? 'Letter' : 'A4'
}

/** Paper size for a BCP 47 system locale such as `en-US` or `zh-Hans-CN`. */
export function paperSizeForLocale(locale: string | null | undefined): BlankPaperSize {
  if (!locale) return 'A4'
  let region: string | undefined
  try {
    region = new Intl.Locale(locale.replace(/_/g, '-')).maximize().region
  } catch {
    region = undefined
  }
  return paperSizeForRegion(region)
}

const PAPER_TWIPS: Record<BlankPaperSize, { w: number; h: number }> = {
  A4: { w: 11906, h: 16838 },
  Letter: { w: 12240, h: 15840 },
}

export interface BlankDocxOptions {
  /**
   * docDefaults East Asian font (w:eastAsia); pick per UI language so e.g.
   * Japanese/Korean users don't start with a Simplified-Chinese face.
   * When omitted no w:eastAsia is written — like an en-US Word document,
   * Word/our renderer then substitute per script when CJK text appears.
   */
  eastAsiaFont?: string
  /**
   * docDefaults w:lang w:val (BCP-47). Word hyphenates only text that declares a
   * language; omitted, none is written.
   */
  lang?: string
  /** Page size of the single section; defaults to A4. */
  paperSize?: BlankPaperSize
  /** Creation stamp of docProps/core.xml; defaults to now (tests pin a fixed date). */
  createdAt?: Date
  /** docProps/app.xml Application; defaults to "GenOffice". */
  application?: string
  /** docProps/app.xml AppVersion; defaults to the OOXML-formatted engine major/minor. */
  appVersion?: string
  /** docProps/app.xml Template; defaults to Word's "Normal.dotm". */
  template?: string
  /** docDefaults paragraph spacing (twips; w:line in 240ths): a converter whose
   *  source format defines its own defaults (ODF: single spacing, no gap) passes
   *  them so unstyled paragraphs keep the source's spacing; defaults to
   *  after 120, line 276 */
  spacingDefault?: { after: number; line: number }
  /** docDefaults run font and size (half-points); defaults to Calibri 11 */
  fontDefault?: { name: string; halfPoints: number }
  /** docDefaults w:widowControl, written when set: a source format whose
   *  paragraphs keep no widow/orphan lines unless asked (ODF without
   *  fo:widows / fo:orphans) passes false, since Docs treats an unstated
   *  value as Word's on */
  widowControlDefault?: boolean
  /** start like a document Word creates: the current compatibility mode
   *  (settings.xml), the Normal Table style and the current Office theme. Converters that write their own
   *  settings part, or keep an older mode, leave it off; defaults to false. */
  wordDefaults?: boolean
  /** black, bold headings and a Title without a font of its own. For a converter
   *  that opens an existing file of another word processor: what that file
   *  leaves unsaid must not take the look of a new document's headings. */
  plainHeadings?: boolean
  /** drop the Application / AppVersion generator fields from docProps/app.xml
   *  (the Word-default Template stays); defaults to false. */
  omitGeneratorFields?: boolean
}

/** Build a minimal valid .docx: one empty paragraph, portrait page, standard styles. */
export async function buildBlankDocx(options?: BlankDocxOptions): Promise<Uint8Array> {
  const zip = new JSZip()

  zip.file(
    '[Content_Types].xml',
    `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' +
      (options?.wordDefaults
        ? '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
          `<Override PartName="/${THEME_PART_PATH}" ContentType="${THEME_CONTENT_TYPE}"/>`
        : '') +
      `<Override PartName="/${CORE_PROPERTIES_PATH}" ContentType="${CORE_PROPERTIES_CONTENT_TYPE}"/>` +
      `<Override PartName="/${APP_PROPERTIES_PATH}" ContentType="${APP_PROPERTIES_CONTENT_TYPE}"/>` +
      '</Types>',
  )

  zip.file(
    '_rels/.rels',
    `${XML_DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      `<Relationship Id="rId2" Type="${CORE_PROPERTIES_REL_TYPE}" Target="${CORE_PROPERTIES_PATH}"/>` +
      `<Relationship Id="rId3" Type="${APP_PROPERTIES_REL_TYPE}" Target="${APP_PROPERTIES_PATH}"/>` +
      '</Relationships>',
  )

  zip.file(
    'word/_rels/document.xml.rels',
    `${XML_DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>' +
      (options?.wordDefaults
        ? '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>' +
          `<Relationship Id="rId4" Type="${THEME_REL_TYPE}" Target="theme/theme1.xml"/>`
        : '') +
      '</Relationships>',
  )

  const wordDefaults = options?.wordDefaults === true
  zip.file(
    'word/styles.xml',
    stylesXml(options?.eastAsiaFont, options?.lang, wordDefaults, options),
  )
  zip.file('word/numbering.xml', NUMBERING_XML)
  if (wordDefaults) {
    zip.file('word/settings.xml', SETTINGS_XML)
    zip.file(
      THEME_PART_PATH,
      buildThemeXml({ ...WORD_THEME_FONTS, eastAsia: options?.eastAsiaFont }, WORD_THEME_COLORS),
    )
  }

  // Word always writes both parts; a document created here carries minimal
  // Word-like ones so later property sets have a home (and DMS tools see the
  // expected metadata instead of nothing)
  zip.file(CORE_PROPERTIES_PATH, newDocumentCorePropertiesXml(options?.createdAt))
  zip.file(
    APP_PROPERTIES_PATH,
    newDocumentAppPropertiesXml({
      application: options?.application,
      appVersion: options?.appVersion,
      template: options?.template,
      omitGeneratorFields: options?.omitGeneratorFields,
    }),
  )

  const paper = PAPER_TWIPS[options?.paperSize ?? 'A4']
  const sectPr =
    `<w:sectPr><w:pgSz w:w="${paper.w}" w:h="${paper.h}"/>` +
    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>' +
    '</w:sectPr>'
  zip.file(
    'word/document.xml',
    `${XML_DECL}<w:document ${DOC_NS}><w:body><w:p/>${sectPr}</w:body></w:document>`,
  )

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}
