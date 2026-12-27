import JSZip from 'jszip'
import { builtInThemeFonts } from './parse-props'
import { parseStyles } from './parse-styles'
import type { StyleUpsert } from './style-upsert'
import type { StyleInfo, ThemeColors, ThemeFonts } from './types'

const MAJOR_FONTS =
  '<w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/>'
const MAJOR_EAST_ASIA = '<w:rFonts w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/>'

const ACCENT = 'val="0F4761" w:themeColor="accent1" w:themeShade="BF"'
const color = (attrs: string) => `<w:color w:${attrs}/>`
const BLUE = color(ACCENT)
const text = (hex: string, tint: string) =>
  color(`val="${hex}" w:themeColor="text1" w:themeTint="${tint}"`)
const size = (halfPoints: number) => `<w:sz w:val="${halfPoints}"/><w:szCs w:val="${halfPoints}"/>`
const BOLD = '<w:b/><w:bCs/>'
const ITALIC = '<w:i/><w:iCs/>'
const LINE_ABOVE_AND_BELOW = ['top', 'bottom']
  .map(
    (side) =>
      `<w:${side} w:val="single" w:sz="4" w:space="10" w:color="0F4761" w:themeColor="accent1" w:themeShade="BF"/>`,
  )
  .join('')

const style = (type: string, name: string, priority: number, rest: string) =>
  `<w:style w:type="${type}" w:styleId="${name.replace('heading', 'Heading').replace(/ /g, '')}">` +
  `<w:name w:val="${name}"/>${rest.replace('<w:pr/>', `<w:uiPriority w:val="${priority}"/><w:qFormat/>`)}</w:style>`

const paragraph = (name: string, priority: number, pPr: string, rPr = '', next = true) =>
  style(
    'paragraph',
    name,
    priority,
    `<w:basedOn w:val="Normal"/>${next ? '<w:next w:val="Normal"/>' : ''}<w:pr/>` +
      `<w:pPr>${pPr}</w:pPr>${rPr && `<w:rPr>${rPr}</w:rPr>`}`,
  )
const character = (name: string, priority: number, rPr: string) =>
  style('character', name, priority, `<w:pr/><w:rPr>${rPr}</w:rPr>`)

const heading = (level: number, spacing: string, rPr: string) =>
  paragraph(
    `heading ${level}`,
    9,
    `<w:keepNext/><w:keepLines/><w:spacing ${spacing}/><w:outlineLvl w:val="${level - 1}"/>`,
    rPr,
  )

/**
 * The styles Word lists in every document, defined there or not, as Word 16
 * defines them under its Office theme (Aptos, body text at 12pt).
 */
const BUILT_IN_QUICK_STYLES: readonly string[] = [
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>',
  style(
    'paragraph',
    'No Spacing',
    1,
    '<w:pr/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>',
  ),
  heading(1, 'w:before="360" w:after="80"', MAJOR_FONTS + BLUE + size(40)),
  heading(2, 'w:before="160" w:after="80"', MAJOR_FONTS + BLUE + size(32)),
  heading(3, 'w:before="160" w:after="80"', MAJOR_EAST_ASIA + BLUE + size(28)),
  heading(4, 'w:before="80" w:after="40"', MAJOR_EAST_ASIA + ITALIC + BLUE),
  heading(5, 'w:before="80" w:after="40"', MAJOR_EAST_ASIA + BLUE),
  heading(6, 'w:before="40" w:after="0"', MAJOR_EAST_ASIA + ITALIC + text('595959', 'A6')),
  heading(7, 'w:before="40" w:after="0"', MAJOR_EAST_ASIA + text('595959', 'A6')),
  heading(8, 'w:after="0"', MAJOR_EAST_ASIA + ITALIC + text('272727', 'D8')),
  heading(9, 'w:after="0"', MAJOR_EAST_ASIA + text('272727', 'D8')),
  paragraph(
    'Title',
    10,
    '<w:spacing w:after="80" w:line="240" w:lineRule="auto"/><w:contextualSpacing/>',
    `${MAJOR_FONTS}<w:spacing w:val="-10"/><w:kern w:val="28"/>${size(56)}`,
  ),
  paragraph(
    'Subtitle',
    11,
    '<w:spacing w:after="160"/>',
    `${MAJOR_EAST_ASIA}${text('595959', 'A6')}<w:spacing w:val="15"/>${size(28)}`,
  ),
  character('Subtle Emphasis', 19, ITALIC + text('404040', 'BF')),
  character('Emphasis', 20, ITALIC),
  character('Intense Emphasis', 21, ITALIC + BLUE),
  character('Strong', 22, BOLD),
  paragraph(
    'Quote',
    29,
    '<w:spacing w:before="160"/><w:jc w:val="center"/>',
    ITALIC + text('404040', 'BF'),
  ),
  paragraph(
    'Intense Quote',
    30,
    `<w:pBdr>${LINE_ABOVE_AND_BELOW}</w:pBdr><w:spacing w:before="360" w:after="360"/>` +
      '<w:ind w:left="864" w:right="864"/><w:jc w:val="center"/>',
    ITALIC + BLUE,
  ),
  character('Subtle Reference', 31, `<w:smallCaps/>${text('5A5A5A', 'A5')}`),
  character('Intense Reference', 32, `${BOLD}<w:smallCaps/>${BLUE}<w:spacing w:val="5"/>`),
  character('Book Title', 33, `${BOLD}${ITALIC}<w:spacing w:val="5"/>`),
  paragraph('List Paragraph', 34, '<w:ind w:left="720"/><w:contextualSpacing/>', '', false),
]

/**
 * Without a theme part Word colours them by its current Office theme, which is
 * what the definitions hold; a reference would be read against an older one here.
 */
const inTheme = (xml: string, themed: boolean) =>
  themed ? xml : xml.replace(/ w:theme(?:Color|Tint|Shade)="[^"]*"/g, '')

/** the definition of one of those styles for a document whose default paragraph style is Normal */
export function builtInQuickStyleXml(
  styleId: string,
  /** the document has a theme for it to follow */
  themed: boolean,
): string | null {
  const definition = BUILT_IN_QUICK_STYLES.find((xml) => xml.includes(` w:styleId="${styleId}"`))
  return definition === undefined ? null : inTheme(definition, themed)
}

/** those styles read as a document would read them, for one that does not define them */
export async function builtInQuickStyleInfos(
  colors?: ThemeColors | null,
  /** null where the document has no theme part; its colours are a fallback then */
  fonts?: ThemeFonts | null,
): Promise<Map<string, StyleInfo>> {
  const zip = new JSZip()
  zip.file(
    'word/styles.xml',
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      `${inTheme(BUILT_IN_QUICK_STYLES.join(''), !!fonts)}</w:styles>`,
  )
  return (await parseStyles(zip, colors, fonts ?? builtInThemeFonts())).styles
}

/**
 * The definition a document gets with the first use of one of those styles. It
 * stands on the document's own default paragraph style, on none where there is none.
 */
export function builtInQuickStyleUpsert(
  styleId: string,
  defaultParagraphStyleId: string | undefined,
  /** the document has a theme for it to follow */
  themed: boolean,
): StyleUpsert | null {
  const sourceXml = builtInQuickStyleXml(styleId, themed)
  if (!sourceXml) return null
  const own = defaultParagraphStyleId ?? null
  return {
    styleId,
    sourceXml,
    ...(sourceXml.includes('<w:basedOn') ? { basedOn: own } : {}),
    ...(sourceXml.includes('<w:next') ? { next: own } : {}),
  }
}

/**
 * Word's "heading N" for a document that defines none. The id is HeadingN:
 * parse-styles reads that id as the level, so the saved heading survives reopen.
 */
export function builtInHeadingStyleUpsert(
  level: number,
  defaultParagraphStyleId: string | undefined,
  themed: boolean,
): StyleUpsert {
  const known = Math.min(Math.max(Math.round(level) || 1, 1), 9)
  return builtInQuickStyleUpsert(`Heading${known}`, defaultParagraphStyleId, themed)!
}
