/** XML escaping utilities (same as docx-engine's, used for patch generation). */

/**
 * A fast-xml-parser element node: attributes are '@_'-prefixed, text is '#text',
 * child elements are nested nodes (a single child collapses to an object instead
 * of an array). Parse trees are inherently untyped, so readers probe them through
 * the narrowing helpers below instead of `any`.
 */
export type XmlNode = Record<string, unknown>

/** View an unknown parse-tree value as an element node; non-objects read as empty. */
export function asXmlNode(v: unknown): XmlNode {
  return typeof v === 'object' && v !== null ? (v as XmlNode) : {}
}

/** Normalize fast-xml-parser's single-child collapse: always get an array of element nodes. */
export function xmlArray(v: unknown): XmlNode[] {
  if (Array.isArray(v)) return v.map(asXmlNode)
  return v ? [asXmlNode(v)] : []
}

/** Decode numeric references only when they name a Unicode scalar value. */
export function decodeNumericCharRefs(text: string): string {
  return text.replace(/&#(?:x([0-9a-fA-F]+)|(\d+));/g, (reference, hex, decimal) => {
    const code = hex === undefined ? Number(decimal) : Number.parseInt(hex, 16)
    return code <= 0x10ffff && (code < 0xd800 || code > 0xdfff)
      ? String.fromCodePoint(code)
      : reference
  })
}

/**
 * An ST_Percentage as a fraction of one. The schema's own form is an integer
 * in 1/1000 % ("50000"), and Google Slides writes the suffixed form ("50%").
 * Reading the suffix as a bare integer turns every such value into a
 * thousandth of what the file meant, so both forms are accepted here.
 */
export function percentFraction(raw: unknown): number | undefined {
  if (raw == null) return undefined
  const text = String(raw).trim()
  const n = Number.parseFloat(text)
  if (!Number.isFinite(n)) return undefined
  return text.endsWith('%') ? n / 100 : n / 100000
}

/** The same value in percent; one division keeps whole percents exact. */
export function percentPoints(raw: unknown): number | undefined {
  if (raw == null) return undefined
  const text = String(raw).trim()
  const n = Number.parseFloat(text)
  if (!Number.isFinite(n)) return undefined
  return text.endsWith('%') ? n : n / 1000
}

/** XML 1.0 forbids C0 controls (minus tab/LF/CR), U+FFFE/FFFF and lone
    surrogates even when escaped — one such byte makes the whole part
    unparseable and PowerPoint offers repair. VT/FF (common in PDF-extracted
    text) degrade to a space; the rest have no textual meaning and drop. */
// eslint-disable-next-line no-control-regex -- the forbidden chars are the subject
const XML_INVALID_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|\p{Cs}/gu

function sanitizeXmlChars(text: string): string {
  XML_INVALID_CHARS.lastIndex = 0
  if (!XML_INVALID_CHARS.test(text)) return text
  XML_INVALID_CHARS.lastIndex = 0
  return text.replace(XML_INVALID_CHARS, (ch) => (ch === '\u000B' || ch === '\u000C' ? ' ' : ''))
}

export function escapeXmlText(text: string): string {
  return sanitizeXmlChars(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

export function escapeXmlAttr(text: string): string {
  return escapeXmlText(text).replace(/"/g, '&quot;')
}

/**
 * An `<a:srgbClr val="…">` value as `#RRGGBB`. ST_HexColorRGB is six hex
 * digits; anything else is a broken attribute, and handing it to a lenient
 * hex reader invents a colour ('#UNDEFINED' reads as 00 DE 0F — bright green).
 * An eight-digit value is accepted and its first six digits are the colour.
 */
export function srgbHexValue(raw: unknown): string | undefined {
  const text = String(raw ?? '').trim()
  return /^[0-9a-fA-F]{6}([0-9a-fA-F]{2})?$/.test(text) ? '#' + text.toUpperCase() : undefined
}

const RELATIONSHIP_ID = /\bId\s*=\s*(["'])rId(\d+)\1/g

/**
 * Highest rIdN already present in a .rels part. The Id attribute is read
 * quote-agnostically, so a rels file that spells its ids with single quotes
 * still raises the counter instead of handing out a duplicate id.
 */
export function maxRelationshipIdNumber(relsXml: string): number {
  let max = 0
  for (const match of relsXml.matchAll(RELATIONSHIP_ID)) {
    const n = Number(match[2])
    if (n > max) max = n
  }
  return max
}

const PART_NAME = /\bPartName\s*=\s*(["'])(.*?)\1/g

/**
 * Whether [Content_Types].xml already declares an Override for the part.
 * Quote-agnostic for the same reason as maxRelationshipIdNumber: an existing
 * single-quoted PartName must be recognized so no second Override is emitted
 * for the same part (PowerPoint offers to repair such a package).
 */
export function hasContentTypeOverride(contentTypes: string, partPath: string): boolean {
  const wanted = `/${partPath}`
  for (const match of contentTypes.matchAll(PART_NAME)) {
    if (match[2] === wanted) return true
  }
  return false
}

/**
 * a16:creationId extLst for a newborn <p:cNvPr> — durable identity from birth
 * (design step 0): the GUID is written into the file bytes, so ids survive
 * save→reopen, reparse, group/ungroup, and editors that renumber cNvPr ids.
 * The a16 namespace is declared inline so the fragment is valid standalone.
 */
export function creationIdExtXml(): string {
  return (
    '<a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">' +
    `<a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{${globalThis.crypto.randomUUID().toUpperCase()}}"/>` +
    '</a:ext>'
  )
}

export function creationIdXml(): string {
  return `<a:extLst>${creationIdExtXml()}</a:extLst>`
}

const DEFAULT_TAG = /<Default\b[^>]*\/?>/g
const EXTENSION_ATTR = /\bExtension\s*=\s*(["'])(.*?)\1/

/** Any <Default> already declaring this extension, whatever its attribute order or quoting. */
export function hasDefaultFor(ct: string, ext: string): boolean {
  // The extension is typed data, not a regex: interpolating `a+b` into a RegExp
  // made a real `a+b` default invisible and matched `ab` by accident.
  for (const tag of ct.matchAll(DEFAULT_TAG)) {
    if (EXTENSION_ATTR.exec(tag[0])?.[2] === ext) return true
  }
  return false
}

/**
 * Prefix PowerPoint (and this engine's literal `p:`/`a:`/`r:` lookups) expect for each OOXML
 * namespace. `''` marks namespaces that are conventionally the default namespace of their part.
 */
const CANONICAL_NS_PREFIX: Record<string, string> = {
  'http://schemas.openxmlformats.org/presentationml/2006/main': 'p',
  'http://schemas.openxmlformats.org/drawingml/2006/main': 'a',
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships': 'r',
  'http://schemas.openxmlformats.org/drawingml/2006/chart': 'c',
  'http://schemas.openxmlformats.org/drawingml/2006/chartDrawing': 'cdr',
  'http://schemas.openxmlformats.org/drawingml/2006/diagram': 'dgm',
  'http://schemas.openxmlformats.org/drawingml/2006/picture': 'pic',
  'http://schemas.openxmlformats.org/markup-compatibility/2006': 'mc',
  'http://schemas.microsoft.com/office/drawing/2014/chartex': 'cx',
  'http://schemas.microsoft.com/office/drawing/2008/diagram': 'dsp',
  'http://schemas.microsoft.com/office/drawing/2010/main': 'a14',
  'http://schemas.microsoft.com/office/drawing/2014/main': 'a16',
  'http://schemas.microsoft.com/office/drawing/2016/SVG/main': 'asvg',
  'http://schemas.microsoft.com/office/drawing/2017/model3d': 'am3d',
  'http://schemas.microsoft.com/office/drawing/2012/chart': 'c15',
  'http://schemas.microsoft.com/office/powerpoint/2010/main': 'p14',
  'http://schemas.microsoft.com/office/powerpoint/2012/main': 'p15',
  'http://schemas.microsoft.com/office/powerpoint/2015/09/main': 'p159',
  'http://schemas.microsoft.com/office/powerpoint/2015/main': 'p159',
  'urn:schemas-microsoft-com:vml': 'v',
  'http://schemas.openxmlformats.org/package/2006/relationships': '',
  'http://schemas.openxmlformats.org/package/2006/content-types': '',
}

interface ParsedAttr {
  ws: string
  name: string
  rawRest: string
}

interface ParsedStartTag {
  tagName: string
  attrs: ParsedAttr[]
  xmlns: Map<string, string>
  tail: string
}

/** Advance past an XML tag body starting after `<`, ignoring `>` inside quoted attribute values. */
function findTagEnd(xml: string, start: number): number {
  let quote = ''
  for (let i = start; i < xml.length; i++) {
    const ch = xml[i]!
    if (quote) {
      if (ch === quote) quote = ''
    } else if (ch === '"' || ch === "'") {
      quote = ch
    } else if (ch === '>') {
      return i
    }
  }
  return -1
}

/** Advance past a markup declaration (`<!DOCTYPE ...>`) including any `[ ... ]` internal subset. */
function findMarkupDeclEnd(xml: string, start: number): number {
  let quote = ''
  let inSubset = false
  for (let i = start; i < xml.length; i++) {
    const ch = xml[i]!
    if (quote) {
      if (ch === quote) quote = ''
    } else if (inSubset && xml.startsWith('<!--', i)) {
      const end = xml.indexOf('-->', i + 4)
      if (end < 0) return -1
      i = end + 2
    } else if (inSubset && xml.startsWith('<?', i)) {
      const end = xml.indexOf('?>', i + 2)
      if (end < 0) return -1
      i = end + 1
    } else if (ch === '"' || ch === "'") {
      quote = ch
    } else if (!inSubset && ch === '[') {
      inSubset = true
    } else if (inSubset && ch === ']') {
      inSubset = false
    } else if (!inSubset && ch === '>') {
      return i
    }
  }
  return -1
}

/** Parse a start or empty-element tag (`<...>`) into its name, tokenized attributes, and xmlns bindings. */
function parseStartTag(tag: string): ParsedStartTag | null {
  if (!tag.startsWith('<') || tag.startsWith('</') || !tag.endsWith('>')) return null
  let i = 1
  const nameStart = i
  while (i < tag.length && !/[\s/>]/.test(tag[i]!)) i++
  const tagName = tag.slice(nameStart, i)
  if (!tagName) return null

  const attrs: ParsedAttr[] = []
  const xmlns = new Map<string, string>()
  while (i < tag.length) {
    const wsStart = i
    while (i < tag.length && /\s/.test(tag[i]!)) i++
    const ws = tag.slice(wsStart, i)
    if (i === tag.length - 1 && tag[i] === '>') {
      return { tagName, attrs, xmlns, tail: `${ws}>` }
    }
    if (i === tag.length - 2 && tag[i] === '/' && tag[i + 1] === '>') {
      return { tagName, attrs, xmlns, tail: `${ws}/>` }
    }
    if (!ws) return null

    const attrStart = i
    while (i < tag.length && !/[\s=/>]/.test(tag[i]!)) i++
    const name = tag.slice(attrStart, i)
    if (!name) return null

    const eqStart = i
    while (i < tag.length && /\s/.test(tag[i]!)) i++
    if (tag[i] !== '=') return null
    i++
    while (i < tag.length && /\s/.test(tag[i]!)) i++
    const q = tag[i]
    if (q !== '"' && q !== "'") return null
    const endQuote = tag.indexOf(q, i + 1)
    if (endQuote < 0) return null
    const value = tag.slice(i + 1, endQuote)
    i = endQuote + 1
    const rawRest = tag.slice(eqStart, i)

    if (name === 'xmlns' || name.startsWith('xmlns:')) {
      const prefix = name === 'xmlns' ? '' : name.slice(6)
      if (name.startsWith('xmlns:') && !prefix) return null
      if (xmlns.has(prefix)) return null
      xmlns.set(prefix, value)
    }
    attrs.push({ ws, name, rawRest })
  }
  return null
}

/** Find the first element start tag, skipping comments, processing instructions, and declarations. */
function findRootStartTag(xml: string): string | null {
  let i = 0
  while (i < xml.length) {
    const lt = xml.indexOf('<', i)
    if (lt < 0) return null
    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4)
      if (end < 0) return null
      i = end + 3
    } else if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9)
      if (end < 0) return null
      i = end + 3
    } else if (xml.startsWith('<?', lt)) {
      const end = xml.indexOf('?>', lt + 2)
      if (end < 0) return null
      i = end + 2
    } else if (xml.startsWith('<!', lt)) {
      const end = findMarkupDeclEnd(xml, lt + 2)
      if (end < 0) return null
      i = end + 1
    } else if (xml[lt + 1] === '/') {
      return null
    } else {
      const end = findTagEnd(xml, lt + 1)
      return end < 0 ? null : xml.slice(lt, end + 1)
    }
  }
  return null
}

function rewriteQualifiedName(
  name: string,
  renames: ReadonlyMap<string, string>,
  forAttr: boolean,
): string | null {
  const colon = name.indexOf(':')
  if (colon < 0) return name
  if (colon === 0 || colon === name.length - 1) return null
  const prefix = name.slice(0, colon)
  const want = renames.get(prefix)
  if (want === undefined) return name
  // Default namespace declarations do not apply to attributes (XML Namespaces 1.0 §6.2).
  if (forAttr && want === '') return null
  const local = name.slice(colon + 1)
  return want ? `${want}:${local}` : local
}

function rewriteTag(
  tag: string,
  renames: ReadonlyMap<string, string>,
  rootUris: ReadonlyMap<string, string>,
  targetUris: ReadonlyMap<string, string>,
): string | null {
  if (tag.startsWith('</')) {
    let i = 2
    while (i < tag.length && !/[\s>]/.test(tag[i]!)) i++
    const rawName = tag.slice(2, i)
    if (!rawName) return null
    const tail = tag.slice(i)
    if (!/^\s*>$/.test(tail)) return null
    const newName = rewriteQualifiedName(rawName, renames, false)
    return newName === null ? null : `</${newName}${tail}`
  }

  const parsed = parseStartTag(tag)
  if (!parsed) return null

  // Check local xmlns declarations on this tag for shadowing or duplicate-xmlns collisions.
  for (const [p, uri] of parsed.xmlns) {
    const targetUri = targetUris.get(p)
    if (targetUri !== undefined && uri !== targetUri) return null
    const want = renames.get(p)
    if (want !== undefined) {
      if (uri !== rootUris.get(p)) return null
      if (parsed.xmlns.has(want)) return null
    }
  }

  // Introducing a default namespace would capture unprefixed elements that had no namespace.
  if (targetUris.has('') && !parsed.tagName.includes(':') && !parsed.xmlns.has('')) return null

  const newTagName = rewriteQualifiedName(parsed.tagName, renames, false)
  if (newTagName === null) return null

  let out = `<${newTagName}`
  for (const attr of parsed.attrs) {
    let newAttrName: string | null
    if (attr.name === 'xmlns') {
      newAttrName = 'xmlns'
    } else if (attr.name.startsWith('xmlns:')) {
      const p = attr.name.slice(6)
      const want = renames.get(p)
      newAttrName = want === undefined ? attr.name : want ? `xmlns:${want}` : 'xmlns'
    } else {
      newAttrName = rewriteQualifiedName(attr.name, renames, true)
    }
    if (newAttrName === null) return null
    out += attr.ws + newAttrName + attr.rawRest
  }
  return out + parsed.tail
}

/**
 * Rewrite namespace prefixes to the ones PowerPoint writes. Tools that re-serialize a part
 * through a generic XML library (Python ElementTree writes `ns0:`, `ns1:`, …) keep the XML
 * namespace-correct, and PowerPoint opens such decks, but every reader here addresses
 * elements by literal prefix and would see an empty presentation. Only element, attribute,
 * and `xmlns:*` names are rewritten; text nodes, comments, CDATA, and attribute values
 * (including QName-valued attributes such as `mc:Ignorable` / `xsi:type`) are preserved
 * verbatim. Returns the input unchanged when every declared prefix is already canonical or
 * the rewrite would collide with an existing declaration.
 */
export function canonicalizeNsPrefixes(xml: string): string {
  const root = findRootStartTag(xml)
  if (!root) return xml
  const parsedRoot = parseStartTag(root)
  if (!parsedRoot) return xml
  const declared = parsedRoot.xmlns
  const renames = new Map<string, string>()
  const claimed = new Set<string>(declared.keys())
  const targetUris = new Map<string, string>()
  for (const [prefix, uri] of declared) {
    const want = CANONICAL_NS_PREFIX[uri]
    if (want === undefined || want === prefix || prefix === '') continue
    if (claimed.has(want)) return xml
    claimed.add(want)
    renames.set(prefix, want)
    targetUris.set(want, uri)
  }
  if (!renames.size) return xml

  let out = ''
  let i = 0
  while (i < xml.length) {
    const lt = xml.indexOf('<', i)
    if (lt < 0) {
      out += xml.slice(i)
      break
    }
    out += xml.slice(i, lt)
    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4)
      if (end < 0) return xml
      out += xml.slice(lt, end + 3)
      i = end + 3
    } else if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9)
      if (end < 0) return xml
      out += xml.slice(lt, end + 3)
      i = end + 3
    } else if (xml.startsWith('<?', lt)) {
      const end = xml.indexOf('?>', lt + 2)
      if (end < 0) return xml
      out += xml.slice(lt, end + 2)
      i = end + 2
    } else if (xml.startsWith('<!', lt)) {
      const end = findMarkupDeclEnd(xml, lt + 2)
      if (end < 0) return xml
      out += xml.slice(lt, end + 1)
      i = end + 1
    } else {
      const end = findTagEnd(xml, lt + 1)
      if (end < 0) return xml
      const rewritten = rewriteTag(xml.slice(lt, end + 1), renames, declared, targetUris)
      if (rewritten === null) return xml
      out += rewritten
      i = end + 1
    }
  }
  return out
}

/** A block that is one object (ink, an extended chart, a 3D model): a frame in the Choice, or a picture in the Fallback. */
export function isObjectBlock(xml: string): boolean {
  return (
    /^<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<p:graphicFrame\b/.test(xml) ||
    /^<mc:AlternateContent\b[\s\S]*?<mc:Fallback\b[^>]*>\s*<p:pic\b/.test(xml)
  )
}
