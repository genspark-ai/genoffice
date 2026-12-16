import { XMLParser } from 'fast-xml-parser'
import { parseMarkupShared } from '../../core-wasm/src/markup'

/** preserveOrder node shape from fast-xml-parser */
export type XNode = Record<string, unknown>

const parserOptions = {
  preserveOrder: true,
  ignoreAttributes: false,
  attributeNamePrefix: '',
  trimValues: false,
  parseTagValue: false,
  parseAttributeValue: false,
} as const

/** what the parts are read through: fast-xml-parser's `parse`, or one that answers the same */
export interface PartParser {
  parse(xml: string): XNode[]
}

/** Is `c` one of the XML white-space characters? */
function isXmlSpace(c: number): boolean {
  return c === 0x20 || c === 0x09 || c === 0x0a || c === 0x0d
}

/**
 * Where the prolog's processing instructions end: past a leading U+FEFF,
 * white space and `<?…?>` pairs, the end of the last pair (0 when there is
 * none). -1 when a pair does not close.
 */
function prologEnd(xml: string): number {
  let end = 0
  let i = xml.charCodeAt(0) === 0xfeff ? 1 : 0
  for (;;) {
    while (i < xml.length && isXmlSpace(xml.charCodeAt(i))) i++
    if (!xml.startsWith('<?', i)) return end
    const close = xml.indexOf('?>', i + 2)
    if (close < 0) return -1
    end = i = close + 2
  }
}

/**
 * fast-xml-parser's tree, built by the wasm core (packages/core-wasm/src/markup.ts)
 * where it reads the part the same way. That core reads with the ODF options
 * (processing instructions dropped, comments and CDATA kept as nodes), so a
 * part with a comment, a CDATA section, a DOCTYPE or a processing instruction
 * past the prolog goes to fast-xml-parser whole; the prolog's own
 * instructions (the `<?xml …?>` declaration) are read by fast-xml-parser and
 * put in front of the core's tree, as fast-xml-parser lays them out. Where the
 * core defers (input fast-xml-parser throws on, nesting past its cap)
 * fast-xml-parser answers, and throws as it did. Most readings are a single
 * paragraph (the body is split before it is read), so they share instances.
 */
export function corePartParser(fallback: XMLParser): PartParser {
  return {
    parse(xml: string): XNode[] {
      const end = xml.indexOf('<!') < 0 ? prologEnd(xml) : -1
      if (end >= 0 && xml.indexOf('<?', end) < 0) {
        const body = parseMarkupShared(end === 0 ? xml : xml.slice(end))
        if (body !== null) {
          if (end === 0) return body
          try {
            const prolog = fallback.parse(xml.slice(0, end)) as XNode[]
            return prolog.concat(body)
          } catch {
            // the whole part answers, and fails, as fast-xml-parser reads it
          }
        }
      }
      return fallback.parse(xml) as XNode[]
    },
  }
}

export const xmlParser: PartParser = corePartParser(new XMLParser(parserOptions))

/**
 * Table XML only: deep nesting is legitimate there (POI stress files nest 5000 table
 * levels, far past the default 100-tag cap). fxp parses iteratively, but callers must
 * cap their own recursion when walking the result.
 */
export const deepXmlParser: PartParser = corePartParser(
  new XMLParser({ ...parserOptions, maxNestedTags: 100_000 }),
)

export function nameOf(node: XNode): string | undefined {
  for (const k in node) {
    if (Object.prototype.hasOwnProperty.call(node, k) && k !== ':@' && k !== '#text') return k
  }
  return undefined
}

export function childrenOf(node: XNode): XNode[] {
  const name = nameOf(node)
  if (!name) return []
  const value = node[name]
  return Array.isArray(value) ? (value as XNode[]) : []
}

export function attrsOf(node: XNode): Record<string, string> {
  return (node[':@'] as Record<string, string>) ?? {}
}

export function textOf(node: XNode): string {
  // Iterative on purpose: deepXmlParser legitimately builds very deep trees
  // (POI stress files nest 5000 table levels — see deepXmlParser's note), and
  // fxp builds those iteratively, so the walk must not re-introduce a
  // per-level stack frame or hostile depth kills us where the parser held.
  let out = ''
  const stack: (string | XNode)[] = [node]
  while (stack.length > 0) {
    const item = stack.pop()!
    if (typeof item === 'string') {
      out += item
      continue
    }
    const children = childrenOf(item)
    for (let i = children.length - 1; i >= 0; i--) {
      const child = children[i]!
      stack.push('#text' in child ? String(child['#text']) : child)
    }
  }
  return out
}

export function findChild(node: XNode, name: string): XNode | undefined {
  const children = childrenOf(node)
  for (let i = 0; i < children.length; i++) {
    const child = children[i]!
    if (nameOf(child) === name) return child
  }
  return undefined
}

export function findChildren(node: XNode, name: string): XNode[] {
  return childrenOf(node).filter((c) => nameOf(c) === name)
}

/**
 * Direct children with `name`, looking through transparent OOXML wrappers:
 * w:sdt → w:sdtContent and w:customXml (nested wrappers included). Both may
 * wrap table rows, cells or paragraphs at any level; for display purposes the
 * wrapper is transparent (research-report templates wrap every field in an
 * sdt; Word's custom XML markup wraps block/row/cell content directly).
 */
export function childrenThroughSdt(node: XNode, name: string | readonly string[]): XNode[] {
  const names = Array.isArray(name) ? (name as readonly string[]) : [name as string]
  const out: XNode[] = []
  const visit = (n: XNode): void => {
    for (const child of childrenOf(n)) {
      const cn = nameOf(child)
      if (cn !== undefined && names.includes(cn)) out.push(child)
      else if (cn === 'w:sdt') {
        const content = findChild(child, 'w:sdtContent')
        if (content) visit(content)
      } else if (cn === 'w:customXml') {
        // CT_CustomXmlBlock holds its block content directly (no sdtContent).
        visit(child)
      }
    }
  }
  visit(node)
  return out
}

/** OOXML boolean property: present => true unless w:val says otherwise */
export function boolProp(parent: XNode, name: string): boolean {
  const child = findChild(parent, name)
  if (!child) return false
  const val = attrsOf(child)['w:val']
  if (val === undefined) return true
  return !['0', 'false', 'none', 'off'].includes(val.toLowerCase())
}

/**
 * w:u is NOT an OOXML boolean (CT_OnOff) — it is CT_Underline, where the
 * underline pattern lives entirely in w:val. A <w:u> with no w:val (e.g.
 * `<w:u w:color="415461"/>` as emitted by Pages/LibreOffice) means no
 * underline, matching how Word renders it.
 */
export function underlineProp(parent: XNode): boolean {
  const child = findChild(parent, 'w:u')
  if (!child) return false
  const val = attrsOf(child)['w:val']
  return val !== undefined && val !== 'none'
}

/**
 * XNode → XML text (attribute order = parse order, empty elements self-close). Semantic
 * fidelity, not byte fidelity: used to store parse-tree fragments (e.g. a run's rPr) as
 * writable source slices.
 */
export function serializeXNode(node: XNode): string {
  if ('#text' in node) return escapeXmlText(String(node['#text']))
  const name = nameOf(node)
  if (!name) return ''
  const attrs = Object.entries(attrsOf(node))
    .map(([k, v]) => ` ${k}="${escapeXmlAttr(String(v))}"`)
    .join('')
  const inner = childrenOf(node).map(serializeXNode).join('')
  return inner === '' ? `<${name}${attrs}/>` : `<${name}${attrs}>${inner}</${name}>`
}

// Control characters outside \t \n \r are illegal in XML 1.0 even when escaped
// eslint-disable-next-line no-control-regex
const ILLEGAL_XML_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g

export function escapeXmlText(text: string): string {
  return text
    .replace(ILLEGAL_XML_CHARS, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
}

export function escapeXmlAttr(text: string): string {
  return escapeXmlText(text).replace(/"/g, '&quot;')
}

/** Text contains complex-script characters (Arabic/Hebrew/Syriac/Thaana/NKo/Indic/Thai), i.e. the w:*Cs run properties apply */
export function textHasComplexScript(text: string): boolean {
  return /[\u0590-\u05FF\u0600-\u077F\u0780-\u07FF\u08A0-\u08FF\u0900-\u0DFF\u0E00-\u0E7F\uFB1D-\uFDFF\uFE70-\uFEFF]/.test(
    text,
  )
}
