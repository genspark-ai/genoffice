import { XMLValidator } from 'fast-xml-parser'
import { sdtRanges } from './parse-sdt'
import type { Run } from './types'
import {
  attrsOf,
  childrenOf,
  escapeXmlAttr,
  findChild,
  nameOf,
  numericXmlParser,
  serializeXNode,
  xmlParser,
  type XNode,
} from './xml-utils'

export type InlineSdt = NonNullable<Run['inlineSdt']>[number]
const originals = new WeakMap<XNode, { openXml: string; closeXml: string; xml: string }>()

/** Keep the source shell on its actual parse node, including lexical entities and end properties. */
export function parseInlineSdtSource(xml: string, parser = xmlParser): XNode[] {
  const roots = parser.parse(xml) as XNode[]
  if (!xml.includes('<w:sdt')) return roots
  const ranges = sdtRanges(xml)
  const nodes: { node: XNode; namespaces: Record<string, string> }[] = []
  const pending = roots
    .map((node) => ({ node, namespaces: {} as Record<string, string> }))
    .reverse()
  while (pending.length) {
    const { node, namespaces } = pending.pop()!
    if (nameOf(node) === 'w:sdt' && findChild(node, 'w:sdtContent'))
      nodes.push({ node, namespaces })
    const declarations = Object.entries(attrsOf(node)).filter(([k]) => k.startsWith('xmlns:'))
    const next = declarations.length
      ? { ...namespaces, ...Object.fromEntries(declarations) }
      : namespaces
    const children = childrenOf(node)
    for (let i = children.length - 1; i >= 0; i--)
      pending.push({ node: children[i], namespaces: next })
  }
  if (ranges.length === nodes.length)
    ranges.forEach((r, i) => {
      const { node, namespaces } = nodes[i]
      const full = xml.slice(r.openStart, r.closeEnd)
      // Regenerating the containing paragraph/table removes its local namespace declarations.
      const inherited = Object.entries(namespaces)
        .filter(
          ([k]) => k !== 'xmlns:w' && !(k in attrsOf(node)) && full.includes(k.slice(6) + ':'),
        )
        .map(([k, v]) => ` ${k}="${escapeXmlAttr(v)}"`)
        .join('')
      const openXml = xml
        .slice(r.openStart, r.openEnd)
        .replace(/^<w:sdt\b/, () => '<w:sdt' + inherited)
      originals.set(node, {
        openXml,
        closeXml: xml.slice(r.closeStart, r.closeEnd),
        xml: openXml + xml.slice(r.openEnd, r.closeEnd),
      })
    })
  return roots
}

export function inlineSdtShell(node: XNode, content: XNode, occurrence: number): InlineSdt {
  const stored = originals.get(node)
  if (stored) return { occurrence, openXml: stored.openXml, closeXml: stored.closeXml }
  const children = childrenOf(node)
  const at = children.indexOf(content)
  const openTag = (el: XNode) => serializeXNode({ ...el, [nameOf(el)!]: [] }).replace(/\/>$/, '>')
  return {
    occurrence,
    openXml: openTag(node) + children.slice(0, at).map(serializeXNode).join('') + openTag(content),
    closeXml:
      '</w:sdtContent>' +
      children
        .slice(at + 1)
        .map(serializeXNode)
        .join('') +
      '</w:sdt>',
  }
}

export const emptySdtXml = (node: XNode) => originals.get(node)?.xml ?? serializeXNode(node)

/** Read a clipboard control definition, never XML content supplied by HTML. A copied
 * control has no source document ID; Word assigns one when the document is opened. */
export function copiedInlineSdt(xml: string, occurrence: number): InlineSdt | undefined {
  if (/[<][!?]/.test(xml) || XMLValidator.validate(xml) !== true) return
  let roots: XNode[]
  try {
    roots = numericXmlParser.parse(xml) as XNode[]
  } catch {
    return
  }
  if (roots.length !== 1 || nameOf(roots[0]) !== 'w:sdt') return
  const node = roots[0]
  if (
    attrsOf(node)['xmlns:w'] &&
    attrsOf(node)['xmlns:w'] !== 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  )
    return
  let content = findChild(node, 'w:sdtContent')
  if (content && childrenOf(content).length) return
  const allowed = ['w:sdtPr', 'w:sdtEndPr', 'w:sdtContent']
  const tags = childrenOf(node)
    .filter((child) => nameOf(child) || String(child['#text'] ?? '').trim())
    .map((child) => allowed.indexOf(nameOf(child) ?? ''))
  if (tags.some((tag, i) => tag < 0 || (i > 0 && tags[i - 1] >= tag))) return
  const props = findChild(node, 'w:sdtPr')
  if (props) props['w:sdtPr'] = childrenOf(props).filter((child) => nameOf(child) !== 'w:id')
  if (!content) {
    content = { 'w:sdtContent': [] }
    node['w:sdt'] = [...childrenOf(node), content]
  }
  return inlineSdtShell(node, content, occurrence)
}
