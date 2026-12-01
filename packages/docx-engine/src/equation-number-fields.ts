import { isMathTypeProgId } from './mtef'
import { parseSeqInstruction } from './seq-fields'
import type { Run } from './types'
import {
  attrsOf,
  childrenOf,
  findChild,
  nameOf,
  serializeXNode,
  textOf,
  type XNode,
  xmlParser,
} from './xml-utils'

interface NumberField {
  code: string
  result?: string
}

const MATH_TYPE_SEQUENCE = /^MT(?:Eqn|Sec|Chap)$/i
const MATH_TYPE_MACRO = /^\s*MACROBUTTON\s+(MTPlaceRef|MTEditEquationSection\d*)\b\s*/i
const MATH_TYPE_IDENTIFIER = /\b(?:MTPlaceRef|MTEditEquationSection\d*|MTEqn|MTSec|MTChap)\b/i

/** Skip the full paragraph parse for ordinary Word fields. */
export function mayHaveMathTypeNumbering(xml: string): boolean {
  if (MATH_TYPE_IDENTIFIER.test(xml)) return true
  const first = xml.indexOf('<w:instrText')
  if (first === -1 || first === xml.lastIndexOf('<w:instrText')) return false
  // Word can split an instruction across runs.
  const instruction = Array.from(
    xml.matchAll(/<w:instrText\b[^>]*>([^<]*)<\/w:instrText>/g),
    (match) => match[1],
  ).join('')
  return MATH_TYPE_IDENTIFIER.test(instruction)
}

function isMathTypeObject(node: XNode): boolean {
  const object = nameOf(node) === 'w:r' && findChild(node, 'w:object')
  const ole = object && findChild(object, 'o:OLEObject')
  return !!ole && isMathTypeProgId(attrsOf(ole).ProgID)
}

function runContent(run: XNode): XNode[] {
  return childrenOf(run).filter((child) => nameOf(child) && nameOf(child) !== 'w:rPr')
}

function isText(child: XNode): boolean {
  return nameOf(child) === 'w:t' || nameOf(child) === 'w:instrText'
}

function isBookmark(node: XNode): boolean {
  return nameOf(node) === 'w:bookmarkStart' || nameOf(node) === 'w:bookmarkEnd'
}

function completeBookmarks(nodes: XNode[]): boolean {
  const open = new Set<string>()
  for (const node of nodes) {
    if (!isBookmark(node)) continue
    const id = attrsOf(node)['w:id']
    if (!id) return false
    if (nameOf(node) === 'w:bookmarkStart') {
      if (open.has(id)) return false
      open.add(id)
    } else if (!open.delete(id)) return false
  }
  return !open.size
}

/** Replace each supported field span with one inline atom, keeping the field and
 * its surrounding bookmarks together. If any field cannot be represented intact,
 * the caller uses the ordinary field paragraph path for the whole paragraph. */
export function equationNumberFields(paragraph: XNode): ReadonlyMap<XNode, Run | null> | undefined {
  const nodes = childrenOf(paragraph)
  if (
    !nodes.some(
      (n) => nameOf(n) === 'w:fldSimple' || (nameOf(n) === 'w:r' && findChild(n, 'w:fldChar')),
    )
  )
    return
  return readFields(nodes.filter((child) => nameOf(child)))
}

/** Read a field carried by the editor clipboard through the same numbering-field
 * grammar as a document. The entire fragment must be one field and its bookmarks. */
export function readEquationNumberField(xml: string): Run | undefined {
  let nodes: XNode[]
  try {
    nodes = (xmlParser.parse(xml) as XNode[]).filter((node) => nameOf(node))
  } catch {
    return
  }
  const fields = readFields(nodes)
  if (fields?.size === nodes.length && nodes.slice(1).every((node) => fields.get(node) === null))
    return fields.get(nodes[0]) ?? undefined
  return
}

function readFields(nodes: XNode[]): ReadonlyMap<XNode, Run | null> | undefined {
  const fields = new Map<XNode, Run | null>()
  const stack: NumberField[] = []
  const bookmarks: XNode[] = []
  let start = 0

  function displayedNumber({ code, result }: NumberField, nested: boolean): string | undefined {
    const seq = parseSeqInstruction(code)
    if (seq) {
      // An OLE object or a nested counter does not make an outer field a
      // MathType field. Native captions stay on the ordinary field path.
      if (!nested && !MATH_TYPE_SEQUENCE.test(seq.id)) return undefined
      return seq.hidden ? '' : (result ?? '')
    }
    const macro = MATH_TYPE_MACRO.exec(code)
    if (!macro) return undefined
    if (result !== undefined) return result
    if (macro[1].toLowerCase() !== 'mtplaceref') return ''
    // MTPlaceRef commonly has a prompt containing nested SEQ fields and no cached result.
    return code
      .slice(macro[0].length)
      .replace(/\\\*\s+MERGEFORMAT\b/gi, '')
      .trim()
  }

  function append(field: NumberField, value: string): void {
    if (field.result === undefined) field.code += value
    else field.result += value
  }

  function finish(end: number, text: string): boolean {
    const parent = stack.at(-1)
    if (parent) {
      append(parent, text)
      return true
    }
    let first = start
    let last = end
    while (first > 0 && last + 1 < nodes.length) {
      const open = nodes[first - 1]
      const close = nodes[last + 1]
      const id = attrsOf(open)['w:id']
      if (
        nameOf(open) !== 'w:bookmarkStart' ||
        nameOf(close) !== 'w:bookmarkEnd' ||
        !id ||
        attrsOf(close)['w:id'] !== id
      )
        break
      first--
      last++
    }
    const span = nodes.slice(first, last + 1)
    if (!completeBookmarks(span)) return false
    for (const child of span) fields.set(child, null)
    fields.set(span[0], { text, mathTypeFieldXml: span.map(serializeXNode).join('') })
    return true
  }

  for (const [i, node] of nodes.entries()) {
    const name = nameOf(node)
    const current = stack.at(-1)
    if (name === 'w:fldSimple') {
      const content = childrenOf(node).filter((child) => nameOf(child))
      if (!completeBookmarks(content)) return
      const runs = content.filter((child) => !isBookmark(child))
      if (!runs.every((run) => nameOf(run) === 'w:r' && runContent(run).every(isText))) return
      const text = displayedNumber(
        {
          code: attrsOf(node)['w:instr'] ?? '',
          result: runs.length ? runs.flatMap(runContent).map(textOf).join('') : undefined,
        },
        !!current,
      )
      if (text === undefined) return
      if (!current) start = i
      if (!finish(i, text)) return
      continue
    }
    if (name !== 'w:r') {
      if (isBookmark(node)) bookmarks.push(node)
      else if (current || !['w:pPr', 'm:oMath', 'm:oMathPara'].includes(name!)) return
      continue
    }
    const contents = runContent(node)
    const marker = contents.find((child) => nameOf(child) === 'w:fldChar')
    if (!marker) {
      if (current) {
        if (!contents.every(isText)) return
        append(current, contents.map(textOf).join(''))
      } else if (
        !(contents.length === 1 && isMathTypeObject(node)) &&
        contents.some((child) => !['w:t', 'w:tab', 'w:br', 'w:cr'].includes(nameOf(child)!))
      )
        return
      continue
    }
    if (contents.length !== 1) return
    switch (attrsOf(marker)['w:fldCharType']) {
      case 'begin':
        if (!current) start = i
        stack.push({ code: '' })
        break
      case 'separate':
        if (!current || current.result !== undefined) return
        current.result = ''
        break
      case 'end': {
        if (!current) return
        const text = displayedNumber(current, stack.length > 1)
        if (text === undefined) return
        stack.pop()
        if (!finish(i, text)) return
        break
      }
      default:
        return
    }
  }
  if (!stack.length && fields.size && bookmarks.every((node) => fields.has(node))) return fields
}
