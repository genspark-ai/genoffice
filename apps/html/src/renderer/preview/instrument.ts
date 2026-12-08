import type { ParseMap } from '../document/parse-map'

export const SID_ATTR = 'data-gx-sid'

interface StartAttribute {
  name: string
  start: number
  end: number
}

function startAttributes(tag: string): {
  prefixEnd: number
  closeStart: number
  attributes: StartAttribute[]
} {
  const prefix = /^<[A-Za-z][^\s/>]*/.exec(tag)
  const close = /\s*\/?>$/.exec(tag)
  const prefixEnd = prefix?.[0].length ?? 1
  const closeStart = close?.index ?? tag.length
  const attributes: StartAttribute[] = []
  let index = prefixEnd
  const whitespace = (at: number) => at < closeStart && /\s/.test(tag[at]!)
  while (index < closeStart) {
    while (whitespace(index)) index += 1
    if (index >= closeStart) break
    const start = index
    while (index < closeStart && !whitespace(index) && tag[index] !== '=' && tag[index] !== '>') {
      index += 1
    }
    if (index === start) {
      index += 1
      continue
    }
    const name = tag.slice(start, index)
    while (whitespace(index)) index += 1
    if (tag[index] === '=') {
      index += 1
      while (whitespace(index)) index += 1
      const quote = tag[index] === '"' || tag[index] === "'" ? tag[index] : ''
      if (quote) {
        const end = tag.indexOf(quote, index + 1)
        index = end >= 0 && end < closeStart ? end + 1 : closeStart
      } else {
        while (index < closeStart && !whitespace(index)) index += 1
      }
    }
    attributes.push({ name, start, end: index })
  }
  return { prefixEnd, closeStart, attributes }
}

function replaceAuthoredSid(tag: string, sid: number): string {
  const { prefixEnd, closeStart, attributes } = startAttributes(tag)
  const authored = attributes.filter((attribute) => attribute.name.toLowerCase() === SID_ATTR)
  let withoutAuthored = tag
  if (authored.length > 0) {
    const kept = attributes
      .filter((attribute) => !authored.includes(attribute))
      .map((attribute) => ` ${tag.slice(attribute.start, attribute.end)}`)
    withoutAuthored = tag.slice(0, prefixEnd) + kept.join('') + tag.slice(closeStart)
  }
  const close = /\s*\/?>$/.exec(withoutAuthored)
  const at = close?.index ?? withoutAuthored.length
  return `${withoutAuthored.slice(0, at)} ${SID_ATTR}="${sid}"${withoutAuthored.slice(at)}`
}

function containsAsciiIgnoreCase(text: string, start: number, end: number, needleLower: string): boolean {
  const nLen = needleLower.length
  const limit = end - nLen
  const firstLower = needleLower.charCodeAt(0)
  const firstUpper = firstLower >= 97 && firstLower <= 122 ? firstLower - 32 : firstLower
  for (let i = start; i <= limit; i++) {
    const ch = text.charCodeAt(i)
    if (ch !== firstLower && ch !== firstUpper) continue
    let j = 1
    while (j < nLen) {
      let c = text.charCodeAt(i + j)
      if (c >= 65 && c <= 90) c += 32
      if (c !== needleLower.charCodeAt(j)) break
      j++
    }
    if (j === nLen) return true
  }
  return false
}

function isAsciiSpace(code: number): boolean {
  return code === 32 || code === 9 || code === 10 || code === 13 || code === 12
}

/** Insertion offset right before optional `\s*\/?>$` at the end of a start tag. */
function sidInsertOffset(text: string, start: number, end: number): number {
  let at = end
  if (at > start && text.charCodeAt(at - 1) === 62 /* > */) {
    at -= 1
    if (at > start && text.charCodeAt(at - 1) === 47 /* / */) at -= 1
    while (at > start && isAsciiSpace(text.charCodeAt(at - 1))) at -= 1
    return at
  }
  return end
}

/**
 * The preview copy of the document: the element map is already in ascending
 * startTag order, so we assemble chunks in one linear O(N + E) forward pass
 * rather than splicing from the end in O(E × N). Tags without an authored
 * `data-gx-sid` avoid slicing multi-MB attributes (e.g. inline base64 images).
 */
export function instrumentForPreview(text: string, map: ParseMap, inspectorSource: string): string {
  const els = map.elements
  let sortedEls = els
  for (let i = 1; i < els.length; i++) {
    if (els[i]!.startTag[0] < els[i - 1]!.startTag[0]) {
      sortedEls = [...els].sort((a, b) => a.startTag[0] - b.startTag[0])
      break
    }
  }

  const script = `<script data-gx-inspector>${inspectorSource.replace('__GX_VERSION__', String(map.version))}</script>`
  const bodyCloseMatch = /<\/body\s*>/i.exec(text)
  const bodyCloseAt = bodyCloseMatch ? bodyCloseMatch.index : -1

  const chunks: string[] = []
  let cursor = 0
  let scriptInserted = false

  for (let i = 0; i < sortedEls.length; i++) {
    const entry = sortedEls[i]!
    const start = entry.startTag[0]
    const end = entry.startTag[1]
    if (start < cursor) continue

    if (!scriptInserted && bodyCloseAt >= 0 && bodyCloseAt <= start) {
      chunks.push(text.slice(cursor, bodyCloseAt), script)
      cursor = bodyCloseAt
      scriptInserted = true
    }

    if (containsAsciiIgnoreCase(text, start, end, SID_ATTR)) {
      chunks.push(
        text.slice(cursor, start),
        replaceAuthoredSid(text.slice(start, end), entry.sid),
      )
      cursor = end
    } else {
      const at = sidInsertOffset(text, start, end)
      chunks.push(text.slice(cursor, at), ` ${SID_ATTR}="${entry.sid}"`)
      cursor = at
    }
  }

  if (!scriptInserted) {
    if (bodyCloseAt >= cursor) {
      chunks.push(text.slice(cursor, bodyCloseAt), script, text.slice(bodyCloseAt))
    } else {
      chunks.push(text.slice(cursor), script)
    }
  } else {
    chunks.push(text.slice(cursor))
  }

  return chunks.join('')
}
