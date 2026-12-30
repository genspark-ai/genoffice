export interface XmlNode {
  name: string
  attrs: Record<string, string>
  children: XmlNode[]
  text: string
}

const NAMED: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: ' ',
}

export function decodeEntities(value: string): string {
  if (!value.includes('&')) return value
  return value.replace(/&(#x[0-9a-f]{1,6}|#[0-9]{1,7}|[a-z]+);/gi, (whole, ref: string) => {
    if (ref[0] !== '#') return NAMED[ref.toLowerCase()] ?? whole
    const code = /^#x/i.test(ref) ? parseInt(ref.slice(2), 16) : parseInt(ref.slice(1), 10)
    return code > 0 && code <= 0x10ffff && !(code >= 0xd800 && code <= 0xdfff)
      ? String.fromCodePoint(code)
      : whole
  })
}

/** The words of an HTML label, a line for every block and break. */
/**
 * The text up to its last `>` and what follows it. No tag closes in what follows, and a
 * pattern for tags would read to the end from each `<` there to find that out.
 */
export function closedPart(value: string): [string, string] {
  const end = value.lastIndexOf('>') + 1
  return [value.slice(0, end), value.slice(end)]
}

const blankEnd = (line: string) => {
  let end = line.length
  while (end > 0 && (line[end - 1] === ' ' || line[end - 1] === '\t')) end--
  return line.slice(0, end)
}

export function htmlText(value: string): string {
  if (!value.includes('<')) return decodeEntities(value).trim()
  const [closed, rest] = closedPart(
    value.replace(/<br\s*\/?>/gi, '\n').replace(/<\/(?:div|p|li|h[1-6]|tr)\s*>/gi, '\n'),
  )
  return decodeEntities(closed.replace(/<[^>]*>/g, '') + rest)
    .split('\n')
    .map((line, at, lines) => (at < lines.length - 1 ? blankEnd(line) : line))
    .join('\n')
    .replace(/\n{2,}/g, '\n')
    .trim()
}

const TAG = /<\/([^\s>]+)\s*>|<([^\s/>]+)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/y
const ATTR = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g
const CDATA = '<![CDATA['
const MARKUP = [
  ['<!--', '-->'],
  [CDATA, ']]>'],
  ['<?', '?>'],
  ['<!', '>'],
] as const

/**
 * The root element of a well-formed document; no namespaces, DTD or entity declarations.
 * Read in one pass that gives up at the first `<` that opens nothing: looking on from each
 * of them for an end that never comes takes minutes on a small file.
 */
export function parseXml(source: string): XmlNode | undefined {
  const top: XmlNode = { name: '', attrs: {}, children: [], text: '' }
  const open = [top]
  let at = 0
  while (at < source.length) {
    const node = open[open.length - 1]
    if (source[at] !== '<') {
      const next = source.indexOf('<', at)
      const end = next < 0 ? source.length : next
      node.text += decodeEntities(source.slice(at, end))
      at = end
      continue
    }
    const markup = MARKUP.find(([start]) => source.startsWith(start, at))
    if (markup) {
      const [start, close] = markup
      const end = source.indexOf(close, at + start.length)
      if (end < 0) return
      if (start === CDATA) node.text += source.slice(at + start.length, end)
      at = end + close.length
      continue
    }
    TAG.lastIndex = at
    const tag = TAG.exec(source)
    if (!tag) return
    at = TAG.lastIndex
    const [, closing, opening, attrs, empty] = tag
    if (closing !== undefined) {
      if (open.length < 2 || node.name !== closing) return
      open.pop()
      continue
    }
    const child: XmlNode = { name: opening, attrs: {}, children: [], text: '' }
    for (const [, key, double, single] of attrs.matchAll(ATTR))
      child.attrs[key] = decodeEntities(double ?? single)
    node.children.push(child)
    if (!empty) {
      if (open.length > 200) return
      open.push(child)
    }
  }
  return open.length === 1 ? top.children[0] : undefined
}
