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
export function htmlText(value: string): string {
  if (!value.includes('<')) return decodeEntities(value).trim()
  return decodeEntities(
    value
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<\/(?:div|p|li|h[1-6]|tr)\s*>/gi, '\n')
      .replace(/<[^>]*>/g, ''),
  )
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{2,}/g, '\n')
    .trim()
}

const TOKEN =
  /<!--[\s\S]*?-->|<!\[CDATA\[([\s\S]*?)\]\]>|<\?[\s\S]*?\?>|<![^>]*>|<\/([^\s>]+)\s*>|<([^\s/>]+)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g
const ATTR = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g

/** The root element of a well-formed document; no namespaces, DTD or entity declarations. */
export function parseXml(source: string): XmlNode | undefined {
  const top: XmlNode = { name: '', attrs: {}, children: [], text: '' }
  const open = [top]
  for (const token of source.matchAll(TOKEN)) {
    const [, cdata, closing, opening, attrs, empty, text] = token
    const node = open[open.length - 1]
    if (cdata !== undefined) node.text += cdata
    else if (text !== undefined) node.text += decodeEntities(text)
    else if (closing !== undefined) {
      if (open.length < 2 || node.name !== closing) return
      open.pop()
    } else if (opening !== undefined) {
      const child: XmlNode = { name: opening, attrs: {}, children: [], text: '' }
      for (const [, key, double, single] of attrs.matchAll(ATTR))
        child.attrs[key] = decodeEntities(double ?? single)
      node.children.push(child)
      if (!empty) {
        if (open.length > 200) return
        open.push(child)
      }
    }
  }
  return open.length === 1 ? top.children[0] : undefined
}
