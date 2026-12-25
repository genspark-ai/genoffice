/**
 * What a file named .doc/.dot really holds. Export systems write HTML, MHTML,
 * RTF or Word 2003 XML under the .doc name and Word opens each by its content,
 * so the import route asks here before it picks a reader.
 */
export type DocContentKind = 'cfb' | 'zip' | 'html' | 'mhtml' | 'rtf' | 'wordml' | 'unknown'

const CFB_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
const HEAD_BYTES = 4096

function headText(bytes: Uint8Array): string {
  const head = bytes.subarray(0, HEAD_BYTES)
  if (head[0] === 0xff && head[1] === 0xfe) return new TextDecoder('utf-16le').decode(head)
  if (head[0] === 0xfe && head[1] === 0xff) return new TextDecoder('utf-16be').decode(head)
  // latin1 keeps every ASCII marker in place whatever the real 8-bit encoding is
  return new TextDecoder('latin1').decode(head).replace(/^\u00ef\u00bb\u00bf/, '')
}

export function sniffDocContent(bytes: Uint8Array): DocContentKind {
  if (CFB_SIGNATURE.every((byte, index) => bytes[index] === byte)) return 'cfb'
  if (bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 3 && bytes[3] === 4) return 'zip'
  const head = headText(bytes)
    .replace(/^\ufeff/, '')
    .trimStart()
  if (head.startsWith('{\\rtf')) return 'rtf'
  if (/^[a-z][a-z0-9-]*[ \t]*:/i.test(head)) {
    return /^mime-version\s*:/im.test(head) &&
      /^content-type\s*:\s*(multipart\/|text\/html)/im.test(head)
      ? 'mhtml'
      : 'unknown'
  }
  if (!head.startsWith('<')) return 'unknown'
  if (
    /<\?mso-application\s+progid="Word\.Document"|<w:wordDocument[\s>]|<pkg:package[\s>]/.test(head)
  )
    return 'wordml'
  if (/<!doctype\s+html|<html[\s>]/i.test(head)) return 'html'
  // a fragment with no <html> wrapper, as some exporters write
  const first = head.replace(/^(?:<!--[\s\S]*?-->\s*)+/, '').match(/^<([a-z][a-z0-9]*)[\s>/]/i)
  return first && HTML_ELEMENTS.has(first[1].toLowerCase()) ? 'html' : 'unknown'
}

const HTML_ELEMENTS = new Set(
  (
    'a abbr address article aside b blockquote body br caption center code col colgroup dd div dl dt em ' +
    'figure font footer form h1 h2 h3 h4 h5 h6 head header hr i img li link main meta nav ol p pre ' +
    's script section small span strike strong style sub sup table tbody td tfoot th thead title tr u ul'
  ).split(' '),
)

/**
 * The text of an HTML page as its byte-order mark or charset declaration
 * says, with every declaration rewritten for a reader that takes UTF-8 only.
 */
export function decodeHtmlBytes(bytes: Uint8Array, transportCharset?: string | null): string {
  const utf16 =
    bytes[0] === 0xff && bytes[1] === 0xfe
      ? 'utf-16le'
      : bytes[0] === 0xfe && bytes[1] === 0xff
        ? 'utf-16be'
        : null
  const utf8Bom = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf
  // as a browser ranks them: the byte-order mark, what the carrier says, the page's own declaration
  const label =
    utf16 ?? (utf8Bom ? 'utf-8' : transportCharset || declaredCharset(headText(bytes)) || 'utf-8')
  const text = decodeAs(bytes, label) ?? decodeAs(bytes, 'utf-8') ?? ''
  return text.replace(META_TAG, (tag) => {
    const at = charsetLabelIn(tag)
    return at ? tag.slice(0, at.start) + 'utf-8' + tag.slice(at.end) : tag
  })
}

const META_TAG = /<!--[\s\S]*?-->|<meta\b[^>]*>/gi
const ATTRIBUTE = /([^\s"'=<>/]+)(\s*=\s*)("[^"]*"|'[^']*'|[^\s"'>]+)?/g

/** Where a meta tag names the page's encoding: its charset attribute, or the content of a Content-Type pragma. */
function charsetLabelIn(tag: string): { start: number; end: number } | null {
  if (!/^<meta\b/i.test(tag)) return null
  let pragma = false
  let content: { start: number; value: string } | null = null
  for (const found of tag.slice(5).matchAll(ATTRIBUTE)) {
    const name = found[1].toLowerCase()
    const raw = found[3] ?? ''
    const quoted = raw.startsWith('"') || raw.startsWith("'")
    const value = quoted ? raw.slice(1, -1) : raw
    const start = 5 + found.index + found[1].length + found[2].length + (quoted ? 1 : 0)
    if (name === 'charset' && value) return { start, end: start + value.length }
    if (name === 'http-equiv') pragma = value.toLowerCase() === 'content-type'
    if (name === 'content') content = { start, value }
  }
  const inContent = pragma && content ? /charset\s*=\s*["']?([\w-]+)/i.exec(content.value) : null
  if (!inContent || !content) return null
  const start = content.start + inContent.index + inContent[0].length - inContent[1].length
  return { start, end: start + inContent[1].length }
}

function declaredCharset(head: string): string | null {
  for (const [tag] of head.matchAll(META_TAG)) {
    const at = charsetLabelIn(tag)
    if (at) return tag.slice(at.start, at.end)
  }
  return null
}

function decodeAs(bytes: Uint8Array, label: string): string | null {
  try {
    return new TextDecoder(label).decode(bytes)
  } catch {
    return null
  }
}
