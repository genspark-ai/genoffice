/**
 * A web archive (MHTML) as one HTML page: the first HTML part, decoded, with
 * the pictures and stylesheets it references from the other parts inlined.
 * Word's "Single File Web Page" and wiki exports are written this way, often
 * under a .doc name, and a browser loads an archive with scripts off, which
 * the HTML converter cannot work in.
 */
import { decodeHtmlBytes } from './sniff'

interface Leaf {
  type: string
  charset: string | null
  location: string | null
  id: string | null
  encoding: string
  body: string
}

const MAX_DEPTH = 8

function parameter(value: string, name: string): string | null {
  const found = new RegExp(`(?:^|;)\\s*${name}\\s*=\\s*(?:"([^"]*)"|([^;\\s]+))`, 'i').exec(value)
  return found ? (found[1] ?? found[2]) : null
}

/** raw is the entity as a binary string: one char per byte */
function leavesOf(raw: string, depth: number): Leaf[] {
  const blank = /^\r?\n|\r?\n\r?\n/.exec(raw)
  const headerText = blank ? raw.slice(0, blank.index) : raw
  const body = blank ? raw.slice(blank.index + blank[0].length) : ''
  const headers = new Map<string, string>()
  for (const line of headerText.replace(/\r?\n[ \t]+/g, ' ').split(/\r?\n/)) {
    const colon = line.indexOf(':')
    if (colon > 0)
      headers.set(line.slice(0, colon).trim().toLowerCase(), line.slice(colon + 1).trim())
  }
  const contentType = headers.get('content-type') ?? ''
  const boundary = parameter(contentType, 'boundary')
  if (/^multipart\//i.test(contentType) && boundary) {
    if (depth >= MAX_DEPTH) return []
    const pieces = `\n${body}`.split(`\n--${boundary}`).slice(1)
    const leaves: Leaf[] = []
    for (const piece of pieces) {
      if (piece.startsWith('--')) break
      const part = piece.replace(/^[ \t]*\r?\n/, '').replace(/\r$/, '')
      leaves.push(...leavesOf(part, depth + 1))
    }
    return leaves
  }
  return [
    {
      type: contentType.split(';')[0].trim().toLowerCase(),
      charset: parameter(contentType, 'charset'),
      location: headers.get('content-location') ?? null,
      id: headers.get('content-id')?.replace(/^<|>$/g, '') ?? null,
      encoding: (headers.get('content-transfer-encoding') ?? '').toLowerCase(),
      body,
    },
  ]
}

function decodedBody(leaf: Leaf): string {
  if (leaf.encoding === 'base64') {
    try {
      return atob(leaf.body.replace(/[^A-Za-z0-9+/]/g, ''))
    } catch {
      return ''
    }
  }
  if (leaf.encoding === 'quoted-printable') {
    return leaf.body
      .replace(/=[ \t]*\r?\n/g, '')
      .replace(/=([0-9A-Fa-f]{2})/g, (_match, hex: string) =>
        String.fromCharCode(parseInt(hex, 16)),
      )
  }
  return leaf.body
}

function dataUrl(leaf: Leaf): string {
  const base64 =
    leaf.encoding === 'base64' ? leaf.body.replace(/[^A-Za-z0-9+/=]/g, '') : btoa(decodedBody(leaf))
  return `data:${leaf.type};base64,${base64}`
}

function referenceKey(reference: string): string {
  let text = reference.trim()
  try {
    text = decodeURI(text)
  } catch {
    // a stray % is part of the name
  }
  return text.replace(/\\/g, '/').toLowerCase()
}

function resolved(reference: string, base: string | null): string | null {
  try {
    return new URL(reference, base ?? undefined).href
  } catch {
    return null
  }
}

const ATTRIBUTE_REFERENCE = /(\s(src|href|background)\s*=\s*)(?:"([^"]*)"|'([^']*)'|([^\s>]+))/gi
const CSS_REFERENCE = /url\(\s*(?:"([^"]*)"|'([^']*)'|([^)\s]+))\s*\)/gi

export function unpackMhtml(bytes: Uint8Array): string | null {
  let raw = ''
  for (let at = 0; at < bytes.length; at += 0x8000) {
    raw += String.fromCharCode(...bytes.subarray(at, at + 0x8000))
  }
  const leaves = leavesOf(raw.replace(/^\s+/, ''), 0)
  const main = leaves.find((leaf) => leaf.type === 'text/html')
  if (!main) return null
  const body = decodedBody(main)
  const page = new Uint8Array(body.length)
  for (let at = 0; at < body.length; at++) page[at] = body.charCodeAt(at)
  const html = decodeHtmlBytes(page, main.charset)

  const resources = new Map<string, Leaf>()
  for (const leaf of leaves) {
    if (leaf === main || !(leaf.type.startsWith('image/') || leaf.type === 'text/css')) continue
    if (leaf.id) resources.set(referenceKey(`cid:${leaf.id}`), leaf)
    if (!leaf.location) continue
    resources.set(referenceKey(leaf.location), leaf)
    const absolute = resolved(leaf.location, main.location)
    if (absolute) resources.set(referenceKey(absolute), leaf)
  }
  if (resources.size === 0) return html
  const urls = new Map<Leaf, string>()
  const inlined = (reference: string | undefined, stylesheet: boolean): string | null => {
    if (!reference) return null
    const plain = reference.replace(/&amp;/g, '&')
    const absolute = resolved(plain, main.location)
    const leaf =
      resources.get(referenceKey(plain)) ??
      (absolute ? resources.get(referenceKey(absolute)) : undefined)
    if (!leaf || (leaf.type === 'text/css') !== stylesheet) return null
    if (!urls.has(leaf)) urls.set(leaf, dataUrl(leaf))
    return urls.get(leaf)!
  }
  return html
    .replace(ATTRIBUTE_REFERENCE, (match, lead: string, name: string, a, b, c) => {
      const url = inlined(a ?? b ?? c, name.toLowerCase() === 'href')
      return url ? `${lead}"${url}"` : match
    })
    .replace(CSS_REFERENCE, (match, a, b, c) => {
      const url = inlined(a ?? b ?? c, false)
      // unquoted: the reference may sit inside a quoted style attribute
      return url ? `url(${url})` : match
    })
}
