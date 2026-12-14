export const PREVIEW_SCHEME = 'html-preview'
export const ASSET_SCHEME = 'html-asset'

/** Encode an absolute directory as an html-asset base URL with a trailing slash.
 * The scheme is registered as standard, so it needs a host; `local` is a fixed placeholder. */
export function assetBaseHref(documentDir: string): string {
  const normalized = documentDir.replace(/\\/g, '/').replace(/\/+$/, '')
  const path = normalized.startsWith('/') ? normalized : `/${normalized}`
  const encoded = path
    .split('/')
    .map((segment) => encodeURIComponent(segment).replace(/%3A/gi, ':'))
    .join('/')
  return `${ASSET_SCHEME}://local${encoded}/`
}

/**
 * The preview copy of the document: the buffer text with a <base> pointing at
 * the document's directory (so relative assets resolve through html-asset://)
 * unless the author already declared one. The saved file never contains it.
 */
interface TagRange {
  start: number
  end: number
}

function tagEnd(text: string, start: number): number {
  let quote = ''
  for (let index = start + 1; index < text.length; index += 1) {
    const character = text[index]
    if (quote) {
      if (character === quote) quote = ''
      continue
    }
    if (character === '"' || character === "'") {
      quote = character
      continue
    }
    if (character === '>') return index + 1
  }
  return -1
}

const RAW_TEXT_TAGS = new Set(['script', 'style', 'textarea', 'title'])
const TAG_OPEN_RE = /<([A-Za-z][A-Za-z0-9:-]*)/y
const TAG_OR_CLOSE_RE = /<(\/?)([A-Za-z][A-Za-z0-9:-]*)/y
const BASE_HINT_RE = /<base[\s/>]/i
const RAW_CLOSE_RES: Record<string, RegExp> = {
  script: /<\/script\s*>/gi,
  style: /<\/style\s*>/gi,
  textarea: /<\/textarea\s*>/gi,
  title: /<\/title\s*>/gi,
}

function skipRawText(text: string, index: number, tagName: string): number {
  const re = RAW_CLOSE_RES[tagName]!
  re.lastIndex = index
  const closing = re.exec(text)
  return closing ? closing.index + closing[0].length : text.length
}

function skipTemplate(text: string, index: number): number {
  let depth = 1
  while (index < text.length) {
    const start = text.indexOf('<', index)
    if (start < 0) return text.length
    if (text.startsWith('<!--', start)) {
      const end = text.indexOf('-->', start + 4)
      index = end < 0 ? text.length : end + 3
      continue
    }
    if (text.startsWith('<!', start) || text.startsWith('<?', start)) {
      const end = tagEnd(text, start)
      index = end < 0 ? text.length : end
      continue
    }
    TAG_OR_CLOSE_RE.lastIndex = start
    const match = TAG_OR_CLOSE_RE.exec(text)
    if (!match) {
      index = start + 1
      continue
    }
    const end = tagEnd(text, start)
    if (end < 0) return text.length
    const closing = match[1] === '/'
    const tagName = match[2].toLowerCase()
    if (tagName === 'template') {
      if (closing) {
        depth -= 1
        if (depth === 0) return end
      } else {
        depth += 1
      }
    }
    index = end
    if (!closing && RAW_TEXT_TAGS.has(tagName)) index = skipRawText(text, index, tagName)
  }
  return text.length
}

function scanAnchors(
  text: string,
  checkBase: boolean,
): { base: TagRange | null; head: TagRange | null; html: TagRange | null } {
  let index = 0
  let head: TagRange | null = null
  let html: TagRange | null = null
  while (index < text.length) {
    const start = text.indexOf('<', index)
    if (start < 0) break
    if (text.startsWith('<!--', start)) {
      const end = text.indexOf('-->', start + 4)
      index = end < 0 ? text.length : end + 3
      continue
    }
    if (text.startsWith('<!', start) || text.startsWith('<?', start)) {
      const end = tagEnd(text, start)
      index = end < 0 ? text.length : end
      continue
    }
    TAG_OPEN_RE.lastIndex = start
    const match = TAG_OPEN_RE.exec(text)
    if (!match) {
      index = start + 1
      continue
    }
    const end = tagEnd(text, start)
    if (end < 0) break
    const tagName = match[1].toLowerCase()
    if (checkBase && tagName === 'base') return { base: { start, end }, head, html }
    if (tagName === 'head' && !head) {
      head = { start, end }
      if (!checkBase) return { base: null, head, html }
    } else if (tagName === 'html' && !html) {
      html = { start, end }
    }
    if (tagName === 'template') {
      index = skipTemplate(text, end)
      continue
    }
    index = end
    if (RAW_TEXT_TAGS.has(tagName)) index = skipRawText(text, index, tagName)
  }
  return { base: null, head, html }
}

export function buildPreviewDocument(text: string, baseHref: string | null): string {
  if (!baseHref) return text
  const checkBase = BASE_HINT_RE.test(text)
  const { base, head, html } = scanAnchors(text, checkBase)
  if (base) return text
  const tag = `<base href="${baseHref.replace(/"/g, '%22')}">`
  if (head) {
    const at = head.end
    return text.slice(0, at) + tag + text.slice(at)
  }
  if (html) {
    const at = html.end
    return text.slice(0, at) + tag + text.slice(at)
  }
  return tag + text
}

export function previewUrlFor(webContentsId: number): string {
  return `${PREVIEW_SCHEME}://view-${webContentsId}/`
}
