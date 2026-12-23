/**
 * What a .doc that is no Word 97-2003 binary holds. Word goes by a file's
 * content, so .doc is also the name office automation systems, wikis and web
 * apps give the pages they export: HTML, or HTML with its pictures in a web
 * archive (Confluence). RTF and Word's own XML travel under it too.
 */
import { decodeHtmlBytes, decodeMhtToHtml } from '@genoffice/docx-engine'

export type ForeignDocContent =
  /** a page as text, the pictures of a web archive inlined */
  | { kind: 'html'; html: string }
  /** a Word format there is no reader for */
  | { kind: 'rtf' | 'word_xml' }

/** the opening bytes the format shows in */
const HEAD_BYTES = 4096

const HTML_ELEMENT = /<!doctype\s+html|<html[\s>]/i
/** a page without <html>: the opening tags the WHATWG MIME sniffing standard goes by, and <meta> */
const HTML_FRAGMENT =
  /^<(?:!--|(?:head|body|title|meta|style|script|table|div|p|font|h1|a|b|br|iframe)[\s/>])/i
/** WordprocessingML 2003, or the single-file form of Open XML ("Word XML Document") */
const WORD_XML = /<\?mso-application\s+progid="Word\.Document"|<(?:w:wordDocument|pkg:package)[\s>]/

/** Null when the bytes are none of these; OLE2 and zip files are the caller's to tell apart. */
export function foreignDocContent(bytes: Uint8Array): ForeignDocContent | null {
  const head = decodeHtmlBytes(bytes.subarray(0, HEAD_BYTES)).trimStart()
  if (head.startsWith('{\\rtf')) return { kind: 'rtf' }
  if (isWebArchive(head)) {
    const html = decodeMhtToHtml(bytes)
    return html === null ? null : page(html)
  }
  if (!head.startsWith('<')) return null
  if (HTML_ELEMENT.test(head) || HTML_FRAGMENT.test(head)) return page(decodeHtmlBytes(bytes))
  return WORD_XML.test(head) ? { kind: 'word_xml' } : null
}

/** A MIME header block; Date, Message-ID or Subject may come before the lines that tell. */
function isWebArchive(head: string): boolean {
  const headers = head.split(/\r?\n\r?\n/, 1)[0]!
  return /^[\w-]+:/.test(headers) && /^(?:MIME-Version|Content-Type):/im.test(headers)
}

function page(html: string): ForeignDocContent {
  return { kind: 'html', html: declaringUtf8(withoutXmlIslands(html)) }
}

/**
 * Word reads an <xml> island (`<xml><w:WordDocument><w:View>Print</w:View>…`)
 * as settings, a browser as text: the converted document would begin with
 * "Print". Exports often leave out the conditional comment that hides it.
 */
function withoutXmlIslands(html: string): string {
  let out = ''
  let kept = 0
  let open = -1
  for (const tag of html.matchAll(/<xml(?:\s[^<>]*)?>|<\/xml>/gi)) {
    if (tag[0][1] !== '/') {
      open = tag.index
    } else if (open !== -1) {
      out += html.slice(kept, open)
      kept = tag.index + tag[0].length
      open = -1
    }
  }
  return out + html.slice(kept)
}

/** The page is text by now and gets written out as UTF-8: one that still names GB2312 would be read back wrong. */
function declaringUtf8(html: string): string {
  return html.replace(
    /(<(?:meta|\?xml)\s[^<>]*?(?:charset|encoding)\s*=\s*["']?\s*)[\w-]+/gi,
    '$1utf-8',
  )
}
