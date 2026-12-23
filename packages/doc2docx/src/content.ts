/**
 * What a .doc that is no Word 97-2003 binary holds. Word goes by a file's
 * content, so .doc is also the name office automation systems, wikis and web
 * apps give the pages they export: HTML, or HTML with its pictures in a web
 * archive (Confluence). RTF and Word's own XML travel under it too.
 */
import { decodeHtmlBytes, decodeMhtToHtml } from '@genoffice/docx-engine'
import { LegacyDocError } from './errors'

export type ForeignDocContent =
  /** a page as text, the pictures of a web archive inlined and its scripts turned off */
  | { kind: 'html'; html: string }
  /** a Word format there is no reader for */
  | { kind: 'rtf' | 'word_xml' }

/** the opening bytes the format shows in */
const HEAD_BYTES = 4096

/** no host converts a larger page, and an archive is decoded in full before one could say so */
const MAX_PAGE_BYTES = 64 * 1024 * 1024

const HTML_ELEMENT = /<!doctype\s+html|<html[\s>]/i
/** a page without <html>: the tags an export may begin with instead */
const HTML_FRAGMENT =
  /^<(?:!--|(?:head|body|title|meta|link|base|style|script|table|div|p|span|font|center|h[1-6]|a|b|i|u|br|hr|img|ul|ol|pre|form|iframe)[\s/>])/i
/** WordprocessingML 2003, or the single-file form of Open XML ("Word XML Document") */
const WORD_XML = /<\?mso-application\s+progid="Word\.Document"|<(?:w:wordDocument|pkg:package)[\s>]/

/**
 * Null when the bytes are none of these; OLE2 and zip files are the caller's to
 * tell apart. `legacyCharset` is what a page is read in that names no charset
 * and is not UTF-8.
 */
export function foreignDocContent(
  bytes: Uint8Array,
  legacyCharset?: string,
): ForeignDocContent | null {
  const head = decodeHtmlBytes(bytes.subarray(0, HEAD_BYTES)).trimStart()
  if (head.startsWith('{\\rtf')) return { kind: 'rtf' }
  if (isWebArchive(head)) {
    const html = readWebArchive(bytes, legacyCharset)
    return html === null ? null : page(html)
  }
  if (!head.startsWith('<')) return null
  if (HTML_ELEMENT.test(head) || HTML_FRAGMENT.test(head)) {
    checkSize(bytes)
    return page(decodeHtmlBytes(bytes, legacyCharset))
  }
  return WORD_XML.test(head) ? { kind: 'word_xml' } : null
}

function checkSize(bytes: Uint8Array): void {
  if (bytes.length > MAX_PAGE_BYTES) {
    throw new LegacyDocError('limits_exceeded', 'the page in the file is larger than 64 MB')
  }
}

/** A MIME header block; Date, Message-ID or Subject may come before the lines that tell. */
function isWebArchive(head: string): boolean {
  const headers = head.split(/\r?\n\r?\n/, 1)[0]!
  return /^[\w-]+:/.test(headers) && /^(?:MIME-Version|Content-Type):/im.test(headers)
}

function readWebArchive(bytes: Uint8Array, legacyCharset?: string): string | null {
  checkSize(bytes)
  // the decoder takes the first line for a header: no BOM or blank line may come before it
  let start = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0
  while (bytes[start]! <= 0x20) start++
  try {
    return decodeMhtToHtml(bytes.subarray(start), legacyCharset)
  } catch {
    throw new LegacyDocError('corrupt', 'the web page in the archive cannot be decoded')
  }
}

function page(html: string): ForeignDocContent {
  return { kind: 'html', html: withoutScripts(declaringUtf8(withoutXmlIslands(html))) }
}

/**
 * A .doc must not run anything when it is opened, and Word runs no script of a
 * page either. Styles, fonts and pictures still load.
 */
const NO_SCRIPTS =
  `<meta http-equiv="Content-Security-Policy" content="default-src 'none'; ` +
  `style-src 'unsafe-inline' http: https:; img-src data: http: https:; font-src data: http: https:">`

/**
 * The policy counts for what comes after it, and only inside <head>. So it goes
 * to the very start, or right behind a doctype, which would mean nothing after
 * it. Only what HTML allows in front of a doctype is skipped, not \s: a
 * non-breaking space already opens <body>.
 */
function withoutScripts(source: string): string {
  // a refresh would lead to a page without the policy; character references may spell its value, not its name
  const html = source.replace(/http-equiv(?=\s*=\s*["']?(?:refresh|[a-z]*&))/gi, 'data-$&')
  const doctype = /^[\t\n\f\r ]*(?:<\?xml[^>]*>[\t\n\f\r ]*)?<!doctype[^>]*>/i.exec(html)?.[0] ?? ''
  return doctype + NO_SCRIPTS + html.slice(doctype.length)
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
    /(<(?:meta|\?xml)\s[^<>]*?(?:charset|encoding)\s*=\s*(?:["']\s*)?)[\w-]+/gi,
    '$1utf-8',
  )
}
