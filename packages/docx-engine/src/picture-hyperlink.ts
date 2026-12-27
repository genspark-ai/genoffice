/**
 * The hyperlink of a picture, as Word keeps it: an <a:hlinkClick> under the
 * drawing's <wp:docPr>, naming a hyperlink relationship of the part the
 * picture is in. A picture in a line of text may also stand in a
 * <w:hyperlink> (older files, pasted web content); both are read, and a
 * change keeps the two in step.
 */
import { decodeEntities, type RelInfo } from './parse-xml-text'
import { escapeXmlAttr } from './xml-utils'

/** where a picture leads when it is followed: an address, or `#name` for a place in the document */
export interface PictureHyperlink {
  href: string
  /** the ScreenTip shown over the picture */
  tooltip?: string
}

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const TOKEN = 'aidocs-hlink:'
const TOKEN_RE = /\br:id="aidocs-hlink:([^"]*)"/g
const DOCPR_RE = /<wp:docPr\b[^>]*?(?:\/>|>[\s\S]*?<\/wp:docPr>)/
const CLICK_RE = /<a:hlinkClick\b[^>]*?(?:\/>|>[\s\S]*?<\/a:hlinkClick>)/
const WRAP_OPEN_RE = /<w:hyperlink\b(?:[^>]*[^/>])?>/g
const WRAP_CLOSE = '</w:hyperlink>'

/**
 * What a relationship id holds between an edit and the save when the link is
 * new or leads somewhere else: the address itself, which the save turns into a
 * hyperlink relationship of the part the picture is in.
 */
export const pictureHyperlinkToken = (href: string): string => TOKEN + encodeURIComponent(href)

const attrOf = (tag: string, name: string): string | undefined =>
  new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`)
    .exec(tag)
    ?.slice(1)
    .find((v) => v != null)

/** the address a relationship id stands for: one waiting for the save, or one of the part */
function hrefOf(rId: string, rels: ReadonlyMap<string, RelInfo>): string {
  if (!rId.startsWith(TOKEN)) return rels.get(rId)?.target ?? ''
  try {
    return decodeURIComponent(rId.slice(TOKEN.length))
  } catch {
    return ''
  }
}

/** the <w:hyperlink> the first drawing of `xml` stands in */
function wrapOf(xml: string): { at: number; open: string; closeAt: number } | null {
  const drawingAt = xml.search(/<w:drawing[\s>]/)
  if (drawingAt < 0) return null
  let last: RegExpExecArray | null = null
  for (const m of xml.slice(0, drawingAt).matchAll(WRAP_OPEN_RE)) last = m
  if (!last) return null
  const inside = last.index + last[0].length
  if (xml.slice(inside, drawingAt).includes(WRAP_CLOSE)) return null
  const closeAt = xml.indexOf(WRAP_CLOSE, drawingAt)
  return closeAt < 0 ? null : { at: last.index, open: last[0], closeAt }
}

/**
 * The hyperlink of the first picture of `xml` (a drawing, or the paragraph
 * that holds one); null when it has none. The picture's own click comes
 * first, as it does in Word; a <w:hyperlink> around the picture counts when
 * the picture has no click of its own.
 */
export function pictureHyperlinkOf(
  xml: string,
  rels: ReadonlyMap<string, RelInfo>,
): PictureHyperlink | null {
  const docPr = DOCPR_RE.exec(xml)?.[0]
  const click = docPr ? CLICK_RE.exec(docPr)?.[0] : undefined
  const rId = click ? attrOf(click, 'r:id') : undefined
  if (click && rId) {
    const href = hrefOf(rId, rels)
    const tooltip = attrOf(click, 'tooltip')
    if (href) return { href, ...(tooltip ? { tooltip: decodeEntities(tooltip) } : {}) }
  }
  const wrap = wrapOf(xml)
  if (!wrap) return null
  const wrapId = attrOf(wrap.open, 'r:id')
  const anchor = attrOf(wrap.open, 'w:anchor')
  const target = wrapId ? hrefOf(wrapId, rels) : ''
  const href = `${target}${anchor ? `#${decodeEntities(anchor)}` : ''}`
  if (!href) return null
  const tooltip = attrOf(wrap.open, 'w:tooltip')
  return { href, ...(tooltip ? { tooltip: decodeEntities(tooltip) } : {}) }
}

const clickXml = (link: PictureHyperlink, ns: boolean): string =>
  `<a:hlinkClick${ns ? ` xmlns:a="${A_NS}"` : ''} r:id="${pictureHyperlinkToken(link.href)}"` +
  `${link.tooltip ? ` tooltip="${escapeXmlAttr(link.tooltip)}"` : ''}/>`

/** `el` (an element with its content) with its click replaced by `click`, or taken out */
function withClick(el: string, name: string, click: string | null): string {
  const selfClosed = new RegExp(`^<${name}\\b[^>]*/>$`).test(el)
  const open = selfClosed ? el.replace(/\s*\/>$/, '>') : /^<[^>]*>/.exec(el)![0]
  const inner = selfClosed ? '' : el.slice(open.length, el.length - `</${name}>`.length)
  const rest = inner.replace(CLICK_RE, '')
  // the click is the first child the schema allows
  const next = `${click ?? ''}${rest}`
  return next ? `${open}${next}</${name}>` : open.replace(/>$/, '/>')
}

/**
 * The first picture of `xml` linked to `link`, or to nothing. The click goes
 * on its <wp:docPr>; the copy Word keeps on the picture's own pic:cNvPr
 * follows when the file has one; a <w:hyperlink> around the picture is
 * pointed at the same place, or taken off with the link (what else stood in
 * it stays, unlinked). Everything else is left byte for byte. The new
 * relationship is a token until the save names it
 * (resolvePictureHyperlinkTokens). A drawing without a <wp:docPr> (VML) comes
 * back unchanged.
 */
export function setPictureHyperlink(xml: string, link: PictureHyperlink | null): string {
  const docPr = DOCPR_RE.exec(xml)
  if (!docPr) return xml
  let out =
    xml.slice(0, docPr.index) +
    withClick(docPr[0], 'wp:docPr', link ? clickXml(link, true) : null) +
    xml.slice(docPr.index + docPr[0].length)
  out = out.replace(/<pic:cNvPr\b(?:[^>]*[^/>])?>[\s\S]*?<\/pic:cNvPr>/, (el) =>
    CLICK_RE.test(el) ? withClick(el, 'pic:cNvPr', link ? clickXml(link, false) : null) : el,
  )
  const wrap = wrapOf(out)
  if (!wrap) return out
  if (!link) {
    return (
      out.slice(0, wrap.at) +
      out.slice(wrap.at + wrap.open.length, wrap.closeAt) +
      out.slice(wrap.closeAt + WRAP_CLOSE.length)
    )
  }
  const history = attrOf(wrap.open, 'w:history')
  const place = link.href.startsWith('#') ? link.href.slice(1) : null
  const open =
    '<w:hyperlink' +
    (place === null
      ? ` r:id="${pictureHyperlinkToken(link.href)}"`
      : ` w:anchor="${escapeXmlAttr(place)}"`) +
    (link.tooltip ? ` w:tooltip="${escapeXmlAttr(link.tooltip)}"` : '') +
    (history ? ` w:history="${history}"` : '') +
    '>'
  return out.slice(0, wrap.at) + open + out.slice(wrap.at + wrap.open.length)
}

/** `xml` has a picture hyperlink the save has not named yet */
export const hasPictureHyperlinkToken = (xml: string): boolean => xml.includes(TOKEN)

/** every pending picture hyperlink of `xml` as the relationship `relate` gives its address */
export function resolvePictureHyperlinkTokens(
  xml: string,
  relate: (href: string) => string,
): string {
  if (!xml.includes(TOKEN)) return xml
  return xml.replace(TOKEN_RE, (whole, token: string) => {
    try {
      return `r:id="${relate(decodeURIComponent(token))}"`
    } catch {
      return whole
    }
  })
}

/** two links lead to the same place and say the same over the picture */
export function samePictureHyperlink(
  a: PictureHyperlink | null | undefined,
  b: PictureHyperlink | null | undefined,
): boolean {
  if (!a || !b) return !a && !b
  return a.href === b.href && (a.tooltip ?? '') === (b.tooltip ?? '')
}

/**
 * What tells where the drawing at `at` of `partXml` leads: its paragraph when
 * the drawing stands alone in it, so a <w:hyperlink> around the picture is
 * read and kept in step, else the drawing itself.
 */
export function pictureLinkScope(
  partXml: string,
  at: number,
  drawing: string,
): { from: number; to: number } {
  const own = { from: at, to: at + drawing.length }
  const from = Math.max(partXml.lastIndexOf('<w:p ', at), partXml.lastIndexOf('<w:p>', at))
  const close = partXml.indexOf('</w:p>', own.to)
  if (from < 0 || close < 0) return own
  const to = close + '</w:p>'.length
  return (partXml.slice(from, to).match(/<w:drawing[\s>]/g) ?? []).length === 1 ? { from, to } : own
}
