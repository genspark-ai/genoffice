export const ROOT_CELLS = '<mxCell id="0"/><mxCell id="1" parent="0"/>'

export const BLANK_MXFILE =
  '<mxfile host="genoffice" agent="AI DRAW-IO"><diagram id="page-1" name="Page-1">' +
  `<mxGraphModel dx="1000" dy="800" grid="1" gridSize="10" guides="1" tooltips="1" connect="1" arrows="1" fold="1" page="1" pageScale="1" pageWidth="1169" pageHeight="827" math="0" shadow="0"><root>${ROOT_CELLS}</root></mxGraphModel>` +
  '</diagram></mxfile>'

const XML_PROLOG = /^(?:\s|<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!DOCTYPE[^>[]*(?:\[[\s\S]*?\])?\s*>)*/i

export function stripXmlProlog(xml: string): string {
  return xml.replace(XML_PROLOG, '').trim()
}

export function isMxfile(xml: string): boolean {
  return /^\s*(?:<\?xml[^>]*\?>\s*)?<mxfile[\s>]/i.test(xml)
}

export function isMxGraphModel(xml: string): boolean {
  return /^\s*(?:<\?xml[^>]*\?>\s*)?<mxGraphModel[\s>]/i.test(xml)
}

export function escapeXmlAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/\r?\n/g, '&#10;')
}

export function escapeXmlText(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

export function unescapeXml(value: string): string {
  return value
    .replace(/&#x([0-9a-f]+);/gi, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(Number(dec)))
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
}

/** Accept a bare mxGraphModel or an mxfile and return an mxfile. */
export function normalizeToMxfile(xml: string, pageName = 'Page-1'): string {
  const content = stripXmlProlog(xml)
  if (isMxfile(content)) return content
  if (!isMxGraphModel(content)) return content
  return (
    `<mxfile host="genoffice" agent="AI DRAW-IO"><diagram id="${pageName.toLowerCase().replace(/[^a-z0-9-]+/g, '-')}" name="${escapeXmlAttr(pageName)}">` +
    content +
    '</diagram></mxfile>'
  )
}

/** Pull the first mxfile/mxGraphModel document out of a model reply. */
export function extractDiagramXml(text: string): string | undefined {
  const mxfile = text.match(/<mxfile[\s\S]*?<\/mxfile>/i)
  if (mxfile) return mxfile[0]
  const model = text.match(/<mxGraphModel[\s\S]*?<\/mxGraphModel>/i)
  if (model) return model[0]
  return undefined
}

export function diagramPageCount(xml: string): number {
  return (xml.match(/<diagram[\s>]/gi) ?? []).length || 1
}
