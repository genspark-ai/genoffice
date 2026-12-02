/** Reading the pictures of a diagram's data part: what the drawing and the edits both need. */
import { escapeXmlAttr } from './xml-utils'

export const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const PT = /<dgm:pt\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dgm:pt>)/g
const BLIP_FILL = /<a:blipFill\b[\s\S]*?<\/a:blipFill>/

/** The fill that shows the image a relationship of the part names, over the whole shape */
export const pictureFillXml = (relId: string): string =>
  `<a:blipFill><a:blip xmlns:r="${R_NS}" r:embed="${escapeXmlAttr(relId)}"/><a:srcRect/>` +
  '<a:stretch><a:fillRect/></a:stretch></a:blipFill>'

export const pictureRelId = (fill: string): string | undefined =>
  /\br:embed="([^"]+)"/.exec(fill)?.[1]

/** The id of the point that stands for the whole diagram */
export const dgmDocId = (dataXml: string): string | undefined => {
  for (const m of dataXml.matchAll(PT))
    if (/\btype="doc"/.test(m[1]!)) return /\bmodelId="([^"]*)"/.exec(m[1]!)?.[1]
  return undefined
}

/**
 * The pictures a data part holds, by the point each is shown for: an item's own, or the
 * document point for the one picture of a layout that has one.
 */
export function readDgmPictures(dataXml: string): Map<string, string> {
  const out = new Map<string, string>()
  if (!dataXml.includes('<a:blipFill')) return out
  for (const m of dataXml.matchAll(PT)) {
    if (!/\btype="pres"/.test(m[1]!) || !m[2]) continue
    const of = /\bpresAssocID="([^"]*)"/.exec(m[2])?.[1]
    const fill = BLIP_FILL.exec(m[2])?.[0]
    if (of && fill && pictureRelId(fill) && !out.has(of)) out.set(of, fill)
  }
  return out
}
