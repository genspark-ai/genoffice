import { inflateRaw } from 'pako'
import { BLANK_MXFILE, isMxGraphModel, normalizeToMxfile, stripXmlProlog } from './mxfile'

/** draw.io's default page encoding: encodeURIComponent(xml) -> raw deflate -> base64. */
export function decompressPageContent(compressed: string): string | null {
  try {
    const bytes = Uint8Array.from(atob(compressed.trim()), (character) => character.charCodeAt(0))
    const inflated = inflateRaw(bytes, { to: 'string' })
    try {
      return decodeURIComponent(inflated)
    } catch {
      // Older files store the XML without URI encoding.
      return inflated
    }
  } catch {
    return null
  }
}

function decodePageBody(body: string, warnings: string[]): string {
  const trimmed = body.trim()
  if (!trimmed) return ''
  if (trimmed.startsWith('<')) return trimmed
  const xml = decompressPageContent(trimmed)
  if (!xml) {
    warnings.push('A draw.io page could not be decompressed.')
    return ''
  }
  return xml
}

export interface DrawioPage {
  id: string
  name: string
  model: string
}

/** All page models with compressed bodies expanded to plain mxGraphModel XML. */
export function drawioPages(xml: string): { pages: DrawioPage[]; warnings: string[] } {
  const source = normalizeToMxfile(stripXmlProlog(xml))
  const warnings: string[] = []
  const pages: DrawioPage[] = []
  const pattern = /<diagram\b([^>]*)>([\s\S]*?)<\/diagram>/gi
  let match: RegExpExecArray | null
  while ((match = pattern.exec(source))) {
    const attrs = match[1]
    const model = decodePageBody(match[2], warnings)
    if (!model) continue
    pages.push({
      id: /\bid\s*=\s*"([^"]*)"/i.exec(attrs)?.[1] ?? `page-${pages.length + 1}`,
      name: /\bname\s*=\s*"([^"]*)"/i.exec(attrs)?.[1] ?? `Page-${pages.length + 1}`,
      model,
    })
  }
  if (!pages.length && isMxGraphModel(source)) {
    pages.push({ id: 'page-1', name: 'Page-1', model: source })
  }
  if (!pages.length) {
    pages.push({ id: 'page-1', name: 'Page-1', model: normalizeToMxfile(BLANK_MXFILE) })
  }
  return { pages, warnings }
}

export function buildMxfile(pages: readonly DrawioPage[]): string {
  const body = pages
    .map(
      (page) =>
        `<diagram id="${page.id.replace(/"/g, '&quot;')}" name="${page.name.replace(/"/g, '&quot;')}">${page.model}</diagram>`,
    )
    .join('')
  return `<mxfile host="genoffice" agent="AI DRAW-IO">${body}</mxfile>`
}

/** Rewrite a document with every page body stored uncompressed. */
export function normalizeDrawioDocument(xml: string): { xml: string; warnings: string[] } {
  const { pages, warnings } = drawioPages(xml)
  return { xml: buildMxfile(pages), warnings }
}

export function drawioPageModel(xml: string, index = 0): string {
  const { pages } = drawioPages(xml)
  return pages[Math.max(0, Math.min(index, pages.length - 1))]?.model ?? ''
}

export function hasUserCells(xml: string): boolean {
  return (
    /<mxCell\b[^>]*\bid\s*=\s*"(?!0"|1")[^"]*"/i.test(xml) || /<UserObject\b|<object\b/i.test(xml)
  )
}
