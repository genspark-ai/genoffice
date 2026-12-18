import type { PdfInternalLink } from '../shared/ipc'
import { addPdfInternalLinks } from './pdf-links'

/** Copy only the printed pages into the output, in capture order. */
export async function mergePrintParts(parts: string[], links?: PdfInternalLink[], title?: string) {
  if (!Array.isArray(parts) || !parts.length) throw new Error('No print pages')
  const { PDFDocument } = await import('pdf-lib')
  const merged = await PDFDocument.create()
  for (const encoded of parts) {
    const part = await PDFDocument.load(Buffer.from(encoded, 'base64'))
    for (const page of await merged.copyPages(part, part.getPageIndices())) merged.addPage(page)
  }
  if (!merged.getPageCount()) throw new Error('Empty print document')
  if (links?.length) addPdfInternalLinks(merged, links)
  if (title) merged.setTitle(title)
  const bytes = await merged.save()
  return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)
}
