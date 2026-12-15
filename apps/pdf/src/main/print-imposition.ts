/**
 * The printed sheets of a print-dialog layout (shared/print-layout.ts) as a
 * new PDF, still vector: each sheet embeds the chosen pages, scaled and
 * placed as planned. The same bytes go to the printer and to "Save as PDF".
 *
 * Embedding a page carries its content stream only, not its annotations, so
 * when the print includes markups ("Document and Markups") the annotations
 * that print (Print flag on, not hidden) are first painted into the page from
 * their normal appearance: the markups, stamps and filled form fields print as
 * they show.
 */
import { readFile } from 'node:fs/promises'
import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFName,
  PDFNumber,
  PDFRef,
  PDFStream,
  StandardFonts,
  degrees,
  rgb,
  type PDFEmbeddedPage,
  type PDFPage,
} from 'pdf-lib'
import { planPrintSheets, type PageBox, type PrintLayout } from '../shared/print-layout'
import { openFileBackedDocument, type FileBackedDocument } from './file-backed-document'
import { UnsupportedPdfStructure } from './pdf-file-reader'

const PRINT_FLAG = 4
const HIDDEN_FLAG = 2

/** A number as a content stream takes it: PDF syntax has no exponent form */
export function pdfNumber(value: number): string {
  if (!Number.isFinite(value)) return '0'
  const fixed = value.toFixed(6).replace(/\.?0+$/, '')
  return fixed === '-0' ? '0' : fixed
}

/** Form fields left for the viewer to draw (NeedAppearances) have no appearance to
 *  paint into the page: build the missing ones, as a plain print's renderer does */
async function buildMissingFieldAppearances(doc: PDFDocument): Promise<void> {
  if (!doc.catalog.has(PDFName.of('AcroForm'))) return
  let built = false
  try {
    const form = doc.getForm()
    const font = form.getDefaultFont()
    for (const field of form.getFields()) {
      try {
        if (!field.needsAppearancesUpdate()) continue
        field.defaultUpdateAppearances(font)
        built = true
      } catch {
        // a value the standard font cannot encode: the field stays without
      }
    }
  } catch {
    return
  }
  // the default font is only written into the document when it is flushed
  if (built) await doc.flush()
}

function numbers(array: PDFArray | undefined, count: number): number[] | undefined {
  if (!array || array.size() < count) return undefined
  const out: number[] = []
  for (let i = 0; i < count; i++) {
    const n = array.lookupMaybe(i, PDFNumber)
    if (!n) return undefined
    out.push(n.asNumber())
  }
  return out.every(Number.isFinite) ? out : undefined
}

/** The annotation's normal appearance stream (picking the /AS state of a state dictionary) */
function normalAppearance(
  doc: PDFDocument,
  annot: PDFDict,
): { ref: PDFRef; stream: PDFStream } | undefined {
  const ap = annot.lookupMaybe(PDFName.of('AP'), PDFDict)
  if (!ap) return undefined
  let entry = ap.get(PDFName.of('N'))
  let target = entry === undefined ? undefined : doc.context.lookup(entry)
  if (target instanceof PDFDict && !(target instanceof PDFStream)) {
    const state = annot.get(PDFName.of('AS'))
    if (!(state instanceof PDFName)) return undefined
    entry = target.get(state)
    target = entry === undefined ? undefined : doc.context.lookup(entry)
  }
  if (!(target instanceof PDFStream)) return undefined
  const ref = entry instanceof PDFRef ? entry : doc.context.register(target)
  return { ref, stream: target }
}

/**
 * Paints every printable annotation's normal appearance into its page and
 * drops the page's annotation list. The appearance's own /Matrix applies when
 * it is drawn; the `cm` before it maps the transformed /BBox onto /Rect, as
 * the PDF specification lays out for drawing an appearance (12.5.5).
 */
export function flattenPrintableAnnotations(doc: PDFDocument): void {
  const { context } = doc
  for (const page of doc.getPages()) {
    const annots = page.node.Annots()
    if (!annots) continue
    // a page with no content stream (an inserted blank page) gets an empty one,
    // so the appearances below have a content array to be drawn into
    if (!page.node.Contents()) page.node.set(PDFName.of('Contents'), context.obj([]))
    page.node.normalize()
    const ops: string[] = []
    for (let i = 0; i < annots.size(); i++) {
      const annot = annots.lookupMaybe(i, PDFDict)
      if (!annot) continue
      if (annot.get(PDFName.of('Subtype')) === PDFName.of('Popup')) continue
      const flags = annot.lookupMaybe(PDFName.of('F'), PDFNumber)?.asNumber() ?? 0
      if (!(flags & PRINT_FLAG) || flags & HIDDEN_FLAG) continue
      const appearance = normalAppearance(doc, annot)
      const rect = numbers(annot.lookupMaybe(PDFName.of('Rect'), PDFArray), 4)
      if (!appearance || !rect) continue
      const { dict } = appearance.stream
      const bbox = numbers(dict.lookupMaybe(PDFName.of('BBox'), PDFArray), 4)
      if (!bbox) continue
      const m = numbers(dict.lookupMaybe(PDFName.of('Matrix'), PDFArray), 6) ?? [1, 0, 0, 1, 0, 0]
      const corners = [
        [bbox[0]!, bbox[1]!],
        [bbox[2]!, bbox[1]!],
        [bbox[0]!, bbox[3]!],
        [bbox[2]!, bbox[3]!],
      ].map(([x, y]) => [m[0]! * x! + m[2]! * y! + m[4]!, m[1]! * x! + m[3]! * y! + m[5]!])
      const minX = Math.min(...corners.map((c) => c[0]!))
      const maxX = Math.max(...corners.map((c) => c[0]!))
      const minY = Math.min(...corners.map((c) => c[1]!))
      const maxY = Math.max(...corners.map((c) => c[1]!))
      if (!(maxX > minX) || !(maxY > minY)) continue
      const rx1 = Math.min(rect[0]!, rect[2]!)
      const rx2 = Math.max(rect[0]!, rect[2]!)
      const ry1 = Math.min(rect[1]!, rect[3]!)
      const ry2 = Math.max(rect[1]!, rect[3]!)
      const sx = (rx2 - rx1) / (maxX - minX)
      const sy = (ry2 - ry1) / (maxY - minY)
      const tx = rx1 - minX * sx
      const ty = ry1 - minY * sy
      // an appearance without /Subtype /Form cannot be drawn with Do
      if (!dict.get(PDFName.of('Type'))) dict.set(PDFName.of('Type'), PDFName.of('XObject'))
      if (!dict.get(PDFName.of('Subtype'))) dict.set(PDFName.of('Subtype'), PDFName.of('Form'))
      const name = page.node.newXObject('GOAnnot', appearance.ref)
      const cm = [sx, 0, 0, sy, tx, ty].map(pdfNumber).join(' ')
      ops.push(`q ${cm} cm ${name.asString()} Do Q`)
    }
    page.node.delete(PDFName.of('Annots'))
    if (ops.length === 0) continue
    const start = context.register(context.stream('q'))
    const end = context.register(context.stream(`Q\n${ops.join('\n')}`))
    if (!page.node.wrapContentStreams(start, end))
      throw new Error('pdf: the page has no content array for its annotations')
  }
}

function normalizeRotation(angle: number): number {
  return (((Math.round(angle / 90) * 90) % 360) + 360) % 360
}

/** Draws `ep` so its displayed box (after the page's /Rotate) sits at (x, y), scaled */
function drawRotated(
  sheet: PDFPage,
  ep: PDFEmbeddedPage,
  rotation: number,
  x: number,
  y: number,
  scale: number,
): void {
  const w = ep.width * scale
  const h = ep.height * scale
  const origin =
    rotation === 90
      ? { x, y: y + w }
      : rotation === 180
        ? { x: x + w, y: y + h }
        : rotation === 270
          ? { x: x + h, y }
          : { x, y }
  sheet.drawPage(ep, {
    ...origin,
    xScale: scale,
    yScale: scale,
    rotate: degrees((360 - rotation) % 360),
  })
}

/**
 * The sheets `layout` prints for `pages` (1-based; undefined = every page)
 * of the PDF in `bytes`, as a new PDF.
 */
export async function imposePrintPdf(
  bytes: Uint8Array,
  pages: readonly number[] | undefined,
  layout: PrintLayout,
): Promise<Uint8Array> {
  return imposePrintDocument(
    await PDFDocument.load(bytes, { updateMetadata: false }),
    pages,
    layout,
  )
}

/**
 * The sheets of the file at `path`. The file is read object by object where it
 * allows, so the sheets cost the pages laid out on them rather than the file;
 * one that needs the whole document is loaded whole.
 */
export async function imposePrintFile(
  path: string,
  pages: readonly number[] | undefined,
  layout: PrintLayout,
): Promise<Uint8Array> {
  let source: FileBackedDocument | null = null
  try {
    source = openFileBackedDocument(path)
  } catch (err) {
    if (!(err instanceof UnsupportedPdfStructure)) throw err
  }
  if (source) {
    try {
      return await imposePrintDocument(source.doc, pages, layout)
    } catch (err) {
      if (!(err instanceof UnsupportedPdfStructure)) throw err
    } finally {
      source.close()
    }
  }
  return imposePrintPdf(new Uint8Array(await readFile(path)), pages, layout)
}

/** `src` is changed on the way (markups flattened into its pages) and is not to be saved */
async function imposePrintDocument(
  src: PDFDocument,
  pages: readonly number[] | undefined,
  layout: PrintLayout,
): Promise<Uint8Array> {
  if (layout.markups) {
    await buildMissingFieldAppearances(src)
    flattenPrintableAnnotations(src)
  }
  const all = src.getPages()
  const wanted = pages && pages.length > 0 ? pages : all.map((_p, i) => i + 1)
  const picked = wanted
    .filter((n) => Number.isInteger(n) && n >= 1 && n <= all.length)
    .map((n) => all[n - 1]!)
  if (picked.length === 0) throw new Error('none of the selected pages exist in this document')
  // embedPages throws on a page without a content stream (an inserted blank page)
  for (const p of picked) {
    if (!p.node.Contents())
      p.node.set(PDFName.of('Contents'), src.context.register(src.context.stream('')))
  }
  const rotations = picked.map((p) => normalizeRotation(p.getRotation().angle))
  const crops = picked.map((p) => p.getCropBox())
  const boxes: PageBox[] = crops.map((c, i) =>
    rotations[i] === 90 || rotations[i] === 270
      ? { width: c.height, height: c.width }
      : { width: c.width, height: c.height },
  )
  const plan = planPrintSheets(boxes, layout)
  if (plan.length === 0) throw new Error('the layout leaves no sheets to print')
  const out = await PDFDocument.create()
  const used = [...new Set(plan.flatMap((s) => s.items.map((i) => i.page)))].sort((a, b) => a - b)
  const embedded = await out.embedPages(
    used.map((i) => picked[i]!),
    used.map((i) => {
      const c = crops[i]!
      return { left: c.x, bottom: c.y, right: c.x + c.width, top: c.y + c.height }
    }),
  )
  const byPage = new Map(used.map((index, k) => [index, embedded[k]!]))
  let font: Awaited<ReturnType<PDFDocument['embedFont']>> | undefined
  for (const planned of plan) {
    const sheet = out.addPage([planned.width, planned.height])
    for (const item of planned.items) {
      drawRotated(sheet, byPage.get(item.page)!, rotations[item.page]!, item.x, item.y, item.scale)
    }
    for (const b of planned.borders) {
      // document content, not UI chrome: a thin black border round each page
      sheet.drawRectangle({ ...b, borderColor: rgb(0, 0, 0), borderWidth: 0.5 })
    }
    for (const l of planned.lines ?? []) {
      // poster cut marks: a thin dashed line where the next tile's overlap begins
      sheet.drawLine({
        start: { x: l.x1, y: l.y1 },
        end: { x: l.x2, y: l.y2 },
        thickness: 0.5,
        color: rgb(0, 0, 0),
        dashArray: [4, 3],
      })
    }
    if (planned.label) {
      font ??= await out.embedFont(StandardFonts.Helvetica)
      sheet.drawText(planned.label.text, {
        x: planned.label.x,
        y: planned.label.y,
        size: 7,
        font,
        color: rgb(0, 0, 0),
      })
    }
  }
  return out.save({ useObjectStreams: false })
}
