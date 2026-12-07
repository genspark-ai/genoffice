import { describe, expect, it } from 'vitest'
import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFName,
  PDFRawStream,
  PDFStream,
  decodePDFRawStream,
  degrees,
} from 'pdf-lib'

import { flattenPrintableAnnotations, imposePrintPdf } from '../src/main/print-imposition'
import { DEFAULT_PRINT_LAYOUT, type PrintLayout } from '../src/shared/print-layout'

const A4: [number, number] = [595.28, 841.89]

/** A note annotation with a square appearance, flags as given */
function addAnnotation(doc: PDFDocument, pageIndex: number, flags: number): void {
  const page = doc.getPage(pageIndex)
  const ap = doc.context.register(
    doc.context.stream('0 0 1 rg 0 0 20 20 re f', {
      Type: 'XObject',
      Subtype: 'Form',
      BBox: [0, 0, 20, 20],
    }),
  )
  const annot = doc.context.obj({
    Type: 'Annot',
    Subtype: 'Square',
    Rect: [100, 100, 140, 140],
    F: flags,
    AP: { N: ap },
  })
  page.node.set(PDFName.of('Annots'), doc.context.obj([doc.context.register(annot)]))
}

async function sample(pages: number, rotateFirst = false): Promise<PDFDocument> {
  const doc = await PDFDocument.create()
  for (let i = 0; i < pages; i++) {
    const page = doc.addPage(A4)
    page.drawText(`Halaman ${i + 1}`, { x: 50, y: 780, size: 24 })
  }
  if (rotateFirst) doc.getPage(0).setRotation(degrees(90))
  return doc
}

const layout = (over: Partial<PrintLayout>): PrintLayout => ({ ...DEFAULT_PRINT_LAYOUT, ...over })

describe('imposePrintPdf', () => {
  it('folds five pages into a booklet: two landscape sheets, four printed sides', async () => {
    const doc = await sample(5)
    const out = await PDFDocument.load(
      await imposePrintPdf(await doc.save(), undefined, layout({ mode: 'booklet' })),
    )
    expect(out.getPageCount()).toBe(4)
    const { width, height } = out.getPage(0).getSize()
    expect(width).toBeCloseTo(A4[1])
    expect(height).toBeCloseTo(A4[0])
  })

  it('prints a selection only, four to a sheet', async () => {
    const doc = await sample(6)
    const out = await PDFDocument.load(
      await imposePrintPdf(await doc.save(), [2, 3, 4], layout({ mode: 'multiple', perSheet: 4 })),
    )
    expect(out.getPageCount()).toBe(1)
  })

  it('keeps a turned page inside its box', async () => {
    const doc = await sample(1, true)
    const out = await PDFDocument.load(
      await imposePrintPdf(await doc.save(), undefined, layout({ paper: 'A4' })),
    )
    // the turned A4 page shows landscape, so the A4 sheet turns with it
    const { width, height } = out.getPage(0).getSize()
    expect(width).toBeGreaterThan(height)
  })

  it('tiles a poster and writes its labels', async () => {
    const doc = await sample(1)
    const bytes = await imposePrintPdf(
      await doc.save(),
      undefined,
      layout({
        mode: 'poster',
        posterScale: 200,
        posterLabels: true,
        posterCutMarks: true,
        posterOverlap: 18,
      }),
    )
    const out = await PDFDocument.load(bytes)
    expect(out.getPageCount()).toBe(9)
  })

  it('refuses a selection with no pages in the document', async () => {
    const doc = await sample(2)
    await expect(imposePrintPdf(await doc.save(), [9], DEFAULT_PRINT_LAYOUT)).rejects.toThrow()
  })
})

describe('flattenPrintableAnnotations', () => {
  it('paints a printable annotation into the page and drops the annotation list', async () => {
    const doc = await sample(1)
    addAnnotation(doc, 0, 4)
    flattenPrintableAnnotations(doc)
    const page = doc.getPage(0)
    expect(page.node.Annots()).toBeUndefined()
    const xobjects = page.node.Resources()?.lookupMaybe(PDFName.of('XObject'), PDFDict)
    expect(xobjects?.keys().some((k) => k.asString().startsWith('/GOAnnot'))).toBe(true)
    const contents = page.node.Contents()
    expect(contents instanceof PDFArray || contents instanceof PDFStream).toBe(true)
  })

  it('draws the annotation on a page without a content stream (an inserted blank page)', async () => {
    const doc = await PDFDocument.create()
    doc.addPage(A4)
    expect(doc.getPage(0).node.Contents()).toBeUndefined()
    addAnnotation(doc, 0, 4)
    flattenPrintableAnnotations(doc)
    const contents = doc.getPage(0).node.Contents()
    expect(contents).toBeInstanceOf(PDFArray)
    const drawn = (contents as PDFArray)
      .asArray()
      .map((ref) => doc.context.lookup(ref, PDFStream))
      .map((stream) => new TextDecoder('latin1').decode(stream.getContents()))
      .join('\n')
    expect(drawn).toMatch(/\/GOAnnot\S* Do/)
  })

  it('prints the annotation of a blank page in a laid-out print', async () => {
    const doc = await PDFDocument.create()
    doc.addPage(A4)
    addAnnotation(doc, 0, 4)
    const bytes = await imposePrintPdf(
      await doc.save({ useObjectStreams: false }),
      undefined,
      layout({ mode: 'multiple', perSheet: 2 }),
    )
    // the printed page's own content draws the appearance
    const out = await PDFDocument.load(bytes)
    const drawn = out.context
      .enumerateIndirectObjects()
      .map(([, object]) => object)
      .filter((object): object is PDFRawStream => object instanceof PDFRawStream)
      .map((stream) => new TextDecoder('latin1').decode(decodePDFRawStream(stream).decode()))
      .join('\n')
    expect(drawn).toMatch(/\/GOAnnot\S* Do/)
  })

  it('leaves out annotations that do not print or are hidden', async () => {
    for (const flags of [0, 4 | 2]) {
      const doc = await sample(1)
      addAnnotation(doc, 0, flags)
      flattenPrintableAnnotations(doc)
      const xobjects = doc.getPage(0).node.Resources()?.lookupMaybe(PDFName.of('XObject'), PDFDict)
      expect(xobjects?.keys().some((k) => k.asString().startsWith('/GOAnnot')) ?? false).toBe(false)
    }
  })

  it('is skipped for "Document" printing: the markups stay out', async () => {
    const doc = await sample(1)
    addAnnotation(doc, 0, 4)
    const bytes = await imposePrintPdf(
      await doc.save(),
      undefined,
      layout({ markups: false, paper: 'A4' }),
    )
    expect(new TextDecoder('latin1').decode(bytes)).not.toContain('GOAnnot')
    const withMarkups = await imposePrintPdf(await doc.save(), undefined, layout({ paper: 'A4' }))
    expect(new TextDecoder('latin1').decode(withMarkups)).toContain('GOAnnot')
  })
})
