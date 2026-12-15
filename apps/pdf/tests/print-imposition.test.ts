import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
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

import {
  flattenPrintableAnnotations,
  imposePrintFile,
  imposePrintPdf,
  pdfNumber,
} from '../src/main/print-imposition'
import { DEFAULT_PRINT_LAYOUT, type PrintLayout } from '../src/shared/print-layout'

const A4: [number, number] = [595.28, 841.89]

/** A note annotation with a square appearance, flags as given */
function addAnnotation(
  doc: PDFDocument,
  pageIndex: number,
  flags: number,
  rect = [100, 100, 140, 140],
  bbox = [0, 0, 20, 20],
): void {
  const page = doc.getPage(pageIndex)
  const ap = doc.context.register(
    doc.context.stream('0 0 1 rg 0 0 20 20 re f', {
      Type: 'XObject',
      Subtype: 'Form',
      BBox: bbox,
    }),
  )
  const annot = doc.context.obj({
    Type: 'Annot',
    Subtype: 'Square',
    Rect: rect,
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

  it('writes the placement without exponent notation', async () => {
    const doc = await PDFDocument.create()
    doc.addPage(A4)
    // 0.1 + 0.2 misses 0.3 by 5.5e-17: the offset between the two nearly cancels
    addAnnotation(doc, 0, 4, [0.1 + 0.2, 100, 20.3, 140], [0.3, 0, 20.3, 20])
    flattenPrintableAnnotations(doc)
    const drawn = (doc.getPage(0).node.Contents() as PDFArray)
      .asArray()
      .map((ref) => doc.context.lookup(ref, PDFStream))
      .map((stream) => new TextDecoder('latin1').decode(stream.getContents()))
      .join('\n')
    expect(drawn).toMatch(/q 1 0 0 2 0 100 cm \/GOAnnot\S* Do Q/)
    expect(drawn).not.toMatch(/\de[-+]?\d/i)
  })

  it('formats numbers as PDF syntax takes them', () => {
    expect(pdfNumber(1.42e-14)).toBe('0')
    expect(pdfNumber(-1.42e-14)).toBe('0')
    expect(pdfNumber(0.0000015)).toBe('0.000002')
    expect(pdfNumber(100)).toBe('100')
    expect(pdfNumber(-2.5)).toBe('-2.5')
    expect(pdfNumber(1 / 3)).toBe('0.333333')
  })

  it('prints a filled form field that has no appearance of its own', async () => {
    const doc = await PDFDocument.create()
    const page = doc.addPage(A4)
    const form = doc.getForm()
    const field = form.createTextField('name')
    field.setText('Ada')
    field.addToPage(page, { x: 50, y: 700, width: 200, height: 24 })
    for (const widget of field.acroField.getWidgets()) widget.dict.delete(PDFName.of('AP'))
    form.acroForm.dict.set(PDFName.of('NeedAppearances'), doc.context.obj(true))
    const source = await doc.save({ useObjectStreams: false, updateFieldAppearances: false })
    const bytes = await imposePrintPdf(source, undefined, layout({ mode: 'multiple', perSheet: 2 }))
    const out = await PDFDocument.load(bytes)
    const drawn = out.context
      .enumerateIndirectObjects()
      .map(([, object]) => object)
      .filter((object): object is PDFRawStream => object instanceof PDFRawStream)
      .map((stream) => new TextDecoder('latin1').decode(decodePDFRawStream(stream).decode()))
      .join('\n')
    expect(drawn).toMatch(/\/GOAnnot\S* Do/)
    expect(drawn).toContain('<416461> Tj')
  })

  it('prints a ticked check box and a chosen list entry that have no appearance of their own', async () => {
    const doc = await PDFDocument.create()
    const page = doc.addPage(A4)
    const form = doc.getForm()
    const box = form.createCheckBox('agree')
    box.addToPage(page, { x: 50, y: 700, width: 16, height: 16 })
    box.check()
    const list = form.createDropdown('pick')
    list.addOptions(['Ada', 'Bob'])
    list.select('Bob')
    list.addToPage(page, { x: 50, y: 650, width: 120, height: 20 })
    for (const field of [box, list])
      for (const widget of field.acroField.getWidgets()) widget.dict.delete(PDFName.of('AP'))
    form.acroForm.dict.set(PDFName.of('NeedAppearances'), doc.context.obj(true))
    const source = await doc.save({ useObjectStreams: false, updateFieldAppearances: false })
    const bytes = await imposePrintPdf(source, undefined, layout({ mode: 'multiple', perSheet: 2 }))
    const out = await PDFDocument.load(bytes)
    const drawn = out.context
      .enumerateIndirectObjects()
      .map(([, object]) => object)
      .filter((object): object is PDFRawStream => object instanceof PDFRawStream)
      .map((stream) => new TextDecoder('latin1').decode(decodePDFRawStream(stream).decode()))
      .join('\n')
    expect(new Set(drawn.match(/\/GOAnnot\S* Do/g))).toHaveProperty('size', 2)
    expect(drawn).toContain('<426F62> Tj')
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

describe('imposePrintFile', () => {
  /** What each sheet is and draws, without the object numbering */
  async function sheets(bytes: Uint8Array) {
    const doc = await PDFDocument.load(bytes)
    return doc.getPages().map((page) => {
      const contents = page.node.Contents()
      const stream = contents instanceof PDFArray ? contents.lookup(0) : contents
      const drawn =
        stream instanceof PDFRawStream
          ? Buffer.from(decodePDFRawStream(stream).decode()).toString('latin1')
          : ''
      return { size: page.getSize(), drawn: drawn.replace(/\/[A-Za-z]+-\d+/g, '/X') }
    })
  }

  it.each([
    ['a cross-reference table', false],
    ['object streams', true],
  ])(
    'lays out a file with %s as the loaded document is laid out',
    async (_name, useObjectStreams) => {
      const doc = await sample(7, true)
      addAnnotation(doc, 2, 4)
      const bytes = await doc.save({ useObjectStreams })
      const path = join(mkdtempSync(join(tmpdir(), 'gen-pdf-sheets-')), 'doc.pdf')
      writeFileSync(path, bytes)
      for (const [pages, over] of [
        [undefined, { mode: 'multiple', perSheet: 2 }],
        [[2, 3, 4], { mode: 'multiple', perSheet: 4 }],
        [undefined, { mode: 'booklet' }],
        [[1, 3], { paper: 'A4' }],
      ] as [number[] | undefined, Partial<PrintLayout>][]) {
        const fromFile = await imposePrintFile(path, pages, layout(over))
        const loaded = await imposePrintPdf(bytes, pages, layout(over))
        expect(await sheets(fromFile)).toEqual(await sheets(loaded))
        expect((await sheets(fromFile))[0]!.drawn).toContain(' Do')
      }
    },
  )

  it('a file that cannot be read object by object is loaded whole', async () => {
    const bytes = await (await sample(2)).save({ useObjectStreams: false })
    // the cross-reference offset points nowhere: readers rebuild the table by scanning
    const text = Buffer.from(bytes).toString('latin1')
    const broken = Buffer.from(text.replace(/startxref\n\d+/, 'startxref\n7'), 'latin1')
    const path = join(mkdtempSync(join(tmpdir(), 'gen-pdf-sheets-')), 'doc.pdf')
    writeFileSync(path, broken)
    const out = await imposePrintFile(path, undefined, layout({ mode: 'multiple', perSheet: 2 }))
    expect((await PDFDocument.load(out)).getPageCount()).toBe(1)
  })
})
