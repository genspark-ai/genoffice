import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFDict, PDFDocument, PDFName, StandardFonts } from 'pdf-lib'
import { describe, expect, it } from 'vitest'
import { readStaticFormFillsAt, applySaveRequest } from '../src/main/save-pdf'
import { surveyPages } from '../src/main/page-survey'

const PNG = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  ),
  (c) => c.charCodeAt(0),
)

function write(bytes: Uint8Array): string {
  const path = join(mkdtempSync(join(tmpdir(), 'gen-pdf-sparse-')), 'doc.pdf')
  writeFileSync(path, bytes)
  return path
}

/** text with a link, scan (one image), empty, a short title, text with a form field */
async function makeDoc(useObjectStreams: boolean): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const font = await doc.embedFont(StandardFonts.Helvetica)
  const image = await doc.embedPng(PNG)
  // varied enough not to deflate into a few hundred bytes
  const body = Array.from({ length: 40 }, (_, i) =>
    Array.from({ length: 8 }, (_w, k) => ((i * 7919 + k * 104729) % 99991).toString(36)).join(' '),
  )
  const text = () => {
    const page = doc.addPage([400, 600])
    body.forEach((line, i) => page.drawText(line, { x: 20, y: 580 - i * 14, size: 10, font }))
  }
  text()
  doc.addPage([400, 600]).drawImage(image, { x: 0, y: 0, width: 400, height: 600 })
  doc.addPage([400, 600])
  doc.addPage([400, 600]).drawText('Part One', { x: 20, y: 300, size: 24, font })
  text()
  // a link on a text page is an annotation but no widget
  const link = doc.context.register(
    doc.context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [40, 40, 120, 60] }),
  )
  doc.getPage(0).node.set(PDFName.of('Annots'), doc.context.obj([link]))
  doc
    .getForm()
    .createTextField('name')
    .addToPage(doc.getPage(4), { x: 20, y: 20, width: 100, height: 20 })
  return doc.save({ useObjectStreams })
}

describe.each([
  ['cross-reference stream', true],
  ['cross-reference table', false],
])('surveyPages on a file with a %s', (_name, useObjectStreams) => {
  it('lists the pages that hold next to no text and the ones with a form widget', async () => {
    expect(await surveyPages(write(await makeDoc(useObjectStreams)))).toEqual({
      sparse: [1, 2, 3],
      widgets: [4],
    })
  })
})

describe('surveyPages', () => {
  it('keeps a page of drawing with unused fonts as a scan candidate', async () => {
    const doc = await PDFDocument.load(await makeDoc(false))
    const page = doc.addPage([400, 600])
    page.node.set(PDFName.of('Resources'), doc.getPage(0).node.Resources()!)
    for (let i = 0; i < 600; i++) {
      const at = (k: number) => (i * 7919 + k * 104729) % 397
      page.drawLine({ start: { x: at(1), y: at(2) }, end: { x: at(3), y: at(4) } })
    }
    expect(
      (await surveyPages(write(await doc.save({ useObjectStreams: false }))))?.sparse,
    ).toContain(5)
  })

  it('finds a widget whose subtype is an indirect object', async () => {
    const doc = await PDFDocument.load(await makeDoc(false))
    const subtype = doc.context.register(PDFName.of('Widget'))
    const widget = doc.context.register(doc.context.obj({ Type: 'Annot', Rect: [1, 1, 9, 9] }))
    doc.context.lookup(widget, PDFDict).set(PDFName.of('Subtype'), subtype)
    doc.getPage(3).node.set(PDFName.of('Annots'), doc.context.obj([widget]))
    expect(
      (await surveyPages(write(await doc.save({ useObjectStreams: false }))))?.widgets,
    ).toEqual([3, 4])
  })

  it('is null for a file whose structure cannot be read', async () => {
    const bytes = Buffer.concat([Buffer.from('leading bytes\n'), await makeDoc(false)])
    expect(await surveyPages(write(bytes))).toBeNull()
  })
})

describe('readStaticFormFillsAt', () => {
  const fill = { id: 'a', kind: 'cross' as const, pageIndex: 0, rect: [1, 2, 3, 4] }
  const request = { path: '', markups: [], drawings: [], formValues: [], stamps: [] }

  it('reads the fills a save stored', async () => {
    const { bytes } = await applySaveRequest(await makeDoc(false), {
      ...request,
      staticFormFills: [fill],
    })
    expect(await readStaticFormFillsAt(write(bytes))).toEqual([fill])
    expect(await readStaticFormFillsAt(write(await makeDoc(true)))).toEqual([])
  })

  it('falls back to parsing the whole file', async () => {
    const { bytes } = await applySaveRequest(await makeDoc(false), {
      ...request,
      staticFormFills: [fill],
    })
    const shifted = Buffer.concat([Buffer.from('leading bytes\n'), bytes])
    expect(await readStaticFormFillsAt(write(shifted))).toEqual([fill])
  })
})
