import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { PDFArray, PDFDocument, PDFName, PDFString, StandardFonts } from 'pdf-lib'
import { describe, expect, it, vi } from 'vitest'
import { extractPages, pageScopedSource } from '../src/main/page-extract'
import { PdfFileReader, UnsupportedPdfStructure } from '../src/main/pdf-file-reader'
import { savePdfToPath } from '../src/main/save-pdf'
import { validateTextEdits } from '../src/main/text-edit'
import type { SavePdfRequest, TextEditInput } from '../src/shared/ipc'

vi.mock('electron', () => ({
  // the save pipeline's git hook (versionCommit) reads userData through it;
  // the test never inspects the store — a scratch folder keeps it out of the way
  app: { getPath: () => join(tmpdir(), 'genoffice-pdf-versions-scoped') },
}))

// which installed font draws an insert differs per platform: pin it to a fixture
vi.mock('../src/main/font-locate', async () => {
  const { fontCoversText } = await import('../src/main/font-cmap')
  const fixture = () =>
    readFileSync(resolve(__dirname, '../../../packages/ui/src/fonts/Carlito-Regular.ttf'))
  return {
    findSystemFont: () => fixture(),
    findFontCovering: (text: string) => (fontCoversText(fixture(), text) ? fixture() : null),
    isTruetype: (bytes: Buffer) => bytes.readUInt32BE(0) === 0x00010000,
  }
})

const SIZE = 14

async function pageText(bytes: Uint8Array, pageIndex: number): Promise<string> {
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const doc = await getDocument({ data: bytes.slice(), useSystemFonts: true }).promise
  try {
    const content = await (await doc.getPage(pageIndex + 1)).getTextContent()
    return content.items.map((i) => ('str' in i ? i.str : '')).join(' ')
  } finally {
    await doc.loadingTask.destroy()
  }
}

/** Three pages of one line each; page 2 carries a link annotation */
async function makeDoc(useObjectStreams: boolean): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const font = await doc.embedFont(StandardFonts.Helvetica)
  for (const word of ['alpha', 'bravo', 'charlie']) {
    doc.addPage([400, 300]).drawText(`Line ${word}`, { x: 50, y: 200, size: SIZE, font })
  }
  const link = doc.context.register(
    doc.context.obj({
      Type: 'Annot',
      Subtype: 'Link',
      Rect: [40, 40, 120, 60],
      A: { S: 'URI', URI: PDFString.of('https://example.com/') },
    }),
  )
  doc.getPage(1).node.set(PDFName.of('Annots'), doc.context.obj([link]))
  return doc.save({ useObjectStreams })
}

const edit = (pageIndex: number, oldText: string, newText: string): TextEditInput => ({
  pageIndex,
  rect: [50, 196, 50 + oldText.length * SIZE * 0.6, 214],
  oldText,
  newText,
  fontSize: SIZE,
})

const request = (path: string, over: Partial<SavePdfRequest>): SavePdfRequest => ({
  path,
  markups: [],
  drawings: [],
  formValues: [],
  stamps: [],
  staticFormFills: [],
  annotDeletes: [],
  rotations: [],
  deletedPages: [],
  blankPages: [],
  ...over,
})

function write(bytes: Uint8Array): string {
  const path = join(mkdtempSync(join(tmpdir(), 'gen-pdf-scoped-')), 'doc.pdf')
  writeFileSync(path, bytes)
  return path
}

describe.each([
  ['cross-reference stream', true],
  ['cross-reference table', false],
])('content edits on a file with a %s', (_name, useObjectStreams) => {
  it('finds every page where pdf-lib finds it', async () => {
    const bytes = await makeDoc(useObjectStreams)
    const reader = new PdfFileReader(write(bytes))
    try {
      const expected = (await PDFDocument.load(bytes)).getPages().map((page) => page.ref)
      expect(expected.map((_ref, i) => reader.pageRef(i))).toEqual(expected)
      expect(reader.newestSectionIsStream).toBe(useObjectStreams)
      expect(() => reader.pageRef(3)).toThrow(UnsupportedPdfStructure)
    } finally {
      reader.close()
    }
  })

  it('appends the edited page and leaves every source byte in place', async () => {
    const source = await makeDoc(useObjectStreams)
    const path = write(source)
    const skips = await savePdfToPath(
      path,
      path,
      request(path, { textEdits: [edit(1, 'Line bravo', 'Line delta')] }),
    )
    expect(skips.skippedTextEdits).toEqual([])
    const saved = new Uint8Array(readFileSync(path))
    expect(Buffer.compare(saved.subarray(0, source.length), source)).toBe(0)
    expect(saved.length).toBeGreaterThan(source.length)
    expect(await pageText(saved, 0)).toContain('Line alpha')
    expect(await pageText(saved, 1)).toContain('Line delta')
    expect(await pageText(saved, 1)).not.toContain('bravo')
    expect(await pageText(saved, 2)).toContain('Line charlie')

    const before = await PDFDocument.load(source)
    const after = await PDFDocument.load(saved)
    expect(after.getPages().map((page) => page.ref)).toEqual(
      before.getPages().map((page) => page.ref),
    )
    const annots = after.getPage(1).node.lookup(PDFName.of('Annots'), PDFArray)
    expect(annots.get(0)).toEqual(
      before.getPage(1).node.lookup(PDFName.of('Annots'), PDFArray).get(0),
    )
    // the font the edit did not touch is not written a second time
    expect(saved.length - source.length).toBeLessThan(4096)
  })

  it('saves again on top of its own update, across several pages', async () => {
    const path = write(await makeDoc(useObjectStreams))
    await savePdfToPath(
      path,
      path,
      request(path, { textEdits: [edit(1, 'Line bravo', 'Line delta')] }),
    )
    const first = new Uint8Array(readFileSync(path))
    const skips = await savePdfToPath(
      path,
      path,
      request(path, {
        textEdits: [edit(2, 'Line charlie', 'Line foxtrot'), edit(0, 'Line alpha', 'Line echo')],
      }),
    )
    expect(skips.skippedTextEdits).toEqual([])
    const saved = new Uint8Array(readFileSync(path))
    expect(Buffer.compare(saved.subarray(0, first.length), first)).toBe(0)
    expect(await pageText(saved, 0)).toContain('Line echo')
    expect(await pageText(saved, 1)).toContain('Line delta')
    expect(await pageText(saved, 2)).toContain('Line foxtrot')
    expect(await extractPages(path, [0, 1, 2])).not.toBeNull()
  })

  it('adds new text to a page', async () => {
    const source = await makeDoc(useObjectStreams)
    const path = write(source)
    const skips = await savePdfToPath(
      path,
      path,
      request(path, {
        textInserts: [
          { pageIndex: 2, origin: [50, 120], text: 'Added line', fontSize: 12, color: [0, 0, 0] },
        ],
      }),
    )
    expect(skips.skippedTextInserts).toEqual([])
    const saved = new Uint8Array(readFileSync(path))
    expect(Buffer.compare(saved.subarray(0, source.length), source)).toBe(0)
    expect(await pageText(saved, 2)).toContain('Line charlie')
    expect(await pageText(saved, 2)).toContain('Added line')
    expect(await pageText(saved, 1)).not.toContain('Added line')
  })

  it('reports a skipped insert under the page it was made on', async () => {
    const path = write(await makeDoc(useObjectStreams))
    const insert = (pageIndex: number, text: string) => ({
      pageIndex,
      origin: [50, 120] as [number, number],
      text,
      fontSize: 12,
      color: [0, 0, 0] as [number, number, number],
    })
    const skips = await savePdfToPath(
      path,
      path,
      // an unassigned code point: no font has a glyph for it (DejaVu covers emoji)
      request(path, { textInserts: [insert(0, 'Added line'), insert(2, 'Hi \u{EFFFD}')] }),
    )
    expect(
      skips.skippedTextInserts.map(({ editIndex, pageIndex }) => [editIndex, pageIndex]),
    ).toEqual([[1, 2]])
  })

  it('numbers new objects past every object the file lists, whatever /Size says', async () => {
    const source = Buffer.from(await makeDoc(useObjectStreams))
    const sizeAt = source.lastIndexOf('/Size ')
    const digits = /^\/Size (\d+)/.exec(
      source.subarray(sizeAt, sizeAt + 20).toString('latin1'),
    )![1]!
    // same width, so no offset moves: the file now declares fewer objects than it has
    source.write('1'.padStart(digits.length, '0'), sizeAt + 6, 'latin1')
    const path = write(source)
    const before = new PdfFileReader(path)
    const firstFree = before.size
    before.close()
    expect(firstFree).toBeGreaterThan(Number(digits) - 1)

    await savePdfToPath(
      path,
      path,
      request(path, { textEdits: [edit(1, 'Line bravo', 'Line delta')] }),
    )
    const saved = new Uint8Array(readFileSync(path))
    const appended = Buffer.from(saved.subarray(source.length)).toString('latin1')
    const numbers = [...appended.matchAll(/(?:^|\n)(\d+) 0 obj/g)].map((m) => Number(m[1]))
    const pageNumber = (
      await PDFDocument.load(new Uint8Array(source), { throwOnInvalidObject: false })
    ).getPage(1).ref.objectNumber
    expect(numbers.filter((n) => n !== pageNumber).every((n) => n >= firstFree)).toBe(true)
    expect(await pageText(saved, 0)).toContain('Line alpha')
    expect(await pageText(saved, 1)).toContain('Line delta')
    expect(await pageText(saved, 2)).toContain('Line charlie')
  })

  it('reports a skipped edit under the page it was made on', async () => {
    const path = write(await makeDoc(useObjectStreams))
    const skips = await savePdfToPath(
      path,
      path,
      request(path, {
        textEdits: [edit(2, 'Line missing', 'Line x'), edit(1, 'Line bravo', 'Line delta')],
      }),
    )
    expect(skips.skippedTextEdits.map((skip) => skip.pageIndex)).toEqual([2])
    expect(await pageText(new Uint8Array(readFileSync(path)), 1)).toContain('Line delta')
  })

  it('applies the other changes of the same save on top of the edited pages', async () => {
    const path = write(await makeDoc(useObjectStreams))
    await savePdfToPath(
      path,
      path,
      request(path, {
        textEdits: [edit(1, 'Line bravo', 'Line delta')],
        rotations: [{ pageIndex: 0, delta: 90 }],
        markups: [
          {
            pageIndex: 2,
            type: 'highlight',
            color: [1, 0.87, 0.35],
            quads: [[50, 214, 150, 214, 50, 196, 150, 196]],
          },
        ],
      }),
    )
    const saved = new Uint8Array(readFileSync(path))
    const doc = await PDFDocument.load(saved)
    expect(doc.getPage(0).getRotation().angle).toBe(90)
    expect(doc.getPage(2).node.lookup(PDFName.of('Annots'), PDFArray).size()).toBe(1)
    expect(doc.getPage(1).node.lookup(PDFName.of('Annots'), PDFArray).size()).toBe(1)
    expect(await pageText(saved, 1)).toContain('Line delta')
  })
})

describe('content edits on text shared between pages', () => {
  it('changes the edited page only', async () => {
    const inner = await PDFDocument.create()
    const font = await inner.embedFont(StandardFonts.Helvetica)
    inner.addPage([400, 300]).drawText('Line shared', { x: 50, y: 200, size: SIZE, font })
    const doc = await PDFDocument.create()
    const [template] = await doc.embedPdf(await inner.save())
    for (let i = 0; i < 2; i++) doc.addPage([400, 300]).drawPage(template!, { x: 0, y: 0 })
    const path = write(await doc.save())

    const textEdit = edit(0, 'Line shared', 'Line single')
    const scoped = await pageScopedSource(path, 0)
    expect(scoped.pageIndex).toBe(0)
    const [validation] = await validateTextEdits(scoped.bytes, [textEdit])
    expect(validation!.reason).toBeNull()

    const skips = await savePdfToPath(path, path, request(path, { textEdits: [textEdit] }))
    expect(skips.skippedTextEdits).toEqual([])
    const saved = new Uint8Array(readFileSync(path))
    expect(await pageText(saved, 0)).toContain('Line single')
    expect(await pageText(saved, 1)).toContain('Line shared')
  })
})

describe('files the page-scoped save does not take', () => {
  it('reads a file whose offsets are off as a whole', async () => {
    const shifted = Buffer.concat([Buffer.from('leading bytes\n'), await makeDoc(false)])
    const path = write(shifted)
    expect(() => new PdfFileReader(path)).toThrow(UnsupportedPdfStructure)
    expect((await pageScopedSource(path, 1)).pageIndex).toBe(1)
  })

  it('saves a file with a damaged cross-reference table through the whole document', async () => {
    const bytes = Buffer.from(await makeDoc(false))
    const at = bytes.lastIndexOf('startxref')
    const damaged = Buffer.concat([bytes.subarray(0, at), Buffer.from('startxref\n7\n%%EOF\n')])
    const path = write(damaged)
    expect(await pageScopedSource(path, 1)).toEqual({
      bytes: new Uint8Array(damaged),
      pageIndex: 1,
    })

    await savePdfToPath(
      path,
      path,
      request(path, { textEdits: [edit(1, 'Line bravo', 'Line delta')] }),
    )
    const saved = new Uint8Array(readFileSync(path))
    expect(await pageText(saved, 1)).toContain('Line delta')
  })
})
