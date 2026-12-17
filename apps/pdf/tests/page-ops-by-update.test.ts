import { mkdtempSync, readFileSync as readBuffer, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFDocument, StandardFonts } from 'pdf-lib'
import { describe, expect, it } from 'vitest'
import {
  cropPagesBytes,
  cropPagesIn,
  editPdfFile,
  insertPdfBytes,
  insertPdfIn,
  loadPdfFile,
  replacePagesBytes,
  replacePagesIn,
  setPageSizeBytes,
  setPageSizeIn,
} from '../src/main/save-pdf'

const readFileSync = (path: string): Uint8Array => new Uint8Array(readBuffer(path))

/** Pages told apart by their width; odd pages are turned sideways */
async function makeDoc(
  pages: number,
  base: number,
  useObjectStreams: boolean,
): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const font = await doc.embedFont(StandardFonts.Helvetica)
  for (let i = 0; i < pages; i++) {
    const page = doc.addPage([base + i, 300])
    page.drawText(`Page ${i}`, { x: 50, y: 200, size: 14, font })
    if (i % 2 === 1) page.node.set(page.doc.context.obj('Rotate'), page.doc.context.obj(90))
  }
  return doc.save({ useObjectStreams })
}

function write(bytes: Uint8Array): string {
  const path = join(mkdtempSync(join(tmpdir(), 'gen-pdf-pageops-')), 'doc.pdf')
  writeFileSync(path, bytes)
  return path
}

const round = (box: { x: number; y: number; width: number; height: number }): number[] =>
  [box.x, box.y, box.width, box.height].map((n) => Math.round(n * 100) / 100)

async function shape(bytes: Uint8Array) {
  const doc = await PDFDocument.load(bytes, { updateMetadata: false })
  return doc.getPages().map((page) => ({
    media: round(page.getMediaBox()),
    crop: round(page.getCropBox()),
    rotation: page.getRotation().angle,
    streams: page.node.Contents() ? 1 : 0,
  }))
}

function startsWith(bytes: Uint8Array, prefix: Uint8Array): boolean {
  return (
    bytes.length > prefix.length && Buffer.from(bytes.subarray(0, prefix.length)).equals(prefix)
  )
}

describe.each([
  ['a cross-reference table', false],
  ['object streams', true],
])('page operations on a file with %s', (_name, useObjectStreams) => {
  it('Page size: every page as the whole-document rewrite makes it, appended', async () => {
    const source = await makeDoc(6, 400, useObjectStreams)
    const path = write(source)
    await editPdfFile(path, (doc) => setPageSizeIn(doc, 595.28, 841.89))
    const written = readFileSync(path)
    expect(startsWith(written, source)).toBe(true)
    expect(await shape(written)).toEqual(
      await shape(await setPageSizeBytes(source, 595.28, 841.89)),
    )
  })

  it('Crop: the chosen pages as the whole-document rewrite makes them, appended', async () => {
    const source = await makeDoc(6, 400, useObjectStreams)
    const path = write(source)
    const rect = { l: 0.1, t: 0.2, r: 0.9, b: 0.7 }
    await editPdfFile(path, (doc) => cropPagesIn(doc, [1, 4], rect))
    const written = readFileSync(path)
    expect(startsWith(written, source)).toBe(true)
    expect(written.length - source.length).toBeLessThan(2000)
    expect(await shape(written)).toEqual(await shape(await cropPagesBytes(source, [1, 4], rect)))
  })

  it('Insert PDF: the other file pages land after the anchor, appended', async () => {
    const source = await makeDoc(6, 400, useObjectStreams)
    const other = await makeDoc(3, 700, !useObjectStreams)
    const path = write(source)
    const otherPath = write(other)
    const count = await editPdfFile(path, async (doc) =>
      insertPdfIn(doc, await loadPdfFile(otherPath), 1),
    )
    expect(count).toBe(3)
    const written = readFileSync(path)
    expect(startsWith(written, source)).toBe(true)
    const whole = await insertPdfBytes(source, other, 1)
    expect(await shape(written)).toEqual(await shape(whole.merged))
    expect((await shape(written)).map((page) => page.media[2])).toEqual([
      400, 401, 700, 701, 702, 402, 403, 404, 405,
    ])
  })

  it('Replace pages: the chosen pages give way to the other file, appended', async () => {
    const source = await makeDoc(6, 400, useObjectStreams)
    const other = await makeDoc(2, 700, useObjectStreams)
    const path = write(source)
    const src = await PDFDocument.load(other, { updateMetadata: false })
    const counts = await editPdfFile(path, (doc) => replacePagesIn(doc, src, [2, 3]))
    expect(counts).toEqual({ removed: 2, inserted: 2 })
    const written = readFileSync(path)
    expect(startsWith(written, source)).toBe(true)
    const whole = await replacePagesBytes(source, other, [2, 3])
    expect(await shape(written)).toEqual(await shape(whole.merged))
    expect((await shape(written)).map((page) => page.media[2])).toEqual([
      400, 401, 700, 701, 404, 405,
    ])
  })

  it('a second change extends the first', async () => {
    const source = await makeDoc(6, 400, useObjectStreams)
    const path = write(source)
    await editPdfFile(path, (doc) => cropPagesIn(doc, [0], { l: 0, t: 0, r: 0.5, b: 0.5 }))
    const first = readFileSync(path)
    await editPdfFile(path, (doc) => setPageSizeIn(doc, 612, 792))
    const second = readFileSync(path)
    expect(startsWith(second, first)).toBe(true)
    expect((await shape(second)).every((page) => page.streams === 1)).toBe(true)
    expect((await shape(second))[0]!.media.slice(2)).toEqual([612, 792])
  })
})

describe('a file that cannot be changed by an update', () => {
  it('an operation that fails leaves the file as it was', async () => {
    const source = await makeDoc(3, 400, false)
    const path = write(source)
    await expect(
      editPdfFile(path, (doc) => cropPagesIn(doc, [0], { l: 0.5, t: 0.5, r: 0.5, b: 0.5 })),
    ).rejects.toThrow('empty crop rect')
    expect(Buffer.from(readFileSync(path)).equals(Buffer.from(source))).toBe(true)
  })
})
