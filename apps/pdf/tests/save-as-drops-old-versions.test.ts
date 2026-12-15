import { mkdtempSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFDocument, PDFName, StandardFonts } from 'pdf-lib'
import { describe, expect, it } from 'vitest'
import { PdfFileReader } from '../src/main/pdf-file-reader'
import { editPdfFile, savePdfToPath, setPageSizeIn } from '../src/main/save-pdf'
import type { SavePdfRequest } from '../src/shared/ipc'

async function makeDoc(
  useObjectStreams: boolean,
  signed: 'no' | 'announced' | 'unannounced' = 'no',
): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const font = await doc.embedFont(StandardFonts.Helvetica)
  for (let i = 0; i < 6; i++) {
    doc.addPage([400 + i, 300]).drawText(`Page ${i}`, { x: 50, y: 200, size: 14, font })
  }
  if (signed === 'announced') {
    doc.catalog.set(PDFName.of('AcroForm'), doc.context.obj({ Fields: [], SigFlags: 3 }))
  }
  if (signed === 'unannounced') {
    // a stream: like a real signature, it is never packed into an object stream
    const signature = doc.context.stream('', { Type: 'Sig', ByteRange: [0, 10, 20, 30] })
    doc.catalog.set(PDFName.of('Signature'), doc.context.register(signature))
  }
  return doc.save({ useObjectStreams })
}

function write(bytes: Uint8Array): string {
  const path = join(mkdtempSync(join(tmpdir(), 'gen-pdf-saveas-')), 'doc.pdf')
  writeFileSync(path, bytes)
  return path
}

async function resizeEveryPage(path: string, times: number, from = 0): Promise<void> {
  for (let i = from; i < from + times; i++) {
    await editPdfFile(path, (doc) => setPageSizeIn(doc, 500 + i, 700 + i))
  }
}

function replaced(path: string): number {
  const reader = new PdfFileReader(path)
  try {
    return reader.replacedBytes
  } finally {
    reader.close()
  }
}

const startsWithFile = (path: string, prefix: string): boolean => {
  const head = readFileSync(prefix)
  return readFileSync(path).subarray(0, head.length).equals(head)
}

const request = (path: string): SavePdfRequest => ({
  path,
  markups: [],
  drawings: [],
  formValues: [],
  stamps: [],
})

async function pageWidths(path: string): Promise<number[]> {
  const doc = await PDFDocument.load(new Uint8Array(readFileSync(path)), { updateMetadata: false })
  return doc.getPages().map((page) => Math.round(page.getWidth()))
}

describe.each([false, true])('Save As of a file saved many times (object streams: %s)', (os) => {
  it('counts the versions that later saves replaced', async () => {
    const path = write(await makeDoc(os))
    const first = statSync(path).size
    expect(replaced(path)).toBe(0)
    await resizeEveryPage(path, 1)
    expect(replaced(path)).toBe(0)
    await resizeEveryPage(path, 1, 1)
    const afterTwo = replaced(path)
    expect(afterTwo).toBeGreaterThan(0)
    // only the first of the two saves can have been replaced
    expect(afterTwo).toBeLessThan((statSync(path).size - first) / 2)
    await resizeEveryPage(path, 1, 2)
    expect(replaced(path)).toBeGreaterThan(afterTwo * 1.8)
  })

  it('writes the copy without the replaced versions', async () => {
    const path = write(await makeDoc(os))
    await resizeEveryPage(path, 8)
    const copy = join(mkdtempSync(join(tmpdir(), 'gen-pdf-saveas-')), 'copy.pdf')
    await savePdfToPath(path, copy, request(path))
    expect(replaced(copy)).toBe(0)
    expect(statSync(copy).size).toBeLessThan(statSync(path).size)
    expect(await pageWidths(copy)).toEqual(await pageWidths(path))
  })

  it('keeps appending on a plain save', async () => {
    const path = write(await makeDoc(os))
    await resizeEveryPage(path, 8)
    const before = join(mkdtempSync(join(tmpdir(), 'gen-pdf-saveas-')), 'before.pdf')
    writeFileSync(before, readFileSync(path))
    await savePdfToPath(path, path, { ...request(path), rotations: [{ pageIndex: 0, delta: 90 }] })
    expect(startsWithFile(path, before)).toBe(true)
  })

  it('copies a file saved once as it is', async () => {
    const path = write(await makeDoc(os))
    await resizeEveryPage(path, 1)
    const copy = join(mkdtempSync(join(tmpdir(), 'gen-pdf-saveas-')), 'copy.pdf')
    await savePdfToPath(path, copy, request(path))
    expect(startsWithFile(copy, path)).toBe(true)
  })

  it.each(['announced', 'unannounced'] as const)(
    'leaves a file with an %s signature as it is',
    async (signed) => {
      const path = write(await makeDoc(os, signed))
      await resizeEveryPage(path, 8)
      const copy = join(mkdtempSync(join(tmpdir(), 'gen-pdf-saveas-')), 'copy.pdf')
      await savePdfToPath(path, copy, request(path))
      expect(startsWithFile(copy, path)).toBe(true)
    },
  )
})
