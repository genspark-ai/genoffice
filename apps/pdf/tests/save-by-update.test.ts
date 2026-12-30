import { chmodSync, mkdtempSync, readFileSync as readBuffer, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFArray, PDFDict, PDFDocument, PDFName, PDFRef, StandardFonts } from 'pdf-lib'
import { describe, expect, it } from 'vitest'
import { openFileBackedDocument } from '../src/main/file-backed-document'
import { applySaveRequest, savePdfToPath } from '../src/main/save-pdf'
import type { SavePdfRequest } from '../src/shared/ipc'

const readFileSync = (path: string): Uint8Array => new Uint8Array(readBuffer(path))
const PAGES = 6
// 1x1 red PNG
const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg=='

const MARK: [number, number, number, number] = [300, 10, 380, 40]

/** Six pages told apart by their width */
async function makeDoc(useObjectStreams: boolean): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const font = await doc.embedFont(StandardFonts.Helvetica)
  for (let i = 0; i < PAGES; i++) {
    doc.addPage([400 + i, 300]).drawText(`Page ${i}`, { x: 50, y: 200, size: 14, font })
  }
  doc.setTitle('Before')
  return doc.save({ useObjectStreams })
}

const request = (path: string, over: Partial<SavePdfRequest>): SavePdfRequest => ({
  path,
  markups: [],
  drawings: [],
  formValues: [],
  stamps: [],
  ...over,
})

function write(bytes: Uint8Array): string {
  const path = join(mkdtempSync(join(tmpdir(), 'gen-pdf-update-')), 'doc.pdf')
  writeFileSync(path, bytes)
  return path
}

interface Shape {
  pages: { width: number; rotation: number; annots: string[]; streams: number }[]
  title: string | undefined
  bookmarks: string[]
  attachments: number
}

async function shape(bytes: Uint8Array): Promise<Shape> {
  const doc = await PDFDocument.load(bytes, { updateMetadata: false })
  const bookmarks: string[] = []
  const outlines = doc.catalog.lookupMaybe(PDFName.of('Outlines'), PDFDict)
  let item = outlines?.lookupMaybe(PDFName.of('First'), PDFDict)
  while (item) {
    bookmarks.push(String(item.lookup(PDFName.of('Title'))))
    item = item.lookupMaybe(PDFName.of('Next'), PDFDict)
  }
  const names = doc.catalog.lookupMaybe(PDFName.of('Names'), PDFDict)
  const files = names
    ?.lookupMaybe(PDFName.of('EmbeddedFiles'), PDFDict)
    ?.lookupMaybe(PDFName.of('Names'), PDFArray)
  return {
    pages: doc.getPages().map((page) => {
      const annots = page.node.lookupMaybe(PDFName.of('Annots'), PDFArray)
      const contents = page.node.lookup(PDFName.of('Contents'))
      return {
        width: page.getWidth(),
        rotation: page.getRotation().angle,
        annots: Array.from({ length: annots?.size() ?? 0 }, (_, i) =>
          String(annots!.lookup(i, PDFDict).get(PDFName.of('Subtype'))),
        ),
        streams: contents instanceof PDFArray ? contents.size() : 1,
      }
    }),
    title: doc.getTitle(),
    bookmarks,
    attachments: (files?.size() ?? 0) / 2,
  }
}

const startsWith = (bytes: Uint8Array, prefix: Uint8Array): boolean =>
  bytes.length >= prefix.length && Buffer.compare(bytes.subarray(0, prefix.length), prefix) === 0

const highlight = (pageIndex: number): SavePdfRequest['markups'][number] => ({
  pageIndex,
  type: 'highlight',
  color: [1, 1, 0],
  quads: [[50, 214, 120, 214, 50, 196, 120, 196]],
})

const CASES: [string, Partial<SavePdfRequest>][] = [
  ['a highlight', { markups: [highlight(2)] }],
  ['a rotation', { rotations: [{ pageIndex: 1, delta: 90 }] }],
  ['a removed page', { deletedPages: [3] }],
  ['a new page order', { pageOrder: [5, 4, 3, 2, 1, 0] }],
  ['removed pages in a new order', { deletedPages: [0, 4], pageOrder: [5, 1, 3, 2] }],
  ['document properties', { metadata: { title: 'After' } }],
  [
    'bookmarks',
    {
      outline: [
        { title: 'One', pageIndex: 0 },
        { title: 'Two', pageIndex: 4, children: [{ title: 'Inner', pageIndex: 5 }] },
      ],
    },
  ],
  ['a stamp', { stamps: [{ pageIndex: 0, image: PNG, rect: [10, 10, 60, 60] }] }],
  [
    'an attachment',
    {
      attachments: { add: [{ name: 'a.txt', bytesBase64: Buffer.from('hi').toString('base64') }] },
    },
  ],
  [
    'several kinds at once',
    {
      markups: [highlight(0), highlight(5)],
      rotations: [{ pageIndex: 5, delta: 180 }],
      deletedPages: [2],
      metadata: { title: 'Mixed' },
    },
  ],
]

describe.each([
  ['cross-reference stream', true],
  ['cross-reference table', false],
])('object edits on a file with a %s', (_name, useObjectStreams) => {
  it.each(CASES)('%s is appended and reads as a full rewrite does', async (_case, over) => {
    const source = await makeDoc(useObjectStreams)
    const path = write(source)
    const target = join(path, '..', 'out.pdf')
    await savePdfToPath(path, target, request(path, over))
    const written = readFileSync(target)
    expect(startsWith(written, source)).toBe(true)
    expect(written.length).toBeGreaterThan(source.length)
    const rewritten = await applySaveRequest(source, request(path, over))
    expect(await shape(written)).toEqual(await shape(rewritten.bytes))
  })

  it('removes a saved annotation by its recorded identity', async () => {
    const plain = await makeDoc(useObjectStreams)
    const seedPath = write(plain)
    const marked = join(seedPath, '..', 'marked.pdf')
    await savePdfToPath(
      seedPath,
      marked,
      request(seedPath, { markups: [highlight(2), highlight(3)] }),
    )
    const doc = await PDFDocument.load(readFileSync(marked), { updateMetadata: false })
    const annots = doc.getPage(2).node.lookup(PDFName.of('Annots'), PDFArray)
    const ref = annots.get(0) as PDFRef
    const rect = annots.lookup(0, PDFDict).lookup(PDFName.of('Rect'), PDFArray)
    const target = join(seedPath, '..', 'out.pdf')
    await savePdfToPath(
      marked,
      target,
      request(marked, {
        annotDeletes: [
          {
            pageIndex: 2,
            objNum: ref.objectNumber,
            subtype: 'highlight',
            rect: rect.asArray().map((n) => Number(String(n))) as [number, number, number, number],
          },
        ],
      }),
    )
    const written = readFileSync(target)
    expect(startsWith(written, readFileSync(marked))).toBe(true)
    const after = await shape(written)
    expect(after.pages[2]!.annots).toEqual([])
    expect(after.pages[3]!.annots).toEqual(['/Highlight'])
  })

  it('a request that changes nothing leaves the bytes as they are', async () => {
    const source = await makeDoc(useObjectStreams)
    const path = write(source)
    const target = join(path, '..', 'out.pdf')
    await savePdfToPath(path, target, request(path, {}))
    expect(Buffer.compare(readFileSync(target), source)).toBe(0)
  })

  it('a second save extends the first', async () => {
    const source = await makeDoc(useObjectStreams)
    const path = write(source)
    await savePdfToPath(path, path, request(path, { rotations: [{ pageIndex: 0, delta: 90 }] }))
    const first = readFileSync(path)
    await savePdfToPath(path, path, request(path, { deletedPages: [5], markups: [highlight(1)] }))
    const second = readFileSync(path)
    expect(startsWith(second, first)).toBe(true)
    const after = await shape(second)
    expect(after.pages.map((p) => p.width)).toEqual([400, 401, 402, 403, 404])
    expect(after.pages[0]!.rotation).toBe(90)
    expect(after.pages[1]!.annots).toEqual(['/Highlight'])
  })

  it('reads only what an edit touches', async () => {
    const path = write(await makeDoc(useObjectStreams))
    const document = openFileBackedDocument(path)
    try {
      const page = document.doc.getPage(4)
      expect(document.changes()).toEqual([])
      page.setRotation({ type: 'degrees', angle: 90 } as Parameters<typeof page.setRotation>[0])
      expect(document.changes().map((c) => c.ref)).toEqual([page.ref])
    } finally {
      document.close()
    }
  })
})

// Windows refuses to replace a file that carries the read-only attribute
it.skipIf(process.platform === 'win32').each([
  ['an object edit', { rotations: [{ pageIndex: 0, delta: 90 }] }],
  ['a page content edit', { imageEdits: [{ kind: 'deleteImage', pageIndex: 0, oldRect: MARK }] }],
] as [string, Partial<SavePdfRequest>][])(
  '%s saves over a read-only file, as a full rewrite does',
  async (_case, over) => {
    const doc = await PDFDocument.create()
    const page = doc.addPage([400, 300])
    page.drawImage(await doc.embedPng(PNG), {
      x: MARK[0],
      y: MARK[1],
      width: MARK[2] - MARK[0],
      height: MARK[3] - MARK[1],
    })
    const source = await doc.save({ useObjectStreams: false })
    const path = write(source)
    chmodSync(path, 0o444)
    await savePdfToPath(path, path, request(path, over))
    const written = readFileSync(path)
    expect(startsWith(written, source)).toBe(true)
    expect(written.length).toBeGreaterThan(source.length)
  },
)

it('pages that do not exist yet still take the full rewrite', async () => {
  const source = await makeDoc(true)
  const path = write(source)
  const target = join(path, '..', 'out.pdf')
  await savePdfToPath(
    path,
    target,
    request(path, { blankPages: [{ pageIndex: PAGES, width: 300, height: 300 }] }),
  )
  const written = readFileSync(target)
  expect(startsWith(written, source)).toBe(false)
  expect((await shape(written)).pages).toHaveLength(PAGES + 1)
})
