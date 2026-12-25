import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { deflateSync } from 'node:zlib'
import { afterAll, describe, expect, it } from 'vitest'
import { PDFArray, PDFDict, PDFDocument, PDFName, PDFRef } from 'pdf-lib'
import { applySaveRequest, savePdfToPath } from '../src/main/save-pdf'
import { renderSavedStamp, turnRgba } from '../src/main/stamp-picture'
import type { DrawingInput, SavePdfRequest } from '../src/shared/ipc'

const request = (over: Partial<SavePdfRequest> = {}): SavePdfRequest => ({
  path: '/tmp/test.pdf',
  markups: [],
  drawings: [],
  formValues: [],
  stamps: [],
  ...over,
})

function crc32(bytes: Uint8Array): number {
  let c = ~0
  for (const b of bytes) {
    c ^= b
    for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1))
  }
  return ~c >>> 0
}

function chunk(type: string, data: Uint8Array): Buffer {
  const body = Buffer.concat([Buffer.from(type, 'ascii'), data])
  const out = Buffer.alloc(body.length + 8)
  out.writeUInt32BE(data.length, 0)
  body.copy(out, 4)
  out.writeUInt32BE(crc32(body), body.length + 4)
  return out
}

/** A 2x2 PNG: red and green on top, blue and a clear pixel below */
function quadrantPng(topLeftAlpha = 255): string {
  const header = Buffer.alloc(13)
  header.writeUInt32BE(2, 0)
  header.writeUInt32BE(2, 4)
  header.set([8, 6, 0, 0, 0], 8)
  const rows = Buffer.from([
    ...[0, 255, 0, 0, topLeftAlpha, 0, 255, 0, 255],
    ...[0, 0, 0, 255, 255, 0, 0, 0, 0],
  ])
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', header),
    chunk('IDAT', deflateSync(rows)),
    chunk('IEND', new Uint8Array()),
  ]).toString('base64')
}

const RECT: [number, number, number, number] = [100, 500, 300, 700]
const seal = (over: Partial<DrawingInput> = {}): DrawingInput =>
  ({ kind: 'image', pageIndex: 0, image: quadrantPng(), rect: RECT, ...over }) as DrawingInput

async function stampedPdf(rotate = 0): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  doc.addPage([612, 792])
  const { bytes } = await applySaveRequest(
    await doc.save({ useObjectStreams: false }),
    request({
      drawings: [seal()],
      ...(rotate ? { rotations: [{ pageIndex: 0, delta: rotate }] } : {}),
    }),
  )
  return bytes
}

async function stampOf(bytes: Uint8Array): Promise<{ objNum: number; rect: number[] }[]> {
  const doc = await PDFDocument.load(bytes)
  const annots = doc.getPage(0).node.lookupMaybe(PDFName.of('Annots'), PDFArray)
  if (!annots) return []
  return Array.from({ length: annots.size() }, (_, i) => {
    const rect = annots.lookup(i, PDFDict).lookup(PDFName.of('Rect'), PDFArray)
    return {
      objNum: (annots.get(i) as PDFRef).objectNumber,
      rect: rect.asArray().map((v) => Number(String(v))),
    }
  })
}

async function imageCount(bytes: Uint8Array): Promise<number> {
  const doc = await PDFDocument.load(bytes)
  return doc.context
    .enumerateIndirectObjects()
    .filter(
      ([, o]) =>
        'dict' in o &&
        (o.dict as PDFDict).get(PDFName.of('Subtype')) === PDFName.of('Image') &&
        !(o.dict as PDFDict).has(PDFName.of('Decode')) &&
        (o.dict as PDFDict).get(PDFName.of('ColorSpace')) !== PDFName.of('DeviceGray'),
    ).length
}

const px = (p: { width: number; rgba: Uint8Array }, x: number, y: number): number[] => [
  ...p.rgba.subarray((y * p.width + x) * 4, (y * p.width + x) * 4 + 4),
]

describe('renderSavedStamp', () => {
  it('draws the stamp alone, upright, on a clear ground', async () => {
    const bytes = await stampedPdf()
    const [stamp] = await stampOf(bytes)
    const picture = await renderSavedStamp(bytes, {
      annot: { pageIndex: 0, objNum: stamp!.objNum, subtype: 'stamp', rect: RECT },
      pxSize: 40,
      rotate: 0,
    })
    expect([picture!.width, picture!.height]).toEqual([40, 40])
    expect(px(picture!, 5, 5)).toEqual([255, 0, 0, 255])
    expect(px(picture!, 34, 5)).toEqual([0, 255, 0, 255])
    expect(px(picture!, 5, 34)).toEqual([0, 0, 255, 255])
    expect(px(picture!, 34, 34)[3]).toBe(0)
  })

  it('hands back a translucent pixel with its colour at full strength', async () => {
    const doc = await PDFDocument.create()
    doc.addPage([612, 792])
    const { bytes } = await applySaveRequest(
      await doc.save({ useObjectStreams: false }),
      request({ drawings: [seal({ image: quadrantPng(128) })] }),
    )
    const [stamp] = await stampOf(bytes)
    const picture = await renderSavedStamp(bytes, {
      annot: { pageIndex: 0, objNum: stamp!.objNum, subtype: 'stamp', rect: RECT },
      pxSize: 40,
      rotate: 0,
    })
    const [r, g, b, a] = px(picture!, 5, 5)
    expect([g, b]).toEqual([0, 0])
    expect(a).toBeGreaterThan(120)
    expect(a).toBeLessThan(136)
    expect(r).toBeGreaterThan(250)
  })

  it('shows a stamp on a turned page the way the page shows it', async () => {
    const bytes = await stampedPdf(90)
    const [stamp] = await stampOf(bytes)
    const picture = await renderSavedStamp(bytes, {
      annot: { pageIndex: 0, objNum: stamp!.objNum, subtype: 'stamp', rect: RECT },
      pxSize: 40,
      rotate: 0,
    })
    expect(px(picture!, 5, 5)).toEqual([255, 0, 0, 255])
    expect(px(picture!, 34, 5)).toEqual([0, 255, 0, 255])
    expect(px(picture!, 5, 34)).toEqual([0, 0, 255, 255])
  })

  it('finds the stamp by its rect when the object number is stale', async () => {
    const bytes = await stampedPdf()
    const picture = await renderSavedStamp(bytes, {
      annot: { pageIndex: 0, objNum: 9999, subtype: 'stamp', rect: RECT },
      pxSize: 20,
      rotate: 0,
    })
    expect(picture).not.toBeNull()
    expect(
      await renderSavedStamp(bytes, {
        annot: { pageIndex: 0, objNum: 9999, subtype: 'stamp', rect: [0, 0, 10, 10] },
        pxSize: 20,
        rotate: 0,
      }),
    ).toBeNull()
  })
})

describe('turnRgba', () => {
  it('turns clockwise', () => {
    const a = [1, 1, 1, 1]
    const b = [2, 2, 2, 2]
    const turned = turnRgba(new Uint8Array([...a, ...b]), 2, 1, 1)
    expect([turned.width, turned.height]).toEqual([1, 2])
    expect([...turned.rgba]).toEqual([...a, ...b])
    expect([...turnRgba(new Uint8Array([...a, ...b]), 2, 1, 2).rgba]).toEqual([...b, ...a])
    expect([...turnRgba(new Uint8Array([...a, ...b]), 2, 1, 3).rgba]).toEqual([...b, ...a])
  })
})

describe('a saved stamp moved or resized', () => {
  const dirs: string[] = []
  afterAll(async () => {
    for (const dir of dirs) await rm(dir, { recursive: true, force: true })
  })

  it('changes only the rect of the annotation in the file', async () => {
    const bytes = await stampedPdf()
    const [stamp] = await stampOf(bytes)
    const moved: [number, number, number, number] = [50, 400, 350, 700]
    const { bytes: out } = await applySaveRequest(
      bytes,
      request({ drawings: [seal({ rect: moved, saved: { objNum: stamp!.objNum, rect: RECT } })] }),
    )
    expect((await stampOf(out)).map((s) => s.rect)).toEqual([moved])
    expect(await imageCount(out)).toBe(await imageCount(bytes))
  })

  it('still finds the stamp after the objects were renumbered', async () => {
    const bytes = await stampedPdf()
    const moved: [number, number, number, number] = [50, 400, 350, 700]
    const { bytes: out } = await applySaveRequest(
      bytes,
      request({ drawings: [seal({ rect: moved, saved: { objNum: 9999, rect: RECT } })] }),
    )
    expect((await stampOf(out)).map((s) => s.rect)).toEqual([moved])
  })

  it('writes nothing new when the stamp is gone, and says which move was not made', async () => {
    const bytes = await stampedPdf()
    const [stamp] = await stampOf(bytes)
    const { bytes: out, skippedStampMoves } = await applySaveRequest(
      bytes,
      request({
        drawings: [seal({ saved: { objNum: 9999, rect: [0, 0, 10, 10] } })],
      }),
    )
    expect((await stampOf(out)).map((s) => s.rect)).toEqual([RECT])
    expect(await imageCount(out)).toBe(await imageCount(bytes))
    expect(skippedStampMoves).toMatchObject([{ pageIndex: 0, rect: [0, 0, 10, 10] }])
    expect(skippedStampMoves[0]!.reason).not.toBe('')
    const made = await applySaveRequest(
      bytes,
      request({ drawings: [seal({ saved: { objNum: stamp!.objNum, rect: RECT } })] }),
    )
    expect(made.skippedStampMoves).toEqual([])
  })

  it('reports a move it could not make on the appending save too', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'saved-stamp-'))
    dirs.push(dir)
    const source = join(dir, 'in.pdf')
    await writeFile(source, await stampedPdf())
    const skips = await savePdfToPath(
      source,
      join(dir, 'out.pdf'),
      request({ drawings: [seal({ saved: { objNum: 9999, rect: [0, 0, 10, 10] } })] }),
    )
    expect(skips.skippedStampMoves).toMatchObject([{ pageIndex: 0, rect: [0, 0, 10, 10] }])
  })

  it('finds a stamp an earlier save moved at the rect that save wrote', async () => {
    const bytes = await stampedPdf()
    const [stamp] = await stampOf(bytes)
    const moved: [number, number, number, number] = [50, 400, 350, 700]
    const { bytes: afterMove } = await applySaveRequest(
      bytes,
      request({ drawings: [seal({ rect: moved, saved: { objNum: stamp!.objNum, rect: RECT } })] }),
    )
    const stale = { pageIndex: 0, objNum: stamp!.objNum, subtype: 'stamp' as const }
    const kept = await applySaveRequest(
      afterMove,
      request({ annotDeletes: [{ ...stale, rect: RECT }] }),
    )
    expect(await stampOf(kept.bytes)).toHaveLength(1)
    const gone = await applySaveRequest(
      afterMove,
      request({ annotDeletes: [{ ...stale, rect: moved }] }),
    )
    expect(await stampOf(gone.bytes)).toEqual([])
  })

  it('is appended to the file as a change of that one annotation', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'saved-stamp-'))
    dirs.push(dir)
    const source = join(dir, 'in.pdf')
    const target = join(dir, 'out.pdf')
    const bytes = await stampedPdf()
    await writeFile(source, bytes)
    const [stamp] = await stampOf(bytes)
    const moved: [number, number, number, number] = [50, 400, 350, 700]
    await savePdfToPath(
      source,
      target,
      request({ drawings: [seal({ rect: moved, saved: { objNum: stamp!.objNum, rect: RECT } })] }),
    )
    const out = new Uint8Array(await readFile(target))
    expect(Buffer.from(out.subarray(0, bytes.length)).equals(Buffer.from(bytes))).toBe(true)
    expect(out.length - bytes.length).toBeLessThan(600)
    expect((await stampOf(out)).map((s) => s.rect)).toEqual([moved])
  })

  it('goes with a stamp that is deleted in the same save', async () => {
    const bytes = await stampedPdf()
    const [stamp] = await stampOf(bytes)
    const { bytes: out } = await applySaveRequest(
      bytes,
      request({
        annotDeletes: [{ pageIndex: 0, objNum: stamp!.objNum, subtype: 'stamp', rect: RECT }],
      }),
    )
    expect(await stampOf(out)).toEqual([])
  })
})
