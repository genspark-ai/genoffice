/**
 * A JPEG wrapped in transport filters (ReportLab writes ASCII85Decode +
 * DCTDecode, some producers FlateDecode + DCTDecode) still embeds as the JPEG
 * itself. Re-encoding its pixels as PNG made a 15 MB PDF of photos a 99 MB
 * .docx that took the editor seconds to open.
 */
import { deflateSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { extractPage, isJpegFilterChain, withPdfDocument } from '../src/extract'
import { tinyJpeg } from './helpers/fixtures'
import { loadPdfium } from './helpers/wasm'

/** one page drawing an 8×8 JPEG stored under `filters` (the encoded bytes given) */
async function wrappedJpegPdf(filters: string[], encoded: Uint8Array): Promise<Uint8Array> {
  const {
    PDFDocument,
    concatTransformationMatrix,
    drawObject,
    popGraphicsState,
    pushGraphicsState,
  } = await import('pdf-lib')
  const doc = await PDFDocument.create()
  const page = doc.addPage([612, 792])
  const imgRef = doc.context.register(
    doc.context.stream(encoded, {
      Type: 'XObject',
      Subtype: 'Image',
      Width: 8,
      Height: 8,
      ColorSpace: 'DeviceRGB',
      BitsPerComponent: 8,
      Filter: filters,
    }),
  )
  const name = page.node.newXObject('Image', imgRef)
  page.pushOperators(
    pushGraphicsState(),
    concatTransformationMatrix(140, 0, 0, 140, 236, 500),
    drawObject(name),
    popGraphicsState(),
  )
  return doc.save({ useObjectStreams: false })
}

const hex = (bytes: Uint8Array): Uint8Array =>
  new TextEncoder().encode(Buffer.from(bytes).toString('hex') + '>')

describe('JPEGs under transport filters', () => {
  it('recognizes the chains that leave a JPEG underneath', () => {
    expect(isJpegFilterChain(['DCTDecode'])).toBe(true)
    expect(isJpegFilterChain(['ASCII85Decode', 'DCTDecode'])).toBe(true)
    expect(isJpegFilterChain(['A85', 'Fl', 'DCT'])).toBe(true)
    expect(isJpegFilterChain(['FlateDecode'])).toBe(false)
    expect(isJpegFilterChain(['DCTDecode', 'FlateDecode'])).toBe(false)
    expect(isJpegFilterChain(['JBIG2Decode', 'DCTDecode'])).toBe(false)
    expect(isJpegFilterChain([])).toBe(false)
  })

  for (const [label, filters, encode] of [
    ['ASCIIHex', ['ASCIIHexDecode', 'DCTDecode'], hex],
    ['Flate', ['FlateDecode', 'DCTDecode'], (b: Uint8Array) => new Uint8Array(deflateSync(b))],
  ] as const) {
    it(`embeds the JPEG itself under ${label}`, async () => {
      const m = await loadPdfium()
      const jpeg = tinyJpeg()
      const pdf = await wrappedJpegPdf([...filters], encode(jpeg))
      const page = withPdfDocument(m, pdf, (doc) => extractPage(m, doc, 0))
      expect(page.images).toHaveLength(1)
      const img = page.images[0]!
      expect(img.mime).toBe('image/jpeg')
      expect(Buffer.from(img.data).equals(Buffer.from(jpeg))).toBe(true)
      expect([img.pixelWidth, img.pixelHeight]).toEqual([8, 8])
    })
  }
})
