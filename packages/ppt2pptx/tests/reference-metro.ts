// The TypeScript implementation the Rust port (packages/core-wasm/rust/src/ppt) replaced:
// src/metro.ts as it was, kept for the differential tests.
import { Inflate } from 'fflate'

/** a metroBlob part is a few KB of shape XML; anything past this is a decompression bomb */
const MAX_METRO_PART_BYTES = 16 * 1024 * 1024

function inflateWithinCap(data: Uint8Array, max: number): Uint8Array {
  const chunks: Uint8Array[] = []
  let total = 0
  const stream = new Inflate((chunk) => {
    total += chunk.length
    if (total > max) throw new RangeError('metroBlob part is too large')
    chunks.push(chunk)
  })
  stream.push(data, true)
  const out = new Uint8Array(total)
  let at = 0
  for (const chunk of chunks) {
    out.set(chunk, at)
    at += chunk.length
  }
  return out
}

const utf8 = new TextDecoder()

/**
 * PowerPoint 2007+ saves a shape's DrawingML as a metroBlob (OPT 0x03a9), an
 * OPC package whose drs/shapexml.xml carries what the legacy records cannot
 * (a per-paragraph first-line indent, an outline switched off without the
 * legacy fLine flag); its text is blanked, so only geometry is read.
 */

function zipEntry(bytes: Uint8Array, name: string): Uint8Array | null {
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  let eocd = -1
  for (let at = bytes.length - 22; at >= 0 && at >= bytes.length - 22 - 0xffff; at--) {
    if (v.getUint32(at, true) === 0x06054b50) {
      eocd = at
      break
    }
  }
  if (eocd < 0) return null
  const count = v.getUint16(eocd + 10, true)
  let at = v.getUint32(eocd + 16, true)
  for (let i = 0; i < count && at + 46 <= bytes.length; i++) {
    if (v.getUint32(at, true) !== 0x02014b50) return null
    const method = v.getUint16(at + 10, true)
    const compressed = v.getUint32(at + 20, true)
    const nameLength = v.getUint16(at + 28, true)
    const extraLength = v.getUint16(at + 30, true)
    const commentLength = v.getUint16(at + 32, true)
    const local = v.getUint32(at + 42, true)
    const entryName = utf8.decode(bytes.subarray(at + 46, at + 46 + nameLength))
    if (entryName === name) {
      if (local + 30 > bytes.length) return null
      const dataAt = local + 30 + v.getUint16(local + 26, true) + v.getUint16(local + 28, true)
      const data = bytes.subarray(dataAt, dataAt + compressed)
      if (method === 0) return data
      if (method !== 8) return null
      try {
        return inflateWithinCap(data, MAX_METRO_PART_BYTES)
      } catch {
        return null
      }
    }
    at += 46 + nameLength + extraLength + commentLength
  }
  return null
}

/** the per-paragraph marL / indent (EMU) of the blob's text body, when it has one */
export function metroParagraphIndents(
  blob: Uint8Array,
): Array<{ marL?: number; indent?: number }> | null {
  const xml = zipEntry(blob, 'drs/shapexml.xml')
  if (!xml) return null
  const text = utf8.decode(xml)
  const body = /<p:txBody>([\s\S]*?)<\/p:txBody>/.exec(text)?.[1]
  if (!body) return null
  const out: Array<{ marL?: number; indent?: number }> = []
  for (const paragraph of body.split(/<a:p[\s>]/).slice(1)) {
    const pPr = /<a:pPr\b([^>]*)>/.exec(paragraph)?.[1] ?? ''
    const marL = /\bmarL="(-?\d+)"/.exec(pPr)?.[1]
    const indent = /\bindent="(-?\d+)"/.exec(pPr)?.[1]
    out.push({
      ...(marL !== undefined ? { marL: Number(marL) } : {}),
      ...(indent !== undefined ? { indent: Number(indent) } : {}),
    })
  }
  return out
}

/** true when the blob's own outline is `<a:ln><a:noFill/>`; undefined when it says nothing */
export function metroLineHidden(blob: Uint8Array): true | undefined {
  const xml = zipEntry(blob, 'drs/shapexml.xml')
  if (!xml) return undefined
  const spPr = /<p:spPr\b[^>]*>([\s\S]*?)<\/p:spPr>/.exec(utf8.decode(xml))?.[1]
  const ln = spPr && /<a:ln\b[^>]*>([\s\S]*?)<\/a:ln>/.exec(spPr)?.[1]
  return ln && /^\s*<a:noFill\b/.test(ln) ? true : undefined
}
