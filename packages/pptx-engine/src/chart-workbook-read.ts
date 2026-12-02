/** Reads header cells back from a chart's embedded workbook, where a bubble series keeps the name of its size column. */
import { inflateRawSync } from 'node:zlib'

const MAX_PART_BYTES = 16 * 1024 * 1024

function zipEntry(zip: Uint8Array, name: string): string | undefined {
  const buf = Buffer.from(zip.buffer, zip.byteOffset, zip.byteLength)
  const end = buf.lastIndexOf(Buffer.from([0x50, 0x4b, 0x05, 0x06]))
  if (end < 0) return undefined
  const count = buf.readUInt16LE(end + 10)
  let at = buf.readUInt32LE(end + 16)
  for (let i = 0; i < count && at + 46 <= buf.length; i++) {
    if (buf.readUInt32LE(at) !== 0x02014b50) return undefined
    const method = buf.readUInt16LE(at + 10)
    const size = buf.readUInt32LE(at + 20)
    const nameLen = buf.readUInt16LE(at + 28)
    const skip = buf.readUInt16LE(at + 30) + buf.readUInt16LE(at + 32)
    const local = buf.readUInt32LE(at + 42)
    if (buf.toString('utf8', at + 46, at + 46 + nameLen) === name) {
      const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28)
      const data = buf.subarray(start, start + size)
      if (method === 0) return data.toString('utf8')
      return method === 8
        ? inflateRawSync(data, { maxOutputLength: MAX_PART_BYTES }).toString('utf8')
        : undefined
    }
    at += 46 + nameLen + skip
  }
  return undefined
}

const unescape = (s: string): string =>
  s
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')

/** Text of the cells `refs` (A1 style) on the workbook's first sheet; a missing or non-text cell is undefined */
export function workbookCellTexts(xlsx: Uint8Array, refs: string[]): Array<string | undefined> {
  let sheet: string | undefined
  let shared: string[] = []
  try {
    sheet = zipEntry(xlsx, 'xl/worksheets/sheet1.xml')
    const sst = zipEntry(xlsx, 'xl/sharedStrings.xml') ?? ''
    shared = [...sst.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) =>
      unescape([...m[1]!.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((t) => t[1]).join('')),
    )
  } catch {
    return refs.map(() => undefined)
  }
  return refs.map((ref) => {
    const cell = new RegExp(`<c\\b([^>]*\\br="${ref}"[^>]*)>([\\s\\S]*?)</c>`).exec(sheet ?? '')
    if (!cell || cell[1]!.endsWith('/')) return undefined
    const type = /\bt="(\w+)"/.exec(cell[1]!)?.[1]
    if (type === 's') return shared[Number(/<v>(\d+)<\/v>/.exec(cell[2]!)?.[1])]
    if (type === 'inlineStr' || type === 'str') {
      const text = /<(?:t|v)[^>]*>([\s\S]*?)<\/(?:t|v)>/.exec(cell[2]!)?.[1]
      return text == null ? undefined : unescape(text)
    }
    return undefined
  })
}

/** The header cell above each c:bubbleSize range of a chart part, in series order */
export function bubbleSizeHeaderRefs(chartXml: string): Array<string | undefined> {
  return [...chartXml.matchAll(/<c:bubbleSize>([\s\S]*?)<\/c:bubbleSize>/g)].map((m) => {
    const range = /<c:f>[^<]*!\$?([A-Z]+)\$?(\d+)/.exec(m[1]!)
    const row = range ? Number(range[2]) - 1 : 0
    return range && row >= 1 ? `${range[1]}${row}` : undefined
  })
}
