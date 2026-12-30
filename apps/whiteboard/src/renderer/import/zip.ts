const u16 = (bytes: Uint8Array, at: number) => bytes[at] | (bytes[at + 1] << 8)
const u32 = (bytes: Uint8Array, at: number) => (u16(bytes, at) | (u16(bytes, at + 2) << 16)) >>> 0

const END = 0x06054b50
const ENTRY = 0x02014b50
const LOCAL = 0x04034b50
// the end record is the last thing in the file but for a comment of up to 64 KB
const END_REACH = 22 + 0xffff

export const isZip = (bytes: Uint8Array) => bytes.length > 22 && u32(bytes, 0) === LOCAL

/**
 * Raw-deflated bytes unpacked. `budget.room` is the bytes still allowed, and goes down by what
 * is unpacked, kept or not: a small file can unpack to far more than the board would ever read.
 */
export async function inflated(
  packed: Uint8Array,
  budget: { room: number },
): Promise<Uint8Array | undefined> {
  try {
    const reader = new Blob([packed as Uint8Array<ArrayBuffer>])
      .stream()
      .pipeThrough(new DecompressionStream('deflate-raw'))
      .getReader()
    const parts: Uint8Array<ArrayBuffer>[] = []
    for (;;) {
      const { done, value } = await reader.read()
      if (done) break
      budget.room -= value.length
      if (budget.room < 0) {
        await reader.cancel()
        return undefined
      }
      parts.push(value)
    }
    return new Uint8Array(await new Blob(parts).arrayBuffer())
  } catch {
    return undefined
  }
}

/**
 * The entries of a zip archive that are asked for by name, unpacked. One that is missing,
 * encrypted, packed some other way than deflate, or past the budget is left out.
 */
export async function zipEntries(
  bytes: Uint8Array,
  names: readonly string[],
  budget: { room: number },
): Promise<Map<string, Uint8Array>> {
  const found = new Map<string, Uint8Array>()
  let end = bytes.length - 22
  const least = Math.max(0, bytes.length - END_REACH)
  while (end >= least && u32(bytes, end) !== END) end--
  if (end < least) return found
  const count = u16(bytes, end + 10)
  let at = u32(bytes, end + 16)
  const decoder = new TextDecoder()
  for (let index = 0; index < count && at + 46 <= bytes.length; index++) {
    if (u32(bytes, at) !== ENTRY) break
    const nameEnd = at + 46 + u16(bytes, at + 28)
    const name = decoder.decode(bytes.subarray(at + 46, nameEnd))
    const entry = at
    at = nameEnd + u16(bytes, at + 30) + u16(bytes, at + 32)
    if (!names.includes(name) || found.has(name) || u16(bytes, entry + 8) & 1) continue
    const method = u16(bytes, entry + 10)
    const size = u32(bytes, entry + 20)
    const local = u32(bytes, entry + 42)
    if (local + 30 > bytes.length || u32(bytes, local) !== LOCAL) continue
    const from = local + 30 + u16(bytes, local + 26) + u16(bytes, local + 28)
    if (from + size > bytes.length) continue
    const packed = bytes.subarray(from, from + size)
    if (method === 0) {
      budget.room -= size
      if (budget.room >= 0) found.set(name, packed)
    } else if (method === 8) {
      const data = await inflated(packed, budget)
      if (data) found.set(name, data)
    }
  }
  return found
}

let table: Uint32Array | undefined
function crc32(bytes: Uint8Array): number {
  table ??= Uint32Array.from({ length: 256 }, (_, n) => {
    for (let bit = 0; bit < 8; bit++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1
    return n >>> 0
  })
  let crc = 0xffffffff
  for (const byte of bytes) crc = table[(crc ^ byte) & 0xff] ^ (crc >>> 8)
  return (crc ^ 0xffffffff) >>> 0
}

/** A zip archive of the entries, each kept as it is: what they hold is small. */
export function zipped(entries: readonly [name: string, data: Uint8Array][]): Uint8Array {
  const encoder = new TextEncoder()
  const parts: Uint8Array[] = []
  const index: Uint8Array[] = []
  let at = 0
  for (const [file, data] of entries) {
    const name = encoder.encode(file)
    const head = new DataView(new ArrayBuffer(30))
    head.setUint32(0, LOCAL, true)
    head.setUint16(4, 20, true)
    // the name is UTF-8
    head.setUint16(6, 0x0800, true)
    head.setUint32(14, crc32(data), true)
    head.setUint32(18, data.length, true)
    head.setUint32(22, data.length, true)
    head.setUint16(26, name.length, true)
    const entry = new DataView(new ArrayBuffer(46))
    entry.setUint32(0, ENTRY, true)
    entry.setUint16(4, 20, true)
    new Uint8Array(entry.buffer).set(new Uint8Array(head.buffer, 4, 26), 6)
    entry.setUint32(42, at, true)
    parts.push(new Uint8Array(head.buffer), name, data)
    index.push(new Uint8Array(entry.buffer), name)
    at += 30 + name.length + data.length
  }
  const size = index.reduce((sum, part) => sum + part.length, 0)
  const end = new DataView(new ArrayBuffer(22))
  end.setUint32(0, END, true)
  end.setUint16(8, entries.length, true)
  end.setUint16(10, entries.length, true)
  end.setUint32(12, size, true)
  end.setUint32(16, at, true)
  const all = [...parts, ...index, new Uint8Array(end.buffer)]
  const file = new Uint8Array(at + size + 22)
  let to = 0
  for (const part of all) {
    file.set(part, to)
    to += part.length
  }
  return file
}
