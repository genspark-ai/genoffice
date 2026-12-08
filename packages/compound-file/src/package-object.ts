/**
 * The OLE "Package" object: any file carried whole inside a compound file, in
 * its Ole10Native stream, with the name it had. Office shows it as an icon
 * and hands the file to the system when it is opened.
 */
import * as CFB from 'cfb'
import { hasOle2Signature } from './index'

export interface PackagedFile {
  /** the file's own name, no folder */
  fileName: string
  data: Uint8Array
}

const NATIVE = '\u0001Ole10Native'
const COMP_OBJ = '\u0001CompObj'
/** {0003000C-0000-0000-C000-000000000046}, as the bytes lie in the file */
const PACKAGE_CLSID = '0c00030000000000c000000000000046'

const u16 = (n: number) => Uint8Array.of(n & 0xff, (n >> 8) & 0xff)
const u32 = (n: number) => Uint8Array.of(n & 0xff, (n >> 8) & 0xff, (n >> 16) & 0xff, n >>> 24)
const concat = (parts: Uint8Array[]): Uint8Array => {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0))
  let at = 0
  for (const p of parts) {
    out.set(p, at)
    at += p.length
  }
  return out
}
/** one byte per UTF-16 unit, NUL-terminated; what the code page cannot hold becomes "_" */
const ansi = (text: string) =>
  Uint8Array.from({ length: text.length + 1 }, (_, i) => {
    const code = i < text.length ? text.charCodeAt(i) : 0
    return code < 0x80 ? code : 0x5f
  })
const wide = (text: string) => {
  const out = new Uint8Array(4 + text.length * 2)
  out.set(u32(text.length))
  for (let i = 0; i < text.length; i++) out.set(u16(text.charCodeAt(i)), 4 + i * 2)
  return out
}

const baseName = (path: string) => path.split(/[\\/]/).pop() ?? ''

function nativeStream(file: PackagedFile): Uint8Array {
  const name = baseName(file.fileName) || 'file'
  const body = concat([
    u16(2),
    ansi(name),
    ansi(name),
    u16(0),
    u16(3),
    u32(ansi(name).length),
    ansi(name),
    u32(file.data.length),
    file.data,
    // the same three names again in full, for names the code page cannot hold
    ...(/[^\x20-\x7e]/.test(name) ? [wide(name), wide(name), wide(name)] : []),
  ])
  return concat([u32(body.length), body])
}

function compObj(): Uint8Array {
  const type = ansi('Package')
  return concat([
    Uint8Array.of(1, 0, 0xfe, 0xff, 3, 0x0a, 0, 0, 0xff, 0xff, 0xff, 0xff),
    Uint8Array.from(PACKAGE_CLSID.match(/../g)!.map((h) => parseInt(h, 16))),
    u32(type.length),
    type,
    u32(0),
    u32(type.length),
    type,
    u32(0x71b239f4),
    u32(0),
    u32(0),
    u32(0),
  ])
}

/** The compound file of a Package object holding `file`. */
export function writePackageObject(file: PackagedFile): Uint8Array {
  const cfb = CFB.utils.cfb_new()
  CFB.utils.cfb_add(cfb, COMP_OBJ, compObj())
  CFB.utils.cfb_add(cfb, NATIVE, nativeStream(file))
  cfb.FileIndex[0]!.clsid = PACKAGE_CLSID
  return new Uint8Array(CFB.write(cfb, { type: 'buffer' }) as Uint8Array)
}

interface NativeLayout {
  cfb: CFB.CFB$Container
  entry: CFB.CFB$Entry
  stream: Uint8Array
  /** where the u32 length of the file sits; the file follows it */
  sizeAt: number
  size: number
  label: string
  source: string
}

function nativeLayout(bytes: Uint8Array, maxBytes: number): NativeLayout | null {
  if (bytes.length > maxBytes || !hasOle2Signature(bytes)) return null
  let cfb: CFB.CFB$Container
  let entry: CFB.CFB$Entry | undefined
  try {
    cfb = CFB.read(bytes, { type: 'buffer' })
    entry = cfb.FileIndex.find((e) => e.type === 2 && e.name === NATIVE)
  } catch {
    return null
  }
  const content = entry?.content as Uint8Array | number[] | undefined
  const stream = content ? Uint8Array.from(content) : undefined
  if (!entry || !stream || stream.length < 12) return null
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength)
  let at = 6
  const text = (): string | null => {
    const end = stream.indexOf(0, at)
    if (end < 0) return null
    const s = String.fromCharCode(...stream.subarray(at, end))
    at = end + 1
    return s
  }
  const label = text()
  const source = text()
  if (label == null || source == null || at + 8 > stream.length) return null
  at += 4
  const tempLength = view.getUint32(at, true)
  at += 4 + tempLength
  if (at + 4 > stream.length) return null
  const size = view.getUint32(at, true)
  if (at + 4 + size > stream.length) return null
  return { cfb, entry, stream, sizeAt: at, size, label, source }
}

/** The file a Package object carries; null when the bytes are not such an object. */
export function readPackageObject(bytes: Uint8Array, maxBytes: number): PackagedFile | null {
  const found = nativeLayout(bytes, maxBytes)
  if (!found) return null
  const { stream, label, source } = found
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength)
  let at = found.sizeAt + 4
  const data = stream.slice(at, at + found.size)
  at += found.size
  // names in full follow when the code page could not hold them: command, label, path
  const wideAt = (): string | null => {
    if (at + 4 > stream.length) return null
    const chars = view.getUint32(at, true)
    if (at + 4 + chars * 2 > stream.length) return null
    let s = ''
    for (let i = 0; i < chars; i++) s += String.fromCharCode(view.getUint16(at + 4 + i * 2, true))
    at += 4 + chars * 2
    return s
  }
  wideAt()
  const fullLabel = wideAt()
  const fileName = baseName(fullLabel || label || source).replace(/\0/g, '')
  return fileName ? { fileName, data } : null
}

/**
 * The Package object with the file it carries replaced by `data`: the names and
 * paths recorded with the file and every other stream stay, the two lengths
 * follow the new file. Null when the bytes are not such an object.
 */
export function rewritePackageObject(
  bytes: Uint8Array,
  data: Uint8Array,
  maxBytes: number,
): Uint8Array | null {
  const found = nativeLayout(bytes, maxBytes)
  if (!found) return null
  const { stream, sizeAt, size } = found
  const body = concat([
    stream.subarray(4, sizeAt),
    u32(data.length),
    data,
    stream.subarray(sizeAt + 4 + size),
  ])
  const next = concat([u32(body.length), body])
  found.entry.content = next as CFB.CFB$Blob
  found.entry.size = next.length
  try {
    return new Uint8Array(CFB.write(found.cfb, { type: 'buffer' }) as Uint8Array)
  } catch {
    return null
  }
}
