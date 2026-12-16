/// <reference lib="dom" />
/**
 * The wasm core of @genoffice/hwp2docx and @genoffice/odf2ooxml
 * (packages/core-wasm/rust/src/markup): their zip packages read as JSZip
 * reads them, and the XML of the parts read as fast-xml-parser reads it.
 * @genoffice/docx-engine reads its .docx parts through `parseMarkupShared`.
 *
 * `MarkupPackage` stands where `JSZip.loadAsync` stood: the same archives
 * open, every entry has the same name, and reading one gives the bytes
 * JSZip's stream gave (pako's 16 KiB chunks included), the same refusals
 * included. `parseMarkup` gives fast-xml-parser's `preserveOrder` tree, or
 * null where that parser has to answer itself (a DOCTYPE, or input it
 * throws on): the callers then run it.
 */
import { AnswerReader, CoreInstance, lazyModule } from './runtime'
import { MARKUP_WASM } from './markup-wasm.generated'

interface MarkupExports {
  memory: WebAssembly.Memory
  alloc(len: number): number
  result_ptr(): number
  result_len(): number
  xml_parse(ptr: number, len: number, stripBom: number): number
  jszip_entries(ptr: number, len: number): number
  jszip_inflate(ptr: number, len: number, cap: number): number
}

const markupModule = lazyModule(MARKUP_WASM)

function instance(): CoreInstance<MarkupExports> {
  return new CoreInstance<MarkupExports>(markupModule())
}

// ---- XML ----------------------------------------------------------------------

/** one preserveOrder node: `{'name': children, ':@': attrs}` or `{'#text': '…'}` */
export type MarkupNode = Record<string, unknown>

const OP_OPEN = 0
const OP_EMPTY = 1
const OP_CLOSE = 2
const OP_TEXT = 3
const OP_COMMENT = 4
const OP_CDATA = 5

// the answer's strings are one UTF-16 text; a leading U+FEFF is content
const utf16 = new TextDecoder('utf-16le', { ignoreBOM: true })

/**
 * `units` UTF-16 units at `at`, as a string. A decoder call has a fixed cost
 * that dwarfs a paragraph's text, so short texts are read unit by unit.
 */
function utf16Text(memory: ArrayBuffer, at: number, units: number): string {
  if (units > 4096) return utf16.decode(new Uint8Array(memory, at, units * 2))
  const view = new Uint16Array(memory, at, units)
  return String.fromCharCode.apply(null, view as unknown as number[])
}

/**
 * The tree of an answer, read in place from the instance's memory: the
 * counts, then where the names (start, end pairs), the operations and the
 * UTF-16 text they index sit.
 */
function buildTree(core: CoreInstance<MarkupExports>): MarkupNode[] {
  // the head read in place: nothing runs in the instance until the tree is built
  const head = new AnswerReader(
    new Uint8Array(
      core.exports.memory.buffer,
      core.exports.result_ptr() >>> 0,
      core.exports.result_len() >>> 0,
    ),
  )
  const nameCount = head.u32()
  const textUnits = head.u32()
  const opCount = head.u32()
  const namesAt = head.u32()
  const opsAt = head.u32()
  const textAt = head.u32()
  const memory = core.exports.memory.buffer
  const text = utf16Text(memory, textAt, textUnits)
  const ranges = new Uint32Array(memory, namesAt, nameCount * 2)
  const names: string[] = new Array<string>(nameCount)
  for (let k = 0; k < nameCount; k++) names[k] = text.substring(ranges[k * 2], ranges[k * 2 + 1])
  const words = new Uint32Array(memory, opsAt, opCount)
  const root: MarkupNode[] = []
  const stack: MarkupNode[][] = []
  let current = root
  let p = 0
  while (p < opCount) {
    const word = words[p++]
    switch (word & 7) {
      case OP_OPEN:
      case OP_EMPTY: {
        const name = names[word >>> 3]
        const count = words[p++]
        const children: MarkupNode[] = []
        let node: MarkupNode
        if (count > 0) {
          const attrs: Record<string, string> = {}
          for (let k = 0; k < count; k++) {
            const key = names[words[p]]
            attrs[key] = text.substring(words[p + 1], words[p + 2])
            p += 3
          }
          node = { [name]: children, [':@']: attrs }
        } else {
          node = { [name]: children }
        }
        current.push(node)
        if ((word & 7) === OP_OPEN) {
          stack.push(current)
          current = children
        }
        break
      }
      case OP_CLOSE:
        current = stack.pop() ?? root
        break
      case OP_TEXT:
        current.push({ '#text': text.substring(words[p], words[p + 1]) })
        p += 2
        break
      case OP_COMMENT:
        current.push({ '#comment': [{ '#text': text.substring(words[p], words[p + 1]) }] })
        p += 2
        break
      case OP_CDATA:
        current.push({ '#cdata': [{ '#text': text.substring(words[p], words[p + 1]) }] })
        p += 2
        break
    }
  }
  return root
}

/**
 * UTF-8 XML as fast-xml-parser reads `new TextDecoder().decode(bytes)` (or,
 * with `stripBom` false, the string whose UTF-8 the bytes are). Null: the
 * caller asks fast-xml-parser.
 */
export function parseMarkupBytes(bytes: Uint8Array, stripBom: boolean): MarkupNode[] | null {
  try {
    const core = instance()
    const [ptr, len] = core.put(bytes)
    if (core.exports.xml_parse(ptr, len, stripBom ? 1 : 0) !== 0) return null
    return buildTree(core)
  } catch (err) {
    // out of memory: the reference parser answers (and fails the same way)
    if (err instanceof WebAssembly.RuntimeError || err instanceof RangeError) return null
    throw err
  }
}

const utf8 = new TextEncoder()

/**
 * Starting an instance costs about a quarter of a millisecond, more than a
 * paragraph's reading: short readings share one, until it has read this many
 * bytes (its bump heap never gives memory back) or the task ends.
 */
const SHARED_BUDGET = 1024 * 1024

let shared: { core: CoreInstance<MarkupExports>; left: number } | null = null

function sharedInstance(bytes: number): CoreInstance<MarkupExports> {
  if (shared === null || shared.left < bytes) {
    if (shared === null) setTimeout(() => (shared = null), 0)
    shared = { core: instance(), left: SHARED_BUDGET }
  }
  shared.left -= bytes
  return shared.core
}

/**
 * `parseMarkup` for many readings in a row (a document's paragraphs, one by
 * one): a short string is read in an instance shared with the readings around
 * it, so its start-up is paid once; a long one in an instance of its own.
 */
export function parseMarkupShared(xml: string): MarkupNode[] | null {
  if (!(xml as unknown as { isWellFormed(): boolean }).isWellFormed()) return null
  // at most three UTF-8 bytes per UTF-16 unit
  const room = xml.length * 3
  if (room > SHARED_BUDGET) return parseMarkup(xml)
  try {
    const core = sharedInstance(room)
    const ptr = core.exports.alloc(room) >>> 0
    const { written } = utf8.encodeInto(xml, new Uint8Array(core.exports.memory.buffer, ptr, room))
    if (core.exports.xml_parse(ptr, written, 0) !== 0) return null
    return buildTree(core)
  } catch (err) {
    shared = null
    if (err instanceof WebAssembly.RuntimeError || err instanceof RangeError) return null
    throw err
  }
}

/** An XML string as fast-xml-parser reads it; null: the caller asks fast-xml-parser. */
export function parseMarkup(xml: string): MarkupNode[] | null {
  // a lone surrogate has no UTF-8 spelling: the reference parser reads those
  if (!(xml as unknown as { isWellFormed(): boolean }).isWellFormed()) return null
  return parseMarkupBytes(utf8.encode(xml), false)
}

// ---- zip packages ---------------------------------------------------------------

/** pako hands JSZip's stream 16 KiB at a time; the stream reads one input chunk per turn */
const CHUNK = 16 * 1024

/** JSZip's `utf8decode`: Buffer's decoder where there is a Buffer, else pako's `buf2string` */
function jszipUtf8(bytes: Uint8Array): string {
  const B = (
    globalThis as {
      Buffer?: { from(bytes: Uint8Array): { toString(encoding: string): string } }
    }
  ).Buffer
  if (B !== undefined) return B.from(bytes).toString('utf-8')
  return buf2string(bytes)
}

const UTF8_LEN = (() => {
  const table: number[] = []
  for (let i = 0; i < 256; i++) {
    table[i] = i >= 252 ? 6 : i >= 248 ? 5 : i >= 240 ? 4 : i >= 224 ? 3 : i >= 192 ? 2 : 1
  }
  table[254] = 1
  return table
})()

/** pako's `buf2string`, as JSZip carries it */
function buf2string(buf: Uint8Array): string {
  const len = buf.length
  const units: number[] = []
  for (let i = 0; i < len;) {
    let c = buf[i++]
    if (c < 0x80) {
      units.push(c)
      continue
    }
    let cLen = UTF8_LEN[c]
    if (cLen > 4) {
      units.push(0xfffd)
      i += cLen - 1
      continue
    }
    c &= cLen === 2 ? 0x1f : cLen === 3 ? 0x0f : 0x07
    while (cLen > 1 && i < len) {
      c = (c << 6) | (buf[i++] & 0x3f)
      cLen--
    }
    if (cLen > 1) {
      units.push(0xfffd)
      continue
    }
    if (c < 0x10000) {
      units.push(c)
    } else {
      c -= 0x10000
      units.push(0xd800 | ((c >> 10) & 0x3ff))
      units.push(0xdc00 | (c & 0x3ff))
    }
  }
  let out = ''
  for (let i = 0; i < units.length; i += 4096) {
    out += String.fromCharCode(...units.slice(i, i + 4096))
  }
  return out
}

/** JSZip's `utils.resolve`: `.` and empty inner segments dropped, `..` pops */
function resolvePath(path: string): string {
  const parts = path.split('/')
  const result: string[] = []
  for (let index = 0; index < parts.length; index++) {
    const part = parts[index]
    if (part === '.' || (part === '' && index !== 0 && index !== parts.length - 1)) continue
    else if (part === '..') result.pop()
    else result.push(part)
  }
  return result.join('/')
}

/** What reading a part gives: the bytes, or `over` past the cap. */
export type PartBytes = Uint8Array | 'over'

/** One file of a package, as `zip.file(name)` returns it. */
export class MarkupPart {
  constructor(
    private readonly source: Uint8Array,
    /** the size the central directory declares (JSZip's signed 32-bit reading) */
    readonly declaredSize: number,
    private readonly method: number,
    private readonly dataStart: number,
    private readonly dataEnd: number,
    /** JSZip stored the entry as empty (it declares no bytes) */
    private readonly empty: boolean,
  ) {}

  /** turns JSZip's stream takes to deliver this part */
  get rounds(): number {
    return this.empty ? 0 : Math.ceil((this.dataEnd - this.dataStart) / CHUNK)
  }

  /**
   * The bytes JSZip's `internalStream` delivers, `over` once more than `cap`
   * of them arrived; throws JSZip's own error when they are not the declared
   * size.
   */
  read(cap: number): PartBytes {
    if (this.empty) return new Uint8Array(0)
    const raw = this.source.subarray(this.dataStart, this.dataEnd)
    let bytes: Uint8Array
    if (this.method === 0) {
      if (raw.length > cap) return 'over'
      bytes = raw.slice()
    } else {
      const core = instance()
      const [ptr, len] = core.put(raw)
      if (core.exports.jszip_inflate(ptr, len, cap) !== 0) return 'over'
      bytes = core.answer()
    }
    if (bytes.length !== this.declaredSize) {
      throw new Error('Bug : uncompressed data size mismatch')
    }
    return bytes
  }
}

interface Listed {
  part: MarkupPart
  dir: boolean
}

/** A zip package as `JSZip.loadAsync` loads it. */
export class MarkupPackage {
  /** JSZip's `files`: path → entry (directories under their `/` names) */
  private readonly entries: Record<string, Listed> = Object.create(null) as Record<string, Listed>

  private constructor() {}

  /** null where `JSZip.loadAsync` rejects */
  static load(bytes: Uint8Array): MarkupPackage | null {
    let listing: Uint8Array
    try {
      const core = instance()
      const [ptr, len] = core.put(bytes)
      if (core.exports.jszip_entries(ptr, len) !== 0) return null
      listing = core.answer()
    } catch (err) {
      if (err instanceof WebAssembly.RuntimeError || err instanceof RangeError) return null
      throw err
    }
    const r = new AnswerReader(listing)
    const zip = new MarkupPackage()
    for (let n = r.u32(); n > 0; n--) {
      const nameStart = r.u32()
      const nameEnd = r.u32()
      const versionMadeBy = r.u32()
      const external = r.u32() | 0
      const uncompressed = r.u32() | 0
      const method = r.u32()
      const dataStart = r.u32()
      const dataEnd = r.u32()
      const unsafeName = jszipUtf8(bytes.subarray(nameStart, nameEnd))
      // processAttributes
      let dir = (external & 0x0010) !== 0
      const madeBy = versionMadeBy >> 8
      const dosPermissions = madeBy === 0x00 ? external & 0x3f : null
      const unixPermissions = madeBy === 0x03 ? (external >> 16) & 0xffff : null
      if (!dir && unsafeName.slice(-1) === '/') dir = true
      const inputDir = dir
      // fileAdd
      if (unixPermissions && unixPermissions & 0x4000) dir = true
      if (dosPermissions && dosPermissions & 0x0010) dir = true
      const safeName = resolvePath(unsafeName)
      const name = dir && safeName.slice(-1) !== '/' ? `${safeName}/` : safeName
      const empty = uncompressed === 0 || dir
      zip.entries[name] = {
        dir,
        part: new MarkupPart(bytes, uncompressed, method, dataStart, dataEnd, empty),
      }
      // `zip.file(safeName).unsafeOriginalName = …` throws when that is no file
      if (!inputDir && !zip.file(safeName)) return null
    }
    return zip
  }

  /** `zip.file(path)`: the entry, unless it is missing or a directory */
  file(path: string): MarkupPart | null {
    const entry = this.entries[path]
    return entry && !entry.dir ? entry.part : null
  }

  /** `Object.keys(zip.files)` */
  paths(): string[] {
    return Object.keys(this.entries)
  }
}
