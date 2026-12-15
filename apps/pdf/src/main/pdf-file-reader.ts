import { closeSync, fstatSync, openSync, readSync } from 'node:fs'
import { inflateSync } from 'node:zlib'
import {
  PDFArray,
  PDFContext,
  PDFDict,
  PDFName,
  PDFNumber,
  PDFObject,
  PDFObjectParser,
  PDFRawStream,
  PDFRef,
} from 'pdf-lib'

/** The file's structure is one this reader does not handle; callers fall back to
    loading the whole document. Thrown before anything is written. */
export class UnsupportedPdfStructure extends Error {}

export type XrefEntry =
  | { kind: 'offset'; offset: number; generation: number }
  | { kind: 'compressed'; stream: number; index: number }
  | { kind: 'free' }

interface XrefSection {
  lookup(objectNumber: number): XrefEntry | undefined
  /** every object number the section lists, with its file offset where it places one */
  eachListed(visit: (objectNumber: number, offset: number | undefined) => void): void
  /** one past the highest object number the section lists */
  end: number
  trailer: PDFDict
  isStream: boolean
  offset: number
}

const MORE = Symbol('needs more bytes')
const OBJECT_STREAMS_KEPT = 16

/** pdf-lib's object parser with its cursor exposed: one indirect object is parsed
    out of a window of the file, never out of the whole document */
class WindowParser extends PDFObjectParser {
  constructor(
    private readonly window: Uint8Array,
    context: PDFContext,
  ) {
    // pdf-lib does not export its ByteStream: borrow the one its factory builds
    super(PDFObjectParser.forBytes(window, context)['bytes'], context)
  }
  position(): number {
    return this.bytes.offset()
  }
  moveTo(offset: number): void {
    this.bytes.moveTo(offset)
  }
  skipBlank(): void {
    this.skipWhitespaceAndComments()
  }
  int(): number {
    return this.parseRawInt()
  }
  dict(): PDFDict {
    return this.parseDict()
  }
  startsWith(word: string): boolean {
    const at = this.position()
    if (at + word.length > this.window.length) return false
    for (let i = 0; i < word.length; i++) {
      if (this.window[at + i] !== word.charCodeAt(i)) return false
    }
    return true
  }
  take(word: string): boolean {
    if (!this.startsWith(word)) return false
    this.moveTo(this.position() + word.length)
    return true
  }
  atEnd(): boolean {
    return this.position() >= this.window.length
  }
  byteAt(offset: number): number | undefined {
    return this.window[offset]
  }
}

/**
 * Reads single objects of a PDF straight from disk through its cross-reference
 * data, so a document of any size costs only the objects that are asked for.
 * Handles classic tables, cross-reference streams, hybrid files and /Prev
 * chains; an encrypted or damaged file is refused (UnsupportedPdfStructure).
 */
export class PdfFileReader {
  readonly fileSize: number
  readonly startXref: number
  private readonly fd: number
  private readonly sections: XrefSection[] = []
  private readonly objects = new Map<number, PDFObject>()
  private readonly objectStreams = new Map<
    number,
    { first: number; data: Uint8Array; offsets: number[]; numbers: number[] }
  >()

  /** `context` is the one the parsed objects belong to and resolve their references through */
  constructor(
    path: string,
    private readonly context: PDFContext = PDFContext.create(),
  ) {
    this.fd = openSync(path, 'r')
    try {
      this.fileSize = fstatSync(this.fd).size
      this.startXref = this.findStartXref()
      this.loadSections()
    } catch (error) {
      closeSync(this.fd)
      throw unsupported(error)
    }
  }

  close(): void {
    closeSync(this.fd)
  }

  /** newest trailer: /Root, /Info and /ID of the document as it stands */
  get trailer(): PDFDict {
    return this.sections[0]!.trailer
  }

  get newestSectionIsStream(): boolean {
    return this.sections[0]!.isStream
  }

  /** one past the highest object number in use: what the trailers declare, or what
      the sections list where a writer declared too little */
  get size(): number {
    let size = 0
    for (const section of this.sections) {
      const declared = section.trailer.get(PDFName.of('Size'))
      if (declared instanceof PDFNumber) size = Math.max(size, declared.asNumber())
      size = Math.max(size, section.end)
    }
    return size
  }

  /**
   * Bytes of object versions that a later incremental update replaced. Only
   * versions that were themselves appended are counted: their extent is known
   * from the offsets around them.
   */
  get replacedBytes(): number {
    let updates = 0
    while (
      updates + 1 < this.sections.length &&
      this.sections[updates]!.offset > this.sections[updates + 1]!.offset
    ) {
      updates++
    }
    // a linearized file keeps its main section behind the one its chain ends on
    const firstWrite = Math.max(...this.sections.slice(updates).map((section) => section.offset))
    const newer = new Set<number>()
    const bounds = [this.fileSize]
    const replacedAt: number[] = []
    for (const section of this.sections.slice(0, updates)) {
      const listed: number[] = []
      bounds.push(section.offset)
      section.eachListed((objectNumber, offset) => {
        listed.push(objectNumber)
        // an update may list objects of the first write again
        if (offset === undefined || offset <= firstWrite) return
        bounds.push(offset)
        if (newer.has(objectNumber)) replacedAt.push(offset)
      })
      for (const objectNumber of listed) newer.add(objectNumber)
    }
    bounds.sort((a, b) => a - b)
    replacedAt.sort((a, b) => a - b)
    let bytes = 0
    let next = 0
    for (const offset of replacedAt) {
      while (bounds[next]! <= offset) next++
      bytes += bounds[next]! - offset
    }
    return bytes
  }

  read(offset: number, length: number): Uint8Array {
    const size = Math.max(0, Math.min(length, this.fileSize - offset))
    const out = new Uint8Array(size)
    let done = 0
    while (done < size) {
      const n = readSync(this.fd, out, done, size - done, offset + done)
      if (n <= 0) break
      done += n
    }
    return done === size ? out : out.subarray(0, done)
  }

  entry(objectNumber: number): XrefEntry | undefined {
    for (const section of this.sections) {
      const found = section.lookup(objectNumber)
      if (found) return found
    }
    return undefined
  }

  /** the object a reference points at; PDF null (undefined here) for a free or unknown number */
  object(ref: PDFRef): PDFObject | undefined {
    const cached = this.objects.get(ref.objectNumber)
    if (cached) return cached
    const entry = this.entry(ref.objectNumber)
    if (!entry || entry.kind === 'free') return undefined
    let parsed: PDFObject
    try {
      if (entry.kind === 'offset') {
        const at = this.indirectAt(entry.offset, this.context)
        // offsets that are off (bytes ahead of the header, a stale table) land on another object
        if (at.objectNumber !== ref.objectNumber) {
          throw new UnsupportedPdfStructure(`object ${ref.objectNumber} is not where it is listed`)
        }
        parsed = at.object
      } else {
        parsed = this.compressed(entry.stream, entry.index, ref.objectNumber)
      }
    } catch (error) {
      throw unsupported(error)
    }
    this.objects.set(ref.objectNumber, parsed)
    return parsed
  }

  resolve(value: PDFObject | undefined): PDFObject | undefined {
    let current = value
    for (let hops = 0; current instanceof PDFRef; hops++) {
      if (hops > 32) throw new UnsupportedPdfStructure('reference chain does not end')
      current = this.object(current)
    }
    return current
  }

  /** drop the parsed objects once more than `limit` are held; they are read again when asked for */
  forget(limit: number): void {
    if (this.objects.size > limit) this.objects.clear()
  }

  /** object(), except that a stream comes as its dictionary alone: its data is not read */
  head(ref: PDFRef): PDFObject | undefined {
    const cached = this.objects.get(ref.objectNumber)
    if (cached) return cached instanceof PDFRawStream ? cached.dict : cached
    const entry = this.entry(ref.objectNumber)
    if (entry?.kind !== 'offset') return this.object(ref)
    try {
      return this.indirectAt(entry.offset, this.context, false).object
    } catch (error) {
      throw unsupported(error)
    }
  }

  /** a stream with at most `limit` bytes of its data, read past the cache */
  streamStart(ref: PDFRef, limit: number): PDFRawStream | undefined {
    const entry = this.entry(ref.objectNumber)
    if (entry?.kind !== 'offset') return undefined
    try {
      const { object } = this.indirectAt(entry.offset, this.context, true, limit)
      return object instanceof PDFRawStream ? object : undefined
    } catch (error) {
      throw unsupported(error)
    }
  }

  pageRefs(): PDFRef[] {
    return [...this.pages()]
  }

  /** every page in order, found as the walk reaches it */
  *pages(): Generator<PDFRef> {
    const catalog = this.resolve(this.trailer.get(PDFName.of('Root')))
    if (!(catalog instanceof PDFDict)) throw new UnsupportedPdfStructure('no document catalog')
    const seen = new Set<number>()
    const walk = function* (
      this: PdfFileReader,
      nodeRef: PDFObject | undefined,
      depth: number,
    ): Generator<PDFRef> {
      if (!(nodeRef instanceof PDFRef) || depth > 64 || seen.has(nodeRef.objectNumber)) {
        throw new UnsupportedPdfStructure('page tree is not a tree')
      }
      seen.add(nodeRef.objectNumber)
      const node = this.object(nodeRef)
      if (!(node instanceof PDFDict)) return
      const kids = this.resolve(node.get(PDFName.of('Kids')))
      if (!(kids instanceof PDFArray)) yield nodeRef
      else for (let i = 0; i < kids.size(); i++) yield* walk.call(this, kids.get(i), depth + 1)
    }
    yield* walk.call(this, catalog.get(PDFName.of('Pages')), 0)
  }

  /** reference of the page at `pageIndex`, found by walking the page tree's counts */
  pageRef(pageIndex: number): PDFRef {
    const catalog = this.resolve(this.trailer.get(PDFName.of('Root')))
    if (!(catalog instanceof PDFDict)) throw new UnsupportedPdfStructure('no document catalog')
    let nodeRef = catalog.get(PDFName.of('Pages'))
    let remaining = pageIndex
    for (let depth = 0; depth < 64; depth++) {
      const node = this.resolve(nodeRef)
      if (!(node instanceof PDFDict)) break
      const kids = this.resolve(node.get(PDFName.of('Kids')))
      if (!(kids instanceof PDFArray)) break
      let descended = false
      for (let i = 0; i < kids.size(); i++) {
        const kidRef = kids.get(i)
        const kid = this.resolve(kidRef)
        if (!(kid instanceof PDFDict) || !(kidRef instanceof PDFRef)) continue
        if (kid.has(PDFName.of('Kids'))) {
          const count = this.resolve(kid.get(PDFName.of('Count')))
          const pages = count instanceof PDFNumber ? count.asNumber() : 0
          if (remaining < pages) {
            nodeRef = kidRef
            descended = true
            break
          }
          remaining -= pages
        } else if (remaining === 0) {
          return kidRef
        } else {
          remaining -= 1
        }
      }
      if (!descended) break
    }
    throw new UnsupportedPdfStructure(`page ${pageIndex + 1} not found in the page tree`)
  }

  private findStartXref(): number {
    const tailLength = Math.min(this.fileSize, 2048)
    const tail = Buffer.from(this.read(this.fileSize - tailLength, tailLength)).toString('latin1')
    const at = tail.lastIndexOf('startxref')
    const match = at >= 0 ? /^startxref\s+(\d+)/.exec(tail.slice(at)) : null
    if (!match) throw new UnsupportedPdfStructure('no startxref')
    const offset = Number(match[1])
    if (!(offset > 0 && offset < this.fileSize)) throw new UnsupportedPdfStructure('bad startxref')
    return offset
  }

  private loadSections(): void {
    const seen = new Set<number>()
    let offset: number | undefined = this.startXref
    while (offset !== undefined) {
      if (seen.has(offset)) throw new UnsupportedPdfStructure('cross-reference chain loops')
      seen.add(offset)
      const section = this.sectionAt(offset)
      if (section.trailer.has(PDFName.of('Encrypt'))) {
        throw new UnsupportedPdfStructure('encrypted document')
      }
      this.sections.push({ ...section, offset })
      const prev = section.trailer.get(PDFName.of('Prev'))
      offset = prev instanceof PDFNumber ? prev.asNumber() : undefined
    }
  }

  private sectionAt(offset: number): Omit<XrefSection, 'offset'> {
    const head = Buffer.from(this.read(offset, 16)).toString('latin1')
    if (/^\s*xref/.test(head)) return this.tableSection(offset)
    const { object } = this.indirectAt(offset, this.context)
    if (!(object instanceof PDFRawStream)) {
      throw new UnsupportedPdfStructure('cross-reference section is neither a table nor a stream')
    }
    return { ...streamLookup(object), trailer: object.dict, isStream: true }
  }

  private tableSection(offset: number): Omit<XrefSection, 'offset'> {
    const parsed = this.windowed(offset, 64 * 1024, (parser) => {
      parser.skipBlank()
      if (!parser.take('xref')) throw new UnsupportedPdfStructure('expected xref')
      const subsections: {
        first: number
        offsets: Float64Array
        generations: Uint16Array
        inUse: Uint8Array
      }[] = []
      for (;;) {
        parser.skipBlank()
        if (parser.atEnd()) return MORE
        if (parser.startsWith('trailer')) break
        const first = parser.int()
        parser.skipBlank()
        const count = parser.int()
        const offsets = new Float64Array(count)
        const generations = new Uint16Array(count)
        const inUse = new Uint8Array(count)
        for (let i = 0; i < count; i++) {
          parser.skipBlank()
          offsets[i] = parser.int()
          parser.skipBlank()
          generations[i] = parser.int()
          parser.skipBlank()
          if (parser.atEnd()) return MORE
          if (parser.take('n')) inUse[i] = 1
          else if (!parser.take('f')) throw new UnsupportedPdfStructure('malformed xref entry')
        }
        subsections.push({ first, offsets, generations, inUse })
      }
      parser.take('trailer')
      parser.skipBlank()
      const trailer = parser.dict()
      parser.skipBlank()
      if (parser.atEnd()) return MORE
      return { subsections, trailer }
    })
    const { subsections, trailer } = parsed
    const table = (objectNumber: number): XrefEntry | undefined => {
      for (const s of subsections) {
        const i = objectNumber - s.first
        if (i < 0 || i >= s.offsets.length) continue
        return s.inUse[i]
          ? { kind: 'offset', offset: s.offsets[i]!, generation: s.generations[i]! }
          : { kind: 'free' }
      }
      return undefined
    }
    // hybrid file: objects the table lists as free may live in the companion stream
    const companionOffset = trailer.get(PDFName.of('XRefStm'))
    let companion: Pick<XrefSection, 'lookup' | 'eachListed'> | undefined
    let end = Math.max(0, ...subsections.map((s) => s.first + s.offsets.length))
    if (companionOffset instanceof PDFNumber) {
      const { object } = this.indirectAt(companionOffset.asNumber(), this.context)
      if (object instanceof PDFRawStream) {
        const stream = streamLookup(object)
        companion = stream
        end = Math.max(end, stream.end)
      }
    }
    const lookup = (objectNumber: number): XrefEntry | undefined => {
      const fromTable = table(objectNumber)
      if (fromTable && fromTable.kind !== 'free') return fromTable
      const fromStream = companion?.lookup(objectNumber)
      if (fromStream && fromStream.kind !== 'free') return fromStream
      return fromTable ?? fromStream
    }
    const eachListed: XrefSection['eachListed'] = (visit) => {
      for (const s of subsections) {
        s.offsets.forEach((offset, i) => visit(s.first + i, s.inUse[i] ? offset : undefined))
      }
      companion?.eachListed(visit)
    }
    return { lookup, eachListed, end, trailer, isStream: false }
  }

  /** run `parse` over a window of the file starting at `offset`, widening it until the parse is complete */
  private windowed<T>(
    offset: number,
    initial: number,
    parse: (parser: WindowParser, window: Uint8Array) => T | typeof MORE,
    context = this.context,
  ): T {
    for (let size = initial; ; size *= 4) {
      const window = this.read(offset, size)
      const whole = offset + window.length >= this.fileSize
      let result: T | typeof MORE
      try {
        result = parse(new WindowParser(window, context), window)
      } catch (error) {
        if (whole || error instanceof UnsupportedPdfStructure) throw error
        result = MORE
      }
      if (result !== MORE) return result
      if (whole) throw new UnsupportedPdfStructure(`object at ${offset} is cut off`)
    }
  }

  private indirectAt(
    offset: number,
    context: PDFContext,
    withData = true,
    dataLimit = Infinity,
  ): { object: PDFObject; objectNumber: number } {
    return this.windowed(
      offset,
      8 * 1024,
      (parser, window) => {
        parser.skipBlank()
        const objectNumber = parser.int()
        parser.skipBlank()
        parser.int()
        parser.skipBlank()
        if (!parser.take('obj')) throw new UnsupportedPdfStructure(`no object at ${offset}`)
        parser.skipBlank()
        if (!parser.startsWith('<<')) {
          const object = parser.parseObject()
          parser.skipBlank()
          return parser.startsWith('endobj') ? { object, objectNumber } : MORE
        }
        const dict = parser.dict()
        parser.skipBlank()
        if (parser.startsWith('endobj')) return { object: dict, objectNumber }
        if (!parser.take('stream')) return MORE
        // the keyword is followed by CRLF or LF; both bytes must be inside the window to tell
        let start = parser.position()
        if (start + 2 > window.length && offset + window.length < this.fileSize) return MORE
        if (parser.byteAt(start) === 0x0d && parser.byteAt(start + 1) === 0x0a) start += 2
        else if (parser.byteAt(start) === 0x0a || parser.byteAt(start) === 0x0d) start += 1
        const length = this.streamLength(dict, objectNumber)
        if (!withData) return { object: dict, objectNumber }
        const wanted = Math.min(length, dataLimit)
        const data = this.read(offset + start, wanted)
        if (data.length !== wanted) throw new UnsupportedPdfStructure('stream runs past the file')
        return { object: PDFRawStream.of(dict, data), objectNumber }
      },
      context,
    )
  }

  private streamLength(dict: PDFDict, owner: number): number {
    const declared = dict.get(PDFName.of('Length'))
    const value =
      declared instanceof PDFRef && declared.objectNumber !== owner
        ? this.object(declared)
        : declared
    if (!(value instanceof PDFNumber) || value.asNumber() < 0) {
      throw new UnsupportedPdfStructure('stream without a usable /Length')
    }
    return value.asNumber()
  }

  private compressed(streamNumber: number, index: number, objectNumber: number): PDFObject {
    let stream = this.objectStreams.get(streamNumber)
    if (!stream) {
      const entry = this.entry(streamNumber)
      if (!entry || entry.kind !== 'offset') {
        throw new UnsupportedPdfStructure(`object stream ${streamNumber} is not a plain object`)
      }
      const { object } = this.indirectAt(entry.offset, this.context)
      if (!(object instanceof PDFRawStream)) {
        throw new UnsupportedPdfStructure(`object ${streamNumber} is not a stream`)
      }
      const count = object.dict.get(PDFName.of('N'))
      const first = object.dict.get(PDFName.of('First'))
      if (!(count instanceof PDFNumber) || !(first instanceof PDFNumber)) {
        throw new UnsupportedPdfStructure('object stream without /N or /First')
      }
      const data = decodeStructureStream(object)
      const header = new WindowParser(data.subarray(0, first.asNumber()), this.context)
      const numbers: number[] = []
      const offsets: number[] = []
      for (let i = 0; i < count.asNumber(); i++) {
        header.skipBlank()
        numbers.push(header.int())
        header.skipBlank()
        offsets.push(header.int())
      }
      stream = { first: first.asNumber(), data, offsets, numbers }
      // a walk over every page passes through thousands of these, a few at a time
      if (this.objectStreams.size >= OBJECT_STREAMS_KEPT) {
        this.objectStreams.delete(this.objectStreams.keys().next().value!)
      }
      this.objectStreams.set(streamNumber, stream)
    }
    // the index is authoritative, but a writer that got it wrong still lists the number
    const at = stream.numbers[index] === objectNumber ? index : stream.numbers.indexOf(objectNumber)
    if (at < 0) throw new UnsupportedPdfStructure(`object ${objectNumber} missing from its stream`)
    const parser = new WindowParser(stream.data, this.context)
    parser.moveTo(stream.first + stream.offsets[at]!)
    return parser.parseObject()
  }
}

/** a parse failure of any kind means the same to callers: not a file to read this way */
const unsupported = (error: unknown): UnsupportedPdfStructure =>
  error instanceof UnsupportedPdfStructure
    ? error
    : new UnsupportedPdfStructure(error instanceof Error ? error.message : String(error))

const numberOf = (value: PDFObject | undefined, fallback: number): number =>
  value instanceof PDFNumber ? value.asNumber() : fallback

/** Decoded bytes of a cross-reference or object stream. pdf-lib's decoder ignores
    /DecodeParms, and nearly every writer runs these streams through a PNG predictor. */
function decodeStructureStream(stream: PDFRawStream): Uint8Array {
  const first = <T extends PDFObject>(value: T | undefined): PDFObject | undefined =>
    value instanceof PDFArray ? (value.size() === 1 ? value.get(0) : value) : value
  const filter = first(stream.dict.get(PDFName.of('Filter')))
  if (filter === undefined) return stream.contents
  if (filter !== PDFName.of('FlateDecode')) {
    throw new UnsupportedPdfStructure(`structure stream filter ${String(filter)}`)
  }
  const data = inflateSync(stream.contents)
  const parms = first(stream.dict.get(PDFName.of('DecodeParms')))
  const predictor = parms instanceof PDFDict ? numberOf(parms.get(PDFName.of('Predictor')), 1) : 1
  if (predictor === 1) return data
  if (predictor < 10 || !(parms instanceof PDFDict)) {
    throw new UnsupportedPdfStructure(`structure stream predictor ${predictor}`)
  }
  const colors = numberOf(parms.get(PDFName.of('Colors')), 1)
  const bits = numberOf(parms.get(PDFName.of('BitsPerComponent')), 8)
  const columns = numberOf(parms.get(PDFName.of('Columns')), 1)
  const pixel = Math.max(1, Math.ceil((colors * bits) / 8))
  const rowLength = Math.ceil((colors * bits * columns) / 8)
  const rows = Math.floor(data.length / (rowLength + 1))
  const out = new Uint8Array(rows * rowLength)
  for (let r = 0; r < rows; r++) {
    const tag = data[r * (rowLength + 1)]!
    const from = r * (rowLength + 1) + 1
    const to = r * rowLength
    for (let c = 0; c < rowLength; c++) {
      const left = c >= pixel ? out[to + c - pixel]! : 0
      const up = r > 0 ? out[to + c - rowLength]! : 0
      const upLeft = r > 0 && c >= pixel ? out[to + c - rowLength - pixel]! : 0
      let predicted = 0
      if (tag === 1) predicted = left
      else if (tag === 2) predicted = up
      else if (tag === 3) predicted = (left + up) >> 1
      else if (tag === 4) {
        const p = left + up - upLeft
        const pa = Math.abs(p - left)
        const pb = Math.abs(p - up)
        const pc = Math.abs(p - upLeft)
        predicted = pa <= pb && pa <= pc ? left : pb <= pc ? up : upLeft
      }
      out[to + c] = (data[from + c]! + predicted) & 255
    }
  }
  return out
}

function streamLookup(stream: PDFRawStream): Pick<XrefSection, 'lookup' | 'eachListed' | 'end'> {
  const dict = stream.dict
  const widths = dict.get(PDFName.of('W'))
  if (!(widths instanceof PDFArray) || widths.size() < 3) {
    throw new UnsupportedPdfStructure('cross-reference stream without /W')
  }
  const w = [0, 1, 2].map((i) => {
    const value = widths.get(i)
    return value instanceof PDFNumber ? value.asNumber() : 0
  })
  const rowLength = w[0]! + w[1]! + w[2]!
  const index = dict.get(PDFName.of('Index'))
  const ranges: [number, number][] = []
  if (index instanceof PDFArray) {
    for (let i = 0; i + 1 < index.size(); i += 2) {
      const first = index.get(i)
      const count = index.get(i + 1)
      if (first instanceof PDFNumber && count instanceof PDFNumber) {
        ranges.push([first.asNumber(), count.asNumber()])
      }
    }
  } else {
    const size = dict.get(PDFName.of('Size'))
    ranges.push([0, size instanceof PDFNumber ? size.asNumber() : 0])
  }
  const data = decodeStructureStream(stream)
  // multiplication, not shifts: an offset past 2 GB does not fit a 32-bit shift
  const field = (at: number, width: number): number => {
    let value = 0
    for (let i = 0; i < width; i++) value = value * 256 + data[at + i]!
    return value
  }
  const end = Math.max(0, ...ranges.map(([first, count]) => first + count))
  const lookup = (objectNumber: number): XrefEntry | undefined => {
    let row = 0
    for (const [first, count] of ranges) {
      if (objectNumber >= first && objectNumber < first + count) {
        const at = (row + objectNumber - first) * rowLength
        if (at + rowLength > data.length) return undefined
        const type = w[0] === 0 ? 1 : field(at, w[0]!)
        const second = field(at + w[0]!, w[1]!)
        const third = field(at + w[0]! + w[1]!, w[2]!)
        if (type === 1) return { kind: 'offset', offset: second, generation: third }
        if (type === 2) return { kind: 'compressed', stream: second, index: third }
        return { kind: 'free' }
      }
      row += count
    }
    return undefined
  }
  const eachListed: XrefSection['eachListed'] = (visit) => {
    let at = 0
    for (const [first, count] of ranges) {
      for (let i = 0; i < count && at + rowLength <= data.length; i++, at += rowLength) {
        const placed = w[0] === 0 || field(at, w[0]!) === 1
        visit(first + i, placed ? field(at + w[0]!, w[1]!) : undefined)
      }
    }
  }
  return { lookup, eachListed, end }
}
