import { readFileSync } from 'node:fs'
import type { AxisPin } from './font-instance'
import { hbSubsetWasmPath } from './wasm-path'

/** hb-subset.wasm exports we call (numbers are pointers into its linear memory) */
interface HbSubset {
  memory: WebAssembly.Memory
  malloc(size: number): number
  free(ptr: number): void
  hb_blob_create(data: number, len: number, mode: number, userData: number, destroy: number): number
  hb_blob_destroy(blob: number): void
  hb_blob_get_data(blob: number, len: number): number
  hb_blob_get_length(blob: number): number
  hb_face_create(blob: number, index: number): number
  hb_face_destroy(face: number): void
  hb_face_reference_blob(face: number): number
  hb_set_add(set: number, value: number): void
  hb_set_clear(set: number): void
  hb_set_invert(set: number): void
  hb_subset_input_create_or_fail(): number
  hb_subset_input_destroy(input: number): void
  hb_subset_input_set(input: number, setType: number): number
  hb_subset_input_unicode_set(input: number): number
  /** axis_value is a float user-space coordinate; false when the face lacks the axis */
  hb_subset_input_pin_axis_location(input: number, face: number, tag: number, value: number): number
  hb_subset_or_fail(face: number, input: number): number
}

const HB_MEMORY_MODE_WRITABLE = 2

const HB_SUBSET_SETS_LAYOUT_FEATURE_TAG = 6

let hbPromise: Promise<HbSubset> | null = null

function loadHb(): Promise<HbSubset> {
  hbPromise ??= (async () => {
    const wasmBytes = readFileSync(hbSubsetWasmPath())
    const { instance } = await WebAssembly.instantiate(wasmBytes)
    return instance.exports as unknown as HbSubset
  })()
  return hbPromise
}

/** Serialized: the wasm instance has one linear memory */
let chain: Promise<unknown> = Promise.resolve()

/** Subset a TrueType font to the glyphs needed for text (layout features kept).
    Same hb-subset calls as the subset-font npm package, without its fontverter/
    lodash/require.resolve baggage that breaks under a bundled main process.
    `pins` instance a variable face: each listed axis is fixed at its value and the
    variation tables go, so the subset draws that style rather than the default. */
export function subsetTtf(
  font: Buffer,
  text: string,
  pins: readonly AxisPin[] | null = null,
): Promise<Buffer> {
  // A face hb-subset cannot instance (some CFF2 builds) still subsets unpinned: the
  // default instance beats failing the edit
  const run = chain.then(() =>
    subsetTtfInner(font, text, pins).catch((err: unknown) => {
      if (!pins?.length) throw err
      return subsetTtfInner(font, text, null)
    }),
  )
  chain = run.then(
    () => undefined,
    () => undefined,
  )
  return run
}

/** Read one CFF INDEX at `p`, returning item [start,end) pairs and the end position */
function readCffIndex(b: Buffer, p: number): { items: [number, number][]; end: number } {
  const count = b.readUInt16BE(p)
  if (count === 0) return { items: [], end: p + 2 }
  const offSize = b[p + 2]!
  const readOff = (i: number) => b.readUIntBE(p + 3 + i * offSize, offSize)
  const dataStart = p + 3 + (count + 1) * offSize - 1
  const items: [number, number][] = []
  for (let i = 0; i < count; i++) items.push([dataStart + readOff(i), dataStart + readOff(i + 1)])
  return { items, end: dataStart + readOff(count) }
}

/** Operator -> last operands of a CFF DICT */
function parseCffDict(b: Buffer, start: number, end: number): Map<number, number[]> {
  const ops = new Map<number, number[]>()
  let operands: number[] = []
  let i = start
  while (i < end) {
    const b0 = b[i]!
    if (b0 <= 21) {
      let op = b0
      if (b0 === 12) op = 1200 + b[++i]!
      ops.set(op, operands)
      operands = []
      i++
    } else if (b0 === 28) {
      operands.push(b.readInt16BE(i + 1))
      i += 3
    } else if (b0 === 29) {
      operands.push(b.readInt32BE(i + 1))
      i += 5
    } else if (b0 === 30) {
      // real number: nibbles until an 0xf terminator
      i++
      while (i < end && (b[i]! & 0x0f) !== 0x0f && b[i]! >> 4 !== 0x0f) i++
      i++
      operands.push(NaN)
    } else if (b0 >= 32 && b0 <= 246) {
      operands.push(b0 - 139)
      i++
    } else if (b0 >= 247 && b0 <= 250) {
      operands.push((b0 - 247) * 256 + b[i + 1]! + 108)
      i += 2
    } else if (b0 >= 251 && b0 <= 254) {
      operands.push(-(b0 - 251) * 256 - b[i + 1]! - 108)
      i += 2
    } else {
      i++
    }
  }
  return ops
}

/**
 * Rewrite a CID-keyed CFF's charset to the identity mapping, in a copy of the font.
 *
 * PDFium authors text by GID (Identity-H with CID=GID), but a CID-keyed CFF subset keeps
 * the ORIGINAL CIDs in its charset — conforming viewers (Acrobat/mupdf/poppler) resolve
 * CID→glyph through the charset, find nothing at CID=GID, and render blanks. An identity
 * charset (glyph i ⇔ CID i) makes both interpretations agree. The 5-byte format-2 range
 * always fits over the old charset in place (offsets elsewhere stay valid; the leftover
 * bytes become dead space, which CFF permits). Throws when the font is not rewritable —
 * callers fall back to another face. Non-CID CFFs and glyf-flavored fonts pass through.
 */
export function identityCffCharset(font: Buffer): Buffer {
  if (font.length < 12 || font.readUInt32BE(0) !== 0x4f54544f) return font // not OTTO
  const numTables = font.readUInt16BE(4)
  let cffOff = -1
  for (let t = 0; t < numTables; t++) {
    if (font.toString('latin1', 12 + 16 * t, 12 + 16 * t + 4) === 'CFF ') {
      cffOff = font.readUInt32BE(12 + 16 * t + 8)
      break
    }
  }
  if (cffOff < 0) return font
  const hdrSize = font[cffOff + 2]!
  const nameIndex = readCffIndex(font, cffOff + hdrSize)
  const topIndex = readCffIndex(font, nameIndex.end)
  const top = topIndex.items[0]
  if (!top) throw new Error('CFF top DICT missing')
  const ops = parseCffDict(font, top[0], top[1])
  if (!ops.has(1230)) return font // not CID-keyed: GID addressing already works
  const charsetOff = ops.get(15)?.[0]
  const charStringsOff = ops.get(17)?.[0]
  if (charsetOff === undefined || charsetOff <= 2 || charStringsOff === undefined)
    throw new Error('CID-keyed CFF without a custom charset')
  const nGlyphs = font.readUInt16BE(cffOff + charStringsOff)
  const cs = cffOff + charsetOff
  // The identity range must fit inside the old charset (in-place rewrite): size it first
  const fmt = font[cs]!
  let oldSize: number
  if (fmt === 0) {
    oldSize = 1 + 2 * (nGlyphs - 1)
  } else if (fmt === 1 || fmt === 2) {
    const step = fmt === 1 ? 3 : 4 // Range1: u16 first + u8 nLeft; Range2: u16 first + u16 nLeft
    let covered = 1
    let p = cs + 1
    while (covered < nGlyphs) {
      covered += (fmt === 1 ? font[p + 2]! : font.readUInt16BE(p + 2)) + 1
      p += step
    }
    oldSize = p - cs
  } else {
    throw new Error(`unknown CFF charset format ${fmt}`)
  }
  const out = Buffer.from(font)
  if (nGlyphs >= 2 && oldSize >= 5) {
    out[cs] = 2 // one range: glyphs 1..nGlyphs-1 become CIDs 1..nGlyphs-1
    out.writeUInt16BE(1, cs + 1)
    out.writeUInt16BE(nGlyphs - 2, cs + 3)
  } else if (nGlyphs >= 2 && oldSize === 4 && nGlyphs - 2 <= 0xff) {
    out[cs] = 1
    out.writeUInt16BE(1, cs + 1)
    out[cs + 3] = nGlyphs - 2
  } else if (nGlyphs !== 1) {
    throw new Error('CFF charset too small for an in-place identity rewrite')
  }
  return out
}

/** sfnt table record (tag + full data) */
interface SfntTable {
  tag: string
  data: Buffer
}

const u16 = (b: Buffer, o: number) => b.readUInt16BE(o)
const u32 = (b: Buffer, o: number) => b.readUInt32BE(o)

/** Copy every table of a single-face TrueType sfnt out of the font (ttcf streams
    and CFF flavors are rejected by the glyf check at the call site) */
function readSfntTables(font: Buffer): SfntTable[] | null {
  const version = u32(font, 0)
  if (version !== 0x00010000 && version !== 0x74727565) return null
  const numTables = u16(font, 4)
  if (numTables === 0 || 12 + numTables * 16 > font.length) return null
  const tables: SfntTable[] = []
  for (let i = 0; i < numTables; i++) {
    const rec = 12 + i * 16
    const off = u32(font, rec + 8)
    const len = u32(font, rec + 12)
    if (off + len > font.length) return null
    tables.push({
      tag: font.toString('latin1', rec, rec + 4),
      data: Buffer.from(font.subarray(off, off + len)),
    })
  }
  return tables
}

/** Spec checksum of a table: u32 sum over the data zero-padded to a 4-byte end */
function tableChecksum(data: Buffer): number {
  let sum = 0
  for (let i = 0; i < data.length; i += 4) {
    sum =
      (sum +
        (((data[i] ?? 0) << 24) |
          ((data[i + 1] ?? 0) << 16) |
          ((data[i + 2] ?? 0) << 8) |
          (data[i + 3] ?? 0))) >>>
      0
  }
  return sum
}

/** Serialize tables back into an sfnt: tags sorted, records recomputed, and the
    head checkSumAdjustment refilled so the whole-file checksum equals 0xB1B0AFBA */
function writeSfnt(tables: SfntTable[]): Buffer {
  const sorted = [...tables].sort((a, b) => (a.tag < b.tag ? -1 : a.tag > b.tag ? 1 : 0))
  const n = sorted.length
  let entrySelector = 0
  let pow = 1
  while (pow * 2 <= n) {
    pow *= 2
    entrySelector++
  }
  const searchRange = pow * 16
  const rangeShift = n * 16 - searchRange
  const head = sorted.find((t) => t.tag === 'head')
  if (head && head.data.length >= 12) head.data.writeUInt32BE(0, 8) // adjust from zero below
  let offset = 12 + n * 16
  const records: { tag: string; checksum: number; offset: number; len: number }[] = []
  const chunks: Buffer[] = []
  for (const t of sorted) {
    records.push({ tag: t.tag, checksum: tableChecksum(t.data), offset, len: t.data.length })
    const padded = Buffer.alloc((t.data.length + 3) & ~3)
    t.data.copy(padded)
    chunks.push(padded)
    offset += padded.length
  }
  const out = Buffer.alloc(offset)
  out.writeUInt32BE(0x00010000, 0)
  out.writeUInt16BE(n, 4)
  out.writeUInt16BE(searchRange, 6)
  out.writeUInt16BE(entrySelector, 8)
  out.writeUInt16BE(rangeShift, 10)
  records.forEach((r, i) => {
    const rec = 12 + i * 16
    out.write(r.tag, rec, 'latin1')
    out.writeUInt32BE(r.checksum, rec + 4)
    out.writeUInt32BE(r.offset, rec + 8)
    out.writeUInt32BE(r.len, rec + 12)
  })
  let p = 12 + n * 16
  records.forEach((r, i) => {
    chunks[i]!.copy(out, p)
    p += chunks[i]!.length
  })
  if (head && head.data.length >= 12) {
    head.data.writeUInt32BE((0xb1b0afba - tableChecksum(out)) >>> 0, 8)
    head.data.copy(out, records[sorted.indexOf(head)]!.offset)
  }
  return out
}

/** Every mapped codepoint of the font's best Unicode cmap (formats 4/12, the same
    preference the coverage reader uses), codepoint → gid, zero-gid entries dropped */
function cmapCodepoints(font: Buffer): Map<number, number> | null {
  const numTables = u16(font, 4)
  let cmapOff = -1
  for (let i = 0; i < numTables; i++) {
    const rec = 12 + i * 16
    if (font.toString('latin1', rec, rec + 4) === 'cmap') cmapOff = u32(font, rec + 8)
  }
  if (cmapOff < 0 || cmapOff + 4 > font.length) return null
  const n = u16(font, cmapOff + 2)
  let format4 = -1
  try {
    for (let i = 0; i < n; i++) {
      const rec = cmapOff + 4 + i * 8
      const platform = u16(font, rec)
      const encoding = u16(font, rec + 2)
      if (platform !== 0 && !(platform === 3 && (encoding === 1 || encoding === 10))) continue
      const offset = cmapOff + u32(font, rec + 4)
      const format = u16(font, offset)
      if (format === 12) return expandFormat12(font, offset)
      if (format === 4 && format4 < 0) format4 = offset
    }
  } catch {
    return null
  }
  return format4 >= 0 ? expandFormat4(font, format4) : null
}

/** Expand a format-4 subtable into explicit codepoint → gid pairs (BMP only) */
function expandFormat4(font: Buffer, o: number): Map<number, number> | null {
  const map = new Map<number, number>()
  const segX2 = u16(font, o + 6)
  if (o + 16 + segX2 * 4 > font.length) return null
  const ends = o + 14
  const starts = ends + segX2 + 2
  const deltas = starts + segX2
  const rangeOffs = deltas + segX2
  for (let s = 0; s < segX2; s += 2) {
    const start = u16(font, starts + s)
    const end = u16(font, ends + s)
    if (start === 0xffff || end < start) continue // sentinel / malformed segment
    const delta = font.readInt16BE(deltas + s)
    const ro = u16(font, rangeOffs + s)
    if (ro !== 0 && rangeOffs + s + ro + (end - start) * 2 + 2 > font.length) return null
    for (let cp = start; cp <= end; cp++) {
      let gid: number
      if (ro === 0) gid = (cp + delta) & 0xffff
      else {
        const gi = u16(font, rangeOffs + s + ro + (cp - start) * 2)
        gid = gi === 0 ? 0 : (gi + delta) & 0xffff
      }
      if (gid !== 0) map.set(cp, gid)
    }
  }
  return map.size > 0 ? map : null
}

/** Expand a format-12 subtable into explicit codepoint → gid pairs */
function expandFormat12(font: Buffer, o: number): Map<number, number> | null {
  const map = new Map<number, number>()
  const groups = u32(font, o + 12)
  if (groups > 0x10000) return null // corrupt far beyond any subset face
  for (let i = 0; i < groups; i++) {
    const g = o + 16 + i * 12
    const start = u32(font, g)
    const end = u32(font, g + 4)
    const gid = u32(font, g + 8)
    if (end < start || end - start > 0x10ffff) continue
    for (let cp = start; cp <= end; cp++) {
      const g2 = gid + (cp - start)
      if (g2 !== 0) map.set(cp, g2)
    }
  }
  return map.size > 0 ? map : null
}

/** One glyph that several codepoints share and a fresh gid for each codepoint that
    should own its own copy (lowest codepoint keeps the original gid) */
interface AliasGlyph {
  cp: number
  baseGid: number
  newGid: number
}

/** Groups of codepoints sharing one gid, across the WHOLE cmap: PDFium's generated
    ToUnicode inverts the cmap regardless of which characters the text actually
    uses, so even an unwritten alias would make the same code claim two Unicodes */
function planAliases(map: Map<number, number>, numGlyphs: number): AliasGlyph[] | null {
  const byGid = new Map<number, number[]>()
  for (const cp of [...map.keys()].sort((a, b) => a - b)) {
    const gid = map.get(cp)!
    byGid.set(gid, [...(byGid.get(gid) ?? []), cp])
  }
  const aliases: AliasGlyph[] = []
  for (const [gid, cps] of byGid) {
    if (cps.length < 2) continue
    for (const cp of cps.slice(1)) {
      if (numGlyphs + aliases.length + 1 > 0xffff) return null // gid no longer fits u16
      aliases.push({ cp, baseGid: gid, newGid: numGlyphs + aliases.length })
    }
  }
  return aliases
}

/** Append a copy of `baseGid`'s outline for every alias, extending glyf/loca (the
    copies render identically — same bytes — while owning distinct codes) */
function duplicateGlyphs(tables: Map<string, Buffer>, aliases: AliasGlyph[]): void {
  const head = tables.get('head')!
  const loca = tables.get('loca')!
  const glyf = tables.get('glyf')!
  const indexToLocFormat = u16(head, 50)
  const numGlyphs = u16(tables.get('maxp')!, 4)
  const step = indexToLocFormat === 0 ? 2 : 4
  if (loca.length < (numGlyphs + 1) * step) throw new Error('loca shorter than maxp numGlyphs')
  const locaAt = (i: number): number => (step === 2 ? u16(loca, 2 * i) * 2 : u32(loca, 4 * i))
  const offsets: number[] = []
  for (let i = 0; i <= numGlyphs; i++) offsets.push(locaAt(i))
  // loca entry numGlyphs is both the end of the last old glyph and the start of the first
  // alias, so each alias only appends its own end; an empty outline stays empty
  let pos = offsets[numGlyphs]
  if (step === 2 && pos % 2 !== 0) throw new Error('odd glyf end under a short loca')
  const chunks: Buffer[] = []
  for (const alias of aliases) {
    const piece = Buffer.from(glyf.subarray(locaAt(alias.baseGid), locaAt(alias.baseGid + 1)))
    // no padding: a short loca only yields even lengths, a long one takes any
    chunks.push(piece)
    pos += piece.length
    offsets.push(pos)
  }
  if (step === 2 && pos > 0x1fffe) throw new Error('glyf outgrew the short loca')
  const out = Buffer.concat([glyf.subarray(0, offsets[numGlyphs]), ...chunks])
  const newLoca = Buffer.alloc(offsets.length * step)
  offsets.forEach((off, i) => {
    if (step === 2) newLoca.writeUInt16BE(off / 2, 2 * i)
    else newLoca.writeUInt32BE(off, 4 * i)
  })
  tables.set('glyf', out)
  tables.set('loca', newLoca)
  duplicateMetrics(tables, 'hmtx', 'hhea', numGlyphs, aliases, true)
  duplicateMetrics(tables, 'vmtx', 'vhea', numGlyphs, aliases, false)
  tables.get('maxp')!.writeUInt16BE(offsets.length - 1, 4) // numGlyphs grew by the aliases
}

/** Each alias takes its base glyph's advance and side bearing: a glyph past the long
    metrics would otherwise inherit the last one's advance */
function duplicateMetrics(
  tables: Map<string, Buffer>,
  mtx: 'hmtx' | 'vmtx',
  hea: 'hhea' | 'vhea',
  numGlyphs: number,
  aliases: readonly AliasGlyph[],
  required: boolean,
): void {
  const metrics = tables.get(mtx)
  const header = tables.get(hea)
  if (!metrics || !header) {
    if (required) throw new Error(`${mtx} missing`)
    return
  }
  const longCount = u16(header, 34)
  if (longCount === 0 || longCount > numGlyphs) throw new Error(`${hea} metric count out of range`)
  if (metrics.length < longCount * 4 + (numGlyphs - longCount) * 2)
    throw new Error(`${mtx} shorter than maxp numGlyphs`)
  const total = numGlyphs + aliases.length
  const out = Buffer.alloc(total * 4)
  for (let gid = 0; gid < total; gid++) {
    const src = gid < numGlyphs ? gid : aliases[gid - numGlyphs]!.baseGid
    out.writeUInt16BE(u16(metrics, Math.min(src, longCount - 1) * 4), gid * 4)
    const bearing = src < longCount ? src * 4 + 2 : longCount * 4 + (src - longCount) * 2
    out.writeInt16BE(metrics.readInt16BE(bearing), gid * 4 + 2)
  }
  tables.set(mtx, out)
  header.writeUInt16BE(total, 34)
}

/** One format-4 subtable over the BMP pairs (delta-only segments; a 0xFFFF sentinel) */
function buildCmapFormat4(pairs: readonly [number, number][]): Buffer {
  const segs: { start: number; end: number; delta: number }[] = []
  for (const [cp, gid] of pairs) {
    const delta = (((gid - cp) & 0xffff) ^ 0x8000) - 0x8000 // as int16
    const last = segs[segs.length - 1]
    if (last && last.end === cp - 1 && ((cp + last.delta) & 0xffff) === gid) last.end = cp
    else segs.push({ start: cp, end: cp, delta })
  }
  segs.push({ start: 0xffff, end: 0xffff, delta: 1 })
  const segCount = segs.length
  const segX2 = segCount * 2
  const length = 16 + segCount * 8
  let entrySelector = 0
  let pow = 1
  while (pow * 2 <= segCount) {
    pow *= 2
    entrySelector++
  }
  const searchRange = pow * 2
  const b = Buffer.alloc(length)
  b.writeUInt16BE(4, 0)
  b.writeUInt16BE(length, 2)
  b.writeUInt16BE(segX2, 6)
  b.writeUInt16BE(searchRange, 8)
  b.writeUInt16BE(entrySelector, 10)
  b.writeUInt16BE(segX2 - searchRange, 12)
  segs.forEach((s, i) => {
    b.writeUInt16BE(s.end, 14 + i * 2)
    b.writeUInt16BE(s.start, 14 + segX2 + 2 + i * 2)
    b.writeInt16BE(s.delta, 14 + segX2 * 2 + 2 + i * 2)
    // rangeOffset stays 0: every segment is delta-encoded
    b.writeUInt16BE(0, 14 + segX2 * 3 + 2 + i * 2)
  })
  return b
}

/** One format-12 subtable over all pairs (used when any codepoint is astral) */
function buildCmapFormat12(pairs: readonly [number, number][]): Buffer {
  const groups: [number, number, number][] = []
  for (const [cp, gid] of pairs) {
    const last = groups[groups.length - 1]
    if (last && last[1] === cp - 1 && last[2] + (cp - last[0]) === gid) last[1] = cp
    else groups.push([cp, cp, gid])
  }
  const length = 16 + groups.length * 12
  const b = Buffer.alloc(length)
  b.writeUInt16BE(12, 0)
  b.writeUInt32BE(length, 4)
  b.writeUInt32BE(groups.length, 12)
  groups.forEach(([start, end, gid], i) => {
    const o = 16 + i * 12
    b.writeUInt32BE(start, o)
    b.writeUInt32BE(end, o + 4)
    b.writeUInt32BE(gid, o + 8)
  })
  return b
}

/** A fresh cmap covering the ORIGINAL mappings plus the alias redirections, in the
    classic Windows pairing: (3,1) format 4 always, (3,10) format 12 for astral chars */
function rebuildCmap(map: Map<number, number>, aliases: readonly AliasGlyph[]): Buffer {
  const final = new Map(map)
  for (const a of aliases) final.set(a.cp, a.newGid)
  const entries: [number, number][] = [...final.entries()].sort((x, y) => x[0] - y[0])
  const subs: { platform: number; encoding: number; data: Buffer }[] = [
    // 0xFFFF stays out of the format-4 pairs: the sentinel segment owns that code
    { platform: 3, encoding: 1, data: buildCmapFormat4(entries.filter(([cp]) => cp < 0xffff)) },
  ]
  if (entries.some(([cp]) => cp > 0xffff))
    subs.push({ platform: 3, encoding: 10, data: buildCmapFormat12(entries) })
  const dir = Buffer.alloc(4 + subs.length * 8)
  dir.writeUInt16BE(0, 0)
  dir.writeUInt16BE(subs.length, 2)
  const chunks: Buffer[] = []
  let off = dir.length
  subs.forEach((s, i) => {
    dir.writeUInt16BE(s.platform, 4 + i * 8)
    dir.writeUInt16BE(s.encoding, 4 + i * 8 + 2)
    dir.writeUInt32BE(off, 4 + i * 8 + 4)
    chunks.push(s.data)
    off += (s.data.length + 3) & ~3
  })
  return Buffer.concat([dir, ...chunks])
}

/**
 * Give every Unicode codepoint its own glyph in a subset TrueType face, even when
 * the face draws two of them with one glyph (U+0020/U+00A0 share Arial glyph 3,
 * U+002D/U+00AD share glyph 16). PDFium authors text by glyph id (CID = GID) and
 * generates the ToUnicode CMap by inverting the font's cmap, so aliased codepoints
 * collapse onto one PDF character code that cannot carry both Unicode meanings —
 * the saved searchable text silently lost the NBSP/soft-hyphen identity (and read
 * back a conflicting bfchar/bfrange pair for the shared code). Duplicating the
 * shared outline under a fresh gid keeps rendering byte-identical while making
 * every code's ToUnicode meaning single-valued. Passthrough fonts (CFF flavors,
 * unparseable, or nothing to split) come back untouched; on any surprise the
 * original buffer wins — an unfixed alias is the old behavior, a broken face is
 * not an option.
 */
export function dedupeAliasGlyphs(font: Buffer): Buffer {
  try {
    const tables = readSfntTables(font)
    if (!tables) return font
    const byTag = new Map(tables.map((t) => [t.tag, t.data]))
    if (!byTag.get('glyf') || !byTag.get('loca') || !byTag.get('maxp') || !byTag.get('head'))
      return font // CFF-flavored and other non-glyf faces are out of scope
    const map = cmapCodepoints(font)
    if (!map) return font
    const aliases = planAliases(map, u16(byTag.get('maxp')!, 4))
    if (!aliases || aliases.length === 0) return font
    duplicateGlyphs(byTag, aliases)
    const cmap = rebuildCmap(map, aliases)
    byTag.set('cmap', cmap)
    return writeSfnt([...byTag].map(([tag, data]) => ({ tag, data })))
  } catch {
    return font
  }
}

const tagNumber = (tag: string) =>
  ((tag.charCodeAt(0) << 24) |
    (tag.charCodeAt(1) << 16) |
    (tag.charCodeAt(2) << 8) |
    tag.charCodeAt(3)) >>>
  0

async function subsetTtfInner(
  font: Buffer,
  text: string,
  pins: readonly AxisPin[] | null,
): Promise<Buffer> {
  const hb = await loadHb()
  const input = hb.hb_subset_input_create_or_fail()
  if (!input) throw new Error('hb_subset_input_create_or_fail failed')

  const fontPtr = hb.malloc(font.byteLength)
  // Views are re-taken after every alloc: malloc may grow (and detach) the memory
  new Uint8Array(hb.memory.buffer).set(font, fontPtr)
  const blob = hb.hb_blob_create(fontPtr, font.byteLength, HB_MEMORY_MODE_WRITABLE, 0, 0)
  const face = hb.hb_face_create(blob, 0)
  hb.hb_blob_destroy(blob)

  let subset = 0
  let result = 0
  try {
    // Keep all layout features (equivalent of hb-subset --font-features='*')
    const features = hb.hb_subset_input_set(input, HB_SUBSET_SETS_LAYOUT_FEATURE_TAG)
    hb.hb_set_clear(features)
    hb.hb_set_invert(features)

    const unicodes = hb.hb_subset_input_unicode_set(input)
    for (const ch of text) hb.hb_set_add(unicodes, ch.codePointAt(0)!)
    for (const pin of pins ?? [])
      hb.hb_subset_input_pin_axis_location(input, face, tagNumber(pin.tag), pin.value)

    subset = hb.hb_subset_or_fail(face, input)
    if (!subset) throw new Error('hb_subset_or_fail failed (corrupt font?)')

    result = hb.hb_face_reference_blob(subset)
    const len = hb.hb_blob_get_length(result)
    if (!len) throw new Error('hb-subset produced an empty font')
    const data = hb.hb_blob_get_data(result, 0)
    // hb-subset keeps the face's glyph sharing (U+0020/U+00A0 → one glyph); split the
    // aliases so every codepoint pdfium writes gets a code of its own (see the
    // dedupeAliasGlyphs doc for the ToUnicode conflict this prevents)
    return dedupeAliasGlyphs(
      Buffer.from(new Uint8Array(hb.memory.buffer).subarray(data, data + len)),
    )
  } finally {
    if (result) hb.hb_blob_destroy(result)
    if (subset) hb.hb_face_destroy(subset)
    hb.hb_face_destroy(face)
    hb.hb_subset_input_destroy(input)
    hb.free(fontPtr)
  }
}
