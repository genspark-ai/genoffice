import type JSZip from 'jszip'
import { parseRels, resolveRelationshipTargetPath } from './parse-package'
import type {
  EmbeddedFontLineMetrics,
  EmbeddedFont,
  EmbeddedFontRef,
  EmbeddedFontSlot,
  FontTableEntry,
} from './types'
import { attrsOf, childrenOf, findChild, nameOf, xmlParser, type XNode } from './xml-utils'

export const FONT_TABLE_PART_PATH = 'word/fontTable.xml'

/** word/fontTable.xml → substitution hints (altName / PANOSE / family / pitch) */
export function parseFontTable(xml: string): FontTableEntry[] {
  let parsed: XNode[]
  try {
    parsed = xmlParser.parse(xml) as XNode[]
  } catch {
    return []
  }
  const root = parsed.find((n) => nameOf(n) === 'w:fonts')
  if (!root) return []
  const out: FontTableEntry[] = []
  for (const node of childrenOf(root)) {
    if (nameOf(node) !== 'w:font') continue
    const name = attrsOf(node)['w:name']
    if (!name) continue
    const val = (tag: string) => attrsOf(findChild(node, tag) ?? {})['w:val'] || undefined
    const entry: FontTableEntry = { name }
    const altName = val('w:altName')
    if (altName) entry.altName = altName
    const panose = val('w:panose1')
    if (panose) entry.panose = panose
    const family = val('w:family')
    if (family) entry.family = family
    const charset = val('w:charset')
    if (charset) entry.charset = charset
    const csb0 = attrsOf(findChild(node, 'w:sig') ?? {})['w:csb0']
    if (csb0) entry.csb0 = csb0
    const pitch = val('w:pitch')
    if (pitch) entry.pitch = pitch
    const embedded = parseEmbedSlots(node)
    if (embedded) entry.embedded = embedded
    out.push(entry)
  }
  return out
}

const EMBED_SLOTS: ReadonlyArray<[tag: string, slot: EmbeddedFontSlot]> = [
  ['w:embedRegular', 'regular'],
  ['w:embedBold', 'bold'],
  ['w:embedItalic', 'italic'],
  ['w:embedBoldItalic', 'boldItalic'],
]

function parseEmbedSlots(font: XNode): FontTableEntry['embedded'] | undefined {
  let out: FontTableEntry['embedded']
  for (const [tag, slot] of EMBED_SLOTS) {
    const attrs = attrsOf(findChild(font, tag) ?? {})
    const rId = attrs['r:id']
    if (!rId) continue
    const ref: EmbeddedFontRef = { rId }
    if (attrs['w:fontKey']) ref.fontKey = attrs['w:fontKey']
    ;(out ??= {})[slot] = ref
  }
  return out
}

const SFNT_MAGICS = new Set([0x00010000, 0x4f54544f, 0x74727565])

export function isSfnt(bytes: Uint8Array): boolean {
  if (bytes.length < 12) return false
  const magic = ((bytes[0] << 24) | (bytes[1] << 16) | (bytes[2] << 8) | bytes[3]) >>> 0
  return SFNT_MAGICS.has(magic)
}

/** hhea line box of a single sfnt face in em units; null without head/hhea */
export function sfntLineMetrics(bytes: Uint8Array): EmbeddedFontLineMetrics | null {
  if (!isSfnt(bytes)) return null
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const numTables = dv.getUint16(4)
  let unitsPerEm = 0
  let hhea = -1
  for (let t = 0; t < numTables; t++) {
    const rec = 12 + 16 * t
    if (rec + 16 > bytes.length) return null
    const tag = String.fromCharCode(bytes[rec], bytes[rec + 1], bytes[rec + 2], bytes[rec + 3])
    const off = dv.getUint32(rec + 8)
    const len = dv.getUint32(rec + 12)
    if (tag === 'head' && len >= 20 && off + 20 <= bytes.length) unitsPerEm = dv.getUint16(off + 18)
    if (tag === 'hhea' && len >= 10 && off + 10 <= bytes.length) hhea = off
  }
  if (unitsPerEm === 0 || hhea < 0) return null
  return {
    ascent: dv.getInt16(hhea + 4) / unitsPerEm,
    descent: -dv.getInt16(hhea + 6) / unitsPerEm,
    lineGap: dv.getInt16(hhea + 8) / unitsPerEm,
  }
}

function cmapFormat4(dv: DataView, at: number, out: Array<[number, number]>): void {
  const segs = dv.getUint16(at + 6) / 2
  const ends = at + 14
  const starts = ends + 2 * segs + 2
  const deltas = starts + 2 * segs
  const offsets = deltas + 2 * segs
  for (let i = 0; i < segs; i++) {
    const end = dv.getUint16(ends + 2 * i)
    const start = dv.getUint16(starts + 2 * i)
    const rangeOffset = dv.getUint16(offsets + 2 * i)
    for (let c = start; c <= end && c < 0xffff; c++) {
      const glyph = rangeOffset
        ? dv.getUint16(offsets + 2 * i + rangeOffset + 2 * (c - start))
        : (c + dv.getUint16(deltas + 2 * i)) & 0xffff
      if (!glyph) continue
      const last = out[out.length - 1]
      if (last && last[1] === c - 1) last[1] = c
      else out.push([c, c])
    }
  }
}

/** code point ranges a face's Unicode cmap maps to a glyph (formats 4 and 12); null when unreadable */
export function sfntCodePoints(bytes: Uint8Array): Array<[number, number]> | null {
  if (!isSfnt(bytes)) return null
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  try {
    let cmap = -1
    for (let t = 0, n = dv.getUint16(4); t < n; t++) {
      const rec = 12 + 16 * t
      if (dv.getUint32(rec) === 0x636d6170) cmap = dv.getUint32(rec + 8)
    }
    if (cmap < 0) return null
    let best = -1
    let rank = 0
    for (let i = 0, n = dv.getUint16(cmap + 2); i < n; i++) {
      const rec = cmap + 4 + 8 * i
      const platform = dv.getUint16(rec)
      const encoding = dv.getUint16(rec + 2)
      const at = cmap + dv.getUint32(rec + 4)
      const format = dv.getUint16(at)
      const unicode = platform === 0 || (platform === 3 && (encoding === 1 || encoding === 10))
      const r = !unicode ? 0 : format === 12 ? 2 : format === 4 ? 1 : 0
      if (r > rank) {
        rank = r
        best = at
      }
    }
    if (best < 0) return null
    const out: Array<[number, number]> = []
    if (rank === 1) cmapFormat4(dv, best, out)
    else
      for (let g = 0, n = dv.getUint32(best + 12); g < n; g++) {
        const group = best + 16 + 12 * g
        const start = dv.getUint32(group) + (dv.getUint32(group + 8) ? 0 : 1)
        const end = dv.getUint32(group + 4)
        if (start <= end) out.push([start, end])
      }
    return out
  } catch {
    return null
  }
}

// A fontKey ending in zeroes can leave the sfnt signature intact and mask
// only the first two table tags. In this ambiguous case prefer
// the original bytes unless decoding restores a plausible directory.
function hasSfntDirectory(bytes: Uint8Array): boolean {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const count = dv.getUint16(4)
  const end = 12 + count * 16
  if (!count || end > bytes.length) return false
  for (let rec = 12; rec < end; rec += 16) {
    for (let i = rec; i < rec + 4; i++) {
      if (bytes[i] < 0x20 || bytes[i] > 0x7e) return false
    }
    if (dv.getUint32(rec + 8) + dv.getUint32(rec + 12) > bytes.length) return false
  }
  return true
}

/** Undo ECMA-376 17.8.1 obfuscation with the reversed fontKey GUID. */
export function deobfuscateOdttf(bytes: Uint8Array, fontKey: string | undefined): Uint8Array {
  const hex = fontKey?.replace(/[^0-9a-f]/gi, '') ?? ''
  if (hex.length !== 32 || /^0+$/.test(hex)) return bytes
  const hasMagic = isSfnt(bytes)
  if (hasMagic && (!hex.endsWith('00000000') || hasSfntDirectory(bytes))) return bytes
  const key = new Uint8Array(16)
  for (let i = 0; i < 16; i++) key[i] = parseInt(hex.slice(i * 2, i * 2 + 2), 16)
  const out = new Uint8Array(bytes)
  const n = Math.min(32, out.length)
  for (let i = 0; i < n; i++) out[i] ^= key[15 - (i % 16)]
  return hasMagic && !hasSfntDirectory(out) ? bytes : out
}

export const FONT_TABLE_RELS_PATH = 'word/_rels/fontTable.xml.rels'

/** fontTable embed slots → de-obfuscated faces; unparseable parts are skipped */
export async function readEmbeddedFonts(
  zip: JSZip,
  fontTable: readonly FontTableEntry[],
): Promise<EmbeddedFont[]> {
  if (!fontTable.some((e) => e.embedded)) return []
  const rels = await parseRels(zip, FONT_TABLE_RELS_PATH)
  const out: EmbeddedFont[] = []
  for (const entry of fontTable) {
    for (const [slot, ref] of Object.entries(entry.embedded ?? {}) as Array<
      [EmbeddedFontSlot, EmbeddedFontRef]
    >) {
      const rel = rels.get(ref.rId)
      if (!rel || rel.targetMode === 'External') continue
      const path = resolveRelationshipTargetPath(FONT_TABLE_PART_PATH, rel.target)
      if (!path) continue
      const file = zip.file(path)
      if (!file) continue
      const data = deobfuscateOdttf(await file.async('uint8array'), ref.fontKey)
      if (!isSfnt(data)) continue
      const lineMetrics = sfntLineMetrics(data)
      const codePoints = sfntCodePoints(data)
      out.push({
        family: entry.name,
        bold: slot === 'bold' || slot === 'boldItalic',
        italic: slot === 'italic' || slot === 'boldItalic',
        data,
        ...(lineMetrics ? { lineMetrics } : {}),
        ...(codePoints ? { codePoints } : {}),
      })
    }
  }
  return out
}
