/** Variable-font instancing for text-edit rebuilds. An installed variable face (one
    file for every weight, e.g. Inter's "Inter-VariableFont_opsz,wght.ttf") answers a
    lookup for any of its styles, but embedding it as-is draws its default instance —
    a SemiBold run would come back Regular. The PDF names the style it was drawn in
    (BaseFont "Inter-SemiBold"), so the rebuild pins every axis to that style and
    embeds a static face. */
import { tableOffset } from './font-cmap'

/** One axis pinned to a user-space value (hb_subset_input_pin_axis_location) */
export interface AxisPin {
  tag: string
  value: number
}

interface FvarAxis {
  tag: string
  min: number
  def: number
  max: number
}

interface FvarInstance {
  coords: number[]
  /** postScriptNameID's string, when the instance record carries one */
  ps: string | null
}

const fixed = (b: Buffer, o: number) => b.readInt32BE(o) / 65536

/** The face draws slanted: head.macStyle italic bit, or OS/2 fsSelection ITALIC */
export function isItalicFace(font: Buffer): boolean {
  try {
    const head = tableOffset(font, 'head')
    if (head >= 0 && (font.readUInt16BE(head + 44) & 0x2) !== 0) return true
    const os2 = tableOffset(font, 'OS/2')
    return os2 >= 0 && (font.readUInt16BE(os2 + 62) & 0x1) !== 0
  } catch {
    return false
  }
}

/** OS/2 usWeightClass (400 Regular, 700 Bold); null when the face has no OS/2 */
export function weightClass(font: Buffer): number | null {
  try {
    const os2 = tableOffset(font, 'OS/2')
    return os2 < 0 ? null : font.readUInt16BE(os2 + 4)
  } catch {
    return null
  }
}

/** Decoded name-table string by id (Windows/Unicode UTF-16BE first, Mac Roman else) */
function nameString(font: Buffer, id: number): string | null {
  const name = tableOffset(font, 'name')
  if (name < 0) return null
  const count = font.readUInt16BE(name + 2)
  const strings = name + font.readUInt16BE(name + 4)
  let mac: string | null = null
  for (let i = 0; i < count; i++) {
    const rec = name + 6 + i * 12
    if (font.readUInt16BE(rec + 6) !== id) continue
    const platform = font.readUInt16BE(rec)
    const start = strings + font.readUInt16BE(rec + 10)
    // An odd UTF-16 length is malformed: drop the stray byte rather than the face
    const raw = font.subarray(start, start + (font.readUInt16BE(rec + 8) & ~1))
    if (platform === 3 || platform === 0) return Buffer.from(raw).swap16().toString('utf16le')
    if (platform === 1) mac ??= raw.toString('latin1')
  }
  return mac
}

function readFvar(font: Buffer): { axes: FvarAxis[]; instances: FvarInstance[] } | null {
  const fvar = tableOffset(font, 'fvar')
  if (fvar < 0) return null
  const axesAt = fvar + font.readUInt16BE(fvar + 4)
  const axisCount = font.readUInt16BE(fvar + 8)
  const axisSize = font.readUInt16BE(fvar + 10)
  const instanceCount = font.readUInt16BE(fvar + 12)
  const instanceSize = font.readUInt16BE(fvar + 14)
  const axes: FvarAxis[] = []
  for (let i = 0; i < axisCount; i++) {
    const a = axesAt + i * axisSize
    axes.push({
      tag: font.toString('latin1', a, a + 4),
      min: fixed(font, a + 4),
      def: fixed(font, a + 8),
      max: fixed(font, a + 12),
    })
  }
  const instances: FvarInstance[] = []
  const instancesAt = axesAt + axisCount * axisSize
  const hasPsName = instanceSize >= axisCount * 4 + 6
  for (let i = 0; i < instanceCount; i++) {
    const r = instancesAt + i * instanceSize
    const coords = axes.map((_, k) => fixed(font, r + 4 + k * 4))
    const psId = hasPsName ? font.readUInt16BE(r + 4 + axisCount * 4) : 0xffff
    instances.push({ coords, ps: psId === 0xffff ? null : nameString(font, psId) })
  }
  return { axes, instances }
}

/** Longest spelling first, so "semi bold" is not read as "bold". Matched against
    whole words of the style part only: "Something" is not Thin. */
const WEIGHT_WORDS: readonly (readonly [RegExp, number])[] = [
  [/\b(extra|ultra) ?light\b/, 200],
  [/\b(extra|ultra) ?bold\b/, 800],
  [/\b(semi|demi) ?bold\b/, 600],
  [/\b(thin|hairline)\b/, 100],
  [/\blight\b/, 300],
  [/\bmedium\b/, 500],
  [/\bbold\b/, 700],
  [/\b(black|heavy)\b/, 900],
]

/** The style words of a PostScript name: what follows the family's hyphen, split
    at case changes ('Inter-SemiBoldItalic' → 'semi bold italic') */
const styleWords = (ps: string): string => {
  const dash = ps.indexOf('-')
  if (dash < 0) return ''
  return ps
    .slice(dash + 1)
    .replace(/([a-z])([A-Z])/g, '$1 $2')
    .replace(/[-_,]/g, ' ')
    .toLowerCase()
}

const key = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, '')

export const familyName = (font: Buffer): string | null => nameString(font, 1)

/** Axis values that draw the style `psName` names, one per axis of the face; null
    for a static face (nothing to pin). A named instance with that PostScript name
    wins; otherwise the name's weight and slant words set wght / ital / slnt, and
    every other axis stays at its default. */
export function variationFor(font: Buffer, psName: string): AxisPin[] | null {
  let fvar: ReturnType<typeof readFvar>
  try {
    fvar = readFvar(font)
  } catch {
    return null
  }
  if (!fvar || fvar.axes.length === 0) return null
  const ps = psName.replace(/^[A-Z]{6}\+/, '')
  const named = ps ? fvar.instances.find((i) => i.ps !== null && key(i.ps) === key(ps)) : undefined
  if (named) return fvar.axes.map((a, k) => ({ tag: a.tag, value: named.coords[k]! }))
  const words = styleWords(ps)
  const weight = WEIGHT_WORDS.find(([re]) => re.test(words))?.[1] ?? 400
  const italic = /\b(italic|oblique)\b/.test(words)
  return fvar.axes.map((a) => {
    const clamp = (v: number) => Math.min(a.max, Math.max(a.min, v))
    if (a.tag === 'wght') return { tag: a.tag, value: clamp(weight) }
    if (a.tag === 'ital') return { tag: a.tag, value: italic ? clamp(1) : clamp(0) }
    // Slant runs negative for a forward lean: its minimum is the italic end
    if (a.tag === 'slnt') return { tag: a.tag, value: italic ? a.min : clamp(0) }
    return { tag: a.tag, value: a.def }
  })
}

const checksum = (b: Buffer): number => {
  let sum = 0
  for (let i = 0; i < b.length; i += 4) sum = (sum + b.readUInt32BE(i)) >>> 0
  return sum
}

/** The face with one table's bytes swapped, directory offsets and checksums redone */
function replaceTable(font: Buffer, tag: string, data: Buffer): Buffer {
  const numTables = font.readUInt16BE(4)
  const dirEnd = 12 + numTables * 16
  const tables: { tag: string; body: Buffer }[] = []
  for (let i = 0; i < numTables; i++) {
    const rec = 12 + i * 16
    const t = font.toString('latin1', rec, rec + 4)
    const off = font.readUInt32BE(rec + 8)
    const len = font.readUInt32BE(rec + 12)
    tables.push({ tag: t, body: t === tag ? data : font.subarray(off, off + len) })
  }
  const pad = (n: number) => (n + 3) & ~3
  const out = Buffer.alloc(dirEnd + tables.reduce((n, t) => n + pad(t.body.length), 0))
  font.copy(out, 0, 0, 12)
  let at = dirEnd
  let headAt = -1
  tables.forEach((t, i) => {
    const rec = 12 + i * 16
    const padded = Buffer.alloc(pad(t.body.length))
    t.body.copy(padded)
    out.write(t.tag, rec, 'latin1')
    // head's own checksum is taken with checkSumAdjustment zeroed
    if (t.tag === 'head' && padded.length >= 12) padded.writeUInt32BE(0, 8)
    out.writeUInt32BE(checksum(padded), rec + 4)
    out.writeUInt32BE(at, rec + 8)
    out.writeUInt32BE(t.body.length, rec + 12)
    padded.copy(out, at)
    if (t.tag === 'head') headAt = at
    at += padded.length
  })
  // Whole-file checksum: the adjustment makes the font sum to 0xB1B0AFBA
  if (headAt >= 0) out.writeUInt32BE((0xb1b0afba - checksum(out)) >>> 0, headAt + 8)
  return out
}

/** A PostScript name as the name table allows it: printable ASCII, no spaces or
    delimiters, at most 63 chars ('Monaspace Neon-Bold' → 'MonaspaceNeon-Bold') */
const postScriptName = (s: string): string =>
  s
    .replace(/^[A-Z]{6}\+/, '')
    .replace(/[^\x21-\x7e]|[[\](){}<>/%]/g, '')
    .slice(0, 63)

/** The face renamed (name ID 6) to the style it was instanced at. hb-subset keeps the
    variable file's own name ("Inter-Regular") on every instance, and that name
    becomes the PDF's BaseFont: the next edit of the run would read it as Regular
    and draw the run Regular, as would any viewer's font panel. */
export function renameInstance(font: Buffer, psName: string): Buffer {
  const ps = postScriptName(psName)
  const name = tableOffset(font, 'name')
  if (!ps || name < 0) return font
  try {
    const count = font.readUInt16BE(name + 2)
    const strings = name + font.readUInt16BE(name + 4)
    const records: { key: number[]; text: Buffer }[] = []
    for (let i = 0; i < count; i++) {
      const rec = name + 6 + i * 12
      const key = [0, 2, 4, 6].map((k) => font.readUInt16BE(rec + k))
      if (key[3] === 6) continue
      const start = strings + font.readUInt16BE(rec + 10)
      records.push({ key, text: font.subarray(start, start + font.readUInt16BE(rec + 8)) })
    }
    records.push({ key: [1, 0, 0, 6], text: Buffer.from(ps, 'latin1') })
    records.push({ key: [3, 1, 0x409, 6], text: Buffer.from(ps, 'utf16le').swap16() })
    records.sort((a, b) => {
      for (let k = 0; k < 4; k++) if (a.key[k] !== b.key[k]) return a.key[k]! - b.key[k]!
      return 0
    })
    const head = Buffer.alloc(6 + records.length * 12)
    head.writeUInt16BE(0, 0)
    head.writeUInt16BE(records.length, 2)
    head.writeUInt16BE(head.length, 4)
    let at = 0
    records.forEach((r, i) => {
      const rec = 6 + i * 12
      r.key.forEach((v, k) => head.writeUInt16BE(v, rec + k * 2))
      head.writeUInt16BE(r.text.length, rec + 8)
      head.writeUInt16BE(at, rec + 10)
      at += r.text.length
    })
    return replaceTable(font, 'name', Buffer.concat([head, ...records.map((r) => r.text)]))
  } catch {
    return font
  }
}
