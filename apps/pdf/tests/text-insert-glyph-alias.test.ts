import { existsSync, readFileSync } from 'node:fs'
import { PDFDocument } from 'pdf-lib'
import { describe, expect, it } from 'vitest'
import { dedupeAliasGlyphs, subsetTtf } from '../src/main/font-subset'
import { fontCoversText, mappedGlyph } from '../src/main/font-cmap'
import { applyTextInserts } from '../src/main/text-edit'
import { readPdfText } from '../src/main/read-text'
import type { TextInsertInput } from '../src/shared/ipc'

/** Same candidates as EDIT_FONT_PATHS.arial; the test runs wherever one exists */
const SANS_PATHS = [
  '/System/Library/Fonts/Supplemental/Arial.ttf',
  'C:\\Windows\\Fonts\\arial.ttf',
  '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
]

async function blankPage(): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  doc.addPage([595, 842])
  return doc.save({ useObjectStreams: false })
}

const insert = (text: string): TextInsertInput => ({
  pageIndex: 0,
  origin: [50, 700],
  text,
  fontSize: 14,
  color: [0, 0, 0],
  font: 'arial',
})

describe('dedupeAliasGlyphs', () => {
  it('gives alias codepoints their own glyphs in the subset face', async () => {
    const path = SANS_PATHS.find((p) => existsSync(p))
    if (!path) return
    const file = readFileSync(path)
    // subsetTtf splits glyph-sharing codepoints on the way out: U+0020/U+00A0 and
    // U+002D/U+00AD (one glyph per pair in the raw face) each end up on a glyph of
    // their own, while the face still maps everything the text draws
    const face = await subsetTtf(file, 'a b\u00A0c one-two\u00ADthree')
    expect(fontCoversText(face, 'a b\u00A0c one-two\u00ADthree')).toBe(true)
    expect(mappedGlyph(face, 0x20)).not.toBe(mappedGlyph(face, 0xa0))
    expect(mappedGlyph(face, 0x2d)).not.toBe(mappedGlyph(face, 0xad))
    // a subset whose cmap holds no shared glyphs passes through byte-for-byte
    const plain = await subsetTtf(file, 'plain')
    expect(dedupeAliasGlyphs(plain)).toEqual(plain)
  })

  it('an alias glyph keeps the advance of the glyph it copies', async () => {
    const path = SANS_PATHS.find((p) => existsSync(p))
    if (!path) return
    const file = readFileSync(path)
    const face = await subsetTtf(file, 'a b\u00A0c one-two\u00ADthree')
    const table = (tag: string): Buffer => {
      for (let i = 0; i < face.readUInt16BE(4); i++) {
        const rec = 12 + i * 16
        if (face.toString('latin1', rec, rec + 4) === tag)
          return face.subarray(face.readUInt32BE(rec + 8)).subarray(0, face.readUInt32BE(rec + 12))
      }
      throw new Error(`no ${tag} table`)
    }
    const numGlyphs = table('maxp').readUInt16BE(4)
    const hmtx = table('hmtx')
    expect(table('hhea').readUInt16BE(34)).toBe(numGlyphs)
    expect(hmtx.length).toBe(numGlyphs * 4)
    const advance = (cp: number) => hmtx.readUInt16BE(mappedGlyph(face, cp) * 4)
    const long = table('head').readUInt16BE(50) === 1
    const loca = table('loca')
    expect(loca.length).toBe((numGlyphs + 1) * (long ? 4 : 2))
    const at = (i: number) => (long ? loca.readUInt32BE(i * 4) : loca.readUInt16BE(i * 2) * 2)
    const outline = (cp: number) => {
      const gid = mappedGlyph(face, cp)
      return table('glyf').subarray(at(gid), at(gid + 1))
    }
    // which pairs share a glyph depends on the face found on this machine
    const pairs = [
      [0x20, 0xa0],
      [0x2d, 0xad],
    ].filter(([base, alias]) => mappedGlyph(file, base!) === mappedGlyph(file, alias!))
    for (const [base, alias] of pairs) {
      expect(mappedGlyph(face, alias!)).not.toBe(mappedGlyph(face, base!))
      expect(advance(alias!)).toBe(advance(base!))
      expect(outline(alias!).equals(outline(base!))).toBe(true)
    }
  })
})

/**
 * Issue: Arial draws U+0020 and U+00A0 with one glyph (and U+002D/U+00AD likewise),
 * so the CID font written on save mapped both codepoints to one PDF character code
 * and the generated ToUnicode CMap claimed that code for both Unicodes — the saved
 * searchable text read back "a b c", the NBSP (and soft hyphen) identity gone. The
 * subset face now gives each codepoint its own glyph/code, and the readback must
 * keep them apart.
 */
describe('glyph aliases keep their distinct Unicode in the saved text', () => {
  it('an NBSP between ordinary spaces survives save and readback', async () => {
    if (!SANS_PATHS.some((p) => existsSync(p))) return // no curated sans on this machine
    const result = await applyTextInserts(await blankPage(), [insert('a b\u00A0c')])
    expect(result.skipped).toEqual([])
    const text = (await readPdfText(result.bytes)).pages[0]!.text
    expect(text).toContain('a b\u00A0c')
  })

  it('a soft hyphen next to a real hyphen survives save and readback', async () => {
    if (!SANS_PATHS.some((p) => existsSync(p))) return
    const result = await applyTextInserts(await blankPage(), [insert('one-two\u00ADthree')])
    expect(result.skipped).toEqual([])
    const text = (await readPdfText(result.bytes)).pages[0]!.text
    expect(text).toContain('one-two\u00ADthree')
  })

  it('plain inserts are unchanged by the alias pass', async () => {
    if (!SANS_PATHS.some((p) => existsSync(p))) return
    const result = await applyTextInserts(await blankPage(), [insert('plain text 42')])
    expect(result.skipped).toEqual([])
    const text = (await readPdfText(result.bytes)).pages[0]!.text
    expect(text).toContain('plain text 42')
  })
})
