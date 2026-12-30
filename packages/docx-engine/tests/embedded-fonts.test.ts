/** word/fonts/*.odttf: fontTable embed slots, ECMA-376 17.8.1 de-obfuscation, face listing. */
import { describe, expect, it } from 'vitest'
import {
  deobfuscateOdttf,
  isSfnt,
  parseDocx,
  parseFontTable,
  sfntCodePoints,
  sfntLineMetrics,
} from '../src/index'
import { buildDocx } from './helpers/build-docx'

const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const R_NS = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const KEY = '{AB6E25B2-8B6E-48E9-B1AF-D7B7CFCD6E9F}'
const KEY_BYTES = Uint8Array.from(
  KEY.replace(/[{}-]/g, '')
    .match(/../g)!
    .map((h) => parseInt(h, 16)),
)

/** TrueType magic + 12 fake table records, distinct byte per position */
function fakeSfnt(seed: number): Uint8Array {
  const b = new Uint8Array(64)
  for (let i = 0; i < b.length; i++) b[i] = (i * 7 + seed) & 0xff
  b.set([0x00, 0x01, 0x00, 0x00], 0)
  return b
}

function obfuscate(sfnt: Uint8Array): Uint8Array {
  const out = sfnt.slice()
  for (let i = 0; i < 32; i++) out[i] ^= KEY_BYTES[15 - (i % 16)]
  return out
}

const b64 = (b: Uint8Array) => Buffer.from(b).toString('base64')

describe('deobfuscateOdttf', () => {
  it('XORs the first 32 bytes with the reversed fontKey GUID', () => {
    const sfnt = fakeSfnt(3)
    const odttf = obfuscate(sfnt)
    expect(isSfnt(odttf)).toBe(false)
    expect(deobfuscateOdttf(odttf, KEY)).toEqual(sfnt)
    expect(odttf).not.toEqual(sfnt)
  })

  it('leaves unobfuscated parts and zero/missing keys alone', () => {
    const sfnt = fakeSfnt(5)
    expect(deobfuscateOdttf(sfnt, KEY)).toBe(sfnt)
    const scrambled = obfuscate(sfnt)
    expect(deobfuscateOdttf(scrambled, undefined)).toBe(scrambled)
    expect(deobfuscateOdttf(scrambled, '{00000000-0000-0000-0000-000000000000}')).toBe(scrambled)
  })

  it('restores table tags when the font key leaves the entire offset table intact (#3495)', () => {
    const key = '{AC6E98E7-0000-0000-0000-000000000000}'
    const sfnt = metricSfnt(2048, 1854, -434, 67)
    const encoded = sfnt.slice()
    for (const pos of [12, 28]) {
      for (const [i, octet] of [0xe7, 0x98, 0x6e, 0xac].entries()) encoded[pos + i] ^= octet
    }
    expect(isSfnt(encoded)).toBe(true)
    expect(sfntLineMetrics(encoded)).toBeNull()
    const before = encoded.slice()
    expect(deobfuscateOdttf(encoded, key)).toEqual(sfnt)
    expect(encoded).toEqual(before)
    expect(deobfuscateOdttf(sfnt, key)).toBe(sfnt)
    const truncated = encoded.subarray(0, 32)
    expect(deobfuscateOdttf(truncated, key)).toBe(truncated)
  })

  it('accepts OTTO and true magics', () => {
    expect(isSfnt(Uint8Array.from([0x4f, 0x54, 0x54, 0x4f, ...new Array(12).fill(0)]))).toBe(true)
    expect(isSfnt(Uint8Array.from([0x74, 0x72, 0x75, 0x65, ...new Array(12).fill(0)]))).toBe(true)
    expect(isSfnt(new Uint8Array(4))).toBe(false)
  })
})

/** sfnt with real head (unitsPerEm) and hhea (ascender/descender/lineGap) tables */
function metricSfnt(upm: number, asc: number, desc: number, gap: number): Uint8Array {
  const b = new Uint8Array(12 + 32 + 54 + 36)
  const dv = new DataView(b.buffer)
  dv.setUint32(0, 0x00010000)
  dv.setUint16(4, 2)
  const rec = (i: number, tag: string, off: number, len: number) => {
    b.set(
      [...tag].map((c) => c.charCodeAt(0)),
      12 + 16 * i,
    )
    dv.setUint32(12 + 16 * i + 8, off)
    dv.setUint32(12 + 16 * i + 12, len)
  }
  rec(0, 'head', 44, 54)
  rec(1, 'hhea', 98, 36)
  dv.setUint16(44 + 18, upm)
  dv.setInt16(98 + 4, asc)
  dv.setInt16(98 + 6, desc)
  dv.setInt16(98 + 8, gap)
  return b
}

describe('sfntLineMetrics', () => {
  it('reads the hhea line box in em units', () => {
    expect(sfntLineMetrics(metricSfnt(2000, 1968, -546, 0))).toEqual({
      ascent: 0.984,
      descent: 0.273,
      lineGap: 0,
    })
    expect(sfntLineMetrics(metricSfnt(2048, 1854, -434, 67))).toEqual({
      ascent: 1854 / 2048,
      descent: 434 / 2048,
      lineGap: 67 / 2048,
    })
  })

  it('returns null for faces without head/hhea or a zero em', () => {
    expect(sfntLineMetrics(fakeSfnt(1))).toBeNull()
    expect(sfntLineMetrics(metricSfnt(0, 1, -1, 0))).toBeNull()
    expect(sfntLineMetrics(new Uint8Array([0, 1, 0, 0, 0, 40]))).toBeNull()
  })
})

/** sfnt holding only a cmap: one (3,1) format 4 subtable, or a (3,10) format 12 one beside it */
function cmapSfnt(withFormat12: boolean): Uint8Array {
  const f4 = [
    ...[4, 48, 0, 6, 4, 2, 0],
    ...[0x41, 0x2611, 0xffff, 0],
    ...[0x41, 0x2610, 0xffff],
    ...[0x10000 - 0x40, 0, 1],
    ...[0, 4, 0],
    ...[0, 7],
  ]
  const records = withFormat12 ? 2 : 1
  const f4At = 4 + 8 * records
  const b = new Uint8Array(28 + f4At + 2 * f4.length + (withFormat12 ? 40 : 0))
  const dv = new DataView(b.buffer)
  dv.setUint32(0, 0x00010000)
  dv.setUint16(4, 1)
  b.set([0x63, 0x6d, 0x61, 0x70], 12)
  dv.setUint32(20, 28)
  dv.setUint32(24, b.length - 28)
  dv.setUint16(30, records)
  dv.setUint16(32, 3)
  dv.setUint16(34, 1)
  dv.setUint32(36, f4At)
  f4.forEach((v, i) => dv.setUint16(28 + f4At + 2 * i, v))
  if (withFormat12) {
    const at = f4At + 2 * f4.length
    dv.setUint16(40, 3)
    dv.setUint16(42, 10)
    dv.setUint32(44, at)
    dv.setUint16(28 + at, 12)
    dv.setUint32(28 + at + 12, 2)
    ;[0x41, 0x41, 1, 0x1f600, 0x1f601, 5].forEach((v, i) => dv.setUint32(28 + at + 16 + 4 * i, v))
  }
  return b
}

describe('sfntCodePoints', () => {
  it('lists the code points a format 4 cmap maps to a glyph', () => {
    expect(sfntCodePoints(cmapSfnt(false))).toEqual([
      [0x41, 0x41],
      [0x2611, 0x2611],
    ])
  })

  it('prefers the full-repertoire format 12 subtable', () => {
    expect(sfntCodePoints(cmapSfnt(true))).toEqual([
      [0x41, 0x41],
      [0x1f600, 0x1f601],
    ])
  })

  it('returns null for a face without a readable cmap', () => {
    expect(sfntCodePoints(metricSfnt(2048, 1854, -434, 67))).toBeNull()
    expect(sfntCodePoints(cmapSfnt(false).subarray(0, 60))).toBeNull()
    expect(sfntCodePoints(new Uint8Array(4))).toBeNull()
  })
})

describe('fontTable embed slots', () => {
  const fontTableXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:fonts ${W_NS} ${R_NS}>` +
    '<w:font w:name="Arial"><w:family w:val="swiss"/></w:font>' +
    `<w:font w:name="Fixture Sans"><w:family w:val="auto"/>` +
    `<w:embedRegular r:id="rId1" w:fontKey="${KEY}"/>` +
    `<w:embedBold r:id="rId2" w:fontKey="${KEY}"/>` +
    '<w:embedItalic r:id="rId3"/>' +
    `<w:embedBoldItalic r:id="rId4" w:fontKey="${KEY}"/>` +
    '</w:font>' +
    `<w:font w:name="Dangling"><w:embedRegular r:id="rId9" w:fontKey="${KEY}"/></w:font>` +
    '</w:fonts>'

  it('parses each slot with its rId and fontKey', () => {
    const entries = parseFontTable(fontTableXml)
    expect(entries[0].embedded).toBeUndefined()
    expect(entries[1].embedded).toEqual({
      regular: { rId: 'rId1', fontKey: KEY },
      bold: { rId: 'rId2', fontKey: KEY },
      italic: { rId: 'rId3' },
      boldItalic: { rId: 'rId4', fontKey: KEY },
    })
  })

  it('lists de-obfuscated faces from the package, skipping garbage and missing parts', async () => {
    const regular = fakeSfnt(1)
    const bold = fakeSfnt(2)
    const italic = fakeSfnt(3)
    const relsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font1.odttf"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font2.odttf"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="/word/fonts/font3.odttf"/>' +
      '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font4.odttf"/>' +
      '</Relationships>'
    const odttf = 'application/vnd.openxmlformats-officedocument.obfuscatedFont'
    const bytes = await buildDocx({
      bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>',
      extraParts: [
        {
          path: 'word/fontTable.xml',
          xml: fontTableXml,
          contentType:
            'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml',
        },
        {
          path: 'word/_rels/fontTable.xml.rels',
          xml: relsXml,
          contentType: 'application/vnd.openxmlformats-package.relationships+xml',
        },
      ],
      binaryParts: [
        {
          path: 'word/fonts/font1.odttf',
          base64: b64(obfuscate(regular)),
          extension: 'odttf',
          contentType: odttf,
        },
        {
          path: 'word/fonts/font2.odttf',
          base64: b64(obfuscate(bold)),
          extension: 'odttf',
          contentType: odttf,
        },
        {
          path: 'word/fonts/font3.odttf',
          base64: b64(italic),
          extension: 'odttf',
          contentType: odttf,
        },
        {
          path: 'word/fonts/font4.odttf',
          base64: b64(new Uint8Array(64).fill(0x42)),
          extension: 'odttf',
          contentType: odttf,
        },
      ],
    })
    const doc = await parseDocx(bytes)
    expect(doc.embeddedFonts?.map((f) => [f.family, f.bold, f.italic])).toEqual([
      ['Fixture Sans', false, false],
      ['Fixture Sans', true, false],
      ['Fixture Sans', false, true],
    ])
    expect(doc.embeddedFonts![0].data).toEqual(regular)
    expect(doc.embeddedFonts![1].data).toEqual(bold)
    expect(doc.embeddedFonts![2].data).toEqual(italic)
    expect(doc.embeddedFonts![0].lineMetrics).toBeUndefined()
  })

  it('omits embeddedFonts when the fontTable has no embed slots', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>' }))
    expect(doc.embeddedFonts).toBeUndefined()
  })
})
