/** Windows character sets and code pages as RTF names them, decoded through TextDecoder. */

export const SYMBOL_CODEPAGE = -2

const CODEPAGE_BY_CHARSET: Record<number, number> = {
  2: SYMBOL_CODEPAGE,
  77: 10000,
  128: 932,
  129: 949,
  130: 1361,
  134: 936,
  136: 950,
  161: 1253,
  162: 1254,
  163: 1258,
  177: 1255,
  178: 1256,
  186: 1257,
  204: 1251,
  222: 874,
  238: 1250,
}

const JOHAB_CODEPAGE = 1361

const LABEL_BY_CODEPAGE: Record<number, string> = {
  437: 'windows-1252',
  850: 'windows-1252',
  866: 'ibm866',
  874: 'windows-874',
  932: 'shift_jis',
  936: 'gbk',
  949: 'euc-kr',
  950: 'big5',
  1250: 'windows-1250',
  1251: 'windows-1251',
  1252: 'windows-1252',
  1253: 'windows-1253',
  1254: 'windows-1254',
  1255: 'windows-1255',
  1256: 'windows-1256',
  1257: 'windows-1257',
  1258: 'windows-1258',
  10000: 'macintosh',
  65001: 'utf-8',
}

const DOUBLE_BYTE = new Set([932, 936, 949, 950, JOHAB_CODEPAGE])

/** the code page a font's charset selects; undefined leaves the document's own */
export function codepageOfCharset(charset: number | undefined): number | undefined {
  return charset === undefined ? undefined : CODEPAGE_BY_CHARSET[charset]
}

export const isDoubleByteCodepage = (codepage: number): boolean => DOUBLE_BYTE.has(codepage)

const WINDOWS_1252_HIGH =
  '\u20ac\u0081\u201a\u0192\u201e\u2026\u2020\u2021\u02c6\u2030\u0160\u2039\u0152\u008d\u017d\u008f' +
  '\u0090\u2018\u2019\u201c\u201d\u2022\u2013\u2014\u02dc\u2122\u0161\u203a\u0153\u009d\u017e\u0178'

/** Node's own windows-1252 decoder leaves 0x80-0x9F as C1 controls */
function decodeWindows1252(bytes: Uint8Array): string {
  let out = ''
  for (const byte of bytes)
    out += byte >= 0x80 && byte < 0xa0 ? WINDOWS_1252_HIGH[byte - 0x80]! : String.fromCharCode(byte)
  return out
}

const JOHAB_MEDIAL = [
  -1, -1, 0, 1, 2, 3, 4, 5, -1, -1, 6, 7, 8, 9, 10, 11, -1, -1, 12, 13, 14, 15, 16, 17, -1, -1, 18,
  19, 20, 21, -1, -1,
]
/** compatibility jamo, as offsets from U+3131, of a lone initial or final consonant */
const JOHAB_INITIAL_JAMO = [0, 1, 3, 6, 7, 8, 16, 17, 18, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29]
const JOHAB_FINAL_JAMO = [
  0, 1, 2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 19, 20, 21, 22, 23, 25, 26, 27, 28, 29,
]

/**
 * No decoder ships for Johab. Its syllables are three 5-bit jamo indexes,
 * and the rest is KS X 1001 at other positions, which the EUC-KR decoder reads.
 */
function decodeJohab(bytes: Uint8Array): string {
  let out = ''
  for (let i = 0; i < bytes.length; i++) {
    const lead = bytes[i]!
    if (lead < 0x80) {
      out += String.fromCharCode(lead)
      continue
    }
    const trail = bytes[i + 1]
    const char = trail === undefined ? undefined : johabPair(lead, trail)
    if (char === undefined) {
      out += '\ufffd'
      continue
    }
    out += char
    i++
  }
  return out
}

function johabPair(lead: number, trail: number): string | undefined {
  if (lead < 0xd8) {
    const initial = ((lead >> 2) & 0x1f) - 1
    const medial = JOHAB_MEDIAL[((lead << 3) | (trail >> 5)) & 0x1f]!
    const last = trail & 0x1f
    const final = last === 18 || last > 29 ? -1 : last < 18 ? last : last - 1
    if (initial < 0 || initial > 19 || medial < 0 || final < 1) return undefined
    if (initial > 0 && medial > 0)
      return String.fromCharCode(0xac00 + (initial - 1) * 588 + (medial - 1) * 28 + final - 1)
    const set = (initial > 0 ? 1 : 0) + (medial > 0 ? 1 : 0) + (final > 1 ? 1 : 0)
    if (set === 0) return '\u3000'
    if (set > 1) return undefined
    if (initial > 0) return String.fromCharCode(0x3131 + JOHAB_INITIAL_JAMO[initial - 1]!)
    if (medial > 0) return String.fromCharCode(0x314f + medial - 1)
    return String.fromCharCode(0x3131 + JOHAB_FINAL_JAMO[final - 2]!)
  }
  if (lead === 0xdf || lead > 0xf9 || trail < 0x31 || trail === 0xff) return undefined
  if ((trail >= 0x7f && trail < 0x91) || (lead === 0xda && trail >= 0xa1 && trail <= 0xd3))
    return undefined
  // the two signs code page 949 added, which the EUC-KR decoder does not know
  if (lead === 0xd9 && (trail === 0xe6 || trail === 0xe7))
    return trail === 0xe6 ? '\u20ac' : '\u00ae'
  const column = trail < 0x91 ? trail - 0x31 : trail - 0x43
  const row = (lead < 0xe0 ? 2 * (lead - 0xd9) : 2 * lead - 0x197) + (column < 0x5e ? 0 : 1)
  const text = decodeBytes(Uint8Array.of(row + 0xa1, (column % 0x5e) + 0xa1), 949)
  return text.length === 1 && text !== '\ufffd' ? text : undefined
}

const decoders = new Map<number, InstanceType<typeof TextDecoder>>()

export function decodeBytes(bytes: Uint8Array, codepage: number): string {
  if (codepage === SYMBOL_CODEPAGE) {
    // a symbol font's glyphs live in the private-use block, as Word stores them
    let out = ''
    for (const byte of bytes) out += String.fromCharCode(byte <= 0x20 ? byte : 0xf000 + byte)
    return out
  }
  if (codepage === JOHAB_CODEPAGE) return decodeJohab(bytes)
  const label = LABEL_BY_CODEPAGE[codepage] ?? 'windows-1252'
  if (label === 'windows-1252') return decodeWindows1252(bytes)
  let decoder = decoders.get(codepage)
  if (!decoder) {
    try {
      decoder = new TextDecoder(label)
    } catch {
      return decodeWindows1252(bytes)
    }
    decoders.set(codepage, decoder)
  }
  return decoder.decode(bytes)
}
