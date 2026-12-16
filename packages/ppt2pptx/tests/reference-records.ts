// The TypeScript implementation the Rust port (packages/core-wasm/rust/src/ppt) replaced:
// src/records.ts as it was, kept for the differential tests.
import { LegacyPptError } from '../src/errors'

/**
 * The MS-PPT record walk. Every record opens with a 16-bit (version:4 |
 * instance:12), a 16-bit type, and a 32-byte length; container records carry
 * version 0xF and hold further records, atoms hold their own bytes.
 */

export const RECORD_HEADER = 8

export interface PptRecord {
  /** the 4-bit version */
  version: number
  /** the 12-bit instance */
  instance: number
  type: number
  /** payload length as the header declares */
  length: number
  /** offset of the payload inside the stream */
  offset: number
}

export const PPT_TYPES = {
  documentContainer: 0x03e8,
  environment: 0x03f2,
  ppDrawingGroup: 0x040b,
  ppDrawing: 0x040c,
  fontCollection: 0x07d5,
  colorSchemeAtom: 0x07f0,
  oePlaceholderAtom: 0x0bc3,
  outlineTextRefAtom: 0x0f9e,
  styleTextPropAtom: 0x0fa1,
  txMasterStyleAtom: 0x0fa3,
  textRulerAtom: 0x0fa6,
  fontEntityAtom: 0x0fb7,
  documentAtom: 0x03e9,
  endDocument: 0x03ea,
  slideContainer: 0x03ee,
  slideAtom: 0x03ef,
  notesContainer: 0x03f0,
  slidePersistAtom: 0x03f3,
  mainMasterContainer: 0x03f8,
  textHeaderAtom: 0x0f9f,
  textCharsAtom: 0x0fa0,
  textBytesAtom: 0x0fa8,
  slideListWithText: 0x0ff0,
  cString: 0x0fba,
  styleTextProp9Atom: 0x0fac,
  outlineTextProps9: 0x0fae,
  outlineTextPropsHeader9Atom: 0x0faf,
  list: 0x07d0,
  progTags: 0x1388,
  progBinaryTag: 0x138a,
  binaryTagExtension: 0x138b,
  userEditAtom: 0x0ff5,
  currentUserAtom: 0x0ff6,
  persistPtrIncrementalBlock: 0x1772,
  /** Escher OfficeArtClientTextbox: an atom whose payload holds MS-PPT text records */
  escherClientTextbox: 0xf00d,
} as const

/** Walk the records of one stream (flat; consumers recurse into containers). */
export function* walkRecords(
  stream: Uint8Array,
  from = 0,
  to = stream.length,
): Generator<PptRecord> {
  let at = from
  while (at + RECORD_HEADER <= to) {
    const head = stream[at]! | (stream[at + 1]! << 8)
    const type = stream[at + 2]! | (stream[at + 3]! << 8)
    const v = new DataView(stream.buffer, stream.byteOffset + at + 4, 4)
    const length = v.getUint32(0, true)
    const offset = at + RECORD_HEADER
    if (offset + length > to) {
      throw new LegacyPptError('truncated', `record ${type.toString(16)} claims ${length} bytes`)
    }
    yield { version: head & 0x000f, instance: head >> 4, type, length, offset }
    at = offset + length
  }
}

/**
 * The same walk for the drawing / style layers: a damaged record ends the
 * walk instead of failing the deck, so one bad master or shape costs only
 * itself.
 */
export function* walkRecordsLenient(
  stream: Uint8Array,
  from = 0,
  to = stream.length,
): Generator<PptRecord> {
  let at = from
  while (at + RECORD_HEADER <= to) {
    const head = stream[at]! | (stream[at + 1]! << 8)
    const type = stream[at + 2]! | (stream[at + 3]! << 8)
    const length = new DataView(stream.buffer, stream.byteOffset + at + 4, 4).getUint32(0, true)
    const offset = at + RECORD_HEADER
    if (offset + length > to) return
    yield { version: head & 0x000f, instance: head >> 4, type, length, offset }
    at = offset + length
  }
}

export function payloadOf(stream: Uint8Array, record: PptRecord): Uint8Array {
  return stream.subarray(record.offset, record.offset + record.length)
}

/**
 * True when the payload is itself a record stream: MS-PPT containers carry
 * version 0xF, and the Escher OfficeArtClientTextbox atom (version 0) holds
 * the shape's TextHeaderAtom / TextCharsAtom pair instead of raw bytes.
 */
export function isRecordContainer(record: PptRecord): boolean {
  return record.version === 0xf || record.type === PPT_TYPES.escherClientTextbox
}

/** decode a TextCharsAtom payload: UTF-16LE with PowerPoint's control runes */
export function decodeTextChars(payload: Uint8Array): string {
  return normalizeRunes(rawTextChars(payload))
}

/** decode a TextBytesAtom payload: one byte per char (ANSI, i.e. Windows-1252;
    latin1 covers the bytes outside the 0x80–0x9F block) */
export function decodeTextBytes(payload: Uint8Array): string {
  return normalizeRunes(rawTextBytes(payload))
}

/** the text as PowerPoint stores it: '\r' ends a paragraph, '\u000b' breaks a line */
export function rawTextChars(payload: Uint8Array): string {
  const text = new TextDecoder('utf-16le').decode(payload)
  return nameSpecials(text)
}

export function rawTextBytes(payload: Uint8Array): string {
  const text = Array.from(payload, (b) => String.fromCharCode(b)).join('')
  return nameSpecials(text)
}

/** names the cp1252 runes and blanks the bullet markers, one char for one so run counts still line up */
function nameSpecials(text: string): string {
  return [...text]
    .map((ch) => (ch === '\u001e' || ch === '\u001f' ? ' ' : (CP1252_SPECIALS[ch] ?? ch)))
    .join('')
}

/**
 * Windows-1252's 0x80–0x9F block: latin1 reads those bytes as C1 controls, but
 * in the ANSI codepage a slide's bytes atom comes from they are punctuation.
 * The five bytes cp1252 leaves undefined (0x81, 0x8D, 0x8F, 0x90, 0x9D) keep
 * their latin1 value.
 */
const CP1252_SPECIALS: Record<string, string> = {
  '\u0080': '\u20ac', // €
  '\u0082': '\u201a', // ‚
  '\u0083': '\u0192', // ƒ
  '\u0084': '\u201e', // „
  '\u0085': '\u2026', // …
  '\u0086': '\u2020', // †
  '\u0087': '\u2021', // ‡
  '\u0088': '\u02c6', // ˆ
  '\u0089': '\u2030', // ‰
  '\u008a': '\u0160', // Š
  '\u008b': '\u2039', // ‹
  '\u008c': '\u0152', // Œ
  '\u008e': '\u017d', // Ž
  '\u0091': '\u2018', // ‘
  '\u0092': '\u2019', // ’
  '\u0093': '\u201c', // “
  '\u0094': '\u201d', // ”
  '\u0095': '\u2022', // •
  '\u0096': '\u2013', // –
  '\u0097': '\u2014', // —
  '\u0098': '\u02dc', // ˜
  '\u0099': '\u2122', // ™
  '\u009a': '\u0161', // š
  '\u009b': '\u203a', // ›
  '\u009c': '\u0153', // œ
  '\u009e': '\u017e', // ž
  '\u009f': '\u0178', // Ÿ
}

/** PowerPoint text carries its own paragraph/format runes (\u000B vertical tab
    = soft break, \u001E bullet-in-paragraph, ...); they become newlines or
    disappear, so a converted slide reads like the original */
function normalizeRunes(text: string): string {
  return [...text]
    .map((ch) => {
      if (ch === '\u000b') return '\n'
      // the bullet-in-paragraph rune separates visually where a glyph follows
      if (ch === '\u001e' || ch === '\u001f') return ' '
      return CP1252_SPECIALS[ch] ?? ch
    })
    .join('')
    .replace(/\r\n?/g, '\n')
}
