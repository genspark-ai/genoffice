/// ECMA-376 Part 1 §22.4.2.4: characters illegal in XML (and CR, which XML
/// parsers would fold into LF) are stored in cell text as `_xHHHH_`; a
/// literal `_x` that would read as an escape is itself written `_x005F_x…`.
/// Formula text never carries these escapes.

export function decodeXlsxEscapes(text: string): string {
  if (!text.includes('_x')) return text
  return text.replace(/_x([0-9A-Fa-f]{4})_/g, (match, hex: string) => {
    const code = Number.parseInt(hex, 16)
    return code >= 0xd800 && code <= 0xdfff ? match : String.fromCharCode(code)
  })
}

// eslint-disable-next-line no-control-regex -- illegal XML chars (and CR) are the subject
const ILLEGAL_XML_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF\r]/g

// Lone surrogates matched with lookaround — a raw D800–DFFF class would split valid emoji.
// Dropped rather than escaped: decodeXlsxEscapes refuses to rehydrate a
// _xD8xx_-shaped escape (it could collide with a legitimate literal _x
// marker for a BMP character someone typed), so writing a lone surrogate
// as _xD840_ would come back as that literal seven-character string
// instead of being restored or removed — worse than just dropping it here.
const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g

export function encodeXlsxEscapes(text: string): string {
  // Drop lone surrogates first: removing one after the `_x005F_` guard can
  // join `_` and `xHHHH_` into a new escape the guard never saw.
  return text
    .replace(LONE_SURROGATE, '')
    .replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_')
    .replace(
      ILLEGAL_XML_CHARS,
      (character) => `_x${character.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`,
    )
}

const XML_NAMED_ENTITIES: Record<string, string> = {
  quot: '"',
  apos: "'",
  lt: '<',
  gt: '>',
  amp: '&',
}

/// Single-pass decode of the XML named entities plus numeric character
/// references (&#dd; / &#xhh;), which some producers use for non-ASCII text.
export function decodeXmlText(input: string): string {
  const codeOf = (ref: string): number =>
    ref[0] === 'x' || ref[0] === 'X' ? Number.parseInt(ref.slice(1), 16) : Number(ref)
  // the low half of a pair already written out with its high half
  let consumedAt = -1
  return input.replace(
    /&(?:#(x[0-9A-Fa-f]+|[0-9]+)|(quot|apos|lt|gt|amp));(?=(?:&#(x[0-9A-Fa-f]+|[0-9]+);)?)/g,
    (
      match,
      ref: string | undefined,
      named: string | undefined,
      next: string | undefined,
      offset: number,
    ) => {
      if (named !== undefined) return XML_NAMED_ENTITIES[named] ?? match
      if (offset === consumedAt) return ''
      const code = codeOf(ref!)
      if (code >= 0xd800 && code <= 0xdfff) {
        // some producers write an astral character as two surrogate references
        const low = next === undefined ? -1 : codeOf(next)
        if (code <= 0xdbff && low >= 0xdc00 && low <= 0xdfff) {
          consumedAt = offset + match.length
          return String.fromCharCode(code, low)
        }
        // a lone surrogate cannot be carried by XML 1.0 — keep the reference
        // text, the same rule _xHHHH_ decoding applies, so a resave stays valid
        return match
      }
      return code <= 0x10ffff ? String.fromCodePoint(code) : match
    },
  )
}

/** Excel writes a boolean cell as 1/0; other producers spell it true/false. */
export function isTrueBooleanCell(rawValue: string): boolean {
  const raw = rawValue.trim().toLowerCase()
  return raw === '1' || raw === 'true'
}
