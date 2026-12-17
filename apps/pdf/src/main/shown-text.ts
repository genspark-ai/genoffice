const WHITE = 1
const DELIMITER = 2
const NUMERIC = 4
const KIND = new Uint8Array(256)
for (const byte of [0x00, 0x09, 0x0a, 0x0c, 0x0d, 0x20]) KIND[byte] = WHITE
for (const char of '()<>[]{}/%') KIND[char.charCodeAt(0)] = DELIMITER
for (const char of '0123456789+-.') KIND[char.charCodeAt(0)] = NUMERIC

/**
 * Bytes of string operands, other than spaces and NULs, that a content stream
 * hands to text-showing operators, counted up to `enough`. Strings, comments and inline image data are stepped
 * over so their bytes are not read as operators.
 */
export function shownTextBytes(content: Uint8Array, enough: number): number {
  let shown = 0
  let pending = 0
  let at = 0
  const end = content.length
  while (at < end && shown < enough) {
    const byte = content[at]!
    if (byte === 0x28) {
      let depth = 1
      for (at += 1; at < end && depth > 0; at += 1) {
        let inside = content[at]!
        if (inside === 0x5c) {
          const escaped = escapedByte(content, at + 1)
          at += escaped.length
          if (escaped.length === 0 || escaped.blank) continue
          inside = 0x5c
        } else if (inside === 0x28) depth += 1
        else if (inside === 0x29) depth -= 1
        if (depth > 0 && inside !== 0x20 && inside !== 0x00) pending += 1
      }
    } else if (byte === 0x3c && content[at + 1] !== 0x3c) {
      const start = at + 1
      at = content.indexOf(0x3e, start)
      if (at < 0) at = end
      pending += hexNonBlank(content, start, at)
      at += 1
    } else if (byte === 0x25) {
      while (at < end && content[at] !== 0x0a && content[at] !== 0x0d) at += 1
    } else if (KIND[byte]! & (WHITE | DELIMITER)) {
      at += 1
    } else {
      const start = at
      while (at < end && !(KIND[content[at]!]! & (WHITE | DELIMITER))) at += 1
      // operands (numbers, names) leave the strings before them standing
      if (KIND[byte] === NUMERIC || content[start - 1] === 0x2f) continue
      const second = at - start === 2 ? content[start + 1] : -1
      const shows =
        at - start === 1
          ? byte === 0x27 || byte === 0x22
          : byte === 0x54 && (second === 0x6a || second === 0x4a)
      if (shows) shown += pending
      pending = 0
      if (byte === 0x42 && second === 0x49) at = afterInlineImage(content, at)
    }
  }
  return Math.min(shown, enough)
}

/** What follows a backslash in a literal string: how many bytes it takes and
    whether it stands for a blank (octal 0 or 40, a control character) or for
    nothing at all (a line continuation) */
function escapedByte(content: Uint8Array, at: number): { length: number; blank: boolean } {
  const octal = (byte: number | undefined) => byte !== undefined && byte >= 0x30 && byte <= 0x37
  if (octal(content[at])) {
    let length = 1
    while (length < 3 && octal(content[at + length])) length += 1
    const value = parseInt(String.fromCharCode(...content.subarray(at, at + length)), 8) & 0xff
    return { length, blank: value === 0x20 || value === 0x00 }
  }
  const byte = content[at]
  if (byte === 0x0d) return { length: content[at + 1] === 0x0a ? 2 : 1, blank: true }
  // n r t b f are control characters; any other byte stands for itself
  return { length: 1, blank: byte === 0x0a || 'nrtbf'.includes(String.fromCharCode(byte ?? 0)) }
}

/** bytes of a hex string other than 00 and 20 */
function hexNonBlank(content: Uint8Array, start: number, end: number): number {
  let count = 0
  let high = -1
  for (let at = start; at < end; at += 1) {
    const digit = content[at]!
    if (KIND[digit] === WHITE) continue
    if (high < 0) high = digit
    else {
      if (!((high === 0x30 || high === 0x32) && digit === 0x30)) count += 1
      high = -1
    }
  }
  return count
}

function afterInlineImage(content: Uint8Array, from: number): number {
  for (let at = content.indexOf(0x49, from); at >= 0; at = content.indexOf(0x49, at + 1)) {
    // ID, then the data, then EI between white space
    if (content[at + 1] !== 0x44 || KIND[content[at - 1]!] !== WHITE) continue
    for (let e = content.indexOf(0x45, at + 2); e >= 0; e = content.indexOf(0x45, e + 1)) {
      const closes = content[e + 1] === 0x49 && KIND[content[e - 1]!] === WHITE
      if (closes && (e + 2 >= content.length || KIND[content[e + 2]!] === WHITE)) return e + 2
    }
    break
  }
  return content.length
}
