/**
 * The text of a file: in the encoding its byte order mark says, or the one its XML declaration
 * names, which was read as bytes and so is no encoding of two bytes a character; else UTF-8.
 */
export function decoded(bytes: Uint8Array): string {
  const mark =
    bytes[0] === 0xff && bytes[1] === 0xfe
      ? 'utf-16le'
      : bytes[0] === 0xfe && bytes[1] === 0xff
        ? 'utf-16be'
        : undefined
  const head = String.fromCharCode(...bytes.subarray(0, 200))
  const named = /^\s*<\?xml[^>]*\bencoding\s*=\s*["']([\w.:-]+)["']/i.exec(head)?.[1]
  const told =
    named && !/^(?:utf-?(?:16|32)|ucs|iso-10646|unicode)/i.test(named) ? named : undefined
  try {
    return new TextDecoder(mark ?? told ?? 'utf-8').decode(bytes)
  } catch {
    return new TextDecoder().decode(bytes)
  }
}
