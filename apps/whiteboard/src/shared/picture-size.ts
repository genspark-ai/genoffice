export type PictureKind = 'png' | 'jpeg' | 'gif' | 'webp'

/** What kind of picture the bytes are and how many pixels it has each way; nothing when they do not say. */
export function pictureSize(
  bytes: Uint8Array,
): { kind: PictureKind; width: number; height: number } | undefined {
  try {
    return sizeOf(bytes)
  } catch {
    // a head cut short of what it says it holds
    return
  }
}

function sizeOf(bytes: Uint8Array): ReturnType<typeof pictureSize> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const tag = (at: number, length: number) =>
    String.fromCharCode(...bytes.subarray(at, at + length))
  const sized = (kind: PictureKind, width: number, height: number) =>
    width > 0 && height > 0 ? { kind, width, height } : undefined
  if (bytes.length >= 24 && view.getUint32(0) === 0x89504e47 && tag(12, 4) === 'IHDR')
    return sized('png', view.getUint32(16), view.getUint32(20))
  if (bytes.length >= 10 && tag(0, 3) === 'GIF')
    return sized('gif', view.getUint16(6, true), view.getUint16(8, true))
  if (bytes.length >= 30 && tag(0, 4) === 'RIFF' && tag(8, 4) === 'WEBP') {
    const form = tag(12, 4)
    if (form === 'VP8X')
      return sized(
        'webp',
        1 + (view.getUint32(24, true) & 0xffffff),
        1 + (view.getUint32(27, true) & 0xffffff),
      )
    if (form === 'VP8L') {
      const bits = view.getUint32(21, true)
      return sized('webp', 1 + (bits & 0x3fff), 1 + ((bits >> 14) & 0x3fff))
    }
    if (form === 'VP8 ')
      return sized('webp', view.getUint16(26, true) & 0x3fff, view.getUint16(28, true) & 0x3fff)
    return
  }
  if (bytes.length < 4 || view.getUint16(0) !== 0xffd8) return
  // the frame header of a JPEG, after the segments before it
  for (let at = 2; at + 9 < bytes.length;) {
    if (bytes[at] !== 0xff) return
    // any number of fill bytes may come before a marker
    if (bytes[at + 1] === 0xff) {
      at++
      continue
    }
    const mark = bytes[at + 1]
    if (mark >= 0xc0 && mark <= 0xcf && mark !== 0xc4 && mark !== 0xc8 && mark !== 0xcc)
      return sized('jpeg', view.getUint16(at + 7), view.getUint16(at + 5))
    at += 2 + view.getUint16(at + 2)
  }
  return
}
