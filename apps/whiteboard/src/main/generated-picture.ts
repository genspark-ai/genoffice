const KINDS: [mime: string, starts: (bytes: Buffer) => boolean][] = [
  ['image/png', (bytes) => bytes.subarray(0, 8).equals(Buffer.from('\x89PNG\r\n\x1a\n', 'latin1'))],
  ['image/jpeg', (bytes) => bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff],
  ['image/gif', (bytes) => /^GIF8[79]a/.test(bytes.toString('latin1', 0, 6))],
  [
    'image/webp',
    (bytes) =>
      bytes.toString('latin1', 0, 4) === 'RIFF' && bytes.toString('latin1', 8, 12) === 'WEBP',
  ],
]

/** A generated image as a data URL, typed by its own bytes: a download's label is not always the format. */
export function generatedPictureDataUrl(bytes: Uint8Array): string {
  const buffer = Buffer.from(bytes)
  const kind = KINDS.find(([, starts]) => starts(buffer))
  if (!kind) throw new Error('The generated image is not in a format a board can hold.')
  return `data:${kind[0]};base64,${buffer.toString('base64')}`
}
