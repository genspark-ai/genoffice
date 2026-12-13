export interface BoardPicture {
  dataUrl: string
  base64: string
  width: number
  height: number
}

const PREFIX = 'data:image/png;base64,'
const PNG_SIGNATURE = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
export const MAX_PICTURE_SIDE = 4096
export const MAX_PICTURE_BASE64_CHARS = 64 * 1024 * 1024

const side = (value: unknown): value is number =>
  Number.isInteger(value) && (value as number) >= 1 && (value as number) <= MAX_PICTURE_SIDE

export function parseBoardPicture(dataUrl: unknown, width: unknown, height: unknown): BoardPicture {
  const invalid = new Error('Invalid board picture.')
  if (typeof dataUrl !== 'string' || !dataUrl.startsWith(PREFIX)) throw invalid
  if (dataUrl.length > PREFIX.length + MAX_PICTURE_BASE64_CHARS) throw invalid
  if (!side(width) || !side(height)) throw invalid
  const base64 = dataUrl.slice(PREFIX.length)
  if (base64.length % 4 !== 0 || !/^[A-Za-z0-9+/]+={0,2}$/.test(base64)) throw invalid
  const head = Buffer.from(base64.slice(0, 32), 'base64')
  if (
    head.length < 24 ||
    !head.subarray(0, 8).equals(PNG_SIGNATURE) ||
    head.toString('latin1', 12, 16) !== 'IHDR' ||
    head.readUInt32BE(16) !== width ||
    head.readUInt32BE(20) !== height
  ) {
    throw invalid
  }
  return { dataUrl, base64, width, height }
}
