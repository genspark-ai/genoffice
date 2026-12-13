import { describe, expect, it } from 'vitest'
import { MAX_PICTURE_SIDE, parseBoardPicture } from '../src/main/board-picture'

function pngUrl(width: number, height: number, body = 16): string {
  const bytes = Buffer.alloc(24 + body)
  Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]).copy(bytes)
  bytes.writeUInt32BE(13, 8)
  bytes.write('IHDR', 12, 'latin1')
  bytes.writeUInt32BE(width, 16)
  bytes.writeUInt32BE(height, 20)
  return `data:image/png;base64,${bytes.toString('base64')}`
}

describe('parseBoardPicture', () => {
  it('accepts a PNG data URL whose header carries the stated size', () => {
    const url = pngUrl(640, 360)
    const picture = parseBoardPicture(url, 640, 360)
    expect(picture).toEqual({
      dataUrl: url,
      base64: url.slice('data:image/png;base64,'.length),
      width: 640,
      height: 360,
    })
  })

  it('rejects anything that is not a base64 PNG data URL', () => {
    const base64 = pngUrl(10, 10).split(',')[1]!
    for (const url of [
      undefined,
      42,
      '',
      `data:image/jpeg;base64,${base64}`,
      `data:image/png,${base64}`,
      `https://example.com/board.png`,
      `data:image/png;base64,${base64}<svg>`,
      `data:image/png;base64,${base64.slice(0, -1)}`,
      `data:image/png;base64,${Buffer.alloc(40).toString('base64')}`,
      'data:image/png;base64,',
    ]) {
      expect(() => parseBoardPicture(url, 10, 10)).toThrow('Invalid board picture.')
    }
  })

  it('rejects a size that is not a positive integer within the export limit', () => {
    const url = pngUrl(10, 10)
    for (const size of [0, -1, 1.5, NaN, '10', undefined, MAX_PICTURE_SIDE + 1]) {
      expect(() => parseBoardPicture(url, size, 10)).toThrow('Invalid board picture.')
      expect(() => parseBoardPicture(url, 10, size)).toThrow('Invalid board picture.')
    }
    expect(() => parseBoardPicture(pngUrl(MAX_PICTURE_SIDE, 1), MAX_PICTURE_SIDE, 1)).not.toThrow()
  })

  it('rejects a stated size the PNG header does not carry', () => {
    expect(() => parseBoardPicture(pngUrl(640, 360), 360, 640)).toThrow('Invalid board picture.')
  })
})
