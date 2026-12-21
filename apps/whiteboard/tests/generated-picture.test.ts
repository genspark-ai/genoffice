import { describe, expect, it } from 'vitest'
import { generatedPictureDataUrl } from '../src/main/generated-picture'

const bytes = (text: string) => Buffer.from(text + '\0\0\0\0', 'latin1')

describe('generated picture', () => {
  it('is typed by its bytes, whatever the download called it', () => {
    expect(generatedPictureDataUrl(bytes('\x89PNG\r\n\x1a\n'))).toMatch(/^data:image\/png;base64,/)
    expect(generatedPictureDataUrl(bytes('\xff\xd8\xff\xe0'))).toMatch(/^data:image\/jpeg;base64,/)
    expect(generatedPictureDataUrl(bytes('GIF89a'))).toMatch(/^data:image\/gif;base64,/)
    expect(generatedPictureDataUrl(bytes('RIFF\x10\0\0\0WEBPVP8 '))).toMatch(
      /^data:image\/webp;base64,/,
    )
  })

  it('is refused when it is not an image a board holds: an error page, an SVG', () => {
    expect(() => generatedPictureDataUrl(bytes('<html><body>403'))).toThrow()
    expect(() => generatedPictureDataUrl(bytes('<svg xmlns='))).toThrow()
    expect(() => generatedPictureDataUrl(new Uint8Array())).toThrow()
  })
})
