import { describe, expect, it } from 'vitest'
import { removeBackground, type PixelImage } from '../src/cutout'
import { SUBJECT_TOLERANCE, cutoutGuard, cutoutGuardOf, shownPixels } from '../src/cutout-guard'

type Grey = number

/** a grey picture: `base` everywhere, then each box painted over it */
function picture(
  width: number,
  height: number,
  base: Grey,
  boxes: Array<{ x: number; y: number; w: number; h: number; grey: Grey; alpha?: number }> = [],
): PixelImage {
  const data = new Uint8ClampedArray(width * height * 4)
  const paint = (x: number, y: number, grey: Grey, alpha = 255) =>
    data.set([grey, grey, grey, alpha], (y * width + x) * 4)
  for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) paint(x, y, base)
  for (const box of boxes)
    for (let y = box.y; y < box.y + box.h; y++)
      for (let x = box.x; x < box.x + box.w; x++) paint(x, y, box.grey, box.alpha)
  return { data, width, height }
}

/** the guard as a dialog asks it: the subject from the same picture, the result at `tolerance` */
function guardAt(img: PixelImage, tolerance: number) {
  const guard = cutoutGuardOf(img.data, removeBackground(img, SUBJECT_TOLERANCE).data)
  return guard(removeBackground(img, tolerance).data)
}

describe('shownPixels', () => {
  it('counts what shows, not what is transparent or next to it', () => {
    const img = picture(4, 1, 0, [
      { x: 0, y: 0, w: 1, h: 1, grey: 0, alpha: 0 },
      { x: 1, y: 0, w: 1, h: 1, grey: 0, alpha: 15 },
      { x: 2, y: 0, w: 1, h: 1, grey: 0, alpha: 16 },
    ])
    expect(shownPixels(img.data)).toBe(2)
  })
})

describe('cutoutGuard on counts', () => {
  const shown = 100_000

  it('says nothing about a picture that shows nothing', () => {
    expect(cutoutGuard({ shown: 0, kept: 0, subject: 0 })).toBeNull()
  })

  it('refuses a result with nothing left, whatever the subject was', () => {
    expect(cutoutGuard({ shown, kept: 0, subject: 0 })).toBe('block')
    expect(cutoutGuard({ shown, kept: 0, subject: 30_000 })).toBe('block')
  })

  it('passes a small subject that is still there: 99.98% removed, the subject whole', () => {
    expect(cutoutGuard({ shown, kept: 20, subject: 22 })).toBeNull()
    // a tolerance under the subject's own leaves more than the subject
    expect(cutoutGuard({ shown, kept: 500, subject: 22 })).toBeNull()
  })

  it('refuses when a thousandth is left and all but a fiftieth of the subject is gone', () => {
    expect(cutoutGuard({ shown, kept: 100, subject: 5_000 })).toBe('block')
    expect(cutoutGuard({ shown, kept: 1, subject: 20_000 })).toBe('block')
  })

  it('only warns where the picture cannot say', () => {
    // just over a thousandth left
    expect(cutoutGuard({ shown, kept: 101, subject: 20_000 })).toBe('warn')
    // a thousandth left, a tenth of the subject with it
    expect(cutoutGuard({ shown, kept: 100, subject: 1_000 })).toBe('warn')
    // a twentieth left, two thirds of the subject gone
    expect(cutoutGuard({ shown, kept: 5_000, subject: 15_000 })).toBe('warn')
  })

  it('is quiet below either measure', () => {
    // more than a twentieth left
    expect(cutoutGuard({ shown, kept: 5_001, subject: 60_000 })).toBeNull()
    // less than two thirds of the subject gone
    expect(cutoutGuard({ shown, kept: 3_400, subject: 10_000 })).toBeNull()
  })
})

describe('cutoutGuard on what removeBackground does', () => {
  it('passes a very small subject on a plain background at every tolerance that keeps it', () => {
    // 36 of 40 000 pixels: 99.91% of the picture goes, and should
    const img = picture(200, 200, 255, [{ x: 97, y: 97, w: 6, h: 6, grey: 20 }])
    for (const tolerance of [0, 10, 30, 60, 90]) expect(guardAt(img, tolerance)).toBeNull()
    // black is 92 out of 100 away from white: from there the subject goes too
    expect(guardAt(img, 95)).toBe('block')
  })

  it('refuses when the starting tolerance takes the subject, until it is lowered', () => {
    // the subject is 50 grey levels off the background: within 30, outside 10
    const img = picture(120, 80, 120, [{ x: 40, y: 25, w: 40, h: 30, grey: 170 }])
    expect(guardAt(img, 30)).toBe('block')
    expect(guardAt(img, 20)).toBe('block')
    expect(guardAt(img, 19)).toBeNull()
    expect(guardAt(img, 10)).toBeNull()
  })

  it('refuses a picture that is all background', () => {
    const img = picture(60, 40, 255)
    expect(guardAt(img, 0)).toBe('block')
    expect(guardAt(img, 30)).toBe('block')
  })

  it('warns when most of the subject goes and a small part stays', () => {
    // the pale part (9%) goes at 30, the dark part (0.4%) stays: 99.6% removed
    const img = picture(200, 200, 120, [
      { x: 40, y: 40, w: 60, h: 60, grey: 170 },
      { x: 140, y: 140, w: 12, h: 13, grey: 250 },
    ])
    expect(guardAt(img, 10)).toBeNull()
    expect(guardAt(img, 30)).toBe('warn')
  })

  it('says nothing about a picture already cut out', () => {
    const img = picture(60, 60, 0, [{ x: 20, y: 20, w: 20, h: 20, grey: 90 }])
    for (let i = 3; i < img.data.length; i += 4) if (img.data[i - 1] === 0) img.data[i] = 0
    expect(guardAt(img, 30)).toBeNull()
  })
})

/** the picture at a `factor`th of its size, each pixel the mean of the ones it covers */
function scaledDown(img: PixelImage, factor: number): PixelImage {
  const width = img.width / factor
  const height = img.height / factor
  const data = new Uint8ClampedArray(width * height * 4)
  for (let y = 0; y < height; y++)
    for (let x = 0; x < width; x++)
      for (let c = 0; c < 4; c++) {
        let sum = 0
        for (let dy = 0; dy < factor; dy++)
          for (let dx = 0; dx < factor; dx++)
            sum += img.data[((y * factor + dy) * img.width + x * factor + dx) * 4 + c]!
        data[(y * width + x) * 4 + c] = Math.round(sum / (factor * factor))
      }
  return { data, width, height }
}

describe('cutoutGuardOf with a preview smaller than the picture', () => {
  /** the guard as a dialog with a scaled-down preview asks it, and how often it had to count the picture's subject */
  function scaled(img: PixelImage, factor = 6) {
    const preview = scaledDown(img, factor)
    let counted = 0
    const guard = cutoutGuardOf(preview.data, removeBackground(preview, SUBJECT_TOLERANCE).data, {
      data: img.data,
      subject: () => {
        counted++
        return removeBackground(img, SUBJECT_TOLERANCE).data
      },
    })
    return {
      shows: (tolerance: number) => guard(removeBackground(preview, tolerance).data),
      refuses: (tolerance: number) => guard.refuses(removeBackground(img, tolerance).data),
      counted: () => counted,
    }
  }

  // 6x6 of 600x360, across four pixels of the preview: each is a quarter subject, and the
  // starting tolerance takes all four, where the picture itself keeps the subject up to 50
  const small = picture(600, 360, 120, [{ x: 297, y: 177, w: 6, h: 6, grey: 250 }])

  it('only says so when the preview has lost a subject too small for it', () => {
    const guard = scaled(small)
    expect(guard.shows(10)).toBeNull()
    expect(guard.shows(30)).toBe('warn')
    expect(guard.counted()).toBe(1)
  })

  it('judges what is applied on the picture itself', () => {
    const guard = scaled(small)
    expect(guard.refuses(30)).toBe(false)
    expect(guard.refuses(50)).toBe(false)
    // the subject itself is within this tolerance: nothing would be left
    expect(guard.refuses(52)).toBe(true)
  })

  it('still refuses a picture that is all background', () => {
    const guard = scaled(picture(600, 360, 255))
    expect(guard.shows(30)).toBe('block')
    expect(guard.refuses(30)).toBe(true)
  })

  it('takes the word of the preview for a subject it can show, and leaves the picture uncounted', () => {
    // 240x180 of the picture, 40x30 of the preview: 50 grey levels off, gone at 30
    const guard = scaled(picture(600, 360, 120, [{ x: 180, y: 90, w: 240, h: 180, grey: 170 }]))
    expect(guard.shows(30)).toBe('block')
    expect(guard.shows(19)).toBeNull()
    expect(guard.counted()).toBe(0)
    // plenty is left at 19: what is applied passes without the subject being counted either
    expect(guard.refuses(19)).toBe(false)
    expect(guard.counted()).toBe(0)
    expect(guard.refuses(30)).toBe(true)
  })
})

describe('cutoutGuardOf with the picture as its own preview', () => {
  it('judges what is applied with the counts of the preview', () => {
    const img = picture(120, 80, 120, [{ x: 40, y: 25, w: 40, h: 30, grey: 170 }])
    const guard = cutoutGuardOf(img.data, removeBackground(img, SUBJECT_TOLERANCE).data)
    expect(guard.refuses(removeBackground(img, 30).data)).toBe(true)
    expect(guard.refuses(removeBackground(img, 19).data)).toBe(false)
  })
})
