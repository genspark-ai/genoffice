import { describe, expect, it } from 'vitest'
import { signPlaceK } from '../src/renderer/SignDropOverlay'
import {
  hasTransparency,
  inkBounds,
  isPagingSeal,
  isSeal,
  pagingGroups,
  pagingStripBox,
  pagingStripByPage,
  pagingStrips,
  parseSealWidthMm,
  sealWidthPt,
  whiteToAlpha,
} from '../src/renderer/seal'
import type { SignatureData } from '../src/shared/ipc'

const px = (...pixels: number[][]) => new Uint8ClampedArray(pixels.flat())

/** What a pixel looks like once laid back over white paper */
const overWhite = (rgba: Uint8ClampedArray, i = 0) => {
  const a = rgba[i * 4 + 3]! / 255
  return [0, 1, 2].map((c) => Math.round(rgba[i * 4 + c]! * a + 255 * (1 - a)))
}

describe('whiteToAlpha', () => {
  it('turns paper transparent, JPEG noise included', () => {
    const data = px([255, 255, 255, 255], [250, 251, 248, 255])
    whiteToAlpha(data)
    expect(data[3]).toBe(0)
    expect(data[7]).toBe(0)
  })

  it('keeps the ink looking the same over white', () => {
    const ink = [
      [230, 30, 30],
      [255, 180, 180],
      [20, 20, 20],
      [128, 128, 128],
    ]
    for (const [r, g, b] of ink) {
      const data = px([r!, g!, b!, 255])
      whiteToAlpha(data)
      const back = overWhite(data)
      for (let c = 0; c < 3; c++) expect(Math.abs(back[c]! - [r, g, b][c]!)).toBeLessThanOrEqual(2)
    }
  })

  it('lets the page show through a red seal and keeps it red', () => {
    const data = px([230, 30, 30, 255])
    whiteToAlpha(data)
    expect(data[3]).toBeLessThan(255)
    expect(data[0]).toBeGreaterThan(200)
    expect(data[1]).toBe(0)
    expect(data[2]).toBe(0)
  })

  it('scales the alpha a pixel already had', () => {
    const data = px([0, 0, 0, 128])
    whiteToAlpha(data)
    expect(data[3]).toBe(128)
  })
})

describe('inkBounds', () => {
  it('boxes the visible pixels and ignores faint specks', () => {
    const w = 5
    const h = 4
    const data = new Uint8ClampedArray(w * h * 4)
    const set = (x: number, y: number, a: number) => (data[(y * w + x) * 4 + 3] = a)
    set(1, 1, 255)
    set(3, 2, 200)
    set(4, 3, 10)
    expect(inkBounds(data, w, h)).toEqual([1, 1, 3, 2])
  })

  it('reports a blank picture', () => {
    expect(inkBounds(new Uint8ClampedArray(16), 2, 2)).toBeNull()
  })
})

describe('hasTransparency', () => {
  it('tells a cut-out PNG from an opaque scan', () => {
    expect(hasTransparency(px([1, 2, 3, 255], [4, 5, 6, 255]))).toBe(false)
    expect(hasTransparency(px([1, 2, 3, 255], [4, 5, 6, 0]))).toBe(true)
  })
})

describe('parseSealWidthMm', () => {
  it('accepts widths in range and nothing else', () => {
    expect(parseSealWidthMm('40')).toBe(40)
    expect(parseSealWidthMm(' 42.5 ')).toBe(42.5)
    expect(parseSealWidthMm('')).toBeNull()
    expect(parseSealWidthMm('abc')).toBeNull()
    expect(parseSealWidthMm('4')).toBeNull()
    expect(parseSealWidthMm('301')).toBeNull()
  })
})

describe('seal placement', () => {
  const picture = { kind: 'image', image: 'x', width: 800, height: 400 } as const
  const seal: SignatureData = { ...picture, sealWidthMm: 40 }

  it('tells a seal from an image signature', () => {
    expect(isSeal(seal)).toBe(true)
    expect(isSeal(picture)).toBe(false)
  })

  it('lands at the width set, whatever the page size', () => {
    for (const [w, h] of [
      [595, 842],
      [842, 595],
      [1191, 1684],
    ] as const) {
      expect(seal.width * signPlaceK(seal, w, h)).toBeCloseTo(sealWidthPt(40), 6)
    }
    expect(sealWidthPt(25.4)).toBeCloseTo(72, 6)
  })

  it('shrinks to fit a page smaller than the seal', () => {
    expect(seal.width * signPlaceK(seal, 100, 300)).toBeCloseTo(100, 6)
    expect(seal.height * signPlaceK(seal, 300, 40)).toBeCloseTo(40, 6)
  })

  it('leaves signature sizing alone', () => {
    expect(signPlaceK(picture, 600, 800)).toBeCloseTo(Math.min(600 / 3 / 800, 800 / 6 / 400), 9)
  })
})

describe('cross-page seal', () => {
  const pages = (n: number) => Array.from({ length: n }, (_, i) => i)

  it('cuts the picture into strips that are the picture, once', () => {
    expect(pagingStrips(100, 4)).toEqual([
      [0, 25],
      [25, 25],
      [50, 25],
      [75, 25],
    ])
    const uneven = pagingStrips(100, 7)
    expect(uneven[0]![0]).toBe(0)
    uneven.forEach(([x, w], i) => {
      expect(w).toBeGreaterThan(0)
      if (i > 0) expect(x).toBe(uneven[i - 1]![0] + uneven[i - 1]![1])
    })
    expect(uneven.at(-1)![0] + uneven.at(-1)![1]).toBe(100)
  })

  it('spreads one seal over up to twenty pages', () => {
    expect(pagingGroups(pages(5), 400)).toEqual([pages(5)])
    expect(pagingGroups(pages(20), 400).map((g) => g.length)).toEqual([20])
  })

  it('cuts a longer document into runs of near-equal length, each with a whole seal', () => {
    expect(pagingGroups(pages(21), 400).map((g) => g.length)).toEqual([11, 10])
    expect(pagingGroups(pages(45), 400).map((g) => g.length)).toEqual([15, 15, 15])
    expect(pagingGroups(pages(45), 400).flat()).toEqual(pages(45))
  })

  it('never cuts a strip thinner than the picture can give', () => {
    expect(pagingGroups(pages(6), 12).map((g) => g.length)).toEqual([3, 3])
  })

  it('never leaves a run of one page, which would carry the whole seal', () => {
    expect(pagingGroups(pages(3), 8).map((g) => g.length)).toEqual([3])
    expect(pagingGroups(pages(7), 8).map((g) => g.length)).toEqual([3, 2, 2])
    expect(pagingGroups(pages(4), 8).map((g) => g.length)).toEqual([2, 2])
    for (let n = 2; n <= 60; n++) {
      for (const width of [3, 8, 12, 40, 400]) {
        const runs = pagingGroups(pages(n), width)
        expect(runs.flat()).toEqual(pages(n))
        expect(Math.min(...runs.map((g) => g.length))).toBeGreaterThanOrEqual(2)
        for (const run of runs)
          for (const [, w] of pagingStrips(width, run.length)) expect(w).toBeGreaterThan(0)
      }
    }
  })

  it('does not split a picture too narrow to give every page a column', () => {
    expect(pagingGroups(pages(2), 1)).toEqual([])
    expect(pagingGroups(pages(3), 2)).toEqual([])
  })

  it('lands each strip at the size the ghost shows, also on a page smaller than the seal', () => {
    const seal = { kind: 'image' as const, image: '', width: 800, height: 400, sealWidthMm: 40 }
    const small = { width: 300, height: 40 }
    const k = signPlaceK(seal, small.width, small.height)
    expect(pagingStripBox(seal, [200, 400], small, 20, k)).toEqual({
      left: 300 - 400 * k,
      top: 0,
      width: 400 * k,
      height: 40,
    })
    const a4 = { width: 595, height: 842 }
    const box = pagingStripBox(seal, [0, 200], a4, 421, signPlaceK(seal, a4.width, a4.height))
    expect(box.width).toBeCloseTo(sealWidthPt(40) / 4, 6)
    expect(box.left + box.width).toBeCloseTo(595, 6)
    expect(box.top + box.height / 2).toBeCloseTo(421, 6)
    // near the bottom the strip stays on the page
    expect(pagingStripBox(seal, [0, 200], a4, 840, k).top).toBeCloseTo(842 - 400 * k, 6)
  })

  it('has nothing to split over a single page', () => {
    expect(pagingGroups(pages(1), 400)).toEqual([])
  })

  it('gives the first page the left of the seal and the last page the right', () => {
    const seal = {
      kind: 'image' as const,
      image: '',
      width: 90,
      height: 90,
      sealWidthMm: 40,
      pagingPages: [4, 7, 9],
    }
    expect(isPagingSeal(seal)).toBe(true)
    expect(isPagingSeal({ kind: 'image', image: '', width: 90, height: 90, sealWidthMm: 40 })).toBe(
      false,
    )
    expect([...pagingStripByPage(seal)]).toEqual([
      [4, [0, 30]],
      [7, [30, 30]],
      [9, [60, 30]],
    ])
  })
})
