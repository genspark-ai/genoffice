import { describe, expect, it } from 'vitest'
import { pictureQuads, pictureRegionMask } from '../src/renderer/night-picture-regions'

const upright = (x: number, y: number, w: number, h: number) => [x, y + h, x, y, x + w, y + h]
const whole = [0, 0, 1, 1] as const
const svg = (mask: string | null) => decodeURIComponent(mask!)

describe('night mode picture regions of a live-preview patch', () => {
  it('reads one picture per six recorded numbers', () => {
    expect(pictureQuads(new Float32Array(upright(0.25, 0.25, 0.25, 0.25)))).toEqual([
      [
        [0.25, 0.5],
        [0.25, 0.25],
        [0.5, 0.25],
        [0.5, 0.5],
      ],
    ])
    expect(pictureQuads(null)).toEqual([])
  })

  it('keeps each picture the patch shows, in patch coordinates', () => {
    const quads = pictureQuads(upright(0.25, 0.25, 0.25, 0.25))
    expect(svg(pictureRegionMask(quads, whole, []))).toContain(
      "<path d='M0.2500 0.5000L0.2500 0.2500L0.5000 0.2500L0.5000 0.5000Z'/>",
    )
    expect(svg(pictureRegionMask(quads, [0.25, 0.25, 0.75, 0.75], []))).toContain(
      "<path d='M0.0000 0.5000L0.0000 0.0000L0.5000 0.0000L0.5000 0.5000Z'/>",
    )
  })

  it('skips a picture a pending edit moved away and one outside the patch', () => {
    const quads = pictureQuads(upright(0.25, 0.25, 0.25, 0.25))
    expect(pictureRegionMask(quads, whole, [[0.2, 0.2, 0.55, 0.55]])).toBeNull()
    expect(pictureRegionMask(quads, [0.6, 0.6, 1, 1], [])).toBeNull()
  })

  it('gives overlapping pictures a path each, so opposite windings cannot cancel', () => {
    const mirrored = [0.5, 0.5, 0.5, 0.25, 0.25, 0.5]
    const quads = pictureQuads([...upright(0.25, 0.25, 0.25, 0.25), ...mirrored])
    expect(svg(pictureRegionMask(quads, whole, [])).match(/<path /g)).toHaveLength(2)
  })
})
