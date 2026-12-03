import { describe, expect, it } from 'vitest'
import {
  applyImageEffects,
  artisticPixels,
  saturatePixels,
  temperatureGains,
  temperaturePixels,
} from '../src/renderer/picture-effects'
import { ARTISTIC_EFFECTS } from '@genoffice/pptx-engine'

/** a 16x16 picture: a colour ramp with a hard vertical edge in the middle */
function sample(): Uint8ClampedArray {
  const px = new Uint8ClampedArray(16 * 16 * 4)
  for (let y = 0; y < 16; y++)
    for (let x = 0; x < 16; x++) {
      const i = (y * 16 + x) * 4
      px[i] = x < 8 ? 200 : 40
      px[i + 1] = 60 + y * 8
      px[i + 2] = x * 12
      px[i + 3] = y < 2 ? 128 : 255
    }
  return px
}

describe('colour saturation and tone', () => {
  it('0% is grey, 100% changes nothing, 400% pushes the channels apart', () => {
    const grey = Uint8ClampedArray.from([200, 100, 50, 255])
    saturatePixels(grey, 0)
    expect(grey[0]).toBe(grey[1])
    expect(grey[1]).toBe(grey[2])
    const same = Uint8ClampedArray.from([200, 100, 50, 255])
    saturatePixels(same, 1)
    expect([...same]).toEqual([200, 100, 50, 255])
    const vivid = Uint8ClampedArray.from([150, 120, 100, 77])
    saturatePixels(vivid, 4)
    expect(vivid[0]! - vivid[2]!).toBeGreaterThan(150)
    expect(vivid[3]).toBe(77)
  })

  it('6500 K is neutral; 4700 K is cooler and 11200 K warmer, as PowerPoint shows them', () => {
    const neutral = temperatureGains(6500)
    for (const g of neutral) expect(g).toBeCloseTo(1, 5)
    const cool = temperatureGains(4700)
    const warm = temperatureGains(11200)
    expect(cool[2]).toBeGreaterThan(cool[0])
    expect(warm[0]).toBeGreaterThan(warm[2])
    // a tint, not a colour wash
    expect(warm[2]).toBeGreaterThan(0.5)
    expect(cool[0]).toBeGreaterThan(0.5)
    const px = Uint8ClampedArray.from([128, 128, 128, 200])
    temperaturePixels(px, 11200)
    expect(px[0]).toBeGreaterThan(128)
    expect(px[2]).toBeLessThan(128)
    expect(px[3]).toBe(200)
  })
})

describe('artistic effects', () => {
  it('each of the 22 changes the picture, keeps its transparency, and renders the same twice', () => {
    for (const name of ARTISTIC_EFFECTS) {
      const a = sample()
      artisticPixels(a, 16, 16, name)
      const b = sample()
      artisticPixels(b, 16, 16, name)
      expect([...a], name).toEqual([...b])
      expect([...a], name).not.toEqual([...sample()])
      for (let i = 3; i < a.length; i += 4) expect(a[i]).toBe(sample()[i])
    }
  })

  it('the grey effects come out grey, Glow Edges dark away from an edge', () => {
    const pencil = sample()
    artisticPixels(pencil, 16, 16, 'artisticPencilGrayscale')
    for (let i = 0; i < pencil.length; i += 4) expect(pencil[i]).toBe(pencil[i + 2])
    const glow = sample()
    artisticPixels(glow, 16, 16, 'artisticGlowEdges')
    const at = (x: number) => glow[(8 * 16 + x) * 4]! + glow[(8 * 16 + x) * 4 + 1]!
    expect(at(8)).toBeGreaterThan(at(13))
  })

  it('transparency lets the unchanged picture show through; at 100% nothing is left of the effect', () => {
    const full = sample()
    applyImageEffects(full, 16, 16, { artistic: { name: 'artisticPhotocopy', trans: 1 } })
    expect([...full]).toEqual([...sample()])
    const half = sample()
    applyImageEffects(half, 16, 16, { artistic: { name: 'artisticPhotocopy', trans: 0.5 } })
    const none = sample()
    applyImageEffects(none, 16, 16, { artistic: { name: 'artisticPhotocopy' } })
    const i = (5 * 16 + 3) * 4
    expect(half[i]).toBeCloseTo((none[i]! + sample()[i]!) / 2, -1)
  })
})
