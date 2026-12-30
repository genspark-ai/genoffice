import { describe, expect, it } from 'vitest'
import { AUDIO_SAMPLE_RATE } from '../src/renderer/video-export/encoder'
import { musicBed, musicLoop } from '../src/renderer/video-export/music'

const rms = (a: Float32Array, from = 0, to = a.length): number =>
  Math.sqrt(a.subarray(from, to).reduce((n, v) => n + v * v, 0) / (to - from))

describe('video music', () => {
  it('makes a loop that peaks at 1 and runs into its own start', () => {
    for (const kind of ['soft', 'bright'] as const) {
      const loop = musicLoop(kind)
      expect(loop.some(Number.isNaN)).toBe(false)
      expect(loop.reduce((m, v) => Math.max(m, Math.abs(v)), 0)).toBeCloseTo(1, 5)
      const jump = Math.abs(loop[0]! - loop[loop.length - 1]!)
      const usual = Math.abs(loop[1000]! - loop[999]!) + Math.abs(loop[5000]! - loop[4999]!)
      expect(jump).toBeLessThan(usual * 4 + 0.02)
      expect(musicLoop(kind)).toBe(loop)
    }
  })

  it('has no bed when the music is off', () => {
    expect(musicBed('none', 1000)).toBeNull()
  })

  it('fades in, sits lower under the voice, and fades out', () => {
    const total = AUDIO_SAMPLE_RATE * 20
    const bed = musicBed('soft', total)!
    const buf = new Float32Array(total)
    bed.add(buf, 0, AUDIO_SAMPLE_RATE * 8, AUDIO_SAMPLE_RATE * 14)
    const s = AUDIO_SAMPLE_RATE
    expect(buf[0]).toBe(0)
    expect(Math.abs(buf[total - 1]!)).toBeLessThan(1e-4)
    const open = rms(buf, 3 * s, 7 * s)
    const under = rms(buf, 10 * s, 14 * s)
    expect(under).toBeLessThan(open * 0.75)
    expect(under).toBeGreaterThan(open * 0.2)
    expect(buf.reduce((m, v) => Math.max(m, Math.abs(v)), 0)).toBeLessThanOrEqual(0.12)
  })

  it('is the same music whether it is added whole or piece by piece', () => {
    const total = AUDIO_SAMPLE_RATE * 6
    const whole = new Float32Array(total)
    musicBed('bright', total)!.add(whole, 0, 0, 0)
    const pieces = new Float32Array(total)
    const bed = musicBed('bright', total)!
    for (let at = 0; at < total; at += 50_000) {
      const part = new Float32Array(Math.min(50_000, total - at))
      bed.add(part, at, 0, 0)
      pieces.set(part, at)
    }
    expect(rms(whole.map((v, i) => v - pieces[i]!))).toBe(0)
  })
})
