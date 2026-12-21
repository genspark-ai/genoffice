import { describe, expect, it } from 'vitest'
import { createMp3Splitter } from '../src/renderer/src/voice/mp3-frames'
import { createStretcher, stretchMs } from '../src/renderer/src/voice/speech-decoder'

// MPEG-2 Layer III, 24 kHz: 48 kbit/s frames are 144 bytes, 64 kbit/s ones 192
const frame = (bitrateIndex: number, fill: number): Uint8Array => {
  const length = bitrateIndex === 6 ? 144 : 192
  const bytes = new Uint8Array(length).fill(fill)
  bytes.set([0xff, 0xf3, (bitrateIndex << 4) | 0x04, 0xc4])
  return bytes
}
const id3 = (size: number): Uint8Array => {
  const bytes = new Uint8Array(10 + size).fill(0xff)
  bytes.set([0x49, 0x44, 0x33, 4, 0, 0, 0, 0, size >> 7, size & 0x7f])
  return bytes
}
const join = (...parts: Uint8Array[]): Uint8Array => {
  const all = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0))
  let at = 0
  for (const part of parts) {
    all.set(part, at)
    at += part.length
  }
  return all
}

describe('createMp3Splitter', () => {
  const stream = join(id3(300), frame(6, 1), frame(8, 2), id3(20), frame(6, 3))

  it.each([stream.length, 97, 7, 1])('finds the frames in pieces of %i bytes', (size) => {
    const split = createMp3Splitter()
    const frames = []
    for (let at = 0; at < stream.length; at += size)
      frames.push(...split(stream.subarray(at, at + size)))
    expect(frames.map((found) => [found.data.length, found.data[10], found.sampleRate])).toEqual([
      [144, 1, 24000],
      [192, 2, 24000],
      [144, 3, 24000],
    ])
    expect(frames.every((found) => found.samples === 576)).toBe(true)
  })

  it('goes on after bytes that are no frame', () => {
    const split = createMp3Splitter()
    expect(
      split(join(new Uint8Array([0, 1, 2, 0xff, 0x00]), frame(6, 5), new Uint8Array(12))),
    ).toHaveLength(1)
  })
})

describe('createStretcher', () => {
  it('hands on a stretch once it is as long as asked, and the rest at the end', () => {
    let need = 200
    const got: number[] = []
    const stretcher = createStretcher(
      () => need,
      (samples) => got.push(samples.length),
    )
    const piece = new Float32Array(576)
    for (let i = 0; i < 8; i++) stretcher.add(piece, 24000)
    expect(got).toEqual([])
    stretcher.add(piece, 24000)
    expect(got).toEqual([5184])
    need = 60
    for (let i = 0; i < 4; i++) stretcher.add(piece, 24000)
    expect(got).toEqual([5184, 1728])
    stretcher.flush()
    stretcher.flush()
    expect(got).toEqual([5184, 1728, 576])
  })
})

describe('stretchMs', () => {
  it('asks for what the queue lacks of 200 ms, and never for a sliver', () => {
    expect(stretchMs(0)).toBe(200)
    expect(stretchMs(-5)).toBe(200)
    expect(stretchMs(70)).toBe(130)
    expect(stretchMs(150)).toBe(60)
    expect(stretchMs(5000)).toBe(60)
  })
})
