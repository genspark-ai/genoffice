import { describe, expect, it } from 'vitest'
import type { RenderSlide } from '@genoffice/pptx-render'
import {
  boxTint,
  cueAt,
  deckColour,
  narrationCues,
  pointerAlpha,
  targetRect,
  wrapSubtitle,
} from '../src/renderer/video-export/narration-overlay'

const box = (x: number, y: number, w: number, h: number, rotationDeg = 0) => ({
  x,
  y,
  w,
  h,
  rotationDeg,
  flipH: false,
  flipV: false,
  centerX: x + w / 2,
  centerY: y + h / 2,
})

const slide = {
  widthPx: 960,
  heightPx: 540,
  nodes: [
    {
      type: 'shape',
      sourceId: 'a',
      box: box(100, 50, 400, 200),
      text: {
        lines: [
          { top: 10, height: 20, paraStart: true, runs: [] },
          { top: 30, height: 20, runs: [] },
          { top: 60, height: 20, paraStart: true, runs: [] },
        ],
      },
    },
    {
      type: 'group',
      sourceId: 'g',
      box: box(500, 300, 200, 100),
      children: [{ type: 'shape', sourceId: 'c', box: box(10, 20, 50, 40) }],
    },
    { type: 'shape', sourceId: 'r', box: box(0, 0, 100, 40, 90) },
  ],
} as unknown as RenderSlide

describe('narration overlay', () => {
  it('finds an object, a paragraph of it, a group member', () => {
    expect(targetRect(slide, 'a')).toEqual({ x: 100, y: 50, w: 400, h: 200 })
    expect(targetRect(slide, 'a', 0)).toEqual({ x: 100, y: 60, w: 400, h: 40 })
    expect(targetRect(slide, 'a', 1)).toEqual({ x: 100, y: 110, w: 400, h: 20 })
    expect(targetRect(slide, 'c')).toEqual({ x: 510, y: 320, w: 50, h: 40 })
    expect(targetRect(slide, 'missing')).toBeNull()
  })

  it('takes the bounds of a turned object', () => {
    const r = targetRect(slide, 'r')!
    expect(r.w).toBeCloseTo(40)
    expect(r.h).toBeCloseTo(100)
    expect(r.x).toBeCloseTo(30)
  })

  it('makes cues of voiced sentences only', () => {
    const cues = narrationCues(slide, {
      stored: true,
      audioMs: 3000,
      voiced: false,
      sentences: [
        { text: 'one', startMs: 0, endMs: 1000, stale: false, sourceId: 'a', paragraph: 1 },
        { text: 'two', stale: true },
        { text: 'three', startMs: 1000, endMs: 3000, stale: false },
      ],
    })
    expect(cues.map((c) => c.text)).toEqual(['one', 'three'])
    expect(cues[0]!.rects).toEqual([{ x: 100, y: 110, w: 400, h: 20 }])
    expect(cues[1]!.rects).toEqual([])
    expect(cueAt(cues, 999)?.index).toBe(0)
    expect(cueAt(cues, 1000)?.index).toBe(1)
    expect(cueAt(cues, 3000)).toBeNull()
  })

  it('a sentence about several objects points at each of them', () => {
    const [cue] = narrationCues(slide, {
      stored: true,
      audioMs: 1000,
      voiced: true,
      sentences: [
        {
          text: 'both',
          startMs: 0,
          endMs: 1000,
          stale: false,
          sourceId: 'c',
          also: [{ sourceId: 'a', paragraph: 1 }, { sourceId: 'gone' }],
        },
      ],
    })
    expect(cue!.rects).toEqual([
      { x: 510, y: 320, w: 50, h: 40 },
      { x: 100, y: 110, w: 400, h: 20 },
    ])
  })

  it('takes the colour a deck leans on from its frames, and none from a grey deck', () => {
    const frame = (pixels: number[][]) => ({ data: pixels.flatMap((p) => [...p, 255]) })
    const paper = Array.from({ length: 900 }, () => [250, 248, 240])
    const ink = Array.from({ length: 60 }, () => [23, 23, 23])
    const orange = Array.from({ length: 40 }, () => [255, 74, 28])
    const stray = [[20, 200, 90]]
    expect(deckColour([frame([...paper, ...ink, ...orange, ...stray])])).toEqual([255, 74, 28])
    expect(deckColour([frame([...paper, ...ink])])).toBeNull()
    // one pixel in a thousand and more is not a colour of the deck
    expect(deckColour([frame([...paper, ...paper, ...stray])])).toBeNull()
  })

  it('a box is drawn in the deck colour, but not over a slide of that colour', () => {
    const orange = [255, 74, 28] as const
    expect(boxTint([250, 248, 240], orange).rgb).toBe('255, 74, 28')
    // the slide there is the deck colour: a line in it would not show
    expect(boxTint([240, 80, 40], orange).rgb).toBe('255, 255, 255')
    expect(boxTint([120, 20, 10], orange).rgb).toBe('255, 74, 28')
    expect(boxTint([20, 20, 24], null).rgb).toBe('255, 255, 255')
    expect(boxTint([250, 248, 240], null).rgb).toBe('17, 17, 17')
  })

  it('the pointer comes in and goes out, and stays through sentences about the same object', () => {
    const a = [{ x: 10, y: 10, w: 100, h: 40 }]
    const b = [{ x: 300, y: 10, w: 100, h: 40 }]
    const cues = [
      { startMs: 0, endMs: 2000, text: 'one', rects: a },
      { startMs: 2000, endMs: 4000, text: 'still the same', rects: a },
      { startMs: 4000, endMs: 6000, text: 'another', rects: b },
    ]
    expect(pointerAlpha(cues, 0, 0)).toBe(0)
    expect(pointerAlpha(cues, 0, 1000)).toBe(1)
    // held across the two sentences about the first object
    expect(pointerAlpha(cues, 0, 1990)).toBe(1)
    expect(pointerAlpha(cues, 1, 2010)).toBe(1)
    // gone by the time the next object is spoken of, which comes in anew
    expect(pointerAlpha(cues, 1, 3990)).toBeLessThan(0.2)
    expect(pointerAlpha(cues, 2, 4010)).toBeLessThan(0.2)
    expect(pointerAlpha(cues, 2, 5000)).toBe(1)
  })

  it('wraps subtitles without splitting words or starting a line with punctuation', () => {
    const measure = (s: string) => s.length
    expect(wrapSubtitle('the quick brown fox', 10, measure)).toEqual(['the quick', 'brown fox'])
    expect(
      wrapSubtitle('\u4eca\u5929\u8bb2\u4e09\u4ef6\u4e8b\uff0c\u7b2c\u4e00\u4ef6', 6, measure),
    ).toEqual(['\u4eca\u5929\u8bb2\u4e09\u4ef6\u4e8b\uff0c', '\u7b2c\u4e00\u4ef6'])
  })
})
