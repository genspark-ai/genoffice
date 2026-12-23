import { describe, expect, it } from 'vitest'
import {
  canFoldGesture,
  commitGestureSize,
  foldGestureSize,
  rebaseGestureScale,
} from '../src/renderer/resize-gesture'

describe('canFoldGesture', () => {
  it('folds only for a single unflipped selection (live preview re-lays the content out)', () => {
    expect(canFoldGesture(true, false, false)).toBe(true)
  })

  it('never folds a multi-selection: the content is drawn from the model and no preview updates it', () => {
    expect(canFoldGesture(false, false, false)).toBe(false)
  })

  it('never folds a flipped shape: the preview is disabled and the flip sign rides the scale', () => {
    expect(canFoldGesture(true, true, false)).toBe(false)
    expect(canFoldGesture(true, false, true)).toBe(false)
    expect(canFoldGesture(true, true, true)).toBe(false)
  })
})

describe('foldGestureSize', () => {
  it('multiplies the size by the absolute scale and keeps the flip signs', () => {
    expect(foldGestureSize(200, 60, 1.295, 1.07)).toEqual({
      w: 259,
      h: 64.2,
      flipX: false,
      flipY: false,
    })
  })

  it('keeps a -1 scale as a flip sign, not as shrinkage', () => {
    expect(foldGestureSize(200, 60, -1, 1)).toEqual({
      w: 200,
      h: 60,
      flipX: true,
      flipY: false,
    })
  })

  it('a folded ±1 scale returns the box unchanged', () => {
    const out = foldGestureSize(486.3, 206.2, -1, 1)
    expect(out).toEqual({ w: 486.3, h: 206.2, flipX: true, flipY: false })
  })
})

describe('commitGestureSize', () => {
  it('reports the folded box when the scale is already ±1 (per-event folds)', () => {
    expect(commitGestureSize(486.3, 206.2, 1, 1)).toEqual({ w: 486.3, h: 206.2 })
  })

  it('folds the live scale for gestures that never folded (multi-selection, flipped)', () => {
    expect(commitGestureSize(200, 60, 1.5, 2)).toEqual({ w: 300, h: 120 })
    expect(commitGestureSize(200, 60, -1.5, 1)).toEqual({ w: 300, h: 60 })
  })
})

describe('rebaseGestureScale', () => {
  it('keeps the drawn size continuous when the preview lands a new box', () => {
    // drawn size before: 259 × 1 = 259; the model became 300 → the scale must read 259/300
    const s = rebaseGestureScale(1, 259, 300)
    expect(s).toBeCloseTo(259 / 300, 12)
    expect(s * 300).toBeCloseTo(259, 9)
  })

  it('guard against a zero-size box', () => {
    expect(rebaseGestureScale(1.2, 100, 0)).toBe(1.2)
  })
})
