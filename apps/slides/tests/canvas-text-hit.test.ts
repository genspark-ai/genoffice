import type { ShapeRenderNode } from '@genoffice/pptx-render'
import { describe, expect, it } from 'vitest'
import { isHollowFrame, needsTextFrameHitArea } from '../src/renderer/text-hit-area'

function shape(presetGeometry?: string, hasText = true): ShapeRenderNode {
  return {
    type: 'shape',
    presetGeometry,
    ...(hasText ? { text: { lines: [] } } : {}),
  } as unknown as ShapeRenderNode
}

describe('canvas text-frame hit area', () => {
  it('covers text frames regardless of their geometry', () => {
    expect(needsTextFrameHitArea(shape('rect'))).toBe(true)
    expect(needsTextFrameHitArea(shape('ellipse'))).toBe(true)
    expect(needsTextFrameHitArea(shape('roundRect'))).toBe(true)
    expect(needsTextFrameHitArea(shape('custom'))).toBe(true)
  })

  it('does not add a text-frame target to shapes without text', () => {
    expect(needsTextFrameHitArea(shape('ellipse', false))).toBe(false)
  })
})

describe('hollow frames', () => {
  const frame = (over: object = {}) =>
    ({
      type: 'shape',
      fill: { kind: 'solid', color: '#00000000' },
      stroke: { color: '#1F4A5E', widthPx: 1 },
      text: { lines: [{ runs: [{ text: '' }] }] },
      ...over,
    }) as unknown as Parameters<typeof isHollowFrame>[0]

  it('lets clicks inside an empty outline reach the picture it frames', () => {
    for (const fill of [{ kind: 'none' }, { kind: 'solid', color: '#00000000' }]) {
      expect(isHollowFrame(frame({ fill }))).toBe(true)
      expect(needsTextFrameHitArea(frame({ fill }))).toBe(false)
    }
  })

  it('keeps the whole box clickable for anything with a fill, text, a prompt or no outline', () => {
    for (const over of [
      { fill: { kind: 'solid', color: '#000000' } },
      { fill: { kind: 'solid', color: '#00000001' } },
      { text: { lines: [{ runs: [{ text: 'Label' }] }] } },
      { placeholder: 'body' },
      { stroke: undefined },
      { type: 'text' },
    ]) {
      expect(isHollowFrame(frame(over))).toBe(false)
      expect(needsTextFrameHitArea(frame(over))).toBe(true)
    }
  })
})
