import { describe, expect, it } from 'vitest'
import type { RenderSlide } from '@genoffice/pptx-render'
import { applyStylePreview } from '../src/renderer/style-preview'

const slide = {
  nodes: [
    {
      sourceId: 's1',
      type: 'shape',
      fill: { kind: 'solid', color: '#112233' },
      stroke: { color: '#000000', widthPt: 1, widthPx: 1.33 },
      text: {
        lines: [
          {
            runs: [
              { text: 'hi', color: '#FFFFFF', isBullet: false },
              { text: '•', color: '#FF0000', isBullet: true },
            ],
          },
        ],
      },
    },
    {
      sourceId: 'g1',
      type: 'group',
      children: [
        { sourceId: 'c1', type: 'shape', fill: { kind: 'solid', color: '#222222' } },
        { sourceId: 'p1', type: 'picture', fill: { kind: 'none' } },
      ],
    },
  ],
} as unknown as RenderSlide

describe('hover style preview (#3520 item 4)', () => {
  it('returns the slide untouched without a preview or selection', () => {
    expect(applyStylePreview(slide, ['s1'], null)).toBe(slide)
    expect(applyStylePreview(slide, [], { kind: 'fill', fill: '#FF0000' })).toBe(slide)
  })

  it('recolours the selected shape fill without touching the model', () => {
    const out = applyStylePreview(slide, ['s1'], { kind: 'fill', fill: '#ABC123' })
    expect(out.nodes[0]).toMatchObject({
      sourceId: 's1',
      fill: { kind: 'solid', color: '#ABC123' },
    })
    expect(out.nodes[1]).toBe(slide.nodes[1])
    // original untouched
    expect((slide.nodes[0] as { fill: { color: string } }).fill.color).toBe('#112233')
  })

  it('supports no-fill preview', () => {
    const out = applyStylePreview(slide, ['s1'], { kind: 'fill', fill: 'none' })
    expect((out.nodes[0] as { fill: unknown }).fill).toEqual({ kind: 'none' })
  })

  it('applies a quick style to fill + stroke (+ dash)', () => {
    const out = applyStylePreview(slide, ['s1'], {
      kind: 'shapeStyle',
      preset: { fill: '#FFFFFF', stroke: '#4472C4', dash: 'dash' },
    })
    const n = out.nodes[0] as {
      fill: { color: string }
      stroke: { color: string; dash?: number[] }
    }
    expect(n.fill.color).toBe('#FFFFFF')
    expect(n.stroke.color).toBe('#4472C4')
    expect(n.stroke.dash).toEqual([6, 4])
  })

  it('reaches shape children of a selected group but leaves pictures alone', () => {
    const out = applyStylePreview(slide, ['g1'], { kind: 'fill', fill: '#00FF00' })
    const group = out.nodes[1] as {
      children: Array<{ fill: { kind: string; color?: string } }>
    }
    expect(group.children[0]!.fill).toEqual({ kind: 'solid', color: '#00FF00' })
    expect(group.children[1]!.fill).toEqual({ kind: 'none' })
  })

  it('recolours body text runs for textColor, leaving bullets', () => {
    const out = applyStylePreview(slide, ['s1'], { kind: 'textColor', color: '#123456' })
    const runs = (out.nodes[0] as { text: { lines: Array<{ runs: Array<{ color: string }> }> } })
      .text.lines[0]!.runs
    expect(runs[0]!.color).toBe('#123456')
    expect(runs[1]!.color).toBe('#FF0000')
  })
})
