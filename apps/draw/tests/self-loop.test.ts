import { describe, expect, it } from 'vitest'
import { excalidrawToDrawio, type ExcalidrawElement } from '../src/shared/convert'
import { bindSelfLoopLabels } from '../src/shared/self-loop'

function loopScene(): ExcalidrawElement[] {
  return [
    {
      id: 'a',
      type: 'rectangle',
      x: 0,
      y: 0,
      width: 100,
      height: 60,
      boundElements: [{ type: 'text', id: 'a-text' }],
    },
    {
      id: 'a-text',
      type: 'text',
      x: 10,
      y: 10,
      width: 80,
      height: 20,
      text: 'A',
      containerId: 'a',
      fontSize: 14,
    },
    {
      id: 'loop',
      type: 'arrow',
      x: 100,
      y: 10,
      width: 20,
      height: 20,
      points: [
        [0, 0],
        [20, 20],
      ],
      startBinding: { elementId: 'a', focus: 0, gap: 4 },
      endBinding: { elementId: 'a', focus: 0, gap: 4 },
      boundElements: [],
    },
    {
      id: 'loop-label',
      type: 'text',
      x: 100,
      y: 0,
      width: 120,
      height: 20,
      text: '仅修改附言无需重做预检',
      containerId: null,
      fontSize: 14,
    },
  ] as ExcalidrawElement[]
}

const DEFINITION = 'stateDiagram-v2\n A --> A: 仅修改附言无需重做预检'

describe('Mermaid self-loop labels', () => {
  it('binds a free label to its loop arrow', () => {
    const elements = loopScene()
    expect(bindSelfLoopLabels(elements, DEFINITION)).toBe(1)
    expect(elements[3].containerId).toBe('loop')
    expect(elements[2].boundElements).toContainEqual({ type: 'text', id: 'loop-label' })
  })

  it('writes the bound self-loop label onto the draw.io edge', () => {
    const elements = loopScene()
    bindSelfLoopLabels(elements, DEFINITION)
    const xml = excalidrawToDrawio(elements).data.xml
    expect(xml).toContain('value="仅修改附言无需重做预检"')
  })
})
