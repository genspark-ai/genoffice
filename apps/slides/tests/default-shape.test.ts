import { beforeEach, describe, expect, it } from 'vitest'
import type { RenderNode } from '@genoffice/pptx-render'
import {
  defaultShapeStyle,
  defaultTextBoxStyle,
  saveDefaultShapeStyle,
  saveDefaultTextBoxStyle,
  shapeStyleOf,
  textBoxStyleOf,
} from '../src/renderer/default-shape'

const shape = (over: Record<string, unknown>) =>
  ({ type: 'shape', sourceId: 's', fill: { kind: 'none' }, ...over }) as unknown as RenderNode

describe('default shape style', () => {
  beforeEach(() => localStorage.clear())

  it('keeps the alpha byte of translucent fills and lines', () => {
    expect(
      shapeStyleOf(
        shape({
          fill: { kind: 'solid', color: '#11223380' },
          stroke: { color: '44556680', widthPt: 1.5 },
        }),
      ),
    ).toEqual({ fillColor: '#11223380', stroke: { color: '#44556680', widthPt: 1.5 } })
  })

  it('a translucent fill alone still qualifies', () => {
    expect(shapeStyleOf(shape({ fill: { kind: 'solid', color: '#C43E1C40' } }))).toEqual({
      fillColor: '#C43E1C40',
    })
  })

  it('rejects connectors, gradients without a line, and non-hex colors', () => {
    expect(
      shapeStyleOf(shape({ line: { points: [] }, fill: { kind: 'solid', color: '#112233' } })),
    ).toBeUndefined()
    expect(
      shapeStyleOf(shape({ fill: { kind: 'gradient', stops: [], angleDeg: 0 } })),
    ).toBeUndefined()
    expect(shapeStyleOf(shape({ fill: { kind: 'solid', color: 'red' } }))).toBeUndefined()
    expect(
      shapeStyleOf({ type: 'picture', sourceId: 'p' } as unknown as RenderNode),
    ).toBeUndefined()
  })

  it('round-trips through localStorage and falls back to the factory fill', () => {
    expect(defaultShapeStyle()).toEqual({ fillColor: '#C43E1C' })
    saveDefaultShapeStyle({ fillColor: '#11223380' })
    expect(defaultShapeStyle()).toEqual({ fillColor: '#11223380' })
  })

  it('a text box style is its fill and line, and a plain one is still a style', () => {
    const box = (over: Record<string, unknown>) =>
      ({
        type: 'text',
        txBox: true,
        sourceId: 't',
        fill: { kind: 'none' },
        ...over,
      }) as unknown as RenderNode
    expect(
      textBoxStyleOf(
        box({ fill: { kind: 'solid', color: '#112233' }, stroke: { color: '445566', widthPt: 2 } }),
      ),
    ).toEqual({ fillColor: '#112233', stroke: { color: '#445566', widthPt: 2 } })
    expect(textBoxStyleOf(box({}))).toEqual({})
    expect(textBoxStyleOf(box({ txBox: false }))).toBeUndefined()
    expect(textBoxStyleOf(shape({ fill: { kind: 'solid', color: '#112233' } }))).toBeUndefined()
  })

  it('the text box default is stored apart from the shape default and starts plain', () => {
    expect(defaultTextBoxStyle()).toEqual({})
    saveDefaultTextBoxStyle({ fillColor: '#112233' })
    expect(defaultTextBoxStyle()).toEqual({ fillColor: '#112233' })
    expect(defaultShapeStyle()).toEqual({ fillColor: '#C43E1C' })
  })
})
