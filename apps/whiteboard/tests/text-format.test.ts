// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'
import { boardToVisio } from '../src/main/board-to-visio'
import { applyOps } from '../src/ops/board-ops'
import { drawioShapes } from '../src/renderer/import/drawio'
import { editorBox } from '../src/renderer/ShapeView'
import { layoutOf } from '../src/renderer/shape-layout'
import { lookOf, styleOf, styleScope, withLook, withStyle } from '../src/renderer/style'
import { shapeSchema, type Shape } from '../src/shared/board'
import { onePage } from './one-page'

const shape = (type: string, extra: object = {}): Shape =>
  ({
    id: type,
    type,
    x: 0,
    y: 0,
    width: 200,
    height: 120,
    color: '#ffffff',
    text: 'One line',
    ...extra,
  }) as Shape

describe('underline and where text stands in its box', () => {
  it('stands text where each kind of object does until it is told otherwise', () => {
    expect(styleOf(shape('rectangle')).valign).toBe('middle')
    expect(styleOf(shape('note')).valign).toBe('top')
    expect(layoutOf(shape('note', { valign: 'bottom' })).vertical).toBe('bottom')
    // a title, a label under a symbol and free text have no room to stand in
    for (const fixed of [
      shape('frame'),
      shape('lane'),
      shape('pool'),
      shape('text'),
      shape('rectangle', { shape: 'server' }),
    ]) {
      expect(styleScope(fixed).valign).toBe(false)
      expect(layoutOf({ ...fixed, valign: 'bottom' } as Shape).vertical).toBe(
        layoutOf(fixed).vertical,
      )
    }
  })

  it('keeps only what differs from the way the object stands its text', () => {
    const top = withStyle(shape('rectangle'), { valign: 'top', underline: true })!
    expect(top).toMatchObject({ valign: 'top', underline: true })
    expect(shapeSchema.safeParse(top).success).toBe(true)
    const back = withStyle(top, { valign: 'middle', underline: false })!
    expect(back).not.toHaveProperty('valign')
    expect(back).not.toHaveProperty('underline')
    expect(withStyle(shape('note'), { valign: 'top' })).not.toHaveProperty('valign')
    // a line's label is underlined, and has no box to stand in
    const line = shape('arrow', {
      text: undefined,
      label: 'L',
      points: [
        { x: 0, y: 0 },
        { x: 9, y: 9 },
      ],
    })
    expect(withStyle(line, { underline: true, valign: 'bottom' })).toMatchObject({
      underline: true,
    })
    expect(withStyle(line, { valign: 'bottom' })).toBeUndefined()
  })

  it('edits the text where it is drawn', () => {
    const tops = (['top', 'middle', 'bottom'] as const).map(
      (valign) => editorBox(shape('rectangle', { valign }), 'One line').top,
    )
    expect(tops[0]).toBeLessThan(tops[1])
    expect(tops[2] - tops[1]).toBeCloseTo(tops[1] - tops[0], 0)
    expect(editorBox(shape('rectangle', { underline: true }), 'x').underline).toBe(true)
    expect(editorBox(shape('rectangle', { font: 'Georgia' }), 'x').font).toBe('Georgia')
    // a pool title is drawn in the board's heading, whatever family the pool carries
    expect(editorBox(shape('pool', { font: 'Georgia' }), 'x')).not.toHaveProperty('font')
  })

  it('hands both on with a look, and takes both from the style op', () => {
    const from = shape('rectangle', { id: 'from', underline: true, valign: 'bottom' })
    const [, to] = withLook([from, shape('ellipse', { id: 'to' })], new Set(['to']), lookOf(from))
    expect(to).toMatchObject({ underline: true, valign: 'bottom' })
    const { board } = applyOps(
      { shapes: [shape('diamond', { id: 'd' })] },
      [{ op: 'style', id: 'd', underline: true, valign: 'top' }],
      { id: () => 'n' },
    )
    expect(board.shapes[0]).toMatchObject({ underline: true, valign: 'top' })
  })

  it("reads draw.io's underline, and writes a Visio drawing where the text stands", async () => {
    const source = `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/><mxCell id="a" value="U" style="fontStyle=5" vertex="1" parent="1"><mxGeometry width="80" height="40" as="geometry"/></mxCell></root></mxGraphModel>`
    let next = 0
    const [box] = (await drawioShapes(source, () => `s${next++}`))!
    expect(box).toMatchObject({ bold: true, underline: true })
    expect(box).not.toHaveProperty('italic')
    const [page] = boardToVisio(
      onePage([shape('rectangle', { id: 'a', valign: 'bottom' }), shape('note', { id: 'b' })], 't'),
    ).pages
    expect(page.items.map((item) => item.text?.vertical)).toEqual(['bottom', 'top'])
  })
})
