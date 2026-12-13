import { describe, expect, it } from 'vitest'
import { metafileParts } from '../src/main/metafile'
import { NO_PEN, brush, emf, pen, rectangle, select } from './emf-fixture'

describe('metafileParts', () => {
  it('reads a filled figure onto the unit box of the frame, in the brush and pen selected', () => {
    const parts = metafileParts(
      emf([
        brush(1, 0x0000ff),
        select(1),
        pen(2, 0x00ff00, 2),
        select(2),
        rectangle(10, 20, 90, 80),
      ]),
    )
    expect(parts).toEqual([
      { d: 'M0.1 0.2L0.9 0.2L0.9 0.8L0.1 0.8Z', fill: '#ff0000', stroke: '#00ff00', weight: 0.02 },
    ])
  })

  it('places points through the window, the viewport and the world transform', () => {
    const half = new DataView(new ArrayBuffer(4))
    half.setFloat32(0, 0.5, true)
    const scale = half.getInt32(0, true)
    const mapped = metafileParts(
      emf([
        [17, 8],
        [10, -500, -500],
        [9, 1000, 1000],
        [11, 100, 100],
        select(NO_PEN),
        rectangle(-500, -500, 0, 0),
      ]),
    )
    expect(mapped?.[0]).toMatchObject({ d: 'M0 0L0.5 0L0.5 0.5L0 0.5Z', stroke: null })
    const turned = metafileParts(emf([[35, scale, 0, 0, scale, 0, 0], rectangle(0, 0, 100, 200)]))
    expect(turned?.[0].d).toBe('M0 0L0.5 0L0.5 1L0 1Z')
  })

  it('draws curves, open strokes and a path filled as one', () => {
    const parts = metafileParts(
      emf([
        [42, 0, 0, 100, 100],
        [27, 0, 0],
        [54, 100, 100],
        [59],
        [27, 10, 10],
        [54, 90, 10],
        [54, 90, 90],
        [61],
        [60],
        [62, 0, 0, 0, 0],
      ]),
    )
    expect(parts?.map((part) => [part.d.replace(/[^MLCZ]/g, ''), part.fill, part.stroke])).toEqual([
      ['MCCCCZ', '#ffffff', '#000000'],
      ['ML', null, '#000000'],
      ['MLLZ', '#ffffff', null],
    ])
  })

  it('cuts a stroke at the clip rectangle and drops what lies outside it', () => {
    const parts = metafileParts(
      emf([
        [30, 0, 20, 100, 60],
        [27, 50, 0],
        [54, 50, 100],
        [27, 0, 90],
        [54, 100, 90],
      ]),
    )
    expect(parts?.map((part) => part.d)).toEqual(['M0.5 0.2L0.5 0.6'])
  })

  it('closes the figures of a path it strokes and fills, and drops a path that is aborted', () => {
    const parts = metafileParts(
      emf([
        [59],
        [27, 10, 10],
        [54, 90, 10],
        [54, 90, 90],
        [60],
        [63, 0, 0, 0, 0],
        [59],
        [27, 0, 0],
        [54, 50, 50],
        [68],
        rectangle(0, 0, 10, 10),
      ]),
    )
    expect(parts?.map((part) => part.d)).toEqual([
      'M0.1 0.1L0.9 0.1L0.9 0.9Z',
      'M0.1 0.1L0.9 0.1L0.9 0.9Z',
      'M0 0L0.1 0L0.1 0.1L0 0.1Z',
    ])
  })

  it('moves by the origins in text mode and keeps one scale for both axes when isotropic', () => {
    const moved = metafileParts(emf([[10, -50, -50], rectangle(-50, -50, 0, 0)]))
    expect(moved?.[0].d).toBe('M0 0L0.5 0L0.5 0.5L0 0.5Z')
    const even = metafileParts(
      emf([[17, 7], [9, 100, 100], [11, 100, 50], rectangle(0, 0, 100, 100)]),
    )
    expect(even?.[0].d).toBe('M0 0L0.5 0L0.5 0.5L0 0.5Z')
  })

  it('keeps the viewport an isotropic mapping settled on, and ignores extents in text mode', () => {
    const kept = metafileParts(
      emf([[17, 7], [9, 100, 100], [11, 100, 50], [17, 8], rectangle(0, 0, 100, 100)]),
    )
    expect(kept?.[0].d).toBe('M0 0L0.5 0L0.5 0.5L0 0.5Z')
    const late = metafileParts(
      emf([[17, 8], [9, 100, 100], [11, 100, 50], [17, 7], rectangle(0, 0, 100, 100)]),
    )
    expect(late?.[0].d).toBe('M0 0L0.5 0L0.5 0.5L0 0.5Z')
    const run = metafileParts(
      emf([
        [27, 0, 0],
        [54, 50, 0],
        [9, 5, 5],
        [11, 9, 9],
        [54, 50, 50],
      ]),
    )
    expect(run?.map((part) => part.d)).toEqual(['M0 0L0.5 0L0.5 0.5'])
  })

  it('gives a stroke the width of the mapping it was drawn in', () => {
    const parts = metafileParts(
      emf([
        pen(1, 0, 4),
        select(1),
        [27, 0, 0],
        [54, 50, 50],
        [17, 8],
        [9, 100, 100],
        [11, 25, 25],
      ]),
    )
    expect(parts?.[0].weight).toBe(0.04)
  })

  it('goes on from where an arc ends on its ellipse', () => {
    const parts = metafileParts(
      emf([
        [27, 100, 50],
        [55, 0, 0, 100, 100, 200, 50, 50, -200],
        [54, 50, 50],
      ]),
    )
    expect(parts?.[0].d.endsWith('0.5 0L0.5 0.5')).toBe(true)
  })

  it('cuts a curved hole out of the figure around it', () => {
    const ring = metafileParts(
      emf([[59], [42, 0, 0, 100, 100], [42, 5, 5, 95, 95], [60], [62, 0, 0, 0, 0]]),
    )
    const turns = (d: string) =>
      d
        .split('M')
        .slice(1)
        .map((figure) => {
          const values = (figure.match(/-?[\d.]+/g) ?? []).map(Number)
          let sum = 0
          for (let i = 0; i + 3 < values.length; i += 2)
            sum += values[i] * values[i + 3] - values[i + 2] * values[i + 1]
          return Math.sign(sum)
        })
    expect(turns(ring?.[0].d ?? '')).toEqual([1, -1])
  })

  it('reads nothing from a metafile that paints a bitmap or text, is cut short or is not one', () => {
    const whole = emf([rectangle(0, 0, 10, 10)])
    expect(
      metafileParts(emf([rectangle(0, 0, 10, 10), [81, ...new Array<number>(18).fill(0)]])),
    ).toBeUndefined()
    expect(
      metafileParts(emf([rectangle(0, 0, 10, 10), [84, ...new Array<number>(9).fill(0), 3, 0, 0]])),
    ).toBeUndefined()
    expect(metafileParts(whole.slice(0, whole.length - 30))).toBeUndefined()
    expect(metafileParts(new Uint8Array([137, 80, 78, 71]))).toBeUndefined()
    expect(metafileParts(emf([]))).toBeUndefined()
    expect(metafileParts(whole.slice(0, whole.length - 20))).toBeUndefined()
    expect(
      metafileParts(emf([[93, 1, 0, 0, 0, 0, 0], select(1), rectangle(0, 0, 10, 10)])),
    ).toBeUndefined()
  })
})
