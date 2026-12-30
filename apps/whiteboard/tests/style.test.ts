import { describe, expect, it } from 'vitest'
import { layoutOf } from '../src/renderer/shape-layout'
import { lookOf, restyle, styleOf, styleScope, withLook, withStyle } from '../src/renderer/style'
import type { Shape } from '../src/shared/board'

const shape = (type: string, extra: object = {}): Shape =>
  ({
    id: type,
    type,
    x: 0,
    y: 0,
    width: 120,
    height: 80,
    color: '#ffffff',
    text: 'T',
    ...extra,
  }) as Shape
const arrow = shape('arrow', {
  text: undefined,
  points: [
    { x: 0, y: 0 },
    { x: 9, y: 9 },
  ],
})

describe('Object look', () => {
  it('offers each kind of object the parts it draws', () => {
    expect(styleScope(shape('rectangle'))).toMatchObject({
      text: true,
      outline: true,
      width: true,
      fill: true,
      arrow: false,
    })
    expect(styleScope(shape('note'))).toMatchObject({ text: true, outline: false, dash: false })
    expect(styleScope(shape('text'))).toMatchObject({ text: true, fill: false, outline: false })
    expect(styleScope(arrow)).toMatchObject({
      arrow: true,
      width: true,
      dash: true,
      align: false,
      text: false,
      size: false,
    })
    expect(styleScope({ ...arrow, label: 'Yes' } as Shape)).toMatchObject({
      text: true,
      size: true,
    })
    expect(styleScope(shape('lane'))).toMatchObject({ text: false, outline: true, width: false })
  })

  it("reads the board's defaults where the object carries none", () => {
    expect(styleOf(shape('rectangle'))).toMatchObject({
      fontSize: 16,
      align: 'center',
      strokeWidth: 1,
      dash: 'solid',
      bold: false,
    })
    expect(styleOf(shape('text'))).toMatchObject({ fontSize: 24, align: 'left' })
    expect(styleOf(arrow)).toMatchObject({
      fontSize: 14,
      strokeWidth: 3,
      ends: 'end',
      head: 'open',
    })
  })

  it("keeps the board's padding when a size is picked, and an imported block as it came", () => {
    const plain = shape('rectangle')
    const sized = withStyle(plain, { fontSize: 28 })!
    expect(sized.roomy).toBe(true)
    expect(layoutOf(sized).area).toEqual(layoutOf(plain).area)
    expect(layoutOf(sized).size).toBe(28)
    const imported = shape('rectangle', { fontSize: 9 })
    const grown = withStyle(imported, { fontSize: 12 })!
    expect(grown.roomy).toBeUndefined()
    expect(layoutOf(grown).area.x).toBe(4)
    const label = withStyle(shape('text'), { align: 'right' })!
    expect(layoutOf(label).centered).toBe(false)
    // a block that came aligned stays as it is laid out until its size or side is set
    const aligned = shape('text', { align: 'right' })
    expect(layoutOf(aligned).centered).toBe(true)
    const bolder = withStyle(aligned, { bold: true, textColor: '#ef4444' })!
    expect(bolder.roomy).toBeUndefined()
    expect(layoutOf(bolder).centered).toBe(true)
  })

  it('sets how much of a fill shows on objects that have one, and drops it when all of it does', () => {
    expect(styleOf(shape('rectangle')).fillOpacity).toBe(1)
    const sheer = withStyle(shape('rectangle'), { fillOpacity: 0.4 })!
    expect(sheer.fillOpacity).toBe(0.4)
    expect(styleOf(sheer).fillOpacity).toBe(0.4)
    expect(withStyle(sheer, { fillOpacity: 1 })).not.toHaveProperty('fillOpacity')
    for (const none of [arrow, shape('text'), shape('frame')])
      expect(withStyle(none, { fillOpacity: 0.4 })).toBeUndefined()
    // an imported outline whose parts carry their own opacity shows it, and takes the one set;
    // a part nothing shows of stays unseen
    const parts = shape('rectangle', {
      outline: [
        { d: 'M0 0L1 0L1 1Z', opacity: 0.3 },
        { d: 'M0 0L1 1L0 1Z', fill: '#ff0000', opacity: 0.6 },
        { d: 'M0 0L1 1Z', opacity: 0 },
        { d: 'M0 0L1 1Z', fill: 'none' },
      ],
    })
    // parts that differ show no single value, so any of the choices can be taken
    expect(styleOf(parts).fillOpacity).toBeUndefined()
    const sheerPart = { d: 'M0 0L1 0L1 1Z', opacity: 0.3 }
    const even = shape('rectangle', {
      outline: [sheerPart, { ...sheerPart, fill: '#ff0000' }, { d: 'M0 0L1 1Z', opacity: 0 }],
    })
    expect(styleOf(even).fillOpacity).toBe(0.3)
    const uneven = shape('rectangle', { outline: [sheerPart, { d: 'M0 0L1 1Z' }] })
    expect(styleOf(uneven).fillOpacity).toBeUndefined()
    const set = withStyle(parts, { fillOpacity: 0.8 })!
    expect(set.fillOpacity).toBe(0.8)
    expect(styleOf(set).fillOpacity).toBe(0.8)
    expect('outline' in set && set.outline?.map((part) => part.opacity)).toEqual([
      undefined,
      undefined,
      0,
      undefined,
    ])
  })

  it("sets the family text is set in, drops it for the board's own, and copies it with a look", () => {
    const plain = shape('rectangle')
    expect(styleOf(plain).font).toBe('')
    const set = withStyle(plain, { font: 'Georgia' })!
    expect(set.font).toBe('Georgia')
    expect(styleOf(set).font).toBe('Georgia')
    expect(lookOf(set).patch.font).toBe('Georgia')
    expect(withStyle(set, { font: '' })).not.toHaveProperty('font')
    expect(withStyle({ ...arrow, label: 'calls' } as Shape, { font: 'Georgia' })!.font).toBe(
      'Georgia',
    )
    // a picture has no text to set
    expect(withStyle(shape('image', { text: undefined, src: 'x' }), { font: 'Georgia' })).toBe(
      undefined,
    )
  })

  it('skips locked objects and returns the same list when nothing takes the look', () => {
    const shapes = [shape('rectangle', { locked: true }), shape('note', { id: 'n' })]
    expect(restyle(shapes, new Set(['rectangle', 'n']), { stroke: '#ef4444' })).toBe(shapes)
    const next = restyle(shapes, new Set(['rectangle', 'n']), { italic: true })
    expect(next[0]).toBe(shapes[0])
    expect(next[1]!.italic).toBe(true)
  })
})

describe('A look copied from one object to others', () => {
  const source = shape('rectangle', {
    id: 'from',
    color: '#bfdbfe',
    stroke: '#ff0000',
    strokeWidth: 4,
    dash: 'dash',
    bold: true,
    textColor: '#00ff00',
    fontSize: 20,
  })

  it('carries the fill, outline and text of the object it came from', () => {
    const [, styled] = withLook(
      [source, shape('ellipse', { id: 'to' })],
      new Set(['to']),
      lookOf(source),
    )
    expect(styled).toMatchObject({
      color: '#bfdbfe',
      stroke: '#ff0000',
      strokeWidth: 4,
      dash: 'dash',
      bold: true,
      textColor: '#00ff00',
      fontSize: 20,
      text: 'T',
      width: 120,
    })
  })

  it('gives each object only the parts it shows', () => {
    const shapes = [
      shape('note', { id: 'n', color: '#fef08a' }),
      { ...arrow, id: 'a', color: '#111111' },
    ]
    const [note, line] = withLook(shapes, new Set(['n', 'a']), lookOf(source))
    expect(note).toMatchObject({ color: '#bfdbfe', bold: true })
    expect(note).not.toHaveProperty('stroke')
    // a fill is not a line's colour, and a box has no arrowheads to hand on
    expect(line).toMatchObject({ color: '#111111', strokeWidth: 4, dash: 'dash' })
    expect(line).not.toHaveProperty('ends')
  })

  it('hands a line colour to lines only', () => {
    const from = { ...arrow, id: 'from', color: '#ff0000', ends: 'both', head: 'triangle' } as Shape
    const shapes = [{ ...arrow, id: 'a' } as Shape, shape('rectangle', { id: 'r' })]
    const [line, box] = withLook(shapes, new Set(['a', 'r']), lookOf(from))
    expect(line).toMatchObject({ color: '#ff0000', ends: 'both', head: 'triangle' })
    expect(box).toMatchObject({ color: '#ffffff' })
  })

  it('makes a hollow object hollow, and a filled one fills a hollow object', () => {
    const hollow = shape('rectangle', { id: 'h', noFill: true })
    expect(lookOf(hollow).color).toBeUndefined()
    const [emptied] = withLook(
      [shape('rectangle', { id: 'x', color: '#123456' })],
      new Set(['x']),
      lookOf(hollow),
    )
    expect(emptied).toMatchObject({ noFill: true, color: '#123456' })
    const [filled] = withLook([hollow], new Set(['h']), lookOf(source))
    expect(filled.noFill).toBeUndefined()
    expect(filled.color).toBe('#bfdbfe')
  })

  it('hands on how see-through a fill is, and a fill nothing shows of as hollow', () => {
    const sheer = shape('rectangle', { id: 's', color: '#ffffff', fillOpacity: 0.4 })
    expect(lookOf(sheer).color).toEqual({ value: '#ffffff', of: 'fill', opacity: 0.4 })
    const unseen = shape('rectangle', { id: 'u', color: '#ffffff', fillOpacity: 0 })
    const [made] = withLook([unseen], new Set(['u']), lookOf(shape('rectangle', { id: 'p' })))
    expect(made).not.toHaveProperty('fillOpacity')
    const [faded] = withLook([shape('rectangle', { id: 'x' })], new Set(['x']), lookOf(sheer))
    expect(faded.fillOpacity).toBe(0.4)
    expect(lookOf(unseen)).toMatchObject({ patch: { noFill: true } })
    expect(lookOf(unseen).color).toBeUndefined()
  })

  it('treats a fill kept as fully opaque as a plain one', () => {
    const solid = shape('rectangle', { id: 's', fillOpacity: 1 })
    expect(lookOf(solid).color).not.toHaveProperty('opacity')
    const plain = [shape('rectangle', { id: 'p' })]
    expect(withLook(plain, new Set(['p']), lookOf(solid))).toBe(plain)
    const kept = [solid]
    expect(withLook(kept, new Set(['s']), lookOf(plain[0]))).toBe(kept)
  })

  it('hands on no fill from an object that hides parts drawn in their own colours', () => {
    const hidden = shape('rectangle', {
      id: 'h',
      fillOpacity: 0,
      outline: [{ d: 'M0 0L1 0L1 1Z', fill: '#ff0000' }],
    })
    const look = lookOf(hidden)
    expect(look.color).toBeUndefined()
    expect(look.patch).not.toHaveProperty('noFill')
    // made hollow, it hands that on as any hollow object does
    expect(lookOf({ ...hidden, noFill: true } as Shape).patch.noFill).toBe(true)
  })

  it('takes no fill colour from an object whose parts are all drawn in their own', () => {
    const part = { d: 'M0 0L1 0L1 1Z' }
    const own = shape('rectangle', { id: 'o', outline: [{ ...part, fill: '#ff0000' }] })
    expect(lookOf(own).color).toBeUndefined()
    const shared = shape('rectangle', { id: 'q', outline: [{ ...part, fill: '#ff0000' }, part] })
    expect(lookOf(shared).color?.value).toBe(shared.color)
  })

  it('leaves locked objects, and returns the same list when nothing changes', () => {
    const shapes = [source, shape('ellipse', { id: 'to', locked: true })]
    expect(withLook(shapes, new Set(['to']), lookOf(source))).toBe(shapes)
    expect(withLook(shapes, new Set(['from']), lookOf(source))).toBe(shapes)
  })
})
