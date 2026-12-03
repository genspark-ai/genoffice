import { describe, expect, it } from 'vitest'
import type { GlyphRun, RenderTextLayout } from '@genoffice/pptx-render'
import {
  enteringOpacity,
  leavingOpacity,
  pairPieces,
  textPieces,
  travellingColor,
  wordPlan,
} from '../src/renderer/morph-text'

const run = (text: string, x: number, widthPx: number, more: Partial<GlyphRun> = {}): GlyphRun =>
  ({ text, x, baselineY: 20, widthPx, fontSizePx: 20, ...more }) as GlyphRun
const layout = (...lines: GlyphRun[][]): RenderTextLayout =>
  ({ lines: lines.map((runs, i) => ({ runs, top: i * 24, height: 24 })) }) as RenderTextLayout

describe('the pieces of a text for Morph by Words and by Characters', () => {
  it('cuts a run into its words, each placed by its share of the run', () => {
    // 11 characters over 110 px: ten a character
    const pieces = textPieces(layout([run('Hello world', 50, 110)]), 'word')
    expect(pieces.map((p) => [p.key, p.run.x, p.run.widthPx, p.line])).toEqual([
      ['Hello', 50, 50, 0],
      ['world', 110, 50, 0],
    ])
  })

  it('cuts it into characters and leaves the spaces out', () => {
    const pieces = textPieces(layout([run('a b', 0, 30)], [run('c', 5, 10)]), 'char')
    expect(pieces.map((p) => [p.key, p.run.x, p.line])).toEqual([
      ['a', 0, 0],
      ['b', 20, 0],
      ['c', 5, 1],
    ])
  })

  it('uses the measured widths when it is given them', () => {
    const wide = (_r: GlyphRun, text: string) =>
      [...text].reduce((w, c) => w + (c === 'W' ? 3 : 1), 0)
    const [w, i] = textPieces(layout([run('Wi', 0, 40)]), 'char', wide)
    expect([w!.run.x, w!.run.widthPx, i!.run.x, i!.run.widthPx]).toEqual([0, 30, 30, 10])
  })

  it('keeps a field and a right-to-left run whole', () => {
    const field = run('12 May', 0, 60, { field: 'datetime1' })
    const rtl = run('\u05E9\u05DC\u05D5\u05DD \u05E2\u05D5\u05DC\u05DD', 70, 90, { rtl: true })
    const pieces = textPieces(layout([field, rtl]), 'char')
    expect(pieces.map((p) => [p.key, p.run.x, p.run.widthPx])).toEqual([
      ['12 May', 0, 60],
      [rtl.text, 70, 90],
    ])
  })

  it('keeps an equation as one piece', () => {
    const eq = run('a/b', 10, 30, { equation: { descentPx: 2, xml: '<m/>' } })
    expect(textPieces(layout([eq]), 'char').map((p) => p.key)).toEqual(['a/b'])
  })
})

describe('pairing the pieces of two slides', () => {
  const words = (s: string) => textPieces(layout([run(s, 0, s.length * 10)]), 'word')

  it('takes each word from the one left that says the same, in order', () => {
    const { fromOf, leaving } = pairPieces(words('big red big dog'), words('big dog big cat'))
    // big <- first big, dog <- dog, big <- second big, cat is new; red is left over
    expect(fromOf).toEqual([0, 3, 2, null])
    expect(leaving).toEqual([1])
  })

  it('pairs repeats first with first when both slides have as many', () => {
    const { fromOf, leaving } = pairPieces(words('red blue red green'), words('green red blue red'))
    expect(fromOf).toEqual([3, 0, 1, 2])
    expect(leaving).toEqual([])
    const chars = (s: string) => textPieces(layout([run(s, 0, s.length * 10)]), 'char')
    expect(pairPieces(chars('abca'), chars('aabc')).fromOf).toEqual([0, 3, 1, 2])
  })

  it('leaves the first of the repeats out when the slide left has more of them', () => {
    const { fromOf, leaving } = pairPieces(words('go go go'), words('go go'))
    expect(fromOf).toEqual([1, 2])
    expect(leaving).toEqual([0])
  })

  it('brings the first of the repeats in new when the slide entered has more of them', () => {
    const { fromOf, leaving } = pairPieces(words('go go'), words('go go go'))
    expect(fromOf).toEqual([null, 0, 1])
    expect(leaving).toEqual([])
  })

  it('pairs nothing when no word is shared', () => {
    const { fromOf, leaving } = pairPieces(words('one two'), words('three'))
    expect(fromOf).toEqual([null])
    expect(leaving).toEqual([0, 1])
  })
})

describe('Morph by Words over the whole slide', () => {
  const box = (x: number, y: number, more: object = {}) => ({
    x,
    y,
    w: 200,
    h: 40,
    centerX: x + 100,
    centerY: y + 20,
    rotationDeg: 0,
    flipH: false,
    flipV: false,
    ...more,
  })
  const node = (id: string, text: string, at: object, more: object = {}) =>
    ({
      id,
      sourceId: id,
      type: 'text',
      box: at,
      text: { ...layout([run(text, 0, text.length * 10)]), insets: { l: 0, t: 0, r: 0, b: 0 } },
      ...more,
    }) as never
  const slide = (...nodes: unknown[]) => ({ nodes }) as never
  const keys = (
    plan: NonNullable<ReturnType<typeof wordPlan>>,
    id: string,
    to: { nodes: Array<{ id: string }> },
  ) => {
    const n = to.nodes.find((x) => x.id === id)!
    const cut = plan.to.get(n as never)!
    return cut.pieces.map((p, i) => [
      p.key,
      (cut.from[i]?.node as { id: string } | undefined)?.id ?? null,
    ])
  }

  it('takes a word from its own shape first, then from any other text of the slide left', () => {
    const a1 = node('a1', 'quick brown fox', box(0, 0))
    const b1 = node('b1', 'lazy dog', box(0, 100))
    const a2 = node('a2', 'quick dog', box(300, 0, { rotationDeg: 20 }))
    const b2 = node('b2', 'brown fox lazy', box(0, 200))
    const from = slide(a1, b1)
    const to = slide(a2, b2)
    const pairs = new Map([
      ['a2', a1],
      ['b2', b1],
    ])
    const plan = wordPlan(from, to, pairs as never, 'word')!
    // quick stays with its shape; dog comes over from the other box
    expect(keys(plan, 'a2', to as never)).toEqual([
      ['quick', 'a1'],
      ['dog', 'b1'],
    ])
    expect(keys(plan, 'b2', to as never)).toEqual([
      ['brown', 'a1'],
      ['fox', 'a1'],
      ['lazy', 'b1'],
    ])
    // every word found a place: nothing is left to fade out
    expect([...plan.gone.values()].flat()).toEqual([])
  })

  it('leaves a pair whole when one side cannot be cut, and cuts shapes that have no pair', () => {
    const a1 = node('a1', 'one two', box(0, 0))
    const a2 = node('a2', 'one two', box(0, 0), { box: box(0, 0, { flipH: true }) })
    const lone = node('n', 'two three', box(0, 100))
    const plan = wordPlan(
      slide(a1, node('old', 'three', box(0, 200))),
      slide(a2, lone),
      new Map([['a2', a1]]) as never,
      'word',
    )!
    // the mirrored pair is not cut: its text moves with the shape
    expect(plan.to.has(a2)).toBe(false)
    // the new box takes "three" from the box that leaves; "two" stays with the uncut pair
    expect(
      plan.to.get(lone)!.from.map((x) => (x?.node as { id: string } | undefined)?.id ?? null),
    ).toEqual([null, 'old'])
  })

  it('moves text whole when there is nothing to cut', () => {
    const pic = { id: 'p', sourceId: 'p', type: 'picture', box: box(0, 0) } as never
    expect(wordPlan(slide(pic), slide(pic), new Map(), 'word')).toBeNull()
  })
})

describe('a piece on its way', () => {
  it('is gone in the first quarter when nothing takes it', () => {
    expect(leavingOpacity(0)).toBe(1)
    expect(leavingOpacity(0.125)).toBeCloseTo(0.5)
    expect(leavingOpacity(0.25)).toBe(0)
    expect(leavingOpacity(0.6)).toBe(0)
  })

  it('comes in over the last quarter when it comes from nowhere', () => {
    expect(enteringOpacity(0.5)).toBe(0)
    expect(enteringOpacity(0.75)).toBe(0)
    expect(enteringOpacity(0.875)).toBeCloseTo(0.5)
    expect(enteringOpacity(1)).toBe(1)
  })

  it('changes colour with the move, from the run it leaves to the run it becomes', () => {
    const orange = run('go', 0, 20, { color: '#FF8800' })
    const black = run('go', 0, 20, { color: '000000' })
    expect(travellingColor(orange, black, 0)).toBe('#ff8800')
    expect(travellingColor(orange, black, 0.5)).toBe('#804400')
    expect(travellingColor(orange, black, 1)).toBe('000000')
    const half = run('go', 0, 20, { color: '#00000080' })
    expect(travellingColor(orange, half, 0.5)).toBe('#804400c0')
  })

  it('takes the new colour at once when either run is not one plain colour', () => {
    const plain = run('go', 0, 20, { color: '#FF8800' })
    const named = run('go', 0, 20, { color: 'rgb(0,0,0)' })
    const shaded = run('go', 0, 20, {
      color: '#112233',
      gradient: { stops: [{ pos: 0, color: '#000000' }], angleDeg: 0 },
    })
    expect(travellingColor(plain, named, 0.5)).toBe('rgb(0,0,0)')
    expect(travellingColor(shaded, plain, 0.5)).toBe('#FF8800')
    expect(travellingColor(plain, shaded, 0.5)).toBe('#112233')
  })
})
