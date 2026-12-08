import { describe, expect, it } from 'vitest'
import type { GlyphRun, RenderNode, RenderTextLayout } from '@genoffice/pptx-render'
import {
  enteringOpacity,
  leavingOpacity,
  pairPieces,
  rewrapPieces,
  rewrapPlan,
  stretchPose,
  textGrow,
  textMiddle,
  textPose,
  textPieces,
  travellingColor,
  travellingText,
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

  it('brings the last of the repeats in new when the slide entered has more of them', () => {
    const { fromOf, leaving } = pairPieces(words('go go'), words('go go go'))
    expect(fromOf).toEqual([0, 1, null])
    expect(leaving).toEqual([])
    // as PowerPoint was seen to: "go go stop" to "stop go go go", "abca" to "aabcaa"
    expect(pairPieces(words('go go stop'), words('stop go go go')).fromOf).toEqual([2, 0, 1, null])
    const chars = (s: string) => textPieces(layout([run(s, 0, s.length * 10)]), 'char')
    expect(pairPieces(chars('abca'), chars('aabcaa')).fromOf).toEqual([0, 3, 1, 2, null, null])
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
  const slide = (...nodes: unknown[]) => nodes as never
  const keys = (
    plan: NonNullable<ReturnType<typeof wordPlan>>,
    id: string,
    to: Array<{ id: string }>,
  ) => {
    const n = to.find((x) => x.id === id)!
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

describe('the text of a pair moved whole', () => {
  const colours = (t: RenderTextLayout) => t.lines.map((line) => line.runs.map((r) => r.color))

  it('changes colour along the way, from the old text to the new', () => {
    const blue = layout([run('Morph', 0, 50, { color: '#0000FF' })])
    const red = layout([run('Morph', 0, 120, { color: '#FF0000', fontSizePx: 48 })])
    expect(colours(travellingText(blue, red, 0))).toEqual([['#0000ff']])
    expect(colours(travellingText(blue, red, 0.25))).toEqual([['#4000bf']])
    expect(colours(travellingText(blue, red, 0.5))).toEqual([['#800080']])
    expect(colours(travellingText(blue, red, 1))).toEqual([['#FF0000']])
    // the lines, places and sizes are those of the slide entered
    expect(travellingText(blue, red, 0.5).lines[0]!.runs[0]).toMatchObject({
      widthPx: 120,
      fontSizePx: 48,
    })
  })

  it('grows from the old size to the new', () => {
    const small = layout([run('Morph', 0, 50)])
    const large = layout([run('Morph', 0, 120, { fontSizePx: 48 })])
    expect(textGrow(small, large)).toBeCloseTo(20 / 48)
    expect(textGrow(large, small)).toBeCloseTo(2.4)
    expect(textGrow(small, small)).toBe(1)
    expect(textGrow(layout([]), large)).toBe(1)
  })

  it('takes for each run the colour of the run that said the same letters, however the lines break', () => {
    const old = layout([
      run('one ', 0, 40, { color: '#000000' }),
      run('two three', 40, 90, { color: '#FF0000' }),
    ])
    const wrapped = layout(
      [run('one ', 0, 40, { color: '#FFFFFF' }), run('two', 40, 30, { color: '#FFFFFF' })],
      [run('three', 0, 50, { color: '#FFFFFF' })],
    )
    expect(colours(travellingText(old, wrapped, 0))).toEqual([['#000000', '#ff0000'], ['#ff0000']])
    expect(colours(travellingText(old, wrapped, 0.5))).toEqual([
      ['#808080', '#ff8080'],
      ['#ff8080'],
    ])
  })

  it('is placed by the middle of its lines from the middle of its box', () => {
    const shape = (text: object, more: object = {}) =>
      ({
        type: 'shape',
        box: { x: 100, y: 100, w: 200, h: 100 },
        text: { insets: { l: 10, t: 5, r: 10, b: 5 }, ...text, ...more },
      }) as never
    const lines = layout([run('Morph', 20, 60)], [run('again', 0, 50)])
    // the lines span 0..80 across and 0..48 down, inside the insets
    expect(textMiddle(shape(lines))).toEqual({ x: 10 + 40 - 100, y: 5 + 24 - 50 })
    expect(textMiddle(shape(lines, { txWarp: { prst: 'textArchUp' } }))).toEqual({ x: 0, y: 0 })
    expect(textMiddle(shape(layout([])))).toEqual({ x: 0, y: 0 })
  })
})

describe('the text of a pair flipped top to bottom on one slide', () => {
  const shape = (flipV: boolean, runX = 0) =>
    ({
      type: 'shape',
      box: { x: 0, y: 0, w: 200, h: 100, centerX: 100, centerY: 50, rotationDeg: 0, flipV },
      text: {
        ...layout([run('Morph', runX, 60)]),
        insets: { l: 10, t: 5, r: 10, b: 5 },
      },
    }) as never
  // the line spans 0..60 across and 0..24 down inside the insets: its middle is 60 left of
  // and 33 above the middle of the box

  it('ends on its head in the opposite corner, turning counter-clockwise on the way', () => {
    expect(textPose(shape(false), shape(true), 0)).toEqual({ x: -60, y: -33, turn: 0 })
    expect(textPose(shape(false), shape(true), 0.25)).toEqual({ x: -30, y: -16.5, turn: -45 })
    expect(textPose(shape(false), shape(true), 0.5)).toEqual({ x: 0, y: 0, turn: -90 })
    expect(textPose(shape(false), shape(true), 1)).toEqual({ x: 60, y: 33, turn: -180 })
  })

  it('stays where a flip on both slides puts it, and upright with no flip', () => {
    expect(textPose(shape(true), shape(true), 0.4)).toEqual({ x: 60, y: 33, turn: 180 })
    expect(textPose(shape(false), shape(false), 0.4)).toEqual({ x: -60, y: -33, turn: 0 })
    // flipped on both, its lines elsewhere on the second: the middle moves on the flipped side
    expect(textPose(shape(true), shape(true, 40), 0.5)).toEqual({ x: 40, y: 33, turn: 180 })
  })

  it('is not turned by a flip side to side', () => {
    const flipH = { ...(shape(false) as { box: object }) } as { box: object }
    flipH.box = { ...flipH.box, flipH: true }
    expect(textPose(shape(false), flipH as never, 0.5)).toEqual({ x: -60, y: -33, turn: 0 })
  })
})

describe('Morph by Objects of a text that breaks into other lines', () => {
  // ten px a letter, a run a word with a run for each space between, lines 24 px apart
  const lines = (...rows: string[]): RenderTextLayout =>
    ({
      insets: { l: 10, t: 5, r: 10, b: 5 },
      lines: rows.map((row, li) => {
        let x = 0
        const runs = row.split(/( )/).map((text) => {
          const r = run(text, x, text.length * 10, { baselineY: li * 24 + 20 })
          x += r.widthPx
          return r
        })
        return { runs, top: li * 24, height: 24 }
      }),
    }) as RenderTextLayout
  const two = () => lines('alpha bravo charlie delta echo', 'foxtrot golf hotel')
  const four = () => lines('alpha bravo', 'charlie delta', 'echo foxtrot golf', 'hotel')
  const box = (text: RenderTextLayout, x: number, y: number, w: number, more: object = {}) =>
    ({
      id: `${x}-${w}`,
      sourceId: `${x}-${w}`,
      type: 'text',
      box: { x, y, w, h: 200, centerX: x + w / 2, centerY: y + 100, rotationDeg: 0 },
      text,
      ...more,
    }) as unknown as RenderNode
  const said = (pieces: ReturnType<typeof rewrapPieces>) =>
    pieces!.map((p) => p.runs.map((r) => r.text).join(''))
  /** Where each stretch's baseline starts on the slide, `q` of the way */
  const places = (f: RenderNode, n: RenderNode, q: number) =>
    rewrapPieces(textOfNode(f), textOfNode(n))!.map((p) => {
      const at = stretchPose(p, f, n, q)
      return [
        f.box.centerX + (n.box.centerX - f.box.centerX) * q + at.x,
        f.box.centerY + (n.box.centerY - f.box.centerY) * q + at.y,
      ]
    })
  const textOfNode = (n: RenderNode) => (n as unknown as { text: RenderTextLayout }).text

  it('cuts the text into the stretches that sit on one line in both layouts', () => {
    const pieces = rewrapPieces(two(), four())
    // a space between two stretches of one line goes with the stretch before it
    expect(said(pieces)).toEqual(['alpha bravo', 'charlie delta', 'echo ', 'foxtrot golf', 'hotel'])
    expect(pieces!.map((p) => [p.line, p.from, p.to])).toEqual([
      [0, { x: 0, y: 20 }, { x: 0, y: 20 }],
      [1, { x: 120, y: 20 }, { x: 0, y: 44 }],
      [2, { x: 260, y: 20 }, { x: 0, y: 68 }],
      [2, { x: 0, y: 44 }, { x: 50, y: 68 }],
      [3, { x: 130, y: 44 }, { x: 0, y: 92 }],
    ])
    // the other way the stretches are the same, drawn on the two lines
    const back = rewrapPieces(four(), two())
    expect(said(back)).toEqual(['alpha bravo ', 'charlie delta ', 'echo', 'foxtrot golf ', 'hotel'])
    expect(back!.map((p) => p.line)).toEqual([0, 0, 0, 1, 1])
  })

  it('narrowed in place: two lines to four, each stretch straight to its new place', () => {
    const [f, n] = [box(two(), 100, 100, 400), box(four(), 100, 100, 200)]
    expect(places(f, n, 0)).toEqual([
      [110, 125],
      [230, 125],
      [370, 125],
      [110, 149],
      [240, 149],
    ])
    expect(places(f, n, 0.25)).toEqual([
      [110, 125],
      [200, 131],
      [305, 137],
      [122.5, 155],
      [207.5, 161],
    ])
    expect(places(f, n, 0.5)).toEqual([
      [110, 125],
      [170, 137],
      [240, 149],
      [135, 161],
      [175, 173],
    ])
    expect(places(f, n, 1)).toEqual([
      [110, 125],
      [110, 149],
      [110, 173],
      [160, 173],
      [110, 197],
    ])
  })

  it('widened in place: four lines to two, the same way back', () => {
    const [f, n] = [box(four(), 100, 100, 200), box(two(), 100, 100, 400)]
    const [there, back] = [box(two(), 100, 100, 400), box(four(), 100, 100, 200)]
    for (const q of [0, 0.25, 0.5, 0.75, 1])
      expect(places(f, n, q)).toEqual(places(there, back, 1 - q))
  })

  it('narrowed and moved: the stretches go with the box and to their new lines at once', () => {
    const [f, n] = [box(two(), 100, 100, 400), box(four(), 600, 300, 200)]
    expect(places(f, n, 0.5)).toEqual([
      [360, 225],
      [420, 237],
      [490, 249],
      [385, 261],
      [425, 273],
    ])
    expect(places(f, n, 0.75)).toEqual([
      [485, 275],
      [515, 293],
      [550, 311],
      [522.5, 317],
      [517.5, 335],
    ])
    expect(places(f, n, 1)[4]).toEqual([610, 397])
  })

  it('widened and moved back: every stretch ends where the slide entered has it', () => {
    const [f, n] = [box(four(), 600, 300, 200), box(two(), 100, 100, 400)]
    expect(places(f, n, 0)).toEqual([
      [610, 325],
      [610, 349],
      [610, 373],
      [660, 373],
      [610, 397],
    ])
    expect(places(f, n, 0.5)[2]).toEqual([490, 249])
    expect(places(f, n, 1)).toEqual([
      [110, 125],
      [230, 125],
      [370, 125],
      [110, 149],
      [240, 149],
    ])
  })

  it('is not used when the lines break the same or the texts differ', () => {
    expect(rewrapPieces(two(), two())).toBeNull()
    // the same lines further down are still the same lines
    expect(rewrapPieces(lines('', 'one two', 'three'), lines('one two', 'three'))).toBeNull()
    expect(rewrapPieces(two(), lines('alpha bravo', 'charlie delta', 'echo'))).toBeNull()
    expect(
      rewrapPieces(two(), lines('alpha bravo charlie delta', 'echo foxtrot golf HOTEL')),
    ).toBeNull()
  })

  it('cuts inside a run, and a word broken across lines', () => {
    const one = layout([run('abcdef ghij', 0, 110)])
    const broken = layout([run('abcd', 0, 40)], [run('ef ghij', 0, 70, { baselineY: 44 })])
    const pieces = rewrapPieces(one, broken)
    expect(said(pieces)).toEqual(['abcd', 'ef ghij'])
    expect(pieces!.map((p) => [p.from, p.to])).toEqual([
      [
        { x: 0, y: 20 },
        { x: 0, y: 20 },
      ],
      [
        { x: 40, y: 20 },
        { x: 0, y: 44 },
      ],
    ])
    expect(said(rewrapPieces(broken, one))).toEqual(['abcd', 'ef ghij'])
    expect(rewrapPieces(broken, one)![1]!.runs[0]).toMatchObject({ x: 40, widthPx: 70 })
  })

  it('draws every run of the slide entered once, the spaces between stretches too', () => {
    const drawn = (from: RenderTextLayout, to: RenderTextLayout) => {
      const by = to.lines.map(() => [] as Array<[number, number]>)
      for (const p of rewrapPieces(from, to)!)
        for (const r of p.runs) by[p.line]!.push([r.x, r.widthPx])
      return by
    }
    const all = (t: RenderTextLayout) => t.lines.map((l) => l.runs.map((r) => [r.x, r.widthPx]))
    expect(drawn(two(), four())).toEqual(all(four()))
    expect(drawn(four(), two())).toEqual(all(two()))
    // one run a line: it is cut where a stretch ends, and nothing of it is left out
    const one = layout([run(' abc def  ghi ', 0, 140)])
    const split = layout([run(' abc def ', 0, 90)], [run('ghi ', 0, 40)])
    expect(said(rewrapPieces(split, one))).toEqual([' abc def  ', 'ghi '])
    expect(drawn(split, one)).toEqual([
      [
        [0, 100],
        [100, 40],
      ],
    ])
    expect(rewrapPieces(split, one)!.map((p) => p.to.x)).toEqual([10, 100])
  })

  it('takes the colour and the size of the run each stretch leaves', () => {
    const old = lines('one two three')
    old.lines[0]!.runs.forEach((r) => Object.assign(r, { color: '#FF0000', fontSizePx: 40 }))
    const pieces = rewrapPieces(old, lines('one two', 'three'))!
    expect(pieces.map((p) => p.grow)).toEqual([2, 2])
    expect(pieces[0]!.olds.map((r) => r.color)).toEqual(['#FF0000', '#FF0000', '#FF0000'])
    const [f, n] = [box(old, 0, 0, 400), box(lines('one two', 'three'), 0, 0, 200)]
    expect(stretchPose(pieces[1]!, f, n, 0.5).scale).toBe(1.5)
    expect(stretchPose(pieces[1]!, f, n, 1).scale).toBe(1)
  })

  it('moves a text whole past the cap, and the texts before it stretch by stretch', () => {
    const column = (n: number) => Array.from({ length: n }, (_, i) => `w${i}`)
    const long = column(401)
    expect(rewrapPieces(lines(long.join(' ')), lines(...long))).toBeNull()
    expect(rewrapPieces(lines(long.slice(1).join(' ')), lines(...long.slice(1)))).toHaveLength(400)
    const pair = (id: string, words: string[], more: object = {}) => {
      const f = { ...box(lines(words.join(' ')), 0, 0, 900), sourceId: `f-${id}` }
      const n = { ...box(lines(...words), 0, 0, 100), sourceId: id, ...more }
      return [f, n] as RenderNode[]
    }
    const [a0, a1] = pair('a', column(300))
    const [b0, b1] = pair('b', column(150))
    const [c0, c1] = pair('c', column(100))
    const [d0, d1] = pair('d', column(3), { box: { ...c1!.box, flipH: true } })
    const plan = rewrapPlan(
      [a1!, b1!, c1!, d1!],
      new Map([
        ['a', a0!],
        ['b', b0!],
        ['c', c0!],
        ['d', d0!],
      ]),
    )
    expect([...plan.keys()]).toEqual([a1, c1])
    expect([...plan.values()].map((p) => p.length)).toEqual([300, 100])
  })
})
