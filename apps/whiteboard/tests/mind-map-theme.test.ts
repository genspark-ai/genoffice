import { describe, expect, it, vi } from 'vitest'
import { applyOps, describeBoard } from '../src/ops'
import {
  branchOf,
  isTopic,
  mindMapOf,
  themeOf,
  withFold,
  withTheme,
  relationship,
  sameTheme,
  themeFrom,
  wearsTheme,
} from '../src/renderer/mind-map'
import { boardSchema, type Page, type Shape } from '../src/shared/board'
import { MAP_THEMES, MAP_THEME_NAMES, keepThemes, keptThemes } from '../src/shared/mind-themes'
import { onePage, pageWith } from './one-page'

let made = 0
const run = (page: Page, ops: unknown[]) => applyOps(page, ops, { id: () => `t${++made}` })
const named = (shapes: readonly Shape[], text: string) =>
  shapes.find((shape) => shape.type !== 'arrow' && 'text' in shape && shape.text === text)!
const map = () =>
  run(pageWith([]), [
    {
      op: 'diagram',
      layout: 'mindmap',
      nodes: ['Plan', 'A', 'B', 'A1', 'A2'].map((id) => ({ id, text: id, shape: 'rounded' })),
      edges: [
        { from: 'Plan', to: 'A' },
        { from: 'Plan', to: 'B' },
        { from: 'A', to: 'A1' },
        { from: 'A', to: 'A2' },
      ],
    },
  ]).board.shapes

describe('the colour theme of a mind map', () => {
  it.each(MAP_THEME_NAMES)('%s colours the centre, each branch as one, and the lines', (name) => {
    const shapes = map()
    const next = withTheme(shapes, named(shapes, 'A1').id, name) ?? shapes
    const theme = MAP_THEMES[name]
    expect(named(next, 'Plan')).toMatchObject({ color: theme.center, textColor: theme.words })
    for (const text of ['A', 'A1', 'A2']) expect(named(next, text).color).toBe(theme.branch[0])
    expect(named(next, 'B').color).toBe(theme.branch[1])
    const lines = mindMapOf(next, named(next, 'Plan').id)!.lines
    expect(lines.every((line) => line.color === theme.line)).toBe(true)
    expect(themeOf(next, named(next, 'B').id)).toBe(name)
    expect(boardSchema.safeParse(onePage(next)).success).toBe(true)
    expect(withTheme(next, named(next, 'Plan').id, name)).toBeUndefined()
  })

  it('leaves a locked topic, a topic without a fill, and what is not of the map as they are', () => {
    const shapes = map()
    const a1 = named(shapes, 'A1')
    const a2 = named(shapes, 'A2')
    const apart: Shape = { ...a1, id: 'apart', x: 4000, text: 'Apart', color: '#123456' }
    const given = [
      ...shapes.map((shape) =>
        shape === a1
          ? ({ ...shape, locked: true } as Shape)
          : shape === a2
            ? ({ ...shape, noFill: true } as Shape)
            : shape,
      ),
      apart,
    ]
    const next = withTheme(given, named(given, 'Plan').id, 'warm')!
    expect(named(next, 'A1').color).toBe(a1.color)
    expect(named(next, 'A2').color).toBe(a2.color)
    expect(named(next, 'Apart').color).toBe('#123456')
    expect(named(next, 'A').color).toBe(MAP_THEMES.warm.branch[0])
  })

  it('colours what a collapsed topic keeps, so the branch opens in the theme', () => {
    const shapes = map()
    const folded = withFold(shapes, named(shapes, 'A').id, true)!
    const next = withTheme(folded, named(folded, 'Plan').id, 'vivid')!
    const kept = branchOf(named(next, 'A'))
    expect(named(kept, 'A1').color).toBe(MAP_THEMES.vivid.branch[0])
    expect(
      kept.filter((item) => item.type === 'arrow').every((l) => l.color === MAP_THEMES.vivid.line),
    ).toBe(true)
    const whole = withFold(folded, named(folded, 'Plan').id, true)!
    const all = withTheme(whole, named(whole, 'Plan').id, 'fresh')!
    const inside = branchOf(named(all, 'Plan'))
    expect(named(inside, 'B').color).toBe(MAP_THEMES.fresh.branch[1])
    expect(isTopic(whole, named(whole, 'Plan').id)).toBe(true)
    // a locked topic keeps what it is collapsed over as it is, central or not
    const fixed = (shapes: Shape[], text: string) =>
      shapes.map((shape) => (shape === named(shapes, text) ? { ...shape, locked: true } : shape))
    expect(withTheme(fixed(whole, 'Plan'), named(whole, 'Plan').id, 'warm')).toBeUndefined()
    const part = withTheme(fixed(folded, 'A'), named(folded, 'Plan').id, 'warm')!
    expect(named(part, 'A')).toEqual(named(fixed(folded, 'A'), 'A'))
    expect(withTheme(fixed(folded, 'A'), named(folded, 'A').id, 'warm')).toBeUndefined()
  })

  it('gives a new main topic the next colour of the theme the map is in', () => {
    const shapes = map()
    const themed = withTheme(shapes, named(shapes, 'Plan').id, 'business')!
    const { board, rejected } = run(pageWith(themed), [
      { op: 'topic', under: named(themed, 'Plan').id, text: 'C' },
    ])
    expect(rejected).toEqual([])
    expect(named(board.shapes, 'C').color).toBe(MAP_THEMES.business.branch[2])
  })

  it('is an operation, and read tells the theme on the central topic', () => {
    const shapes = map()
    const { board, rejected, applied } = run(pageWith(shapes), [
      { op: 'theme', id: named(shapes, 'B').id, theme: 'fresh' },
      { op: 'theme', id: named(shapes, 'B').id, theme: 'fresh' },
    ])
    expect(rejected).toEqual([])
    expect(applied).toHaveLength(2)
    const central = describeBoard(board).find((object) => object.mindMap)!
    expect(central).toMatchObject({ text: 'Plan', theme: 'fresh', color: MAP_THEMES.fresh.center })
    const loose = run(pageWith([{ ...named(shapes, 'B'), id: 'loose' }]), [
      { op: 'theme', id: 'loose', theme: 'mono' },
      { op: 'theme', id: 'nowhere', theme: 'mono' },
      { op: 'theme', id: 'loose', theme: 'neon' },
    ])
    expect(loose.rejected.map((r) => r.reason)).toEqual(['unsupported', 'missing', 'invalid'])
    const b = named(shapes, 'B')
    const held = run(pageWith(shapes.map((s) => (s === b ? { ...s, locked: true } : s))), [
      { op: 'theme', id: b.id, theme: 'mono' },
    ])
    expect(held.rejected.map((r) => r.reason)).toEqual(['locked'])
  })
})

describe('colours of a map kept as a theme', () => {
  const own = {
    center: '#102030',
    words: '#fafafa',
    line: '#405060',
    branch: ['#a1b2c3', '#d4e5f6'],
  }

  it('are read from a map and put on another, and new main topics go on in them', () => {
    const shapes = map()
    const next = withTheme(shapes, named(shapes, 'B').id, own)!
    expect(named(next, 'Plan')).toMatchObject({ color: own.center, textColor: own.words })
    expect(['A', 'A1', 'B'].map((text) => named(next, text).color)).toEqual([
      own.branch[0],
      own.branch[0],
      own.branch[1],
    ])
    expect(themeOf(next, named(next, 'Plan').id)).toBeUndefined()
    expect(themeFrom(next, named(next, 'A1').id)).toEqual(own)
    expect(sameTheme(themeFrom(next, named(next, 'A1').id)!, own)).toBe(true)
    expect(withTheme(next, named(next, 'Plan').id, own)).toBeUndefined()
    const { board } = run(pageWith(next), [
      { op: 'topic', under: named(next, 'Plan').id, text: 'C' },
    ])
    expect(named(board.shapes, 'C').color).toBe(own.branch[0])
  })

  it('leaves the words of the central topic alone when the theme names none', () => {
    const shapes = map()
    const before = named(shapes, 'Plan').textColor
    const { words: _words, ...plain } = own
    expect(named(withTheme(shapes, named(shapes, 'Plan').id, plain)!, 'Plan').textColor).toBe(
      before,
    )
  })

  it('are an operation too, and one that changes nothing is taken', () => {
    const shapes = map()
    const op = { op: 'theme', id: named(shapes, 'A').id, theme: own }
    const { board, rejected } = run(pageWith(shapes), [op, op])
    expect(rejected).toEqual([])
    expect(named(board.shapes, 'B').color).toBe(own.branch[1])
    const bad = run(pageWith(shapes), [{ ...op, theme: { ...own, branch: [] } }])
    expect(bad.rejected.map((r) => r.reason)).toEqual(['invalid'])
  })

  it('are kept on the computer, the newest six', () => {
    const store = new Map<string, string>()
    vi.stubGlobal('localStorage', {
      getItem: (key: string) => store.get(key) ?? null,
      setItem: (key: string, value: string) => void store.set(key, value),
    })
    expect(keptThemes()).toEqual([])
    keepThemes(Array.from({ length: 8 }, (_, at) => ({ ...own, center: `#00000${at}` })))
    expect(keptThemes().map((theme) => theme.center)).toEqual(
      [2, 3, 4, 5, 6, 7].map((at) => `#00000${at}`),
    )
    store.set('whiteboard.mapThemes', '{broken')
    expect(keptThemes()).toEqual([])
    vi.unstubAllGlobals()
  })
  it('tells a map in a theme by all of its colours, however few main topics it has', () => {
    const shapes = map()
    const wide = { ...own, branch: [...own.branch, '#778899'] }
    const next = withTheme(shapes, named(shapes, 'Plan').id, wide)!
    expect(wearsTheme(next, named(next, 'B').id, wide)).toBe(true)
    expect(wearsTheme(next, named(next, 'B').id, { ...wide, words: '#000000' })).toBe(false)
    expect(sameTheme(wide, { ...wide, words: '#000000' })).toBe(false)
    // a branch given a colour of its own takes the map out of the theme it was in
    const fresh = withTheme(shapes, named(shapes, 'Plan').id, 'fresh')!
    const b = named(fresh, 'B')
    const off = fresh.map((shape) => (shape === b ? { ...shape, color: '#123456' } : shape))
    expect(themeOf(fresh, b.id)).toBe('fresh')
    expect(themeOf(off, b.id)).toBeUndefined()
    // and a new main topic then goes on in the colours the main topics are in
    const { board } = run(pageWith(off), [{ op: 'topic', under: named(off, 'Plan').id, text: 'C' }])
    expect([MAP_THEMES.fresh.branch[0], '#123456']).toContain(named(board.shapes, 'C').color)
  })

  it('reads locked when a line kept from the colours leaves the map out of them', () => {
    const shapes = map()
    const line = shapes.find((shape) => shape.type === 'arrow')!
    const held = shapes.map((shape) => (shape === line ? { ...shape, locked: true } : shape))
    const op = { op: 'theme', id: named(held, 'B').id, theme: 'warm' }
    const first = run(pageWith(held), [op])
    expect(first.rejected).toEqual([])
    expect(run(first.board, [op]).rejected.map((r) => r.reason)).toEqual(['locked'])
  })
  it('reads the words of a central topic that names no colour, and what collapsed topics keep', () => {
    const shapes = map()
    const themed = withTheme(shapes, named(shapes, 'Plan').id, 'warm')!
    const plan = named(themed, 'Plan')
    const bare = themed.map((shape) => {
      if (shape !== plan) return shape
      const { textColor: _textColor, ...rest } = shape
      return rest as Shape
    })
    expect(themeOf(bare, plan.id)).toBeUndefined()
    // a line a collapsed topic keeps in another colour leaves the map out of the theme
    const folded = withFold(themed, named(themed, 'A').id, true)!
    expect(themeOf(folded, plan.id)).toBe('warm')
    const a = named(folded, 'A')
    const off = folded.map((shape) =>
      shape === a
        ? ({
            ...a,
            folded: branchOf(a).map((item) =>
              item.type === 'arrow' ? { ...item, color: '#ff0000' } : item,
            ),
          } as Shape)
        : shape,
    )
    expect(themeOf(off, plan.id)).toBeUndefined()
    const whole = withFold(themed, plan.id, true)!
    expect(themeOf(whole, plan.id)).toBe('warm')
    // a relationship from the central topic is no branch: the topic it goes to is no main topic
    const a1 = named(themed, 'A1')
    const related = [
      ...themed.map((shape) => (shape === a1 ? { ...shape, color: '#123456' } : shape)),
      relationship('rel', plan.id, a1.id),
    ]
    expect(themeOf(related, plan.id)).toBe('warm')
    expect(themeOf(withFold(related, plan.id, true)!, plan.id)).toBe('warm')
  })
})
