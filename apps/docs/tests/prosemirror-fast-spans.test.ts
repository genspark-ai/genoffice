import { describe, expect, it } from 'vitest'
import { readFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { FAST_TAKE_SPANS, ORIGINAL_TAKE_SPANS } from '../vite-prosemirror-spans'

type Span = { from: number; to: number; id: number }
type Node = { isLeaf: boolean; nodeSize: number }
type Take = (spans: Array<Span | null>, node: Node, offset: number) => Span[] | null

const compile = (src: string): Take => new Function(`${src}\nreturn takeSpansForNode`)() as Take

const original = compile(ORIGINAL_TAKE_SPANS)
const fast = compile(FAST_TAKE_SPANS)

/** deterministic PRNG, so a failure reproduces */
function rng(seed: number) {
  let s = seed >>> 0
  return () => {
    s = (s * 1664525 + 1013904223) >>> 0
    return s / 2 ** 32
  }
}

/** a walk over siblings, as buildTree and addInner make it */
function walk(
  take: Take,
  spans: Array<Span | null>,
  sizes: number[],
  leaves: Set<number>,
  base: number,
) {
  const out: Array<number[] | null> = []
  let offset = base
  sizes.forEach((size, i) => {
    const found = take(spans, { isLeaf: leaves.has(i), nodeSize: size }, offset)
    out.push(found ? found.map((s) => s.id) : null)
    offset += size
  })
  return { out, left: spans.map((s) => (s ? s.id : null)) }
}

describe('prosemirror-view takeSpansForNode replacement', () => {
  it('is the function prosemirror-view ships', () => {
    const require = createRequire(import.meta.url)
    const path = require.resolve('prosemirror-view').replace(/index\.cjs$/, 'index.js')
    expect(readFileSync(path, 'utf8')).toContain(ORIGINAL_TAKE_SPANS)
  })

  it('takes the same spans, in the same order, as the original on random sibling walks', () => {
    for (let seed = 1; seed <= 400; seed++) {
      const r = rng(seed)
      const children = 1 + Math.floor(r() * 120)
      const sizes = Array.from({ length: children }, () => 1 + Math.floor(r() * 30))
      const leaves = new Set(sizes.flatMap((_, i) => (r() < 0.1 ? [i] : [])))
      const base = Math.floor(r() * 5)
      const total = sizes.reduce((a, b) => a + b, 0)
      // small and large arrays: the replacement only changes path from 64 spans up
      const count = r() < 0.3 ? Math.floor(r() * 64) : 64 + Math.floor(r() * 600)
      const spans: Array<Span | null> = Array.from({ length: count }, (_, id) => {
        const from = base + Math.floor(r() * (total + 4)) - 2
        const to = from + Math.floor(r() * (r() < 0.8 ? 6 : 60))
        return r() < 0.03 ? null : { from, to, id }
      })
      const a = walk(original, spans.slice(), sizes, leaves, base)
      const b = walk(fast, spans.slice(), sizes, leaves, base)
      expect(b, `seed ${seed}`).toEqual(a)
    }
  })

  it('starts a new pass when the same array is walked again', () => {
    const make = () =>
      Array.from({ length: 200 }, (_, id): Span => ({ from: id + 1, to: id + 3 + (id % 7), id }))
    const a = make()
    const b = make()
    const big = [60, 60, 60, 60]
    const small = Array.from({ length: 80 }, () => 3)
    expect(walk(fast, b, big, new Set(), 0)).toEqual(walk(original, a, big, new Set(), 0))
    expect(walk(fast, b, small, new Set(), 0)).toEqual(walk(original, a, small, new Set(), 0))
  })
})
