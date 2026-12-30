import { describe, expect, it } from 'vitest'
import { layerNodes } from '../src/renderer/ai/diagram-layout'

type Edge = { from: string; to: string }
const graph = (edges: Edge[], ids?: string[]) => ({
  nodes: (ids ?? [...new Set(edges.flatMap((edge) => [edge.from, edge.to]))]).map((id) => ({ id })),
  edges,
})
const edge = (pair: string): Edge => ({ from: pair[0], to: pair[1] })

// lines between one layer and the next that cross, by where their ends stand
function crossings(layers: string[][], edges: Edge[]): number {
  const at = new Map(
    layers.flatMap((layer, depth) => layer.map((id, index) => [id, { depth, index }])),
  )
  const runs = edges.map((e) => [at.get(e.from)!, at.get(e.to)!])
  let count = 0
  for (let a = 0; a < runs.length; a++)
    for (let b = a + 1; b < runs.length; b++) {
      const [p, q] = [runs[a], runs[b]]
      if (p[0].depth !== q[0].depth || p[1].depth !== q[1].depth) continue
      if ((p[0].index - q[0].index) * (p[1].index - q[1].index) < 0) count++
    }
  return count
}

// a graph in layers, every line from one layer to the next, the same for the same seed
function layered(seed: number, depth: number, width: number) {
  let state = seed
  const random = () => (state = (state * 1103515245 + 12345) % 2147483648) / 2147483648
  const layers = Array.from({ length: depth }, (_, d) =>
    Array.from({ length: 2 + Math.floor(random() * (width - 1)) }, (_, i) => `n${d}_${i}`),
  )
  const edges: Edge[] = []
  for (let d = 1; d < depth; d++)
    for (const to of layers[d]) {
      const from = [...layers[d - 1]]
        .sort(() => random() - 0.5)
        .slice(0, 1 + Math.floor(random() * 2))
      for (const id of from) edges.push({ from: id, to })
    }
  return graph(edges, layers.flat())
}

describe('the order of the nodes in a layer', () => {
  it('is changed in an earlier layer for what a later one joins', () => {
    // p joins the first and the last root: with the roots as given its lines pass round q's
    const spec = graph(['ap', 'cp', 'bq'].map(edge), ['a', 'b', 'c', 'p', 'q'])
    const layers = layerNodes(spec)
    expect(crossings(layers, spec.edges)).toBe(0)
    expect(layers.map((layer) => [...layer].sort())).toEqual([
      ['a', 'b', 'c'],
      ['p', 'q'],
    ])
  })

  it('is as given where no lines cross', () => {
    const spec = graph(['ab', 'ac', 'bd', 'cd'].map(edge))
    expect(layerNodes(spec)).toEqual([['a'], ['b', 'c'], ['d']])
    const lone = graph([], ['x', 'y', 'z'])
    expect(layerNodes(lone)).toEqual([['x', 'y', 'z']])
  })

  it('gives a line past a layer its place among the nodes there', () => {
    // a's line to z passes the layer of m on a's side: z stands on that side, y under m
    const spec = graph(['bm', 'my', 'mz', 'az'].map(edge), ['a', 'b', 'm', 'y', 'z'])
    expect(layerNodes(spec)).toEqual([['a', 'b'], ['m'], ['z', 'y']])
  })

  it('leaves far fewer crossings than the order the nodes are given in, and never more', () => {
    let before = 0
    let after = 0
    for (let seed = 1; seed <= 40; seed++) {
      const spec = layered(seed, 5, 5)
      const given = [...new Set(spec.nodes.map((node) => node.id.split('_')[0]))].map((d) =>
        spec.nodes.map((node) => node.id).filter((id) => id.startsWith(`${d}_`)),
      )
      const was = crossings(given, spec.edges)
      const now = crossings(layerNodes(spec), spec.edges)
      expect(now).toBeLessThanOrEqual(was)
      before += was
      after += now
    }
    expect(after).toBeLessThan(before / 2)
  })

  it('keeps every node, once, in its layer', () => {
    const spec = layered(7, 6, 6)
    const layers = layerNodes(spec)
    expect(layers.flat().sort()).toEqual(spec.nodes.map((node) => node.id).sort())
    layers.forEach((layer, depth) =>
      expect(layer.every((id) => id.startsWith(`n${depth}_`))).toBe(true),
    )
  })

  it('orders a large graph in little time', () => {
    const spec = layered(3, 40, 24)
    const started = performance.now()
    layerNodes(spec)
    expect(performance.now() - started).toBeLessThan(1500)
  })
})
