import { expect, it } from 'vitest'
import { appendTailCuts, buildPageCuts } from '../src/renderer/pagination-cuts'
import { sectionTail } from '../src/renderer/pagination-model-tail'
import type { MeasuredModelFlow } from '../src/renderer/pagination-model'
import { computeSectionedSlicesF2, insertParityBlanks } from '../src/renderer/pagination-slices'
import type { BlockBox, SectionGeom, SliceOutputs } from '../src/renderer/pagination-types'

function flow(firstHeight: number): MeasuredModelFlow {
  let top = 0
  const blocks: BlockBox[] = Array.from({ length: 1000 }, (_, i) => {
    const height = i === 0 ? firstHeight : 35
    const block: BlockBox = {
      sourcePos: 1 + i * 3,
      sourceKind: 'body',
      section: i < 2 ? 0 : i < 500 ? 1 : 2,
      top,
      height,
      domHeight: height,
    }
    top += height
    return block
  })
  return { blocks, totalHeight: top, floats: [], sectBreaks: new Set<number>() }
}

it('retains a completed section tail with identical cuts and story numbering after a local height change', () => {
  const geoms: SectionGeom[] = [
    { contentHeight: 100, forceBreak: true },
    { contentHeight: 110, firstContentHeight: 85, forceBreak: true, cols: 2 },
    { contentHeight: 100, forceBreak: true, pageNumberStart: 5 },
  ]
  const hfs = [{ headerPx: 3, footerPx: 4, evenHeaderPx: 5 }]
  const opts = { evenOddHf: true, titlePgOf: (section: number) => section === 1 }
  const solve = (input: ReturnType<typeof flow>, stop?: number) => {
    const out: SliceOutputs = { sectionStarts: [] }
    out.preParity = computeSectionedSlicesF2(
      input.blocks,
      geoms,
      input.totalHeight,
      out,
      undefined,
      stop,
    )
    return { ...input, out, rowFills: new Map() }
  }
  const initial = solve(flow(35))
  const old = {
    ...initial,
    cuts: buildPageCuts(initial.blocks, initial.out.preParity!, geoms, hfs, opts),
  }
  const edited = flow(135)
  const tail = sectionTail(edited, old, geoms, 1)!
  const prefix = solve(tail.prefix, tail.stopBefore)
  expect(tail.matches(prefix.out.stoppedAtSection)).toBe(true)
  const actual = tail.join(prefix)
  const reused = actual.retainedTail!
  const cuts = appendTailCuts(
    buildPageCuts(actual.blocks, actual.slices.slice(0, reused.page), geoms, hfs, opts),
    old.cuts.slice(reused.oldPage),
    reused.shift,
    geoms,
    hfs,
    opts,
  )
  const cold = solve(edited)
  expect(prefix.blocks).toHaveLength(3)
  expect(actual.out.reusedPages).toBeGreaterThan(250)
  expect(actual.slices).toEqual(insertParityBlanks(cold.out.preParity!, geoms))
  expect(cuts).toEqual(buildPageCuts(cold.blocks, cold.out.preParity!, geoms, hfs, opts))

  const alternate = geoms.map((geom, i) => (i === 1 ? { ...geom, evenContentHeight: 90 } : geom))
  const parityTail = sectionTail(edited, old, alternate, 1)!
  const start = old.out.sectionStarts![0]
  expect(parityTail.matches({ ...start, number: start.number + 1 })).toBe(false)
})
