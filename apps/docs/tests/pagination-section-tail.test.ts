import { expect, it } from 'vitest'
import { appendTailCuts, buildPageCuts } from '../src/renderer/pagination-cuts'
import { retainPages } from '../src/renderer/pagination-model-tail'
import type { MeasuredModelFlow } from '../src/renderer/pagination-model'
import {
  computeSectionedSlicesF2,
  insertParityBlanks,
  type SliceResume,
} from '../src/renderer/pagination-slices'
import type { BlockBox, SectionGeom, SliceOutputs } from '../src/renderer/pagination-types'

function flow(changedHeight: number, edited = 0): MeasuredModelFlow {
  let top = 0
  const blocks: BlockBox[] = Array.from({ length: 1000 }, (_, i) => {
    const height = i === edited ? changedHeight : 35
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

it.each([0, 300, 998])(
  'retains completed sections around a local height change at block %i',
  (index) => {
    const geoms: SectionGeom[] = [
      { contentHeight: 100, forceBreak: true },
      { contentHeight: 110, firstContentHeight: 85, forceBreak: true, cols: 2 },
      { contentHeight: 100, forceBreak: true, pageNumberStart: 5 },
    ]
    const hfs = [{ headerPx: 3, footerPx: 4, evenHeaderPx: 5 }]
    const opts = { evenOddHf: true, titlePgOf: (section: number) => section === 1 }
    const solve = (
      input: ReturnType<typeof flow>,
      range?: { start?: SliceResume; stopBefore?: number },
    ) => {
      const out: SliceOutputs = { restartPoints: [] }
      out.preParity = computeSectionedSlicesF2(
        input.blocks,
        geoms,
        input.totalHeight,
        out,
        range?.start,
        range?.stopBefore,
      )
      return { ...input, out, rowFills: new Map() }
    }
    const initial = solve(flow(35))
    const old = {
      ...initial,
      cuts: buildPageCuts(initial.blocks, initial.out.preParity!, geoms, hfs, opts),
    }
    const edited = flow(135, index)
    const reuse = retainPages(edited, old, geoms, edited.blocks[index].sourcePos!)!
    const changed = solve(reuse.flow, reuse.range)
    expect(reuse.matches(changed.out.stoppedAtSection)).toBe(true)
    const actual = reuse.join(changed)
    const tail = actual.retainedTail
    const before = actual.retainedPrefix?.pages ?? 0
    const context = Math.max(0, before - 1)
    const changedCuts = buildPageCuts(
      actual.blocks,
      actual.slices.slice(context, tail?.page),
      geoms,
      hfs,
      opts,
      old.cuts[context - 1],
    )
    const prefix = before ? old.cuts.slice(0, before).concat(changedCuts.slice(1)) : changedCuts
    const cuts = tail
      ? appendTailCuts(prefix, old.cuts.slice(tail.oldPage), tail.shift, geoms, hfs, opts)
      : prefix
    const cold = solve(edited)
    expect(changed.blocks.length).toBeLessThanOrEqual(index === 0 ? 3 : index === 300 ? 499 : 500)
    expect(actual.out.reusedPages).toBeGreaterThan(0)
    expect(actual.slices).toEqual(insertParityBlanks(cold.out.preParity!, geoms))
    expect(cuts).toEqual(buildPageCuts(cold.blocks, cold.out.preParity!, geoms, hfs, opts))

    const alternate = geoms.map((geom, i) => (i === 1 ? { ...geom, evenContentHeight: 90 } : geom))
    const parityTail = retainPages(flow(135), old, alternate, 1)!
    const start = old.out.restartPoints![0]
    expect(parityTail.matches({ ...start, number: start.number + 1 })).toBe(false)
  },
)

it('keeps the leading blank section when its first body block has no preceding context', () => {
  const geoms: SectionGeom[] = [
    { contentHeight: 100, forceBreak: false },
    { contentHeight: 100, forceBreak: true, startType: 'nextPage' },
    { contentHeight: 100, forceBreak: true, startType: 'nextPage' },
  ]
  function withBlankSection(height: number) {
    const input = flow(height, 1)
    for (const block of input.blocks) if (block.section === 0) block.section = 1
    return input
  }
  const initial = withBlankSection(35)
  const out: SliceOutputs = { restartPoints: [] }
  out.preParity = computeSectionedSlicesF2(initial.blocks, geoms, initial.totalHeight, out)
  expect(
    out.restartPoints?.filter((start) => start.firstOfSection).map((start) => start.block),
  ).toEqual([0, 500])
  const old = {
    ...initial,
    out,
    rowFills: new Map(),
    cuts: buildPageCuts(initial.blocks, out.preParity, geoms, []),
  }
  const edited = withBlankSection(135)
  const reuse = retainPages(edited, old, geoms, edited.blocks[1].sourcePos!)!
  expect(reuse.range.start).toBeUndefined()
  const changed: SliceOutputs = { restartPoints: [] }
  changed.preParity = computeSectionedSlicesF2(
    reuse.flow.blocks,
    geoms,
    reuse.flow.totalHeight,
    changed,
    reuse.range.start,
    reuse.range.stopBefore,
  )
  const cold = computeSectionedSlicesF2(edited.blocks, geoms, edited.totalHeight)
  expect(reuse.join({ ...reuse.flow, out: changed, rowFills: new Map() }).slices).toEqual(
    insertParityBlanks(cold, geoms),
  )
})

it('resumes from a whole-block page turn inside the same section', () => {
  const geoms: SectionGeom[] = [
    { contentHeight: 100, evenContentHeight: 110, firstContentHeight: 70, forceBreak: false },
  ]
  const hfs = [{ headerPx: 3, footerPx: 4, evenHeaderPx: 5 }]
  const options = { evenOddHf: true, titlePgOf: () => true }
  const input = (height: number) => {
    const current = flow(height, 900)
    for (const [i, block] of current.blocks.entries()) {
      block.section = 0
      // A table can change the page demand of the heading kept with it.
      if (i === 898 || i === 899) block.keepNext = true
    }
    return current
  }
  const solve = (
    measured: MeasuredModelFlow,
    range?: { start?: SliceResume; stopBefore?: number },
  ) => {
    const out: SliceOutputs = { restartPoints: [] }
    out.preParity = computeSectionedSlicesF2(
      measured.blocks,
      geoms,
      measured.totalHeight,
      out,
      range?.start,
      range?.stopBefore,
    )
    return { ...measured, out, rowFills: new Map() }
  }
  const initial = solve(input(35))
  const cutsOf = (layout: Pick<typeof initial, 'blocks' | 'out'>) =>
    buildPageCuts(layout.blocks, layout.out.preParity!, geoms, hfs, options)
  const old = { ...initial, cuts: cutsOf(initial) }
  const edited = input(135)
  const reuse = retainPages(edited, old, geoms, edited.blocks[900].sourcePos!)!
  expect(reuse).toBeDefined()
  expect(reuse.flow.blocks.length).toBeLessThan(110)
  const actual = reuse.join(solve(reuse.flow, reuse.range))
  const cold = solve(edited)
  expect(actual.retainedPrefix?.block).toBeLessThan(898)
  expect(actual.slices).toEqual(cold.out.preParity)
  expect(cutsOf(actual)).toEqual(cutsOf(cold))
})
