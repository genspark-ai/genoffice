import { describe, expect, it, vi } from 'vitest'
import { computeSectionedSlicesF2, measureBlocks } from '../src/renderer/pagination'
import { prepareLineSampling } from '../src/renderer/pagination-lines'
import type { BlockBox } from '../src/renderer/pagination-types'

const rectOf = (top: number, height: number, width = 100) =>
  ({
    top,
    height,
    bottom: top + height,
    left: 0,
    right: width,
    width,
    x: 0,
    y: top,
    toJSON: () => ({}),
  }) as DOMRect

/** a flow of top-level blocks; inner gives each block its markup */
function flowOf(specs: Array<{ top: number; height: number; inner: string; tag?: string }>) {
  const pm = document.createElement('div')
  for (const spec of specs) {
    const el = document.createElement(spec.tag ?? 'p')
    el.innerHTML = spec.inner
    el.getBoundingClientRect = () => rectOf(spec.top, spec.height)
    pm.appendChild(el)
  }
  return pm
}

describe('line sampling after a measurement window is released', () => {
  it('retains the atomic wrapper, image and applied clip gates', () => {
    const pm = flowOf([
      { top: 0, height: 300, inner: 'shape' },
      { top: 300, height: 300, inner: 'band' },
      { top: 600, height: 100, inner: 'image' },
      { top: 700, height: 100, inner: 'clipped' },
    ])
    pm.children[0].classList.add('doc-protected-textboxes')
    pm.children[1].classList.add('img-wrap-band')
    pm.children[2].classList.add('doc-protected-image')
    pm.children[3].setAttribute('data-oversize-clip', '100')
    const { blocks } = measureBlocks(pm, 0, 1)
    for (const block of blocks) delete block.el
    const geoms = [{ contentHeight: 150, forceBreak: false }]
    const requested = new Set(blocks)
    const sampling = prepareLineSampling(blocks, geoms, undefined, requested)
    expect(sampling.candidateIndexes()).toEqual([2, 3])
    blocks[2].lineLeadPx = 0
    expect(sampling.candidateIndexes()).toEqual([3])
  })

  it('honors first-page capacity and skips sampled and virtual blocks', () => {
    const blocks: BlockBox[] = [
      { sourceKind: 'body', top: 10, height: 60 },
      { sourceKind: 'body', top: 70, height: 60, lineBoxes: [{ offsetInBlock: 0, height: 60 }] },
      { top: 130, height: 201 },
      { sourceKind: 'body', top: 331, height: 60 },
    ]
    const geoms = [{ contentHeight: 200, firstContentHeight: 50, forceBreak: false }]
    const slices = [
      { start: 0, end: 150, section: 0 },
      { start: 150, end: 391, section: 0 },
    ]
    expect(prepareLineSampling(blocks, geoms, slices).candidateIndexes()).toEqual([0])
  })

  it('samples only the mounted target of a keepNext chain', () => {
    const table = () => {
      const el = document.createElement('table')
      el.insertRow().insertCell()
      return el
    }
    const blocks: BlockBox[] = [
      { sourceKind: 'body', top: 0, height: 20, keepNext: true },
      { sourceKind: 'table', top: 20, height: 40, el: table() },
      { sourceKind: 'table', top: 60, height: 40, hasCellBreak: true, el: table() },
    ]
    const geoms = [{ contentHeight: 200, forceBreak: false }]
    const sampling = prepareLineSampling(blocks, geoms)
    expect(sampling.candidateIndexes()).toEqual([1, 2])
    expect(sampling.fill(1, undefined, new Set([1]))).toBe(true)
    expect(blocks[1].tableRows).toHaveLength(1)
    expect(blocks[2].tableRows).toBeUndefined()
  })

  it('uses the same mixed-column boundaries in separately mounted batches', () => {
    const blocks: BlockBox[] = Array.from({ length: 6 }, (_, i) => ({
      sourceKind: 'table',
      top: i * 40,
      height: 40,
      section: i < 5 ? 0 : 1,
    }))
    const geoms = [
      { contentHeight: 200, forceBreak: false, cols: 2 },
      { contentHeight: 200, forceBreak: false },
    ]
    const slices = computeSectionedSlicesF2(blocks, geoms, 240)
    expect(slices[0].regions?.map((r) => r.columns.length)).toEqual([2, 1])
    const targets = slices[0].regions!.map((r) =>
      blocks.findIndex((b) => b.top === r.columns.at(-1)!.start),
    )
    const sampling = prepareLineSampling(blocks, geoms, slices)
    const revisit = vi.spyOn(slices, 'forEach')
    try {
      expect(sampling.candidateIndexes()).toEqual(targets)
      for (const index of targets) {
        const table = document.createElement('table')
        table.insertRow().insertCell()
        blocks[index].el = table
        expect(sampling.fill(1, undefined, new Set([index]))).toBe(true)
        expect(blocks[index].tableRows).toHaveLength(1)
        delete blocks[index].el
      }
      expect(sampling.candidateIndexes()).toEqual([])
      expect(revisit).not.toHaveBeenCalled()
    } finally {
      revisit.mockRestore()
    }
  })
})

describe('measureBlocks — whole-flow break scan (genoffice#526 bucketing)', () => {
  it('a page-type break in a body paragraph forces the next block to a new page', () => {
    const pm = flowOf([
      { top: 0, height: 20, inner: 'one' },
      { top: 20, height: 20, inner: 'two<br class="doc-page-br">' },
      { top: 40, height: 20, inner: 'after' },
    ])
    const { blocks } = measureBlocks(pm, 0, 1)
    // the trailing break pushes the next block (the slicer consumes breakAfter;
    // measureBlocks itself sets no breakBefore there)
    expect(blocks[1].breakAfter).toBe(true)
    expect(blocks[2].breakBefore).toBeUndefined()
  })

  it('a page-type break inside a table cell never breaks the body flow', () => {
    const pm = flowOf([
      { top: 0, height: 20, inner: 'one' },
      {
        top: 20,
        height: 40,
        inner: '<table><tr><td>cell<br class="doc-page-br">text</td></tr></table>',
        tag: 'div',
      },
      { top: 60, height: 20, inner: 'after' },
    ])
    const { blocks } = measureBlocks(pm, 0, 1)
    expect(blocks[1].breakAfter).toBeUndefined()
    expect(blocks[2].breakBefore).toBeUndefined()
    // the table still marks the block non-reflowable
    expect(blocks[1].fixedWidthPx).toBeDefined()
    expect(blocks[0].fixedWidthPx).toBeUndefined()
  })

  it('a break inside a textbox lays out the box, not the body flow', () => {
    const pm = flowOf([
      { top: 0, height: 20, inner: 'one' },
      { top: 20, height: 30, inner: '<div class="doc-textbox">box<br class="doc-page-br"></div>' },
      { top: 50, height: 20, inner: 'after' },
    ])
    const { blocks } = measureBlocks(pm, 0, 1)
    expect(blocks[1].breakAfter).toBeUndefined()
    expect(blocks[2].breakBefore).toBeUndefined()
  })

  it('in-block inline gap bands subtract from the block height', () => {
    const pm = flowOf([
      {
        top: 0,
        height: 60,
        inner: 'before<div class="page-gap-inline" style="height:18px"></div>after',
      },
      { top: 60, height: 20, inner: 'next' },
    ])
    // jsdom lays out nothing: give the band the rect the browser would
    for (const g of pm.querySelectorAll('.page-gap-inline'))
      (g as HTMLElement).getBoundingClientRect = () => rectOf(40, 18)
    const { blocks } = measureBlocks(pm, 0, 1)
    expect(blocks[0].height).toBe(42)
  })

  it('an image-bearing paragraph is not an empty paragraph', () => {
    const pm = flowOf([
      { top: 0, height: 20, inner: '<img src="x.png">' },
      { top: 20, height: 20, inner: '' },
    ])
    const { blocks } = measureBlocks(pm, 0, 1)
    expect(blocks[0].emptyPara).toBeUndefined()
    expect(blocks[1].emptyPara).toBe(true)
  })

  it('a break-only paragraph keeps its dedicated line height despite the ProseMirror separator img', () => {
    const pm = flowOf([
      { top: 0, height: 20, inner: 'one' },
      {
        top: 20,
        height: 30,
        inner:
          '<img class="ProseMirror-separator" alt=""><br class="doc-page-br"><br class="ProseMirror-trailingBreak">',
      },
      { top: 50, height: 20, inner: 'after' },
    ])
    const { blocks } = measureBlocks(pm, 0, 1)
    expect(blocks[1].breakAfter).toBe(true)
    expect(blocks[1].breakOnlyLineH).toBe(30)
  })

  it('a leading break found through nested markup leads its block to the next page', () => {
    const pm = flowOf([
      {
        top: 0,
        height: 50,
        inner: '<div><span><em><br class="doc-page-br">c</em></span></div>',
      },
      { top: 50, height: 20, inner: 'after' },
    ])
    const { blocks } = measureBlocks(pm, 0, 1)
    // no text before the break, text after: the break leads (Word keeps the
    // break line here and starts the text on the next page). The block has
    // text, so it is not a break-only paragraph (no dedicated line height).
    expect(blocks[0].breakBefore).toBe(true)
    expect(blocks[0].breakOnlyLineH).toBeUndefined()
  })

  it('bucketing agrees with the old per-block scan on a mixed flow', () => {
    const pm = flowOf([
      { top: 0, height: 20, inner: 'plain' },
      { top: 20, height: 20, inner: 'lead<br class="doc-page-br">' },
      {
        top: 40,
        height: 30,
        inner: '<table><tr><td>x</td></tr></table>',
        tag: 'div',
      },
      {
        top: 70,
        height: 40,
        inner: 'a<div class="page-gap-inline" style="height:10px"></div>b<br class="doc-page-br">',
      },
      { top: 110, height: 20, inner: '<img src="y.png">' },
    ])
    for (const g of pm.querySelectorAll('.page-gap-inline'))
      (g as HTMLElement).getBoundingClientRect = () => rectOf(80, 10)
    const { blocks } = measureBlocks(pm, 0, 1)
    expect(blocks).toHaveLength(5)
    expect(blocks[1].breakAfter).toBe(true)
    expect(blocks[2].fixedWidthPx).toBeDefined()
    expect(blocks[3].height).toBe(30)
    expect(blocks[3].breakAfter).toBe(true)
    expect(blocks[4].emptyPara).toBeUndefined()
  })
})
