/**
 * A paragraph that starts with a column break (genoffice#3319: each answer
 * option of a PDF-converted exam sheet opens its own column). Word export of
 * the sample: a paragraph holding only the break is one line in the next
 * column, and a paragraph the break moved keeps its space before there.
 */
import { describe, expect, it } from 'vitest'
import { fromPmNode } from '../src/renderer/editor/para-layout-spec'
import { foldColumnBreakSpaceBefore } from '../src/renderer/pagination-sections'
import type { BlockBox } from '../src/renderer/pagination'

const colBreak = { type: { name: 'hardBreak' }, attrs: { colBreak: true } }
const text = { type: { name: 'text' }, attrs: {} }
const classesOf = (children: unknown[], textContent: string) =>
  JSON.stringify(
    fromPmNode({
      attrs: { docxIndex: null },
      content: [],
      firstChild: children[0] ?? null,
      childCount: children.length,
      textContent,
    } as never),
  )

describe('the paragraph a column break leads', () => {
  it('opens the next column with its first line of text', () => {
    expect(classesOf([colBreak, text], 'D')).toContain('doc-lead-col-br')
  })

  it('is one line there when the break is all it holds', () => {
    expect(classesOf([colBreak], '')).toContain('doc-lead-col-br')
  })

  it('keeps the line of a second break', () => {
    expect(classesOf([colBreak, colBreak], '')).not.toContain('doc-lead-col-br')
  })

  it('is left alone when the break is not first', () => {
    expect(classesOf([text, colBreak], 'D')).not.toContain('doc-lead-col-br')
  })
})

describe('the space before a paragraph its column break moved', () => {
  const box = (top: number, height: number, extra: Partial<BlockBox>): BlockBox => ({
    top,
    height,
    el: document.createElement('p'),
    section: 0,
    ...extra,
  })

  it('stays with the paragraph when the section opener holds its own inside its box', () => {
    const blocks = [
      box(0, 30, { marginBeforePx: 8, leadFoldPx: 8, spaceAfterPx: 8 }),
      box(30, 20, { marginBeforePx: 8, colBreakBefore: true }),
    ]
    foldColumnBreakSpaceBefore(blocks)
    expect(blocks[0]).toMatchObject({ height: 22, spaceAfterPx: 0 })
    expect(blocks[1]).toMatchObject({ top: 22, height: 28, spaceBeforePx: 8, leadFoldPx: 8 })
  })

  it('is already there when the opener starts below an equal margin', () => {
    const blocks = [
      box(0, 30, { marginBeforePx: 8, spaceAfterPx: 8 }),
      box(30, 20, { marginBeforePx: 8, colBreakBefore: true }),
    ]
    foldColumnBreakSpaceBefore(blocks)
    expect(blocks[1]).toMatchObject({ top: 30, height: 20 })
    expect(blocks[1].leadFoldPx).toBeUndefined()
  })

  it('is only what goes beyond the margin of the opener', () => {
    const blocks = [
      box(0, 30, { marginBeforePx: 3, spaceAfterPx: 8 }),
      box(30, 20, { marginBeforePx: 8, colBreakBefore: true }),
    ]
    foldColumnBreakSpaceBefore(blocks)
    expect(blocks[1]).toMatchObject({ top: 25, height: 25, spaceBeforePx: 5 })
  })

  it('measures against the opener of its own section', () => {
    const blocks = [
      box(0, 30, { marginBeforePx: 8, spaceAfterPx: 8 }),
      box(30, 30, { marginBeforePx: 8, leadFoldPx: 8, spaceAfterPx: 8, section: 1 }),
      box(60, 20, { marginBeforePx: 8, colBreakBefore: true, section: 1 }),
    ]
    foldColumnBreakSpaceBefore(blocks)
    expect(blocks[2]).toMatchObject({ top: 52, height: 28 })
  })

  it('starts the columns above the space before of the opener, which it takes in', () => {
    const blocks = [
      box(0, 30, { spaceAfterPx: 8 }),
      box(30, 20, { marginBeforePx: 8, spaceAfterPx: 2, section: 1 }),
      box(50, 20, { marginBeforePx: 2, colBreakBefore: true, section: 1 }),
      box(70, 20, { marginBeforePx: 0, colBreakBefore: true, section: 1 }),
    ]
    foldColumnBreakSpaceBefore(blocks)
    expect(blocks[0]).toMatchObject({ height: 22, spaceAfterPx: 0 })
    expect(blocks[1]).toMatchObject({ top: 22, height: 26, leadFoldPx: 8, spaceAfterPx: 0 })
    expect(blocks[2]).toMatchObject({ top: 48, height: 22, leadFoldPx: 2 })
    expect(blocks[3]).toMatchObject({ top: 70, height: 20 })
    expect(blocks[3].leadFoldPx).toBeUndefined()
  })

  it('leaves the opener of a section no break divides', () => {
    const blocks = [
      box(0, 30, { spaceAfterPx: 8 }),
      box(30, 20, { marginBeforePx: 8, section: 1 }),
      box(50, 20, { marginBeforePx: 8, section: 1 }),
    ]
    foldColumnBreakSpaceBefore(blocks)
    expect(blocks[1]).toMatchObject({ top: 30, height: 20 })
  })

  it('leaves a paragraph that no break moved', () => {
    const blocks = [
      box(0, 30, { marginBeforePx: 8, leadFoldPx: 8, spaceAfterPx: 8 }),
      box(30, 20, { marginBeforePx: 8 }),
    ]
    foldColumnBreakSpaceBefore(blocks)
    expect(blocks[1]).toMatchObject({ top: 30, height: 20 })
  })
})
