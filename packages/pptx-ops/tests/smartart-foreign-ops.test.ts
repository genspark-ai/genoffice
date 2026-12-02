import { describe, expect, it } from 'vitest'
import { openPptx, type OpenedPptx, type PassthroughElement } from '@genoffice/pptx-engine'
import {
  DATA,
  DRAWING,
  foreignDiagramDeck,
  LAYOUT,
} from '../../pptx-engine/tests/dgm-foreign-fixture'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const frame = (opened: OpenedPptx) =>
  opened.deck.slides[0]!.elements.find((e) => e.type === 'passthrough' && e.kind === 'smartart') as
    PassthroughElement | undefined

const run = (opened: OpenedPptx, op: Record<string, unknown>) =>
  runTxn(opened, { ops: [{ target: { slide: 0, el: frame(opened)!.id }, ...op } as never] })

const known = async () =>
  openPptx(
    await foreignDiagramDeck('basicProcess', ['One', 'Two', 'Three'], { officeName: 'process1' }),
  )
const other = async () =>
  openPptx(
    await foreignDiagramDeck('verticalBulletList', ['One', 'Two', 'Three'], {
      officeName: 'radial9',
    }),
  )

describe("the SmartArt ops on another application's diagram", () => {
  it('a layout this app has takes every op, under the layout part the file came with', async () => {
    const opened = await known()
    const layoutPart = opened.archive.readText(LAYOUT)
    const id = frame(opened)!.diagram!.ids![1]!
    for (const op of [
      { op: 'editSmartArtNode', action: 'addAfter', node: [2], text: 'Four' },
      { op: 'editSmartArtNode', action: 'setText', id, text: 'Second' },
      { op: 'editSmartArtNode', action: 'moveBefore', id },
      { op: 'setFill', fill: '#C00000', node: [0] },
      { op: 'setSmartArtColors', accent: 2 },
      { op: 'setSmartArtItems', items: ['A', { text: 'B', children: [{ text: 'b' }] }] },
      { op: 'resetSmartArt' },
    ]) {
      const r = run(opened, op)
      expect(r.failures ?? [], op.op).toEqual([])
      expect(r.applied, op.op).toBe(true)
    }
    expect(frame(opened)!.diagram!.items).toEqual([
      { text: 'A' },
      { text: 'B', children: [{ text: 'b' }] },
    ])
    expect(opened.archive.readText(LAYOUT)).toBe(layoutPart)
    const changed = run(opened, { op: 'setSmartArtLayout', layout: 'cycle' })
    expect(changed.applied).toBe(true)
    expect(opened.archive.readText(LAYOUT)).toContain('urn:genoffice/officeart/layout/basicCycle')
  })

  it('any other layout takes text and a conversion, and says so for the rest', async () => {
    const opened = await other()
    const before = {
      data: opened.archive.readText(DATA),
      drawing: opened.archive.readText(DRAWING),
    }
    for (const op of [
      { op: 'editSmartArtNode', action: 'addAfter', node: [0] },
      { op: 'editSmartArtNode', action: 'delete', node: [0] },
      { op: 'setSmartArtLayout', layout: 'cycle' },
      { op: 'setSmartArtColors', accent: 2 },
      { op: 'resetSmartArt' },
    ]) {
      const r = run(opened, op)
      expect(r.applied, op.op).toBe(false)
      expect(JSON.stringify(r.failures), op.op).toContain('cannot lay out')
    }
    expect(run(opened, { op: 'setSmartArtItems', items: ['One', 'Two'] }).applied).toBe(false)
    expect(opened.archive.readText(DATA)).toBe(before.data)
    expect(opened.archive.readText(DRAWING)).toBe(before.drawing)

    const typed = run(opened, {
      op: 'editSmartArtNode',
      action: 'setText',
      node: [2],
      text: 'Third',
    })
    expect(typed.failures ?? []).toEqual([])
    expect(typed.records![0]!.after).toEqual({ elementId: frame(opened)!.id, node: [2] })
    expect(opened.archive.readText(DRAWING)).toContain('<a:t>Third</a:t>')
    expect(run(opened, { op: 'setSmartArtItems', items: ['Uno', 'Two', 'Third'] }).applied).toBe(
      true,
    )
    expect(frame(opened)!.diagram!.items.map((i) => i.text)).toEqual(['Uno', 'Two', 'Third'])

    const converted = run(opened, { op: 'convertSmartArt', to: 'shapes' })
    expect(converted.failures ?? []).toEqual([])
    expect(frame(opened)).toBeUndefined()
    expect(opened.deck.slides[0]!.elements.some((e) => e.type === 'group')).toBe(true)
  })

  it('a batch that fails after a text edit leaves the diagram as it was', async () => {
    const opened = await other()
    const before = {
      data: opened.archive.readText(DATA),
      drawing: opened.archive.readText(DRAWING),
    }
    const el = frame(opened)!.id
    const r = runTxn(opened, {
      ops: [
        {
          op: 'editSmartArtNode',
          target: { slide: 0, el },
          action: 'setText',
          node: [0],
          text: 'X',
        },
        { op: 'editSmartArtNode', target: { slide: 0, el }, action: 'delete', node: [0] },
      ] as never,
    })
    expect(r.applied).toBe(false)
    expect(opened.archive.readText(DATA)).toBe(before.data)
    expect(opened.archive.readText(DRAWING)).toBe(before.drawing)
    expect(frame(opened)!.diagram!.items.map((i) => i.text)).toEqual(['One', 'Two', 'Three'])
  })
})
