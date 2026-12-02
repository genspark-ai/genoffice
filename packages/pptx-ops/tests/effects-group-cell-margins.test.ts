import { describe, it, expect } from 'vitest'
import {
  addElement,
  addTable,
  createBlankPptx,
  groupElements,
  openPptx,
} from '@genoffice/pptx-engine'
import type { GroupElement, TableElement, TextElement } from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const GLOW = { glow: { color: '#FFC000', radius: 63500 } }

describe('setEffects on a group child', () => {
  it('one transaction reaches a top-level shape and a child named with its group', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide0 = opened.deck.slides[0]!
    const add = (x: number) =>
      addElement(slide0, { kind: 'rect', offset: { x, y: 0, cx: 1000000, cy: 1000000 } }).id
    add(0)
    const { groupId, slide } = groupElements(opened, 0, [add(2000000), add(4000000)])!
    const grp = slide.elements.find((e) => e.id === groupId) as GroupElement
    const lone = slide.elements.find((e) => e.type !== 'group')!.id

    const r = runTxn(opened, {
      ops: [
        { op: 'setEffects', target: { slide: 0, el: lone }, effects: GLOW },
        {
          op: 'setEffects',
          target: { slide: 0, el: grp.children[0]!.id },
          group: groupId,
          effects: GLOW,
        },
      ],
    })
    expect(r.applied).toBe(true)
    const after = opened.deck.slides[0]!.elements
    const group = after.find((e) => e.type === 'group') as GroupElement
    expect(group.children.map((c) => !!(c as TextElement).glow)).toEqual([true, false])
    expect((after.find((e) => e.type !== 'group') as TextElement).glow).toBeTruthy()

    const bad = runTxn(opened, {
      ops: [
        { op: 'setEffects', target: { slide: 0, el: 'e_nope' }, group: group.id, effects: GLOW },
      ],
    })
    expect(bad.applied).toBe(false)
  })
})

describe('setTableCellMargins', () => {
  it('sets and clears the margins of the cells listed, and rejects a bad request', async () => {
    const opened = await openPptx(await createBlankPptx())
    const t = addTable(opened, 0, {
      rows: 2,
      cols: 2,
      offset: { x: 0, y: 0, cx: 2000000, cy: 800000 },
    })!
    const target = { slide: 0, el: t.elementId }
    const cells = [
      { row: 0, col: 0 },
      { row: 0, col: 1 },
    ]
    const table = () =>
      opened.deck.slides[0]!.elements.find((e) => e.type === 'table') as TableElement
    const set = (margins: unknown, c: unknown = cells) =>
      runTxn(opened, { ops: [{ op: 'setTableCellMargins', target, cells: c, margins }] })

    expect(set({ l: 0, r: 0, t: 0, b: 0 }).applied).toBe(true)
    expect(table().rows[0]!.map((c) => c.text?.insets.l)).toEqual([0, 0])
    expect(table().rows[1]!.map((c) => c.text?.insets.l)).toEqual([91440, 91440])
    expect(set(null).applied).toBe(true)
    expect(table().rows[0]!.map((c) => c.text?.insets.l)).toEqual([91440, 91440])

    // a side left out keeps what each cell has
    expect(set({ l: 137160 }).applied).toBe(true)
    expect(table().rows[0]![0]!.text?.insets).toEqual({ l: 137160, r: 91440, t: 45720, b: 45720 })
    expect(set({}).applied).toBe(false)
    expect(set({ l: -1, r: 0, t: 0, b: 0 }).applied).toBe(false)
    expect(set(null, []).applied).toBe(false)
    expect(set(null, [{ row: 9, col: 0 }]).applied).toBe(false)
  })
})

describe('setEffects with the forms PowerPoint writes', () => {
  it('takes a theme glow, a bottom bevel and a field of view, and refuses names that are not names', async () => {
    const opened = await openPptx(await createBlankPptx())
    const id = addElement(opened.deck.slides[0]!, {
      kind: 'rect',
      offset: { x: 0, y: 0, cx: 1000000, cy: 1000000 },
    }).id
    const set = (effects: unknown) =>
      runTxn(opened, { ops: [{ op: 'setEffects', target: { slide: 0, el: id }, effects }] })
    expect(
      set({
        glow: { color: '#4472C466', radius: 63500, scheme: 'accent1' },
        camera: { prst: 'perspectiveFront', fov: 2700000 },
        bevel: { prst: 'softRound' },
        bevelBottom: { prst: 'softRound' },
      }).applied,
    ).toBe(true)
    const xml = opened.deck.slides[0]!.elements[0]!.anchor.originalXml
    expect(xml).toContain('<a:schemeClr val="accent1"><a:satMod val="175000"/>')
    expect(xml).toContain('<a:camera prst="perspectiveFront" fov="2700000"/>')
    expect(xml).toContain('<a:bevelB prst="softRound"/>')
    expect(set({ bevelBottom: { prst: 'soft round' } }).applied).toBe(false)
    expect(set({ glow: { color: '#000000', radius: 1, scheme: 'accent 1' } }).applied).toBe(false)
    expect(set({ bevelBottom: null }).applied).toBe(true)
  })
})
