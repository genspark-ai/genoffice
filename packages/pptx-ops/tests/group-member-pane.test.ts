import { describe, it, expect } from 'vitest'
import {
  appendRawElements,
  createBlankPptx,
  groupMemberRows,
  openPptx,
  savePptx,
  type GroupElement,
  type OpenedPptx,
} from '@genoffice/pptx-engine'
import { buildRenderSlide, type GroupRenderNode } from '@genoffice/pptx-render'
import { runTxn } from '../src/ops/index'

const XFRM =
  '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm>'
const member = (id: number) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>'
const grp = (id: number, inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr>${XFRM}</p:grpSpPr>${inner}</p:grpSp>`

/** [S21, S22, G23 [S24, S25]] */
async function deck(): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  appendRawElements(opened, 0, [
    grp(20, member(21) + member(22) + grp(23, member(24) + member(25))),
  ])
  return opened
}

const top = (opened: OpenedPptx) =>
  opened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
const rows = (opened: OpenedPptx) => groupMemberRows(top(opened).anchor.originalXml)
const names = (opened: OpenedPptx) => rows(opened).map((r) => r.name)
const run = (opened: OpenedPptx, op: Record<string, unknown>, el: string) =>
  runTxn(opened, { ops: [{ target: { slide: 0, el }, group: top(opened).id, ...op } as never] })

describe('one member of a group: lock, rename, hide, reorder', () => {
  it('locks one member and leaves the group and the others free', async () => {
    const opened = await deck()
    const id = top(opened).children[0]!.id
    expect(run(opened, { op: 'setElementLocked', locked: true }, id).applied).toBe(true)
    expect(rows(opened).map((r) => r.locked)).toEqual([true, false, false])
    expect(top(opened).anchor.originalXml).toMatch(
      /<p:cNvPr id="21" name="S21"\/><p:cNvSpPr><a:spLocks [^>]*noMove="1"/,
    )
    const node = buildRenderSlide(opened.deck.slides[0]!, opened.deck.size, {
      fitWidthPx: 960,
    }).nodes.find((n) => n.type === 'group') as GroupRenderNode
    expect(node.locked).toBeFalsy()
    expect(node.children.map((c) => !!c.locked)).toEqual([true, false, false])
    // a second lock says so rather than writing the same thing again
    expect(run(opened, { op: 'setElementLocked', locked: true }, 'e_21').applied).toBe(false)
    expect(run(opened, { op: 'setElementLocked', locked: false }, 'e_21').applied).toBe(true)
    expect(top(opened).anchor.originalXml).not.toContain('noMove')
  })

  it('renames a member of the group inside the group', async () => {
    const opened = await deck()
    expect(run(opened, { op: 'setElementName', name: 'Deep <one>' }, '25').applied).toBe(true)
    expect(rows(opened)[2]!.children!.map((r) => r.name)).toEqual(['S24', 'Deep <one>'])
    expect(names(opened)).toEqual(['S21', 'S22', 'G23'])
  })

  it('a hidden member leaves the slide, stays in the file and the pane, and comes back', async () => {
    const opened = await deck()
    const id = top(opened).children[1]!.id
    expect(run(opened, { op: 'setElementHidden', hidden: true }, id).applied).toBe(true)
    expect(top(opened).children).toHaveLength(2)
    expect(rows(opened).map((r) => [r.name, r.hidden])).toEqual([
      ['S21', false],
      ['S22', true],
      ['G23', false],
    ])
    const again = await openPptx(await savePptx(opened))
    expect(rows(again).map((r) => r.hidden)).toEqual([false, true, false])
    // no element stands for it any more: its cNvPr id names it
    expect(run(again, { op: 'setElementHidden', hidden: false }, 'e_22').applied).toBe(true)
    expect(top(again).children).toHaveLength(3)
    expect(rows(again).map((r) => r.hidden)).toEqual([false, false, false])
  })

  it('moves a member among the members of its own group only', async () => {
    const opened = await deck()
    expect(run(opened, { op: 'reorderElement', dir: 'front' }, 'e_21').applied).toBe(true)
    expect(names(opened)).toEqual(['S22', 'G23', 'S21'])
    expect(run(opened, { op: 'reorderElement', to: 1 }, 'e_21').applied).toBe(true)
    expect(names(opened)).toEqual(['S22', 'S21', 'G23'])
    expect(run(opened, { op: 'reorderElement', dir: 'backward' }, 'e_25').applied).toBe(true)
    expect(rows(opened)[2]!.children!.map((r) => r.name)).toEqual(['S25', 'S24'])
    expect(top(opened).children.map((c) => c.type)).toEqual(['shape', 'shape', 'group'])
    // already at the back; a place past the last member; a member that is not there
    expect(run(opened, { op: 'reorderElement', dir: 'back' }, 'e_22').applied).toBe(false)
    expect(run(opened, { op: 'reorderElement', to: 3 }, 'e_22').applied).toBe(false)
    expect(run(opened, { op: 'reorderElement', dir: 'front' }, 'e_99').applied).toBe(false)
  })

  it('a failed member op leaves the deck as it was', async () => {
    const opened = await deck()
    const before = top(opened).anchor.originalXml
    expect(run(opened, { op: 'setElementName', name: 'S21' }, 'e_21').applied).toBe(false)
    expect(top(opened).anchor.originalXml).toBe(before)
  })
})
