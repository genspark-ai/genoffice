import { describe, it, expect } from 'vitest'
import {
  appendRawElements,
  createBlankPptx,
  findGroupChild,
  groupChildSlices,
  groupMemberSlideTransform,
  openPptx,
  savePptx,
  type GroupElement,
  type OpenedPptx,
  type SlideElement,
} from '@genoffice/pptx-engine'
import { buildRenderSlide, type GroupRenderNode } from '@genoffice/pptx-render'
import { runTxn } from '../src/ops/index'

const sp = (id: number, x: number, y: number, locks = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr>${locks}</p:cNvSpPr><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="1000000" cy="1000000"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>t</a:t></a:r></a:p></p:txBody></p:sp>'
const grp = (id: number, xfrm: string, inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr>${xfrm}</p:grpSpPr>${inner}</p:grpSp>`

// outer: shown at half the size of its child space, turned 90°; inner: child space shifted
const OUTER =
  '<a:xfrm rot="5400000"><a:off x="2000000" y="1000000"/><a:ext cx="2000000" cy="1000000"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="2000000"/></a:xfrm>'
const INNER =
  '<a:xfrm><a:off x="2000000" y="0"/><a:ext cx="2000000" cy="2000000"/>' +
  '<a:chOff x="5000000" y="5000000"/><a:chExt cx="2000000" cy="2000000"/></a:xfrm>'

/** G20 [S21, G23 [S24, S25 (locked)]] */
async function deck(): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  appendRawElements(opened, 0, [
    grp(
      20,
      OUTER,
      sp(21, 0, 0) +
        grp(
          23,
          INNER,
          sp(24, 5000000, 5000000) + sp(25, 6000000, 6000000, '<a:spLocks noMove="1"/>'),
        ),
    ),
  ])
  return opened
}

const top = (opened: OpenedPptx) =>
  opened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
const inner = (opened: OpenedPptx) => top(opened).children[1] as GroupElement
const deep = (opened: OpenedPptx, i: number): SlideElement => inner(opened).children[i]!
const xml = (opened: OpenedPptx) => top(opened).anchor.originalXml
const slice = (opened: OpenedPptx, id: string): string => {
  const find = (grpXml: string): string | undefined => {
    for (const s of groupChildSlices(grpXml)) {
      if (s.nvId === id) return s.xml
      const below = s.xml.startsWith('<p:grpSp') ? find(s.xml) : undefined
      if (below) return below
    }
    return undefined
  }
  return find(xml(opened))!
}
const run = (opened: OpenedPptx, op: Record<string, unknown>, el: string) =>
  runTxn(opened, { ops: [{ target: { slide: 0, el }, group: top(opened).id, ...op } as never] })

describe('a member of a group inside a group', () => {
  it('takes fill, outline and text; the other members keep their bytes', async () => {
    const opened = await deck()
    const kept = [slice(opened, '21'), slice(opened, '25')]
    const id = deep(opened, 0).id
    expect(run(opened, { op: 'setFill', fill: '#FF0000' }, id).applied).toBe(true)
    expect(
      run(opened, { op: 'setStroke', stroke: { color: '#00FF00', widthEmu: 12700 } }, id).applied,
    ).toBe(true)
    const paragraphs = [{ runs: [{ text: 'deep' }] }]
    expect(run(opened, { op: 'setText', paragraphs }, 'e_24').applied).toBe(true)
    const mine = slice(opened, '24')
    expect(mine).toContain('<a:srgbClr val="FF0000"/>')
    expect(mine).toContain('<a:ln w="12700"')
    expect(mine).toContain('<a:t>deep</a:t>')
    expect([slice(opened, '21'), slice(opened, '25')]).toEqual(kept)
    const again = await openPptx(await savePptx(opened))
    expect(slice(again, '24')).toBe(mine)
    expect([slice(again, '21'), slice(again, '25')]).toEqual(kept)
  })

  it('moves in the coordinates of the group it sits in, and the frames follow', async () => {
    const opened = await deck()
    const kept = [slice(opened, '21'), slice(opened, '25')]
    const box = { x: 7000000, y: 5000000, cx: 1000000, cy: 1000000 }
    expect(run(opened, { op: 'setTransform', box }, deep(opened, 0).id).applied).toBe(true)
    expect(slice(opened, '24')).toContain('<a:off x="7000000" y="5000000"/>')
    expect([slice(opened, '21'), slice(opened, '25')]).toEqual(kept)
    // inner: members now span x 6000000..8000000, y 5000000..7000000 in its child space
    expect(inner(opened).childOffset).toEqual({ x: 6000000, y: 5000000, cx: 2000000, cy: 2000000 })
    expect(inner(opened).transform.offset).toEqual({ x: 3000000, y: 0, cx: 2000000, cy: 2000000 })
    // outer: its members span x 0..5000000; it is turned 90° about its centre and drawn at half size
    expect(top(opened).childOffset).toEqual({ x: 0, y: 0, cx: 5000000, cy: 2000000 })
    expect(top(opened).transform.offset).toEqual({
      x: 1750000,
      y: 1250000,
      cx: 2500000,
      cy: 1000000,
    })
    expect(xml(opened)).toContain(
      '<a:xfrm rot="5400000"><a:off x="1750000" y="1250000"/><a:ext cx="2500000" cy="1000000"/>' +
        '<a:chOff x="0" y="0"/><a:chExt cx="5000000" cy="2000000"/></a:xfrm>',
    )
    const again = await openPptx(await savePptx(opened))
    expect(top(again).transform.offset).toEqual(top(opened).transform.offset)
    expect(inner(again).childOffset).toEqual(inner(opened).childOffset)
  })

  it('takes a box on the slide through both groups', async () => {
    const opened = await deck()
    // S24 stands at 3000000,1000000 on the slide before the outer group is turned, half size
    const absBox = { x: 3500000, y: 1000000, cx: 500000, cy: 500000 }
    expect(run(opened, { op: 'setTransform', absBox }, 'e_24').applied).toBe(true)
    expect(deep(opened, 0).transform.offset).toEqual({
      x: 6000000,
      y: 5000000,
      cx: 1000000,
      cy: 1000000,
    })
  })

  it('is removed alone; a group left with one member is dissolved', async () => {
    const opened = await deck()
    const kept = slice(opened, '21')
    const onSlide = (id: string) => {
      const chain = findGroupChild(opened.deck.slides[0]!, top(opened).id, id)!.chain
      return groupMemberSlideTransform(top(opened), chain)
    }
    const s25 = onSlide(deep(opened, 1).id)
    expect(run(opened, { op: 'deleteElement' }, 'e_24').applied).toBe(true)
    // G23 is left with S25, which takes its place in G20 and stays where it stood
    expect(top(opened).children.map((c) => c.nvId)).toEqual(['21', '25'])
    expect(xml(opened)).not.toContain('name="S24"')
    expect(xml(opened)).not.toContain('name="G23"')
    expect(slice(opened, '21')).toBe(kept)
    expect(slice(opened, '25')).toContain('<a:spLocks noMove="1"/>')
    expect(top(opened).children[1]!.transform.offset).toEqual({
      x: 3000000,
      y: 1000000,
      cx: 1000000,
      cy: 1000000,
    })
    expect(onSlide(top(opened).children[1]!.id)).toEqual(s25)
    const again = await openPptx(await savePptx(opened))
    expect(top(again).children.map((c) => [c.nvId, c.transform])).toEqual(
      top(opened).children.map((c) => [c.nvId, c.transform]),
    )

    const s21 = onSlide(top(opened).children[0]!.id)
    expect(run(opened, { op: 'deleteElement' }, 'e_25').applied).toBe(true)
    // G20 is left with S21, which stands on the slide as the group showed it
    const els = opened.deck.slides[0]!.elements
    expect(els.map((e) => [e.type, e.name])).toEqual([['shape', 'S21']])
    expect(els[0]!.transform).toEqual(s21)
    expect(s21).toEqual({
      offset: { x: 3000000, y: 500000, cx: 500000, cy: 500000 },
      rot: 5400000,
      flipH: false,
      flipV: false,
    })
  })

  it('members deleted together leave the last one on the slide', async () => {
    const opened = await deck()
    const r = runTxn(opened, {
      ops: [
        {
          op: 'deleteElement',
          target: { slide: 0 },
          group: top(opened).id,
          els: [top(opened).children[0]!.id, deep(opened, 0).id],
        } as never,
      ],
    })
    expect(r.applied).toBe(true)
    const els = opened.deck.slides[0]!.elements
    expect(els.map((e) => [e.type, e.name])).toEqual([['shape', 'S25']])
    expect(els[0]!.anchor.originalXml).toContain('<a:spLocks noMove="1"/>')
    expect(els[0]!.transform.rot).toBe(5400000)
  })

  it('shows its own lock on the slide', async () => {
    const opened = await deck()
    const node = buildRenderSlide(opened.deck.slides[0]!, opened.deck.size, {
      fitWidthPx: 960,
    }).nodes.find((n) => n.type === 'group') as GroupRenderNode
    const members = (node.children[1] as GroupRenderNode).children
    expect(members.map((c) => !!c.locked)).toEqual([false, true])
    expect(node.children.map((c) => !!c.locked)).toEqual([false, false])
  })
})
