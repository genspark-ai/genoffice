import { describe, it, expect } from 'vitest'
import {
  appendRawElements,
  createBlankPptx,
  getElementActions,
  getSlideActions,
  openPptx,
  type GroupElement,
  type OpenedPptx,
  type TextElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/index'

const XFRM =
  '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm>'
const member = (id: number, text: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
const grp = (id: number, inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr>${XFRM}</p:grpSpPr>${inner}</p:grpSp>`

/** A group holding a text box and an inner group of two more: [outer, [inner a, inner b]]. */
async function nested(): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  appendRawElements(opened, 0, [
    grp(20, member(21, 'outer') + grp(22, member(23, 'inner a') + member(24, 'inner b'))),
  ])
  return opened
}

const top = (opened: OpenedPptx) =>
  opened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
const innerGroup = (opened: OpenedPptx) =>
  top(opened).children.find((c) => c.type === 'group') as GroupElement
const deep = (opened: OpenedPptx) => innerGroup(opened).children[1] as TextElement
const direct = (opened: OpenedPptx) =>
  top(opened).children.find((c) => c.type !== 'group') as TextElement

describe('format ops on a group member', () => {
  it('setTextAnchor reaches a direct child and a member of a group inside the group', async () => {
    const opened = await nested()
    const r = runTxn(opened, {
      ops: [direct(opened), deep(opened)].map((el, i) => ({
        op: 'setTextAnchor',
        target: { slide: 0, el: el.id },
        group: top(opened).id,
        anchor: i ? 'bottom' : 'middle',
      })),
    })
    expect(r.applied).toBe(true)
    expect(direct(opened).text!.anchor).toBe('middle')
    expect(deep(opened).text!.anchor).toBe('bottom')
    expect((innerGroup(opened).children[0] as TextElement).text!.anchor).not.toBe('bottom')
    const xml = top(opened).anchor.originalXml
    expect(xml.match(/anchor="ctr"/g)).toHaveLength(1)
    expect(xml.match(/anchor="b"/g)).toHaveLength(1)

    const miss = runTxn(opened, {
      ops: [
        {
          op: 'setTextAnchor',
          target: { slide: 0, el: 'e_nope' },
          group: top(opened).id,
          anchor: 'top',
        },
      ],
    })
    expect(miss.applied).toBe(false)
  })

  it('setParagraphFormat and setTextBodyProps reach a member of a group inside the group', async () => {
    const opened = await nested()
    const target = { slide: 0, el: deep(opened).id }
    const r = runTxn(opened, {
      ops: [
        { op: 'setParagraphFormat', target, group: top(opened).id, format: { align: 'right' } },
        { op: 'setTextBodyProps', target, group: top(opened).id, props: { numCol: 2 } },
      ],
    })
    expect(r.applied).toBe(true)
    expect(deep(opened).text!.paragraphs[0]!.align).toBe('right')
    expect(deep(opened).text!.numCol).toBe(2)
    const xml = top(opened).anchor.originalXml
    expect(xml.match(/algn="r"/g)).toHaveLength(1)
    expect(xml.match(/numCol="2"/g)).toHaveLength(1)
    expect(xml).toMatch(/algn="r"[\s\S]*inner b/)
  })

  it('setAction writes the action into the member, reads it back and clears it', async () => {
    const opened = await nested()
    for (const member of [direct, deep]) {
      const set = runTxn(opened, {
        ops: [
          {
            op: 'setAction',
            target: { slide: 0, el: member(opened).id },
            group: top(opened).id,
            click: { link: { kind: 'action', action: 'nextslide' }, highlight: true },
          },
        ],
      })
      expect(set.applied).toBe(true)
      expect(getElementActions(opened, 0, member(opened).id, top(opened).id).click).toEqual({
        link: { kind: 'action', action: 'nextslide' },
        highlight: true,
      })
    }
    // the group itself and the other member hold none
    expect(getElementActions(opened, 0, top(opened).id)).toEqual({})
    expect(
      getElementActions(opened, 0, innerGroup(opened).children[0]!.id, top(opened).id),
    ).toEqual({})
    expect(
      getSlideActions(opened, 0)
        .map((a) => a.elementId)
        .sort(),
    ).toEqual([direct(opened).id, deep(opened).id].sort())

    const cleared = runTxn(opened, {
      ops: [
        {
          op: 'setAction',
          target: { slide: 0, el: deep(opened).id },
          group: top(opened).id,
          click: null,
        },
      ],
    })
    expect(cleared.applied).toBe(true)
    expect(getElementActions(opened, 0, deep(opened).id, top(opened).id)).toEqual({})
    expect(top(opened).anchor.originalXml.match(/<a:hlinkClick\b/g)).toHaveLength(1)
  })
})
