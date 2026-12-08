import { describe, it, expect } from 'vitest'
import {
  appendRawElements,
  copyGroupMemberData,
  createBlankPptx,
  getSlideAnimations,
  openPptx,
  savePptx,
  type GroupElement,
  type OpenedPptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import { listSlideAnimations } from '../src/ops/animation-ops'
import '../src/ops/index'

const sp = (id: number, x: number, y: number, hidden = false) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"${hidden ? ' hidden="1"' : ''}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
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

/** G20 [S21, G23 [S24, S25, S26 (hidden)]] and S30 beside it */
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
          sp(24, 5000000, 5000000) + sp(25, 6000000, 6000000) + sp(26, 5000000, 6000000, true),
        ),
    ),
    sp(30, 6000000, 3000000),
  ])
  return opened
}

const slide = (opened: OpenedPptx) => opened.deck.slides[0]!
const top = (opened: OpenedPptx) =>
  slide(opened).elements.find((e) => e.type === 'group') as GroupElement
const timing = (opened: OpenedPptx) =>
  /<p:timing>[\s\S]*<\/p:timing>/.exec(slide(opened).bodySuffix)?.[0] ?? ''
const targets = (opened: OpenedPptx) =>
  [...timing(opened).matchAll(/<p:spTgt spid="(\d+)"/g)].map((m) => Number(m[1]))
const txn = (opened: OpenedPptx, ...ops: Array<Record<string, unknown>>) =>
  runTxn(opened, { ops: ops as never })
const item = (sourceId: string, more: Record<string, unknown> = {}) => ({
  sourceId,
  effect: 'fade',
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
  ...more,
})
const setAll = (opened: OpenedPptx, items: Array<Record<string, unknown>>) =>
  txn(opened, { op: 'setAnimations', target: { slide: 0 }, items })

describe('an effect on a member of a group', () => {
  it('is written with the member as its target and read back with its group', async () => {
    const opened = await deck()
    const r = txn(opened, {
      op: 'addAnimation',
      target: { slide: 0, el: 'e_24' },
      group: 'e_20',
      effect: 'flyIn',
      direction: 'left',
    })
    expect(r.applied).toBe(true)
    expect(targets(opened).every((id) => id === 24)).toBe(true)
    expect(listSlideAnimations(slide(opened))).toMatchObject([
      { seq: 0, el: 'e_24', group: 'e_20', spid: 24, effect: 'flyIn', direction: 'left' },
    ])
    const again = await openPptx(await savePptx(opened))
    expect(listSlideAnimations(slide(again))).toMatchObject([
      { el: 'e_24', group: 'e_20', spid: 24, effect: 'flyIn' },
    ])
  })

  it('is refused without its group, and nothing is written', async () => {
    const opened = await deck()
    const r = txn(opened, { op: 'addAnimation', target: { slide: 0, el: 'e_24' }, effect: 'fade' })
    expect(r.applied).toBe(false)
    const all = setAll(opened, [item('e_24')])
    expect(all.applied).toBe(false)
    expect(all.failures?.[0]?.error).toContain('groupId')
    expect(timing(opened)).toBe('')
  })

  it('sits in one list with effects on the group and on other objects', async () => {
    const opened = await deck()
    const groupId = top(opened).id
    const r = setAll(opened, [
      item('e_30'),
      item('e_24', { groupId, effect: 'spin', durationMs: 2000 }),
      item(groupId, { effect: 'flyIn', trigger: 'afterPrev' }),
      item('e_21', {
        groupId: 'e_20',
        trigger: 'withPrev',
        triggerId: 'e_25',
        triggerGroupId: 'e_20',
      }),
    ])
    expect(r.applied).toBe(true)
    expect(listSlideAnimations(slide(opened))).toMatchObject([
      { el: 'e_30', spid: 30 },
      { el: 'e_24', group: 'e_20', effect: 'spin' },
      { el: 'e_20', spid: 20, effect: 'flyIn', trigger: 'afterPrev' },
      { el: 'e_21', group: 'e_20', triggeredBy: 'e_25', triggeredByGroup: 'e_20' },
    ])
    expect(listSlideAnimations(slide(opened))[0]).not.toHaveProperty('group')
  })

  it('keeps its bytes when another effect is added, moved or removed', async () => {
    const opened = await deck()
    expect(
      txn(opened, {
        op: 'addAnimation',
        target: { slide: 0, el: 'e_25' },
        group: 'e_20',
        effect: 'wipe',
        direction: 'top',
        duration: 730,
      }).applied,
    ).toBe(true)
    const par = (xml: string) =>
      /<p:par><p:cTn id="\d+" presetID="22"[\s\S]*?<\/p:par>/
        .exec(xml)?.[0]
        .replace(/ id="\d+"/g, '')
    const kept = par(timing(opened))
    expect(kept).toContain('<p:spTgt spid="25"/>')
    expect(
      txn(opened, { op: 'addAnimation', target: { slide: 0, el: 'e_30' }, effect: 'fade' }).applied,
    ).toBe(true)
    expect(
      txn(opened, { op: 'reorderAnimation', target: { slide: 0 }, seq: 1, to: 0 }).applied,
    ).toBe(true)
    expect(par(timing(opened))).toBe(kept)
    expect(
      txn(opened, { op: 'removeAnimation', target: { slide: 0, el: 'e_25' }, group: 'e_20' })
        .applied,
    ).toBe(true)
    expect(targets(opened).every((id) => id === 30)).toBe(true)
  })

  it('stays in the list when its member is hidden', async () => {
    const opened = await deck()
    const groupId = top(opened).id
    expect(setAll(opened, [item('nv:26', { groupId }), item('e_30')]).applied).toBe(true)
    expect(getSlideAnimations(slide(opened)).map((a) => a.spid)).toEqual([26, 30])
    expect(setAll(opened, [item('nv:99', { groupId })]).applied).toBe(false)
    expect(setAll(opened, [item('nv:20', { groupId })]).applied).toBe(false)
  })
})

describe('the timing of a slide when its groups change', () => {
  async function animated(): Promise<OpenedPptx> {
    const opened = await deck()
    const groupId = top(opened).id
    expect(
      setAll(opened, [
        item('e_24', { groupId }),
        item('e_25', { groupId, effect: 'spin', durationMs: 2000 }),
        item(groupId, { effect: 'flyIn' }),
        item('e_30', { triggerId: 'e_24', triggerGroupId: groupId }),
      ]).applied,
    ).toBe(true)
    return opened
  }
  const dangling = (opened: OpenedPptx): number[] => {
    const ids = new Set(
      slide(opened).elements.flatMap((e) =>
        [...e.anchor.originalXml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => Number(m[1])),
      ),
    )
    return targets(opened).filter((id) => !ids.has(id))
  }

  it('a deleted member takes its effects and what its click played with it', async () => {
    const opened = await animated()
    expect(
      txn(opened, { op: 'deleteElement', target: { slide: 0, el: 'e_24' }, group: 'e_20' }).applied,
    ).toBe(true)
    expect(dangling(opened)).toEqual([])
    expect(listSlideAnimations(slide(opened)).map((a) => a.spid)).toEqual([25, 20])
  })

  it('ungrouping keeps the effects on the members and drops those of the group itself', async () => {
    const opened = await animated()
    expect(txn(opened, { op: 'ungroupElement', target: { slide: 0, el: 'e_20' } }).applied).toBe(
      true,
    )
    expect(dangling(opened)).toEqual([])
    const list = listSlideAnimations(slide(opened))
    expect(list.map((a) => a.spid)).toEqual([24, 25, 30])
    // S24 and S25 are still two groups deep: the inner group is now a top-level one
    expect(list[0]).toMatchObject({ el: 'e_24', group: 'e_23' })
    expect(list[2]).toMatchObject({ triggeredBy: 'e_24', triggeredByGroup: 'e_23' })
  })

  it('grouping shapes keeps their effects on them', async () => {
    const opened = await deck()
    appendRawElements(opened, 0, [sp(31, 6000000, 1000000)])
    expect(
      setAll(opened, [item('e_30'), item('e_31', { effect: 'spin', durationMs: 2000 })]).applied,
    ).toBe(true)
    const before = timing(opened)
    expect(
      txn(opened, { op: 'groupElements', target: { slide: 0 }, els: ['e_30', 'e_31'] }).applied,
    ).toBe(true)
    expect(timing(opened)).toBe(before)
    const made = slide(opened).elements.at(-1) as GroupElement
    expect(made.type).toBe('group')
    const group = listSlideAnimations(slide(opened))[0]!.group
    expect(group).toBeTruthy()
    expect(listSlideAnimations(slide(opened))).toMatchObject([
      { el: 'e_30', group, spid: 30 },
      { el: 'e_31', group, spid: 31, effect: 'spin' },
    ])
  })

  it('a locked path of a member stays on the slide when its group is moved', async () => {
    const opened = await deck()
    const groupId = top(opened).id
    expect(
      setAll(opened, [
        item('e_24', {
          groupId,
          effect: 'motionPath',
          durationMs: 2000,
          motionPath: 'M 0 0 L 0.25 0.1',
          pathLocked: true,
        }),
      ]).applied,
    ).toBe(true)
    const o = top(opened).transform.offset
    const dx = opened.deck.size.cx / 10
    expect(
      txn(opened, {
        op: 'setTransform',
        target: { slide: 0, el: 'e_20' },
        box: { ...o, x: o.x + dx },
        rotDeg: 90,
      }).applied,
    ).toBe(true)
    expect(getSlideAnimations(slide(opened))[0]).toMatchObject({
      motionPath: 'M -0.1 0 L 0.15 0.1',
      pathLocked: true,
    })
  })
})

describe('the timing of a slide when members are copied or deleted', () => {
  const dangling = (opened: OpenedPptx): number[] => {
    const ids = new Set(
      slide(opened).elements.flatMap((e) =>
        [...e.anchor.originalXml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => Number(m[1])),
      ),
    )
    return targets(opened).filter((id) => !ids.has(id))
  }
  const deep = (opened: OpenedPptx) => (top(opened).children[1] as GroupElement).children

  it('a pasted copy of a member takes no effect with it', async () => {
    const opened = await deck()
    const groupId = top(opened).id
    expect(setAll(opened, [item('e_24', { groupId })]).applied).toBe(true)
    const before = timing(opened)
    const copy = copyGroupMemberData(opened, slide(opened), groupId, deep(opened)[0]!.id)!
    const r = txn(opened, {
      op: 'pasteElements',
      target: { slide: 0 },
      group: top(opened).id,
      items: [copy],
      dx: 0,
      dy: 0,
    })
    expect(r.failures ?? []).toEqual([])
    expect(timing(opened)).toBe(before)
    expect(listSlideAnimations(slide(opened)).map((a) => a.spid)).toEqual([24])
  })

  it('a deleted member takes its effects along, and a group dissolved around its last member takes its own', async () => {
    const opened = await deck()
    const groupId = top(opened).id
    expect(
      setAll(opened, [
        item('e_20'),
        item('e_24', { groupId }),
        item('e_25', { groupId, effect: 'spin', durationMs: 2000 }),
        item('e_30'),
      ]).applied,
    ).toBe(true)
    const del = (el: string) =>
      txn(opened, { op: 'deleteElement', target: { slide: 0, el }, group: top(opened).id })
    expect(del('e_25').failures ?? []).toEqual([])
    expect(dangling(opened)).toEqual([])
    expect(listSlideAnimations(slide(opened)).map((x) => x.spid)).toEqual([20, 24, 30])
    // G23 holds S24 and a hidden shape: it is not a group of one
    expect(deep(opened).map((m) => m.nvId)).toEqual(['24'])
    expect(top(opened).anchor.originalXml).toContain('name="S26"')

    expect(del('e_21').failures ?? []).toEqual([])
    expect(slide(opened).elements.map((e) => e.name)).toEqual(['G23', 'S30'])
    expect(dangling(opened)).toEqual([])
    expect(listSlideAnimations(slide(opened)).map((x) => x.spid)).toEqual([24, 30])
  })
})

describe('a locked path of a member whose neighbour is moved', () => {
  it('keeps its text: the frames of its groups are redrawn, it has not moved', async () => {
    const opened = await deck()
    const groupId = top(opened).id
    const motionPath = 'M 0 0 L 0.250001 0.1'
    expect(
      setAll(opened, [
        item('e_24', {
          groupId,
          effect: 'motionPath',
          durationMs: 2000,
          motionPath,
          pathLocked: true,
        }),
      ]).applied,
    ).toBe(true)
    const before = timing(opened)
    expect(before).toContain(motionPath)
    expect(
      txn(opened, {
        op: 'setTransform',
        target: { slide: 0, el: 'e_25' },
        group: 'e_20',
        box: { x: 6333333, y: 6777777, cx: 1000000, cy: 1000000 },
      }).applied,
    ).toBe(true)
    expect(timing(opened)).toBe(before)
  })
})
