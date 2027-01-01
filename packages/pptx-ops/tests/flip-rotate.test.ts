import { describe, it, expect } from 'vitest'
import {
  addElement,
  createBlankPptx,
  elementDurableId,
  groupChildDurableId,
  groupElements,
  openPptx,
  savePptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

describe('flipElements on rotated shape', () => {
  it('keeps offset unchanged, only toggles flip', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const el = addElement(slide, {
      kind: 'rect',
      offset: { x: 100000, y: 100000, cx: 1000000, cy: 500000 },
    })
    el.transform.rot = 45 * 60000
    const before = { ...el.transform.offset }
    const r = runTxn(opened, {
      ops: [{ op: 'flipElements', target: { slide: 0 }, els: [el.id], axis: 'h' }],
    })
    expect(r.applied).toBe(true)
    const after = slide.elements.find((x) => x.id === el.id)!.transform
    expect(after.flipH).toBe(true)
    expect(after.offset).toEqual(before)
  })

  it('flipping a group member survives save → reopen (#3557)', async () => {
    const opened = await openPptx(await createBlankPptx())
    const fresh = opened.deck.slides[0]!
    const a = addElement(fresh, {
      kind: 'triangle',
      offset: { x: 100000, y: 100000, cx: 1000000, cy: 500000 },
    })
    const b = addElement(fresh, {
      kind: 'rect',
      offset: { x: 1200000, y: 100000, cx: 1000000, cy: 500000 },
    })
    const grouped = groupElements(opened, 0, [a.id, b.id])
    expect(grouped).toBeTruthy()
    const groupId = grouped!.groupId
    const grpBefore = grouped!.slide.elements.find((x) => x.id === groupId) as {
      id: string
      children?: Array<{ id: string; nvSpPr?: unknown }>
    }
    const firstChild = grpBefore.children![0]!
    const childRef = groupChildDurableId(grpBefore as never, firstChild as never) ?? firstChild.id
    const r = runTxn(opened, {
      ops: [
        {
          op: 'flipElements',
          target: { slide: 0 },
          group: elementDurableId(grpBefore as never) ?? groupId,
          els: [childRef],
          axis: 'h',
        },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    expect(grouped!.slide.structureDirty).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    const grp = reopened.deck.slides[0]!.elements.find((x) => x.type === 'group') as {
      children?: Array<{ transform: { flipH?: boolean } }>
    }
    expect(grp.children?.filter((c) => c.transform.flipH)).toHaveLength(1)
    expect(grp.children?.some((c) => !c.transform.flipH)).toBe(true)
  })

  it('setTransform commits flipH/flipV with the new box', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const el = addElement(slide, {
      kind: 'triangle',
      offset: { x: 100000, y: 100000, cx: 1000000, cy: 500000 },
    })
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setTransform',
          target: { slide: 0, el: el.id },
          box: { x: 200000, y: 300000, cx: 900000, cy: 400000 },
          rotDeg: 22.4,
          flipH: true,
          flipV: false,
        },
      ],
    })
    expect(r.applied).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    const el2 = reopened.deck.slides[0]!.elements.find((x) => x.transform.flipH)
    expect(el2).toBeTruthy()
    expect(el2!.transform.rot).toBe(1344000)
    expect(el2!.transform.offset).toEqual({ x: 200000, y: 300000, cx: 900000, cy: 400000 })
  })
})
