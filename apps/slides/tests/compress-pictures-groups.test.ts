import { describe, expect, it } from 'vitest'
import {
  addElement,
  createBlankPptx,
  groupChildDurableId,
  openPptx,
  savePptx,
  type GroupElement,
  type OpenedPptx,
  type PictureElement,
  type SlideElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '@genoffice/pptx-ops'
import { compressTargets } from '../src/main/picture-compress'

const PNG_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
const png = `data:image/png;base64,${PNG_B64}`
const OTHER_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

const pictures = (els: SlideElement[]): PictureElement[] =>
  els.flatMap((e) =>
    e.type === 'picture' ? [e] : e.type === 'group' ? pictures((e as GroupElement).children) : [],
  )

/** a deck whose only picture is a member of a group, read back from its saved bytes */
async function groupedDeck(): Promise<{ opened: OpenedPptx; top: GroupElement }> {
  let opened = await openPptx(await createBlankPptx())
  const slide = opened.deck.slides[0]!
  const card = addElement(slide, {
    kind: 'roundRect',
    offset: { x: 0, y: 500000, cx: 914400, cy: 457200 },
  }).id
  addElement(slide, {
    kind: 'rect',
    offset: { x: 2000000, y: 500000, cx: 914400, cy: 457200 },
  })
  const added = runTxn(opened, {
    ops: [
      {
        op: 'addPicture',
        target: { slide: 0 },
        bytes: png,
        offset: { x: 0, y: 0, cx: 1828800, cy: 914400 },
      },
    ],
  })
  const pic = added.records![0]!.created![0]!
  expect(
    runTxn(opened, { ops: [{ op: 'groupElements', target: { slide: 0 }, els: [pic, card] }] })
      .applied,
  ).toBe(true)
  opened = await openPptx(await savePptx(opened))
  const top = opened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
  return { opened, top }
}

describe('Compress Pictures reaches pictures inside groups', () => {
  it('finds a picture in a group, with the group and its shown size', async () => {
    const { opened, top } = await groupedDeck()
    const els = opened.deck.slides[0]!.elements
    const all = compressTargets(els)
    expect(all).toHaveLength(1)
    expect(all[0]!.groupId).toBe(top.id)
    expect(all[0]!.frame.cx).toBeCloseTo(1828800, -2)
    expect(all[0]!.frame.cy).toBeCloseTo(914400, -2)
    // selected only: the group or the picture itself brings it; another element does not
    expect(compressTargets(els, [top.id])).toHaveLength(1)
    expect(compressTargets(els, [all[0]!.el!.id])).toHaveLength(1)
    expect(compressTargets(els, [top.children.find((c) => c.type !== 'picture')!.id])).toHaveLength(
      0,
    )
    expect(compressTargets(els, [els.find((e) => e.type !== 'group')!.id])).toHaveLength(0)
  })

  it('a group scaled to half shows its picture at half size', async () => {
    const { opened, top } = await groupedDeck()
    const ext = top.transform.offset
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setTransform',
          target: { slide: 0, el: top.id },
          box: { x: ext.x, y: ext.y, cx: ext.cx / 2, cy: ext.cy / 2 },
        },
      ],
    })
    expect(r.applied).toBe(true)
    const [t] = compressTargets(opened.deck.slides[0]!.elements)
    expect(t!.frame.cx).toBeCloseTo(914400, -2)
  })

  it('replaces the bytes of a grouped picture in place and keeps its crop', async () => {
    const { opened, top } = await groupedDeck()
    const before = pictures(opened.deck.slides[0]!.elements)[0]!
    const r = runTxn(opened, {
      ops: [
        {
          op: 'replacePicture',
          target: { slide: 0, el: before.id },
          group: top.id,
          bytes: `data:image/png;base64,${OTHER_B64}`,
          ext: 'png',
          keepSrcRect: true,
        },
      ],
    })
    expect(r.failures).toBeUndefined()
    expect(r.applied).toBe(true)
    const again = await openPptx(await savePptx(opened))
    const els = again.deck.slides[0]!.elements
    expect(els.filter((e) => e.type === 'group')).toHaveLength(1)
    const after = pictures(els)
    expect(after).toHaveLength(1)
    expect(Buffer.from(again.archive.readBytes(after[0]!.mediaRef)!).toString('base64')).toBe(
      OTHER_B64,
    )
    expect(after[0]!.transform.offset).toEqual(before.transform.offset)
  })

  it('takes the member by its durable id too', async () => {
    const { opened, top } = await groupedDeck()
    const pic = pictures(opened.deck.slides[0]!.elements)[0]!
    const r = runTxn(opened, {
      ops: [
        {
          op: 'replacePicture',
          target: { slide: 0, el: groupChildDurableId(top, pic)! },
          group: top.id,
          bytes: `data:image/png;base64,${OTHER_B64}`,
          ext: 'png',
        },
      ],
    })
    expect(r.failures).toBeUndefined()
  })

  it('names a member that is not there', async () => {
    const { opened, top } = await groupedDeck()
    const r = runTxn(opened, {
      ops: [
        {
          op: 'replacePicture',
          target: { slide: 0, el: 'nope' },
          group: top.id,
          bytes: png,
          ext: 'png',
        },
      ],
    })
    expect(r.applied).toBe(false)
    expect(r.failures![0]!.error).toContain('"nope" is not a picture')
  })
})
