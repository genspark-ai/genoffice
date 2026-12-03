import { describe, expect, it } from 'vitest'
import {
  addElement,
  createBlankPptx,
  openPptx,
  reframedTransform,
  savePptx,
  type GroupElement,
  type OpenedPptx,
  type PictureElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '@genoffice/pptx-ops'
import JSZip from 'jszip'

const PNG =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

const member = (opened: OpenedPptx) => {
  const top = opened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
  return { top, pic: top.children.find((c) => c.type === 'picture') as PictureElement }
}

/** a picture grouped with a shape, read back from the saved file */
async function groupedDeck(): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  const card = addElement(opened.deck.slides[0]!, {
    kind: 'roundRect',
    offset: { x: 2000000, y: 500000, cx: 914400, cy: 457200 },
  }).id
  const pic = runTxn(opened, {
    ops: [
      {
        op: 'addPicture',
        target: { slide: 0 },
        bytes: PNG,
        offset: { x: 0, y: 0, cx: 1828800, cy: 914400 },
      },
    ],
  }).records![0]!.created![0]!
  expect(
    runTxn(opened, { ops: [{ op: 'groupElements', target: { slide: 0 }, els: [pic, card] }] })
      .applied,
  ).toBe(true)
  return openPptx(await savePptx(opened))
}

describe('cropping a picture that is a member of a group', () => {
  it('writes the crop and the new frame inside the group, as one step', async () => {
    const opened = await groupedDeck()
    const { top, pic } = member(opened)
    const was = { ...pic.transform.offset }
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setPictureSrcRect',
          target: { slide: 0, el: pic.id },
          group: top.id,
          srcRect: { l: 0.25, t: 0, r: 0.25, b: 0 },
          frame: { l: 0.25, t: 0, w: 0.5, h: 1 },
        },
      ],
    })
    expect(r.failures).toBeUndefined()
    expect(member(opened).pic.srcRect).toEqual({ l: 0.25, t: 0, r: 0.25, b: 0 })

    const again = member(await openPptx(await savePptx(opened)))
    expect(again.pic.srcRect).toMatchObject({ l: 0.25, r: 0.25 })
    expect(again.pic.transform.offset).toEqual({ ...was, x: was.x + 457200, cx: 914400 })
    expect(again.top.children).toHaveLength(2)
  })

  it('a turned and flipped group: the member changes in its own axes and the group is left as it is', async () => {
    const first = await groupedDeck()
    const g = member(first).top
    expect(
      runTxn(first, {
        ops: [
          {
            op: 'setTransform',
            target: { slide: 0, el: g.id },
            box: g.transform.offset,
            rotDeg: 30,
          },
          { op: 'flipElements', target: { slide: 0 }, els: [g.id], axis: 'h' },
        ],
      }).failures,
    ).toBeUndefined()
    const opened = await openPptx(await savePptx(first))
    const turned = member(opened)
    expect(turned.top.transform.rot).toBe(30 * 60000)
    expect(turned.top.transform.flipH).toBe(true)
    const was = { ...turned.pic.transform.offset }
    const group = { ...turned.top.transform }
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setPictureSrcRect',
          target: { slide: 0, el: turned.pic.id },
          group: turned.top.id,
          srcRect: { l: 0.5, t: 0, r: 0, b: 0 },
          frame: { l: 0.5, t: 0, w: 0.5, h: 1 },
        },
      ],
    })
    expect(r.failures).toBeUndefined()
    const again = member(await openPptx(await savePptx(opened)))
    expect(again.pic.srcRect).toMatchObject({ l: 0.5 })
    expect(again.pic.transform.offset).toEqual({ ...was, x: was.x + was.cx / 2, cx: was.cx / 2 })
    expect(again.top.transform).toEqual(group)
  })

  it('a group within a group: the picture is reached by its own id beside the outer group id', async () => {
    // the inner group wrapped in a turned outer one, as another application writes it
    const zip = await JSZip.loadAsync(await savePptx(await groupedDeck()))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const from = xml.indexOf('<p:grpSp>')
    const to = xml.lastIndexOf('</p:grpSp>') + '</p:grpSp>'.length
    const inner = xml.slice(from, to)
    const off = /<a:off [^>]*\/>/.exec(inner)![0]
    const ext = /<a:ext [^>]*\/>/.exec(inner)![0]
    const outerXml =
      '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="900" name="Outer"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      `<p:grpSpPr><a:xfrm rot="2700000" flipV="1">${off}${ext}` +
      `${off.replace('a:off', 'a:chOff')}${ext.replace('a:ext', 'a:chExt')}</a:xfrm></p:grpSpPr>` +
      `${inner}</p:grpSp>`
    zip.file('ppt/slides/slide1.xml', xml.slice(0, from) + outerXml + xml.slice(to))
    const opened = await openPptx(await zip.generateAsync({ type: 'uint8array' }))
    const nested = (o: OpenedPptx) => {
      const outer = o.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
      const sub = outer.children.find((c) => c.type === 'group') as GroupElement
      return { outer, sub, pic: sub.children.find((c) => c.type === 'picture') as PictureElement }
    }
    const { outer, sub, pic } = nested(opened)
    expect(outer.transform.rot).toBe(2700000)
    const was = { ...pic.transform.offset }
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setPictureSrcRect',
          target: { slide: 0, el: pic.id },
          group: outer.id,
          srcRect: { l: 0, t: 0.25, r: 0, b: 0.25 },
          frame: { l: 0, t: 0.25, w: 1, h: 0.5 },
        },
      ],
    })
    expect(r.failures).toBeUndefined()
    expect(nested(opened).pic.srcRect).toEqual({ l: 0, t: 0.25, r: 0, b: 0.25 })
    const again = nested(await openPptx(await savePptx(opened)))
    expect(again.pic.srcRect).toMatchObject({ t: 0.25, b: 0.25 })
    expect(again.pic.transform.offset).toEqual({ ...was, y: was.y + was.cy / 4, cy: was.cy / 2 })
    expect(again.sub.transform).toEqual(sub.transform)
    expect(again.outer.transform).toEqual(outer.transform)
    expect(again.sub.children).toHaveLength(2)
  })

  it('a member that is itself turned keeps what is left of it in place', () => {
    const t = {
      offset: { x: 1000, y: 2000, cx: 400, cy: 200 },
      rot: 90 * 60000,
      flipH: false,
      flipV: false,
    }
    // the left half goes: the centre moves a quarter of the width along the picture own x, which points down
    expect(reframedTransform(t, { l: 0.5, t: 0, w: 0.5, h: 1 }).offset).toEqual({
      x: 1100,
      y: 2100,
      cx: 200,
      cy: 200,
    })
    // flipped, its own x points left
    expect(
      reframedTransform({ ...t, rot: 0, flipH: true }, { l: 0.5, t: 0, w: 0.5, h: 1 }).offset,
    ).toEqual({ x: 1000, y: 2000, cx: 200, cy: 200 })
  })

  it('removes the crop again', async () => {
    const opened = await groupedDeck()
    const { top, pic } = member(opened)
    const crop = (srcRect: object | null) =>
      runTxn(opened, {
        ops: [
          { op: 'setPictureSrcRect', target: { slide: 0, el: pic.id }, group: top.id, srcRect },
        ],
      })
    expect(crop({ l: 0.1, t: 0.1, r: 0.1, b: 0.1 }).applied).toBe(true)
    expect(crop(null).applied).toBe(true)
    const again = member(await openPptx(await savePptx(opened)))
    expect(again.pic.srcRect).toBeUndefined()
  })

  it('says so when the member is not a picture, and when a frame is given the top-level way', async () => {
    const opened = await groupedDeck()
    const { top, pic } = member(opened)
    const shape = top.children.find((c) => c.type !== 'picture')!
    const bad = runTxn(opened, {
      ops: [
        {
          op: 'setPictureSrcRect',
          target: { slide: 0, el: shape.id },
          group: top.id,
          srcRect: { l: 0.1, t: 0, r: 0, b: 0 },
        },
      ],
    })
    expect(bad.failures![0]!.error).toContain('no croppable picture')
    const boxed = runTxn(opened, {
      ops: [
        {
          op: 'setPictureSrcRect',
          target: { slide: 0, el: pic.id },
          group: top.id,
          srcRect: null,
          box: { x: 0, y: 0, cx: 1, cy: 1 },
        },
      ],
    })
    expect(boxed.failures![0]!.error).toContain('"frame"')
    const framed = runTxn(opened, {
      ops: [
        {
          op: 'setPictureSrcRect',
          target: { slide: 0, el: pic.id },
          group: top.id,
          srcRect: null,
          frame: { l: 0, t: 0, w: 0, h: 1 },
        },
      ],
    })
    expect(framed.failures![0]!.error).toContain('w and h above 0')
  })
})
