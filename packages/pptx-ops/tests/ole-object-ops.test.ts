/** addOleObject / setOleObjectData: an object shown as its content, and its picture after a write-back. */
import { describe, it, expect } from 'vitest'
import JSZip from 'jszip'
import {
  createBlankPptx,
  elementDurableId,
  findOleObject,
  matchesElementRef,
  oleShowsContent,
  openPptx,
  readOlePackage,
  savePptx,
  solidPng,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const b64 = (bytes: Uint8Array) => Buffer.from(bytes).toString('base64')
const FILE = new Uint8Array([0x50, 0x4b, 3, 4, 1])
const EDITED = new Uint8Array([0x50, 0x4b, 3, 4, 2, 2])
const offset = { x: 0, y: 0, cx: 1000000, cy: 500000 }

describe('OLE object ops', () => {
  it('inserts an object as content and redraws it when its file comes back', async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = runTxn(opened, {
      ops: [
        {
          op: 'addOleObject',
          target: { slide: 0 },
          bytes: b64(FILE),
          ext: 'docx',
          icon: b64(solidPng(4, 2, [1, 2, 3])),
          offset,
          content: { cx: 2000000, cy: 1000000 },
        },
      ],
    })
    expect(added.failures ?? []).toEqual([])
    const first = opened.deck.slides[0]!.elements.at(-1)!
    expect(oleShowsContent(first)).toBe(true)
    const ref = elementDurableId(first)!

    const back = runTxn(opened, {
      ops: [
        {
          op: 'setOleObjectData',
          target: { slide: 0, el: ref },
          bytes: b64(EDITED),
          preview: { png: b64(solidPng(2, 2, [4, 5, 6])), cx: 2000000, cy: 2000000 },
        },
      ],
    })
    expect(back.failures ?? []).toEqual([])
    const slide = opened.deck.slides[0]!
    const now = slide.elements.at(-1)!
    // the same reference still finds the object after the slide was re-read
    expect(matchesElementRef(now, ref)).toBe(true)
    expect(now.transform?.offset).toMatchObject({ cx: 1000000, cy: 1000000 })
    expect(readOlePackage(opened, slide, now)?.bytes).toEqual(EDITED)
  })

  it('turns down a content size or a preview that is not a size', async () => {
    const opened = await openPptx(await createBlankPptx())
    const base = {
      op: 'addOleObject',
      target: { slide: 0 },
      bytes: b64(FILE),
      ext: 'docx',
      icon: b64(solidPng(4, 2, [1, 2, 3])),
      offset,
    }
    const bad = runTxn(opened, { ops: [{ ...base, content: { cx: 0, cy: 5 } }] })
    expect(bad.failures?.[0]?.error ?? '').toContain('content')
    expect(runTxn(opened, { ops: [base] }).failures ?? []).toEqual([])
    const ref = elementDurableId(opened.deck.slides[0]!.elements.at(-1)!)!
    const noSize = runTxn(opened, {
      ops: [
        {
          op: 'setOleObjectData',
          target: { slide: 0, el: ref },
          bytes: b64(EDITED),
          preview: { png: b64(solidPng(2, 2, [4, 5, 6])) },
        },
      ],
    })
    expect(noSize.failures?.[0]?.error ?? '').toContain('preview')
  })

  it('writes an edited Package object back as a compound file, and nothing else', async () => {
    const opened = await openPptx(await createBlankPptx())
    const magic = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
    const add = runTxn(opened, {
      ops: [
        {
          op: 'addOleObject',
          target: { slide: 0 },
          bytes: b64(new Uint8Array([...magic, 1])),
          ext: 'bin',
          icon: b64(solidPng(4, 4, [1, 2, 3])),
          offset,
        },
      ],
    })
    expect(add.failures ?? []).toEqual([])
    const slide = opened.deck.slides[0]!
    const ref = elementDurableId(slide.elements.at(-1)!)!
    const set = (bytes: Uint8Array) =>
      runTxn(opened, {
        ops: [{ op: 'setOleObjectData', target: { slide: 0, el: ref }, bytes: b64(bytes) }],
      })
    expect(set(FILE).failures?.[0]?.error ?? '').toContain('compound file')
    const next = new Uint8Array([...magic, 2, 3])
    expect(set(next).failures ?? []).toEqual([])
    expect(readOlePackage(opened, slide, slide.elements.at(-1)!)).toEqual({
      bytes: next,
      ext: 'bin',
    })
  })

  it('writes back to an object inside a group, named by its own id beside the group, at any depth', async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = runTxn(opened, {
      ops: [
        {
          op: 'addOleObject',
          target: { slide: 0 },
          bytes: b64(FILE),
          ext: 'docx',
          icon: b64(solidPng(4, 2, [1, 2, 3])),
          offset,
          content: { cx: 2000000, cy: 1000000 },
        },
      ],
    })
    expect(added.failures ?? []).toEqual([])
    // another application's deck: the object two groups down
    const zip = await JSZip.loadAsync(await savePptx(opened))
    const path = 'ppt/slides/slide1.xml'
    const xfrm =
      '<a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="500000"/><a:chOff x="0" y="0"/><a:chExt cx="1000000" cy="500000"/></a:xfrm>'
    const group = (id: number, inner: string) =>
      `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xfrm}</p:grpSpPr>${inner}</p:grpSp>`
    zip.file(
      path,
      (await zip.file(path)!.async('string')).replace(
        /<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/,
        (frame) => group(60, group(61, frame)),
      ),
    )
    const deck = await openPptx(await zip.generateAsync({ type: 'uint8array' }))
    const slide = () => deck.deck.slides[0]!
    const groupRef = elementDurableId(slide().elements.at(-1)!)!
    const member = (
      slide().elements.at(-1) as unknown as { children: [{ children: [{ nvId: string }] }] }
    ).children[0].children[0]
    const ref = `e_${member.nvId}`
    const set = (extra: object) =>
      runTxn(deck, {
        ops: [
          {
            op: 'setOleObjectData',
            target: { slide: 0, el: ref },
            bytes: b64(EDITED),
            preview: { png: b64(solidPng(2, 2, [4, 5, 6])), cx: 2000000, cy: 1000000 },
            ...extra,
          },
        ],
      })
    // without the group the member is not an element of the slide
    expect(set({}).failures?.[0]?.error ?? '').toContain(ref)
    expect(set({ group: 'e_999' }).failures?.[0]?.error ?? '').toContain('no group')
    expect(
      set({ group: groupRef, target: { slide: 0, el: 'e_999' } }).failures?.[0]?.error,
    ).toContain('no member')
    // a rehearsal leaves the deck as it was: the group's bytes and the embedded file
    const groupXml = () => slide().elements.at(-1)!.anchor.originalXml
    const before = groupXml()
    const tried = runTxn(deck, {
      dryRun: true,
      ops: [
        {
          op: 'setOleObjectData',
          target: { slide: 0, el: ref },
          group: groupRef,
          bytes: b64(EDITED),
          preview: { png: b64(solidPng(2, 4, [4, 5, 6])), cx: 2000000, cy: 2000000 },
        },
      ],
    })
    expect(tried.failures ?? []).toEqual([])
    expect(groupXml()).toBe(before)
    expect(readOlePackage(deck, slide(), findOleObject(slide(), ref)!.el)?.bytes).toEqual(FILE)
    expect(set({ group: groupRef }).failures ?? []).toEqual([])
    const now = findOleObject(slide(), ref)!
    expect(now.group).toBe(slide().elements.at(-1)!.id)
    expect(readOlePackage(deck, slide(), now.el)?.bytes).toEqual(EDITED)
    expect(oleShowsContent(now.el, slide())).toBe(true)
  })
})
