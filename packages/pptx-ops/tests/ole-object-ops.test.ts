/** addOleObject / setOleObjectData: an object shown as its content, and its picture after a write-back. */
import { describe, it, expect } from 'vitest'
import {
  createBlankPptx,
  elementDurableId,
  matchesElementRef,
  oleShowsContent,
  openPptx,
  readOlePackage,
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
})
