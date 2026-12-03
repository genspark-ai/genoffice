import { describe, it, expect } from 'vitest'
import { addElement, createBlankPptx, groupElements, openPptx } from '@genoffice/pptx-engine'
import type { GroupElement, TextElement } from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

describe('setTextBodyProps on a group child', () => {
  it('writes columns on the child named with its group, and refuses an unknown child', async () => {
    const opened = await openPptx(await createBlankPptx())
    const box = (x: number) =>
      addElement(opened.deck.slides[0]!, {
        kind: 'textbox',
        offset: { x, y: 0, cx: 1000000, cy: 1000000 },
        paragraphs: [{ runs: [{ text: 'x' }] }],
      }).id
    const { groupId, slide } = groupElements(opened, 0, [box(0), box(2000000)])!
    const grp = slide.elements.find((e) => e.id === groupId) as GroupElement
    const child = grp.children[0] as TextElement

    const r = runTxn(opened, {
      ops: [
        {
          op: 'setTextBodyProps',
          target: { slide: 0, el: child.id },
          group: groupId,
          props: { numCol: 2, spcCol: 91440 },
        },
      ],
    })
    expect(r.applied).toBe(true)
    const after = opened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
    expect((after.children as TextElement[]).map((c) => c.text?.numCol)).toEqual([2, undefined])
    expect(after.anchor.originalXml.match(/numCol="2"/g)).toHaveLength(1)

    const bad = runTxn(opened, {
      ops: [
        {
          op: 'setTextBodyProps',
          target: { slide: 0, el: 'e_nope' },
          group: after.id,
          props: { numCol: 3 },
        },
      ],
    })
    expect(bad.applied).toBe(false)
  })
})
