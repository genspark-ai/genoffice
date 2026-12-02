import { describe, it, expect } from 'vitest'
import { createBlankPptx, openPptx, savePptx, type OpenedPptx } from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const slideXml = async (opened: OpenedPptx) => {
  const reopened = await openPptx(await savePptx(opened))
  return reopened.archive.readText(reopened.deck.slides[0]!.path)!
}

describe('setFont kernPt', () => {
  it('writes the kerning threshold on the run, in hundredths of a point; 0 turns kerning off', async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = runTxn(opened, {
      ops: [
        {
          op: 'addElement',
          target: { slide: 0 },
          kind: 'textbox',
          offset: { x: 914400, y: 914400, cx: 3657600, cy: 914400 },
          paragraphs: [{ runs: [{ text: 'AVATAR' }] }],
        },
      ],
    })
    expect(added.applied).toBe(true)
    const el = () => opened.deck.slides[0]!.elements.at(-1)!.id
    const setFont = (font: Record<string, unknown>) =>
      runTxn(opened, { ops: [{ op: 'setFont', target: { slide: 0, el: el() }, font }] })

    expect(setFont({ kernPt: 0 }).applied).toBe(true)
    expect(await slideXml(opened)).toMatch(/<a:rPr\b[^>]*\bkern="0"/)
    expect(setFont({ kernPt: 18 }).applied).toBe(true)
    const xml = await slideXml(opened)
    expect(xml).toMatch(/<a:rPr\b[^>]*\bkern="1800"/)
    expect(xml).not.toContain('kern="0"')
    expect(setFont({ kernPt: -1 }).applied).toBe(false)
  })
})
