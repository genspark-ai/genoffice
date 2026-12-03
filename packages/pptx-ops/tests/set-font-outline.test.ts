import { describe, it, expect } from 'vitest'
import { createBlankPptx, openPptx, savePptx, type OpenedPptx } from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const slideXml = async (opened: OpenedPptx) => {
  const reopened = await openPptx(await savePptx(opened))
  return reopened.archive.readText(reopened.deck.slides[0]!.path)!
}

describe('setFont outline', () => {
  it('a colour picked on text with no outline writes the line with its fill alone, no width and no dash', async () => {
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

    expect(setFont({ outline: { color: '#C0504D' } }).applied).toBe(true)
    const plain = '<a:ln><a:solidFill><a:srgbClr val="C0504D"/></a:solidFill></a:ln>'
    expect(await slideXml(opened)).toContain(plain)

    // read back without a width, another colour still states none
    const reopened = await openPptx(await savePptx(opened))
    const target = { slide: 0, el: reopened.deck.slides[0]!.elements.at(-1)!.id }
    const recolour = { op: 'setFont', target, font: { outline: { color: '#4F81BD' } } }
    expect(runTxn(reopened, { ops: [recolour] }).applied).toBe(true)
    expect(await slideXml(reopened)).toContain(
      '<a:ln><a:solidFill><a:srgbClr val="4F81BD"/></a:solidFill></a:ln>',
    )

    // a weight picked afterwards is written
    expect(setFont({ outline: { widthEmu: 19050 } }).applied).toBe(true)
    expect(await slideXml(opened)).toContain(
      '<a:ln w="19050"><a:solidFill><a:srgbClr val="C0504D"/></a:solidFill></a:ln>',
    )
  })
})
