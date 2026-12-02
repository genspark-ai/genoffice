/** setElementTextBodyProps: bodyPr direction/autofit/insets/wrap byte surgery. */
import { describe, it, expect } from 'vitest'
import {
  addElement,
  createBlankPptx,
  groupElements,
  openPptx,
  savePptx,
  setElementTextBodyProps,
  setGroupChildTextBodyProps,
} from '../src/index'
import type { GroupElement, TextElement } from '../src/types'

async function textboxSlide() {
  const opened = await openPptx(await createBlankPptx())
  const slide = opened.deck.slides[0]!
  const el = addElement(slide, {
    kind: 'textbox',
    offset: { x: 0, y: 0, cx: 1000, cy: 1000 },
    paragraphs: [{ runs: [{ text: 'x' }] }],
  })
  return { slide, el: el as TextElement }
}

describe('setElementTextBodyProps', () => {
  it('vert attribute set and cleared, model kept in sync', async () => {
    const { slide, el } = await textboxSlide()
    expect(setElementTextBodyProps(slide, el.id, { vert: 'eaVert' })).toBe(true)
    expect(el.anchor.originalXml).toMatch(/<a:bodyPr vert="eaVert"/)
    expect(el.text!.vert).toBe('eaVert')
    expect(setElementTextBodyProps(slide, el.id, { vert: 'horz' })).toBe(true)
    expect(el.anchor.originalXml).not.toMatch(/<a:bodyPr[^>]*\svert="/)
    expect(el.text!.vert).toBeUndefined()
  })

  it('wrap toggles wrap="none" / wrap="square"', async () => {
    const { slide, el } = await textboxSlide()
    expect(setElementTextBodyProps(slide, el.id, { wrap: false })).toBe(true)
    expect(el.anchor.originalXml).toMatch(/<a:bodyPr wrap="none"/)
    expect(el.text!.wrap).toBe(false)
    expect(setElementTextBodyProps(slide, el.id, { wrap: true })).toBe(true)
    expect(el.anchor.originalXml).toMatch(/<a:bodyPr wrap="square"/)
    expect(el.text!.wrap).toBe(true)
  })

  it('insets written per side (EMU), previously written sides kept', async () => {
    const { slide, el } = await textboxSlide()
    expect(setElementTextBodyProps(slide, el.id, { insets: { l: 180000 } })).toBe(true)
    expect(el.anchor.originalXml).toMatch(/lIns="180000"/)
    expect(el.text!.insets).toMatchObject({ l: 180000, t: 45720 })
    expect(setElementTextBodyProps(slide, el.id, { insets: { t: 0 } })).toBe(true)
    expect(el.anchor.originalXml).toMatch(/tIns="0"/)
    expect(el.anchor.originalXml).toMatch(/lIns="180000"/)
    expect(el.text!.insets).toMatchObject({ l: 180000, t: 0 })
  })

  it('autofit child swapped in place (self-closing bodyPr expands)', async () => {
    const { slide, el } = await textboxSlide()
    expect(setElementTextBodyProps(slide, el.id, { autofit: 'shrink' })).toBe(true)
    expect(el.anchor.originalXml).toMatch(/<a:bodyPr[^>]*><a:normAutofit\/><\/a:bodyPr>/)
    expect(el.text!.autofit).toBe('shrink')
    expect(setElementTextBodyProps(slide, el.id, { autofit: 'resize' })).toBe(true)
    expect(el.anchor.originalXml).toMatch(/<a:spAutoFit\/>/)
    expect(el.anchor.originalXml).not.toMatch(/normAutofit/)
    expect(el.text!.autofit).toBe('resize')
    expect(setElementTextBodyProps(slide, el.id, { autofit: 'none' })).toBe(true)
    expect(el.anchor.originalXml).toMatch(/<a:noAutofit\/>/)
    expect(el.text!.autofit).toBe('none')
  })

  it('combined patch applies attributes and autofit together', async () => {
    const { slide, el } = await textboxSlide()
    expect(
      setElementTextBodyProps(slide, el.id, {
        vert: 'vert270',
        wrap: false,
        insets: { b: 91440 },
        autofit: 'shrink',
      }),
    ).toBe(true)
    const xml = el.anchor.originalXml
    expect(xml).toMatch(/vert="vert270"/)
    expect(xml).toMatch(/wrap="none"/)
    expect(xml).toMatch(/bIns="91440"/)
    expect(xml).toMatch(/<a:normAutofit\/>/)
  })

  it('columns: numCol and spcCol written together, one column clears both', async () => {
    const { slide, el } = await textboxSlide()
    expect(setElementTextBodyProps(slide, el.id, { numCol: 2, spcCol: 182880 })).toBe(true)
    expect(el.anchor.originalXml).toMatch(/<a:bodyPr[^>]*\snumCol="2"/)
    expect(el.anchor.originalXml).toMatch(/<a:bodyPr[^>]*\sspcCol="182880"/)
    expect(el.text).toMatchObject({ numCol: 2, spcCol: 182880 })
    // a new count keeps the gap already set
    expect(setElementTextBodyProps(slide, el.id, { numCol: 3 })).toBe(true)
    expect(el.anchor.originalXml).toMatch(/numCol="3"/)
    expect(el.anchor.originalXml).toMatch(/spcCol="182880"/)
    expect(setElementTextBodyProps(slide, el.id, { numCol: 1 })).toBe(true)
    expect(el.anchor.originalXml).not.toMatch(/numCol=|spcCol=/)
    expect(el.text!.numCol).toBeUndefined()
    expect(el.text!.spcCol).toBeUndefined()
  })

  it('columns: a zero gap is left out, the count is held to 1..16', async () => {
    const { slide, el } = await textboxSlide()
    expect(setElementTextBodyProps(slide, el.id, { numCol: 40, spcCol: 0 })).toBe(true)
    expect(el.anchor.originalXml).toMatch(/numCol="16"/)
    expect(el.anchor.originalXml).not.toMatch(/spcCol=/)
    expect(el.text).toMatchObject({ numCol: 16, spcCol: 0 })
  })

  it('rejects elements without a text body', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    expect(setElementTextBodyProps(slide, 'nope', { wrap: false })).toBe(false)
  })

  it('columns reach a shape inside a group: only that child changes, and it survives a save', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const box = (x: number, text: string) =>
      addElement(slide, {
        kind: 'textbox',
        offset: { x, y: 0, cx: 1000, cy: 1000 },
        paragraphs: [{ runs: [{ text }] }],
      })
    const ids = [box(0, 'one').id, box(2000, 'two').id]
    const grouped = groupElements(opened, 0, ids)!
    const { groupId } = grouped
    const grp = grouped.slide.elements.find((e) => e.id === groupId) as GroupElement
    const [first, second] = grp.children as TextElement[]
    const before = grp.anchor.originalXml

    expect(
      setGroupChildTextBodyProps(grouped.slide, groupId, first!.id, { numCol: 2, spcCol: 91440 }),
    ).toBe(true)
    expect(first!.text).toMatchObject({ numCol: 2, spcCol: 91440 })
    expect(second!.text!.numCol).toBeUndefined()
    const after = grp.anchor.originalXml
    expect(after.match(/numCol="2"/g)).toHaveLength(1)
    expect(after.replace(/ (numCol|spcCol)="\d+"/g, '')).toBe(before)
    expect(setGroupChildTextBodyProps(grouped.slide, groupId, 'nope', { numCol: 2 })).toBe(false)

    const reopened = await openPptx(await savePptx(opened))
    const again = reopened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
    expect((again.children as TextElement[]).map((c) => c.text?.numCol)).toEqual([2, undefined])
  })
})
