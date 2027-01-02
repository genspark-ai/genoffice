/**
 * A text box that does not wrap its text and resizes to fit it is drawn as wide as
 * its longest line, whatever width is saved (#3547). The stylesheet does that: the
 * document keeps the saved width, so showing a box is never an edit of it.
 */
import { Editor } from '@tiptap/core'
import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  buildShapeParagraphXml,
  parseDocx,
  saveDocx,
  type TextboxDisplay,
} from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { withWrapFields } from '../src/renderer/editor/floating-z-order'
import { boxWithSize } from '../src/renderer/editor/shape-size'

const PX = 9525
const BODY = '<w:p><w:r><w:t>Body text</w:t></w:r></w:p>'
const BAND = '<wp:wrapTopAndBottom/>'
const FITS = '<wps:bodyPr wrap="none"><a:spAutoFit/></wps:bodyPr>'

// Word's style for code pasted from a web page
const STYLES =
  '<?xml version="1.0"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:style w:type="paragraph" w:styleId="HTML"><w:name w:val="HTML Preformatted"/><w:pPr><w:tabs>' +
  Array.from({ length: 16 }, (_, i) => `<w:tab w:val="left" w:pos="${916 * (i + 1)}"/>`).join('') +
  '</w:tabs></w:pPr></w:style></w:styles>'
const IN_CODE = '<w:pPr><w:pStyle w:val="HTML"/></w:pPr>'
const OWN_STOPS = '<w:pPr><w:tabs><w:tab w:val="left" w:pos="3000"/></w:tabs></w:pPr>'
const TAB = '<w:r><w:tab/></w:r>'
const PTAB =
  '<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/><w:t>1</w:t></w:r>'

interface BoxXml {
  wrap?: string
  x?: number
  at?: string
  width?: number
  body?: string
  turned?: boolean
  text?: string
  /** put before the text */
  before?: string
}

const boxXml = (o: BoxXml = {}): string =>
  buildShapeParagraphXml({
    prst: 'rect',
    withTextbox: true,
    id: 42,
    widthEmu: (o.width ?? 100) * PX,
    heightEmu: 200 * PX,
  })
    .replace(
      /(<wp:positionH[^>]*>)[\s\S]*?(<\/wp:positionH>)/,
      `$1${o.at ?? `<wp:posOffset>${(o.x ?? 0) * PX}</wp:posOffset>`}$2`,
    )
    .replace(/<wp:wrapSquare[^>]*\/>/, o.wrap ?? '<wp:wrapSquare wrapText="bothSides"/>')
    .replace('<a:xfrm>', o.turned ? '<a:xfrm rot="5400000">' : '<a:xfrm>')
    .replace(
      /<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g,
      `<w:txbxContent><w:p>${o.before ?? ''}<w:r><w:t xml:space="preserve">${o.text ?? 'some code'}</w:t></w:r></w:p></w:txbxContent>`,
    )
    .replace('<wps:bodyPr anchor="ctr"/>', o.body ?? FITS)

/** tells what watches the box the sizes a browser would lay it out in */
let layout: (box: [number, number], column: number) => Promise<void>
class Watch {
  static all: Watch[] = []
  targets: Element[] = []
  constructor(readonly tell: (entries: unknown[]) => void) {
    Watch.all.push(this)
  }
  observe(el: Element) {
    this.targets.push(el)
    if (!el.classList.contains('doc-protected')) return
    layout = async ([inlineSize, blockSize], width) => {
      Object.defineProperty(el, 'offsetWidth', { value: width, configurable: true })
      this.tell(
        this.targets.map((target) => ({
          target,
          borderBoxSize: [{ inlineSize, blockSize }],
        })),
      )
      await new Promise((next) => requestAnimationFrame(next))
    }
  }
  disconnect() {}
}

let editor: Editor | null = null
async function open(o: BoxXml = {}) {
  vi.stubGlobal('ResizeObserver', Watch)
  const parsed = await parseDocx(await buildDocx({ bodyXml: boxXml(o) + BODY, stylesXml: STYLES }))
  editor = new Editor({
    element: document.body.appendChild(document.createElement('div')),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  return parsed
}
afterEach(() => {
  editor?.destroy()
  editor = null
  document.body.replaceChildren()
  vi.unstubAllGlobals()
})

const model = () => (editor!.state.doc.child(0).attrs.textboxes as TextboxDisplay[])[0]
const change = (next: TextboxDisplay) =>
  editor!.view.dispatch(
    editor!.state.tr.setNodeMarkup(0, undefined, {
      ...editor!.state.doc.child(0).attrs,
      textboxes: [next],
    }),
  )
const shown = (selector = '.doc-textbox') => editor!.view.dom.querySelector<HTMLElement>(selector)!
const fits = () => shown().classList.contains('doc-textbox-fits') && !shown().style.width

describe('a text box as wide as its longest line', () => {
  it.each([
    ['beside the text', {}],
    ['with rows of its own', { wrap: BAND }],
    ['saved as wide as the column', { width: 600 }],
    ['with tab stops in its style and no tab', { before: IN_CODE }],
    ['with tab stops of its own and no tab', { before: OWN_STOPS }],
    ['with a tab and no tab stops', { before: TAB }],
  ])('is drawn that way %s, and the document stays as it was', async (_name, o: BoxXml) => {
    const parsed = await open(o)
    expect(fits()).toBe(true)
    const before = editor!.state.doc
    await layout([300, 40], 602)
    expect(editor!.state.doc).toBe(before)
    expect(model().widthPx).toBe(o.width ?? 100)
    editor!.commands.insertContentAt(editor!.state.doc.content.size - 1, ' more')
    const plan = pmDocToSavePlan(editor!.getJSON() as PmNode, parsed.blocks)
    const { blocks } = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    expect(blocks[0].originalXml).toBe(parsed.blocks[0].originalXml)
    expect(blocks[1].originalXml).toContain('Body text more')
  })

  it.each([
    ['wraps its text', { body: '<wps:bodyPr wrap="square"><a:spAutoFit/></wps:bodyPr>' }],
    ['has a fixed size', { body: '<wps:bodyPr wrap="none"><a:noAutofit/></wps:bodyPr>' }],
    ['was turned', { turned: true }],
    ['stands in front of the text', { wrap: '<wp:wrapNone/>' }],
    ['has a tab and tab stops in its style', { before: IN_CODE + TAB }],
    ['has a tab and tab stops of its own', { before: OWN_STOPS + TAB }],
    [
      'has such a tab in a link',
      { before: `${IN_CODE}<w:hyperlink w:anchor="a">${TAB}</w:hyperlink>` },
    ],
    [
      'has such a tab in an insertion',
      { before: `${IN_CODE}<w:ins w:id="9" w:author="A">${TAB}</w:ins>` },
    ],
    [
      'has such a tab in a content control',
      { before: `${IN_CODE}<w:sdt><w:sdtContent>${TAB}</w:sdtContent></w:sdt>` },
    ],
    [
      'has such a tab in a field',
      { before: `${IN_CODE}<w:fldSimple w:instr=" TITLE ">${TAB}</w:fldSimple>` },
    ],
    [
      'has such a tab in a smart tag',
      { before: `${IN_CODE}<w:smartTag w:element="a">${TAB}</w:smartTag>` },
    ],
    ['has a tab to the margin', { before: PTAB }],
    ['is aligned to the right', { at: '<wp:align>right</wp:align>' }],
  ])('has its saved width when it %s', async (_name, o) => {
    await open(o)
    expect(shown().style.width).toBe('100px')
    expect(fits()).toBe(false)
  })

  it('has the width it is given', async () => {
    await open()
    const box = model()
    const size = (px: number) => ({ px, rel: null })
    for (const next of [
      boxWithSize(box, { w: size(150), h: size(90) }),
      boxWithSize(box, { w: size(150) }),
    ]) {
      change(next)
      expect(shown().style.width).toBe('150px')
    }
    change({ ...box, rotDeg: 90 })
    expect(shown().style.width).toBe('100px')
    editor!.commands.undo()
    expect(fits()).toBe(true)
    // the saved width is one to give it as well
    change(boxWithSize(box, { w: size(100) }))
    expect(shown().style.width).toBe('100px')
    editor!.commands.undo()
    change(withWrapFields(box, 'front'))
    expect(fits()).toBe(false)
  })

  it('keeps as many rows free as its text takes', async () => {
    await open({ wrap: BAND })
    const wrapper = shown('.doc-protected-textboxes')
    expect(wrapper.style.minHeight).toBe('200px')
    await layout([300, 40], 602)
    expect(wrapper.style.minHeight).toBe('40px')
    expect(wrapper.dataset.bands).toBe('0:40')
    change({ ...model(), fill: 'FFFF00' })
    expect(wrapper.style.minHeight).toBe('40px')
  })

  it('lets text beside it only where a word fits', async () => {
    await open()
    const gap = model().wrapGapPx
    await layout([300, 40], 602)
    expect(shown('.doc-textbox-side').style.marginRight).toBe(`${gap}px`)
    await layout([570, 40], 602)
    expect(shown('.doc-textbox-side').style.marginRight).toBe('32px')
    expect(shown('.doc-protected-textboxes').dataset.fills).toBe('top')
    await layout([300, 40], 602)
    expect(shown('.doc-protected-textboxes').dataset.fills).toBeUndefined()
    expect(shown('.doc-textbox-side').style.marginRight).toBe(`${gap}px`)
  })

  it('has the text on the side with more room, whatever width is saved', async () => {
    for (const width of [60, 500]) {
      await open({ x: 260, width })
      await layout([300, 40], 602)
      const side = shown('.doc-textbox-side')
      expect(side.style.cssFloat || side.style.float).toBe('right')
      expect(side.style.marginLeft).toBe(`${model().wrapDistPx!.l}px`)
      editor!.destroy()
    }
  })

  it('has its tabs measured again only where its lines wrap', async () => {
    await open({ before: '<w:r><w:tab/></w:r>' })
    const text = shown('.doc-textbox-editor')
    const measured = vi.spyOn(text.classList, 'add')
    const set = (el: Element, key: string, value: number) =>
      Object.defineProperty(el, key, { value, configurable: true })
    set(shown('.doc-protected-textboxes'), 'clientWidth', 602)
    const tabs = Watch.all.filter((watch) => watch.targets.includes(text))
    const measures = (width: number) => {
      set(shown(), 'offsetWidth', width)
      set(text, 'offsetWidth', width - 20)
      measured.mockClear()
      tabs.forEach((watch) => watch.tell([]))
      return measured.mock.calls.some(([name]) => name === 'doc-tabs-measuring')
    }
    expect([300, 310, 602, 310, 320].map(measures)).toEqual([true, false, true, true, false])
  })

  it('names no side for the text in the file when it is moved', async () => {
    const parsed = await open({ width: 60 })
    // in the right half as drawn, in the left half by its saved width
    const x = 220 * PX
    const { attrs } = editor!.state.doc.child(0)
    const textboxes = [{ ...model(), offsetXEmu: x }]
    editor!.view.dispatch(
      editor!.state.tr.setNodeMarkup(0, undefined, {
        ...attrs,
        textboxes,
        imageWrap: 'square-right',
        imageOffsetXEmu: x,
      }),
    )
    const plan = pmDocToSavePlan(editor!.getJSON() as PmNode, parsed.blocks)
    const { blocks } = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    expect(blocks[0].originalXml).toContain(`<wp:posOffset>${x}</wp:posOffset>`)
    expect(blocks[0].originalXml).toContain('wrapText="bothSides"')
  })

  it('takes no width for the spaces that end a line', async () => {
    await open({ text: 'some code   ' })
    expect(shown('.doc-line-end-space').textContent).toBe('   ')
  })
})
