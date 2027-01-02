import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { beforeEach, describe, expect, it, vi } from 'vitest'
import JSZip from 'jszip'
import {
  addElement,
  createBlankPptx,
  openPptx,
  savePptx,
  type OpenedPptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '@genoffice/pptx-ops'
import { buildRenderSlide, type ShapeRenderNode } from '@genoffice/pptx-render'
import { TextEditOverlay } from '../src/renderer/TextEditOverlay'

const TITLE =
  '<a:p><a:r><a:rPr lang="en-US" sz="2400" dirty="0"><a:solidFill><a:srgbClr val="1F2937"/>' +
  '</a:solidFill></a:rPr><a:t>Monday</a:t></a:r></a:p>'
const SMALL_GAP = '<a:p><a:endParaRPr lang="en-US" sz="600" dirty="0"/></a:p>'
// what the model does not hold (fontAlgn, the bullet resets) and what the editor does not
// show as it is in the file (a size between two steps, a space at the end of the line)
const LIST =
  '<a:p><a:pPr fontAlgn="base"><a:buClrTx/><a:buFontTx/><a:buChar char="–"/></a:pPr>' +
  '<a:r><a:rPr lang="en-US" sz="1867"/><a:t>Meet and greet </a:t></a:r></a:p>'
const PAGE =
  '<a:p><a:r><a:rPr lang="en-US"/><a:t>Page </a:t></a:r>' +
  '<a:fld id="{B5C3E2A1-7D4F-4E1B-9A60-3F2C8D10E955}" type="slidenum"><a:rPr lang="en-US" smtClean="0"/>' +
  '<a:t>1</a:t></a:fld></a:p>'
const LAST_LINE = '<a:p><a:endParaRPr lang="en-US" sz="4000"/></a:p>'

let opened: OpenedPptx

/** A text box with these paragraphs, read from a saved file */
async function openBox(...paragraphs: string[]): Promise<void> {
  const blank = await openPptx(await createBlankPptx())
  addElement(blank.deck.slides[0]!, {
    kind: 'textbox',
    offset: { x: 0, y: 0, cx: 6096000, cy: 3048000 },
    paragraphs: [{ runs: [{ text: 'x' }] }],
  })
  const zip = await JSZip.loadAsync(await savePptx(blank))
  const path = 'ppt/slides/slide1.xml'
  const xml = await zip.file(path)!.async('string')
  zip.file(path, xml.replace(/<a:p>[\s\S]*<\/a:p>/, paragraphs.join('')))
  opened = await openPptx(await zip.generateAsync({ type: 'uint8array' }))
}

/** Opens the box in the editor, changes its text and leaves it; what the editor commits is applied */
function edit(change: (editor: HTMLElement) => void): boolean {
  const { slides, size } = opened.deck
  const slide = buildRenderSlide(slides[0]!, size, { fitWidthPx: 1280 })
  const container = document.body.appendChild(document.createElement('div'))
  const root = createRoot(container)
  const onCommit = vi.fn()
  act(() =>
    root.render(
      createElement(TextEditOverlay, {
        node: slide.nodes[0] as ShapeRenderNode,
        scale: slide.scale,
        onCommit,
        onCancel: vi.fn(),
      }),
    ),
  )
  const editor = container.querySelector<HTMLElement>('.slide-text-editor')!
  change(editor)
  act(() => {
    editor.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
  })
  act(() => root.unmount())
  container.remove()
  if (!onCommit.mock.calls.length) return false
  const target = { slide: 0, el: slides[0]!.elements[0]!.id }
  const paragraphs = onCommit.mock.calls[0]![0]
  expect(runTxn(opened, { ops: [{ op: 'setText', target, paragraphs }] }).applied).toBe(true)
  return true
}

const retype = (from: string, to: string) => (editor: HTMLElement) => {
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT)
  for (let n = walker.nextNode(); n; n = walker.nextNode())
    if (n.textContent!.includes(from)) n.textContent = n.textContent!.replace(from, to)
}

/** The paragraphs of the box as they are in the saved file */
async function saved(): Promise<string[]> {
  const el = (await openPptx(await savePptx(opened))).deck.slides[0]!.elements[0]!
  return el.anchor.originalXml.match(/<a:p>[\s\S]*?<\/a:p>/g)!
}

describe('typing in one paragraph of a saved text box', () => {
  beforeEach(() => {
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  })

  it('leaves the other paragraphs as they are in the file', async () => {
    await openBox(TITLE, SMALL_GAP, LIST, PAGE, LAST_LINE)
    expect(edit(retype('Monday', 'Friday'))).toBe(true)
    const title = TITLE.replace('Monday', 'Friday')
    expect(await saved()).toEqual([title, SMALL_GAP, LIST, PAGE, LAST_LINE])
    // and again before the next save, in another paragraph
    expect(edit(retype('Friday', 'Sunday'))).toBe(true)
    expect((await saved()).slice(1)).toEqual([SMALL_GAP, LIST, PAGE, LAST_LINE])
  })

  it('keeps the last line, and all others, when its text is cleared', async () => {
    await openBox(TITLE, SMALL_GAP, LIST)
    const clear = (editor: HTMLElement) =>
      editor.children[2]!.replaceChildren(document.createElement('br'))
    expect(edit(clear)).toBe(true)
    const after = await saved()
    expect(after.slice(0, 2)).toEqual([TITLE, SMALL_GAP])
    expect(after.slice(2).map((p) => p.replace(/<[^>]*>/g, ''))).toEqual([''])
  })

  it('still drops a blank line typed at the end, and only that one', async () => {
    await openBox(TITLE, LAST_LINE)
    const enterAfter = (i: number) => (editor: HTMLElement) => {
      // Enter copies the paragraph's attributes onto the new one
      const added = editor.children[i]!.cloneNode() as HTMLElement
      added.append(document.createElement('br'))
      editor.children[i]!.after(added)
    }
    expect(edit(enterAfter(0))).toBe(false)
    expect(edit(enterAfter(1))).toBe(false)
    expect(
      edit((editor) => {
        enterAfter(1)(editor)
        retype('Monday', 'Friday')(editor)
      }),
    ).toBe(true)
    expect(await saved()).toEqual([TITLE.replace('Monday', 'Friday'), LAST_LINE])
  })
})
