/**
 * While a header or footer is edited, a picture on a line of its own stays on
 * that line: the editor draws it between the paragraphs it holds, at the place
 * the closed strip draws it for the same text.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { createElement } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import type { HeaderFooter, HfImage, HfParagraph, SectionSettings } from '@genoffice/docx-engine'
import { HfContent } from '../src/renderer/components/HeaderFooterArea'
import { hfPictureLines, hfStripGeom, makeGapHfEl } from '../src/renderer/editor/hf-dom'
import {
  hfDocJson,
  hfDocPlaces,
  mountHfEditor,
  type HfEditorHandle,
} from '../src/renderer/editor/hf-editor'

const geom = hfStripGeom({
  pageWidth: 12240,
  pageHeight: 15840,
  marginLeft: 1440,
  marginRight: 1440,
  marginTop: 1440,
  marginBottom: 1440,
  headerDist: 720,
  footerDist: 720,
} as SectionSettings)
const para = (text: string): HfParagraph => ({ runs: [{ text }], spaceAfter: 120 })
const boxed = (text: string): HfParagraph => ({ ...para(text), boxAnchored: true })
const picture = (line: HfImage['line'], drawing = 0): HfImage => ({
  dataUrl: 'data:image/png;base64,AA==',
  widthPx: 160,
  heightPx: 80,
  hlinkDrawing: drawing,
  line,
})
const strip = (paras: HfParagraph[]): HeaderFooter => ({ text: '', paras })

const handles: HfEditorHandle[] = []
afterEach(() => {
  for (const h of handles.splice(0)) {
    if (!h.editor.isDestroyed) h.exit()
  }
})
function mount(value: HeaderFooter, images: HfImage[]) {
  const host = document.createElement('div')
  document.body.append(host)
  const handle = mountHfEditor(host, {
    value,
    pageNo: '1',
    pageTotal: '1',
    spellcheck: false,
    pictureLines: hfPictureLines(images).lines,
    onCommit: () => {},
    onExit: () => host.remove(),
  })
  handles.push(handle)
  return { host, handle, editor: handle.editor }
}

/** the lines top to bottom: the text of a paragraph, or how many pictures a picture line holds */
const kinds = (el: Element) =>
  Array.from(el.children)
    .filter((c) => !c.classList.contains('page-hf-obstacle'))
    .map((c) =>
      c.classList.contains('page-hf-picture-line')
        ? `pictures ${c.children.length}`
        : (c.textContent ?? '').trim(),
    )
const edited = (host: HTMLElement) => kinds(host.querySelector('.page-hf-editor')!)
const closed = (value: HeaderFooter, images: HfImage[]) =>
  kinds(makeGapHfEl({ kind: 'header', value, images, pageNo: 1, pageTotal: 1, geom }))
/** the caret at the end of the editor's paragraph `index` */
const caretAtEndOf = (editor: HfEditorHandle['editor'], index: number) => {
  let end = 0
  editor.state.doc.forEach((node, offset, i) => {
    if (i === index) end = offset + node.nodeSize - 1
  })
  editor.commands.setTextSelection(end)
}

describe('where the paragraphs of an edited strip stand in the strip', () => {
  it('the editable ones take their places, display-only ones keep theirs', () => {
    const base = strip([para('a'), boxed('in a box'), para('b')])
    const [a, b] = hfDocJson(base).content!
    const typed = { type: 'docParagraph', attrs: { hfIndex: null } }
    expect(hfDocPlaces([a, b], base)).toEqual([0, 2])
    // a paragraph typed after another shares its place, whether it is new or the half of a split
    expect(hfDocPlaces([a, b, typed], base)).toEqual([0, 2, 2])
    expect(hfDocPlaces([a, a, b], base)).toEqual([0, 0, 2])
    expect(hfDocPlaces([typed, a, b], base)).toEqual([0, 0, 2])
    // one taken out: the paragraphs after it move up and stay after the boxed one
    expect(hfDocPlaces([b], base)).toEqual([1])
    expect(hfDocPlaces([], base)).toEqual([])
  })
})

describe('pictures on lines of their own while their strip is edited', () => {
  it('stand between the paragraphs of the editor, where the closed strip draws them', () => {
    const value = strip([para('Line above'), para('Line under')])
    const images = [picture({ n: 0, before: 1, spaceAfter: 120 })]
    const { host } = mount(value, images)
    expect(edited(host)).toEqual(['Line above', 'pictures 1', 'Line under'])
    expect(edited(host)).toEqual(closed(value, images))
  })

  it('a line before the first paragraph and lines after the last keep their places and order', () => {
    const value = strip([para('Line above'), para('Line under')])
    const images = [
      picture({ n: 0, before: 0 }, 0),
      picture({ n: 1, before: 2 }, 1),
      picture({ n: 1, before: 2 }, 2),
      picture({ n: 2, before: 2 }, 3),
    ]
    const { host } = mount(value, images)
    expect(edited(host)).toEqual([
      'pictures 1',
      'Line above',
      'Line under',
      'pictures 2',
      'pictures 1',
    ])
    expect(edited(host)).toEqual(closed(value, images))
  })

  it('carries the spacing of its paragraph and what the picture is selected by', () => {
    const value = strip([para('Line above'), para('Line under')])
    const { host } = mount(value, [
      picture({ n: 0, before: 1, spaceBefore: 60, spaceAfter: 120 }, 4),
    ])
    const line = host.querySelector<HTMLElement>('.page-hf-editor > .page-hf-picture-line')!
    expect(line.style.marginTop).toBe('4px')
    expect(line.style.marginBottom).toBe('8px')
    expect(line.contentEditable).toBe('false')
    expect(line.querySelector<HTMLElement>('img')!.dataset.hfOwnDrawing).toBe('4')
  })

  it('follows the text as it is typed: edited and closed draw the same order', () => {
    const value = strip([para('Line above'), para('Line under')])
    const images = [picture({ n: 0, before: 1, spaceAfter: 120 })]
    const { host, handle, editor } = mount(value, images)
    const line = host.querySelector('.page-hf-editor > .page-hf-picture-line')

    // a paragraph more: the line keeps one paragraph before it
    caretAtEndOf(editor, 1)
    editor.chain().splitBlock().insertContent('Typed last').run()
    expect(edited(host)).toEqual(['Line above', 'pictures 1', 'Line under', 'Typed last'])
    expect(edited(host)).toEqual(closed(handle.changed()!, images))
    // the same element: a picture selected on it stays selected through the typing
    expect(host.querySelector('.page-hf-editor > .page-hf-picture-line')).toBe(line)

    // text typed in a paragraph moves no line
    caretAtEndOf(editor, 0)
    editor.commands.insertContent(' and more')
    expect(edited(host)).toEqual(['Line above and more', 'pictures 1', 'Line under', 'Typed last'])
    expect(edited(host)).toEqual(closed(handle.changed()!, images))
  })

  it('Enter at the end of the line above a picture: the new line stands above it too', () => {
    const value = strip([para('Line above'), para('Line under')])
    const images = [picture({ n: 0, before: 1, spaceAfter: 120 })]
    const { host, handle, editor } = mount(value, images)
    caretAtEndOf(editor, 0)
    editor.chain().splitBlock().insertContent('Typed').run()
    const order = ['Line above', 'Typed', 'pictures 1', 'Line under']
    expect(edited(host)).toEqual(order)
    const next = handle.changed()!
    expect(closed(next, images)).toEqual(order)
    expect(next.paras!.map((p) => p.samePlace)).toEqual([undefined, true, undefined])

    // opened again before a save: the same order, and one more line above the picture
    const again = mount(next, images)
    expect(edited(again.host)).toEqual(order)
    caretAtEndOf(again.editor, 1)
    again.editor.chain().splitBlock().insertContent('Typed too').run()
    expect(edited(again.host)).toEqual([
      'Line above',
      'Typed',
      'Typed too',
      'pictures 1',
      'Line under',
    ])
    expect(edited(again.host)).toEqual(closed(again.handle.changed()!, images))

    // taken back: the strip is the one it was
    editor.commands.undo()
    expect(edited(host)).toEqual(['Line above', 'pictures 1', 'Line under'])
    expect(handle.changed()).toBeNull()
  })

  it('Enter on the line of a floating drawing: what is typed there is no such line', () => {
    const line: HfParagraph = { runs: [], spaceAfter: 120, lineOnly: true, source: { at: '0' } }
    const images = [picture({ n: 0, before: 1 })]
    const { host, handle, editor } = mount(strip([line, para('Line under')]), images)
    caretAtEndOf(editor, 0)
    editor.commands.splitBlock()
    editor.commands.splitBlock()
    editor.commands.insertContent('Typed')
    expect(edited(host)).toEqual(['', '', 'Typed', 'pictures 1', 'Line under'])
    const next = handle.changed()!
    expect(edited(host)).toEqual(closed(next, images))
    // the blank one too is written on save, after the drawing's own paragraph
    expect(next.paras!.map((p) => [p.lineOnly, p.source, p.samePlace])).toEqual([
      [true, { at: '0' }, undefined],
      [undefined, { at: '0', half: 'after' }, true],
      [undefined, { at: '0', half: 'after' }, true],
      [undefined, undefined, undefined],
    ])
  })

  it('the first page draws the typed lines and the pictures in the same order', () => {
    const typed: HfParagraph = { ...para('Typed'), samePlace: true }
    const paras = [para('Line above'), typed, para('Line under'), typed]
    const images = [picture({ n: 0, before: 1 }, 0), picture({ n: 1, before: 2 }, 1)]
    const host = document.createElement('div')
    host.innerHTML = renderToStaticMarkup(
      createElement(HfContent, { kind: 'header', paras, images, display: (t: string) => t }),
    )
    const order = ['Line above', 'Typed', 'pictures 1', 'Line under', 'Typed', 'pictures 1']
    expect(kinds(host)).toEqual(order)
    expect(closed(strip(paras), images)).toEqual(order)
  })

  it('Enter at the start of the line under a picture: the new line stands under it', () => {
    const value = strip([para('Line above'), para('Line under')])
    const images = [picture({ n: 0, before: 1 })]
    const { host, handle, editor } = mount(value, images)
    editor.commands.setTextSelection(editor.state.doc.firstChild!.nodeSize + 1)
    editor.commands.splitBlock()
    expect(edited(host)).toEqual(['Line above', 'pictures 1', '', 'Line under'])
    expect(edited(host)).toEqual(closed(handle.changed()!, images))
  })

  it('one paragraph left: the line that had one before it follows it', () => {
    const value = strip([para('Line above'), para('Line under')])
    const images = [picture({ n: 0, before: 1 })]
    const { host, handle, editor } = mount(value, images)
    editor.commands.setTextSelection(editor.state.doc.firstChild!.nodeSize + 1)
    editor.commands.joinBackward()
    expect(edited(host)).toEqual(['Line aboveLine under', 'pictures 1'])
    expect(edited(host)).toEqual(closed(handle.changed()!, images))
  })

  it('a strip of a picture alone: the line stands above the paragraph typed into', () => {
    const images = [picture({ n: 0, before: 0 })]
    const { host } = mount({ text: '', paras: [] }, images)
    expect(edited(host)).toEqual(['pictures 1', ''])
  })

  it('an editor without picture lines draws none', () => {
    const { host } = mount(strip([para('Line above')]), [])
    expect(host.querySelector('.page-hf-picture-line')).toBeNull()
    expect(edited(host)).toEqual(['Line above'])
  })
})
