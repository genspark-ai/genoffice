/**
 * The Picture Format tab on a picture in a line of text: the Adjust and Crop
 * controls a picture block has, each running the block's command. Alignment is
 * the Home tab's, as in Word, and its buttons show where the picture stands.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { parseDocx } from '@genoffice/docx-engine'
import {
  buildDocx,
  IMAGE_PARAGRAPH_XML,
} from '../../../packages/docx-engine/tests/helpers/build-docx'
import { Ribbon } from '../src/renderer/components/Ribbon'
import { computeFormatState } from '../src/renderer/components/ribbon-format-state'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { t } from '../src/renderer/i18n/locale'
import { ribbonProps } from './helpers/ribbon-props'
;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const DRAWING_RUN = IMAGE_PARAGRAPH_XML.slice('<w:p>'.length, -'</w:p>'.length)
const AMONG_TEXT = `<w:p><w:r><w:t>before</w:t></w:r>${DRAWING_RUN}<w:r><w:t>after</w:t></w:r></w:p>`
const ALONE = `${IMAGE_PARAGRAPH_XML}<w:p><w:r><w:t>Text</w:t></w:r></w:p>`

let mounted: { editor: Editor; root: Root; container: HTMLElement } | null = null
afterEach(() => {
  if (!mounted) return
  act(() => mounted!.root.unmount())
  mounted.container.remove()
  mounted.editor.destroy()
  mounted = null
})

/** `runs` false records the commands the controls ask for without running them */
async function mount(bodyXml: string, name: string, runs = true) {
  const parsed = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  let pos = -1
  editor.state.doc.descendants((node, at) => {
    if (pos === -1 && node.type.name === name) pos = at
  })
  editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  const onCommand = vi.fn(
    runs ? ribbonProps(editor, computeFormatState(editor)).onCommand : undefined,
  )
  const render = () =>
    act(() =>
      root.render(
        createElement(Ribbon, { ...ribbonProps(editor, computeFormatState(editor)), onCommand }),
      ),
    )
  render()
  mounted = { editor, root, container }
  const tipped = (key: Parameters<typeof t>[0]) =>
    container.querySelector(`.ribbon-body [data-tip="${t(key)}"]`) as HTMLButtonElement | null
  const showHome = () => {
    const home = [...container.querySelectorAll<HTMLButtonElement>('.ribbon-tab')].find(
      (tab) => tab.textContent === t('ribbonTabHome'),
    )
    act(() => home!.click())
  }
  return { editor, pos, render, tipped, onCommand, showHome }
}

describe('Picture Format on a picture in a line of text', () => {
  it('shows Remove Background, Change Picture and Crop, each running its command', async () => {
    const { tipped, onCommand } = await mount(AMONG_TEXT, 'docInlineImage', false)
    for (const [tip, command] of [
      ['ribbonRemoveBgTip', ['picture-edit', 'cutout']],
      ['ribbonReplacePictureTip', ['picture-replace']],
      ['ribbonCropTip', ['picture-edit', 'crop']],
    ] as const) {
      const button = tipped(tip)
      expect(button, tip).not.toBeNull()
      expect(button!.disabled, tip).toBe(false)
      act(() => button!.click())
      expect(onCommand.mock.lastCall?.slice(0, command.length)).toEqual(command)
    }
  })

  it('greys them for a picture drawn from several, which takes no new bytes', async () => {
    const { editor, pos, render, tipped } = await mount(AMONG_TEXT, 'docInlineImage')
    const attrs = editor.state.doc.nodeAt(pos)!.attrs
    const tr = editor.state.tr.setNodeMarkup(pos, undefined, {
      ...attrs,
      layers: [{ dataUrl: attrs.dataUrl }],
    })
    editor.view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
    render()
    for (const tip of ['ribbonRemoveBgTip', 'ribbonReplacePictureTip', 'ribbonCropTip'] as const)
      expect(tipped(tip)!.disabled, tip).toBe(true)
  })

  it('aligns the paragraph from the Home tab, which shows where it stands', async () => {
    const { editor, render, tipped, showHome } = await mount(AMONG_TEXT, 'docInlineImage')
    expect(tipped('ribbonAlignLeftTip')).toBeNull()
    showHome()
    expect(tipped('ribbonAlignLeftTip')!.className).toContain('active')
    act(() => tipped('ribbonAlignCenterTip')!.click())
    expect(editor.state.doc.child(0).attrs.align).toBe('center')
    expect(editor.state.selection).toBeInstanceOf(NodeSelection)
    render()
    expect(tipped('ribbonAlignCenterTip')!.className).toContain('active')
    expect(tipped('ribbonAlignLeftTip')!.className).not.toContain('active')
  })
})

describe('Picture Format on a picture alone in its paragraph', () => {
  it('keeps its controls, and the Home tab shows and sets the alignment of its paragraph', async () => {
    const { editor, pos, render, tipped, showHome } = await mount(ALONE, 'docInlineImage')
    expect(editor.state.doc.child(0).type.name).toBe('docParagraph')
    for (const tip of ['ribbonRemoveBgTip', 'ribbonReplacePictureTip', 'ribbonCropTip'] as const)
      expect(tipped(tip)!.disabled, tip).toBe(false)
    expect(tipped('ribbonAlignRightTip')).toBeNull()
    showHome()
    expect(tipped('ribbonAlignLeftTip')!.className).toContain('active')
    act(() => tipped('ribbonAlignRightTip')!.click())
    expect(editor.state.doc.child(0).attrs.align).toBe('right')
    expect(editor.state.selection).toBeInstanceOf(NodeSelection)
    expect(editor.state.selection.from).toBe(pos)
    render()
    expect(tipped('ribbonAlignRightTip')!.className).toContain('active')
    expect(tipped('ribbonAlignLeftTip')!.className).not.toContain('active')
    act(() => tipped('ribbonAlignLeftTip')!.click())
    expect(editor.state.doc.child(0).attrs.align).toBeNull()
    render()
    expect(tipped('ribbonAlignLeftTip')!.className).toContain('active')
  })
})
