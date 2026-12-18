// Home → Convert mirrors the PDF app's converter dropdown: one entry per
// export format, routed to the same handlers as the native File menu.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { computeFormatState } from '../src/renderer/components/ribbon-format-state'
import { Ribbon } from '../src/renderer/components/Ribbon'
import { t } from '../src/renderer/i18n/locale'
import { ribbonProps } from './helpers/ribbon-props'

describe('Home → Convert', () => {
  let editor: Editor
  let root: Root
  let container: HTMLElement
  const onConvert = vi.fn()

  beforeEach(() => {
    editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'hello' }] }],
      },
    })
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
  })

  afterEach(() => {
    act(() => root.unmount())
    container.remove()
    editor.destroy()
    onConvert.mockClear()
  })

  function render(hasDoc: boolean, props: Partial<Parameters<typeof Ribbon>[0]> = {}) {
    act(() =>
      root.render(
        createElement(Ribbon, {
          ...ribbonProps(editor, computeFormatState(editor)),
          hasDoc,
          onConvert,
          ...props,
        }),
      ),
    )
    return [...container.querySelectorAll<HTMLButtonElement>('button.rb-big')].find(
      (b) => b.textContent === t('ribbonConvert'),
    )!
  }

  it('opens a PDF submenu and routes its preview and conversion separately', () => {
    const btn = render(true)
    expect(btn.disabled).toBe(false)
    const title = t('ribbonConvertPdf').replace(/…$/, '')
    const openPdf = () => {
      act(() => btn.click())
      const items = [...container.querySelectorAll<HTMLButtonElement>('.file-menu [role=menuitem]')]
      expect(items.map((b) => b.textContent)).toEqual([
        `${title}›`,
        t('ribbonConvertHtml'),
        t('ribbonConvertMarkdown'),
        t('ribbonConvertImages'),
      ])
      expect(items[0].getAttribute('aria-haspopup')).toBe('menu')
      act(() => items[0].click())
      expect(container.querySelector('.file-submenu')?.getAttribute('aria-label')).toBe(title)
      expect(onConvert).toHaveBeenCalledTimes(0)
      const children = [...container.querySelectorAll<HTMLButtonElement>('.file-submenu button')]
      expect(children.map((b) => b.textContent)).toEqual([t('ribbonPbPreview'), t('ribbonConvert')])
      return children
    }
    const [preview] = openPdf()
    act(() => preview.click())
    expect(onConvert).toHaveBeenLastCalledWith('previewPdf')
    expect(container.querySelector('.file-menu')).toBeNull()
    onConvert.mockClear()
    const [, convert] = openPdf()
    act(() => convert.click())
    expect(onConvert).toHaveBeenLastCalledWith('pdf')
    expect(container.querySelector('.file-menu')).toBeNull()
  })

  it('keeps the full PDF command label when an SDK menu places it outside the submenu', () => {
    render(true, {
      embedded: true,
      fileMenuItems: [{ type: 'command', id: 'pdf', command: 'exportPdf' }],
    })
    act(() => container.querySelector<HTMLButtonElement>('.ribbon-tab-file')!.click())
    expect(container.querySelector('.file-menu [role=menuitem]')?.textContent).toBe(
      t('ribbonConvertPdf'),
    )
  })

  it('is disabled without a document', () => {
    expect(render(false).disabled).toBe(true)
  })
})
