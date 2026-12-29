// Inside a header, a footer or a text box the plain list toggles work while the
// galleries behind their arrows only act on the body: the arrow stays usable and
// opens a gallery whose picks are greyed.
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { computeFormatState } from '../src/renderer/components/ribbon-format-state'
import { Ribbon } from '../src/renderer/components/Ribbon'
import { LocaleProvider, setModuleLang, t } from '../src/renderer/i18n/locale'
import { ribbonProps } from './helpers/ribbon-props'

function makeEditor(text: string): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [{ type: 'docParagraph', content: [{ type: 'text', text }] }],
    },
  })
}

describe.each(['ribbonBullets', 'ribbonNumbering'] as const)('%s split button', (key) => {
  let editor: Editor
  let sub: Editor
  let root: Root
  let container: HTMLElement

  beforeEach(() => {
    editor = makeEditor('body')
    sub = makeEditor('header')
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
    ;(window as unknown as { desktop: unknown }).desktop = { onLanguageChanged: () => () => {} }
    setModuleLang('en')
  })

  afterEach(() => {
    act(() => root.unmount())
    container.remove()
    editor.destroy()
    sub.destroy()
    setModuleLang('zh')
  })

  function openGallery(inHeader: boolean) {
    const state = computeFormatState(editor)
    act(() =>
      root.render(
        createElement(LocaleProvider, {
          initial: 'en',
          children: createElement(
            Ribbon,
            ribbonProps(editor, inHeader ? { ...state, sub } : state),
          ),
        }),
      ),
    )
    const arrow = container.querySelector<HTMLButtonElement>(`.rb-caret[aria-label="${t(key)}"]`)!
    const main = arrow.parentElement!.querySelector<HTMLButtonElement>('.rb-icon')!
    expect(main.disabled).toBe(false)
    expect(arrow.disabled).toBe(false)
    expect(arrow.getAttribute('aria-expanded')).toBe('false')
    act(() => arrow.click())
    expect(arrow.getAttribute('aria-expanded')).toBe('true')
    return [...container.querySelectorAll<HTMLButtonElement>('.list-gallery button')]
  }

  it('opens with every pick greyed inside a header', () => {
    const picks = openGallery(true)
    expect(picks.length).toBeGreaterThan(5)
    expect(picks.filter((b) => !b.disabled)).toEqual([])
  })

  it('offers its presets in the body', () => {
    const cards = openGallery(false).filter((b) => b.classList.contains('list-gallery-card'))
    expect(cards.length).toBeGreaterThan(3)
    expect(cards.filter((b) => b.disabled)).toEqual([])
  })
})
