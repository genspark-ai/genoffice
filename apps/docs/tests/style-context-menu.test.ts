import { act, createElement, type RefObject } from 'react'
import { createRoot } from 'react-dom/client'
import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import type { StyleInfo } from '@genoffice/docx-engine'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { LocaleProvider, setModuleLang } from '../src/renderer/i18n/locale'
import type { RibbonFormatState } from '../src/renderer/components/ribbon-format-state'
import { StyleCardMenu, type StyleCardMenuHandle } from '../src/renderer/components/style-menu'

// LocaleProvider subscribes to the shell's language switch on mount
Object.assign(window, { desktop: { onLanguageChanged: () => () => undefined } })
setModuleLang('en')

function createEditor(): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs: { docxIndex: 0 },
          content: [{ type: 'text', text: 'Hello' }],
        },
      ],
    },
  })
}

const INFO: StyleInfo = {
  styleId: 'Heading1',
  name: 'heading 1',
  type: 'paragraph',
  builtIn: true,
  custom: false,
  isDefault: false,
  outlineLevel: 0,
} as StyleInfo

function render(canEdit: boolean) {
  const editor = createEditor()
  const ref: RefObject<StyleCardMenuHandle | null> = { current: null }
  const fs = { doc: editor.state.doc, sub: null, editable: canEdit } as RibbonFormatState
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  act(() =>
    root.render(
      createElement(LocaleProvider, {
        initial: 'en',
        children: createElement(StyleCardMenu, {
          ref,
          editor,
          styles: new Map([[INFO.styleId, INFO]]),
          builtIns: new Map(),
          fs,
          canEdit,
          pending: {},
          onUpsert: () => null,
          onNotice: () => {},
        }),
      }),
    ),
  )
  return {
    ref,
    editor,
    unmount: () => {
      act(() => root.unmount())
      container.remove()
      editor.destroy()
    },
  }
}

/** The ribbon's Quick Style cards show the Styles pane's menu, with no pane open. */
describe('Quick Style right-click menu (genoffice#3435)', () => {
  it('opens Modify… and the other style actions at the ribbon click position', () => {
    const { ref, unmount } = render(true)
    try {
      act(() => ref.current!.open(INFO, 120, 80))
      const menu = document.querySelector<HTMLElement>('.ctx-menu[role="menu"]')!
      expect(menu).not.toBeNull()
      expect([...menu.querySelectorAll('.ctx-label')].map((el) => el.textContent)).toContain(
        'Modify…',
      )
      expect(menu.style.left).toBe('120px')
      expect(menu.style.top).toBe('80px')
      expect(document.querySelector('.styles-pane')).toBeNull()
    } finally {
      unmount()
    }
  })

  it('does not open when editing is disabled', () => {
    const { ref, unmount } = render(false)
    try {
      act(() => ref.current!.open(INFO, 120, 80))
      expect(document.querySelector('.ctx-menu[role="menu"]')).toBeNull()
    } finally {
      unmount()
    }
  })
})
