// The "Selection only" pill beside the AI panel's scope chip (genspark-ai/genoffice#3161):
// shown only with a selection, off by default, toggled in place.
import { beforeAll, describe, expect, it } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { AiPanel } from '../src/renderer/ai/AiPanel'
import { t } from '../src/renderer/i18n/locale'
import { AI_PROVIDERS, type AiSettings } from '../src/shared/ipc'

const settings: AiSettings = {
  provider: 'anthropic',
  providers: Object.fromEntries(
    AI_PROVIDERS.map((p) => [p.id, { apiKey: '', model: p.defaultModel }]),
  ) as AiSettings['providers'],
}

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
          content: [{ type: 'text', text: 'Engineer with ten years of experience.' }],
        },
      ],
    },
  })
}

function mount(element: React.ReactElement): { container: HTMLElement; cleanup: () => void } {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root: Root = createRoot(container)
  act(() => root.render(element))
  return {
    container,
    cleanup: () => {
      act(() => root.unmount())
      container.remove()
    },
  }
}

const pill = (container: HTMLElement) =>
  Array.from(container.querySelectorAll<HTMLButtonElement>('.ai-scope-only-btn')).at(0) ?? null

beforeAll(() => {
  Element.prototype.scrollTo ??= () => {}
})

describe('Selection only pill', () => {
  it('appears with a selection, starts off and toggles', () => {
    const editor = createEditor()
    const { container, cleanup } = mount(
      createElement(AiPanel, { editor, blocks: [], settings, open: true }),
    )
    try {
      // no selection: no scope chip, no pill
      expect(pill(container)).toBeNull()

      act(() => {
        editor.view.dispatch(
          editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 1, 9)),
        )
      })
      const button = pill(container)
      expect(button).not.toBeNull()
      expect(button!.textContent).toBe(t('aiScopeOnly'))
      expect(button!.getAttribute('aria-pressed')).toBe('false')
      expect(button!.dataset.tip).toBe(t('aiScopeOnlyOffTitle'))

      act(() => button!.click())
      expect(pill(container)!.getAttribute('aria-pressed')).toBe('true')
      expect(pill(container)!.classList.contains('on')).toBe(true)
      expect(pill(container)!.dataset.tip).toBe(t('aiScopeOnlyOnTitle'))

      act(() => pill(container)!.click())
      expect(pill(container)!.getAttribute('aria-pressed')).toBe('false')
    } finally {
      cleanup()
      editor.destroy()
    }
  })
})
