import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { EditorState } from '@codemirror/state'
import { EditorView } from '@codemirror/view'
import { foldEffect, foldedRanges } from '@codemirror/language'
import {
  CM_LARGE_DOC_BYTES,
  CM_LARGE_DOC_HYSTERESIS,
  base64Decorations,
  base64FoldExtension,
  effectiveDocLength,
  isLargeDoc,
  refreshBase64Decorations,
} from '../src/renderer/source/cm-perf'
import {
  SourceEditor,
  type SourceEditorHandle,
  type SourceRange,
} from '../src/renderer/source/SourceEditor'
import { LocaleProvider, t } from '../src/renderer/i18n/locale'
import { zh } from '../src/renderer/i18n/app/zh'
import { en } from '../src/renderer/i18n/app/en'
import { ko } from '../src/renderer/i18n/app/ko'
import type { Lang } from '@genoffice/i18n'

beforeEach(() => vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true))

const views: EditorView[] = []
const cleanups: Array<() => void> = []

afterEach(() => {
  while (views.length > 0) views.pop()!.destroy()
  cleanups.splice(0).forEach((cleanup) => cleanup())
  vi.unstubAllGlobals()
})

function mount(element: React.ReactElement): { container: HTMLElement; root: Root } {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  act(() => root.render(element))
  cleanups.push(() => {
    act(() => root.unmount())
    container.remove()
  })
  return { container, root }
}

function collectBase64Ranges(state: EditorState): Array<[number, number]> {
  const deco = state.field(base64Decorations)
  const ranges: Array<[number, number]> = []
  deco.between(0, state.doc.length, (from, to) => {
    ranges.push([from, to])
  })
  return ranges
}

describe('HTML source editor performance and correctness', () => {
  it('collapses base64 payloads (>= 256 chars) without altering offsets and rescans on edit/deletion', () => {
    const exact256 = 'A'.repeat(256)
    const src = `;base64,${exact256}`
    const state = EditorState.create({
      doc: src,
      extensions: [base64FoldExtension()],
    })
    expect(state.doc.toString()).toBe(src)
    const ranges = collectBase64Ranges(state)
    expect(ranges).toHaveLength(1)
    expect(src.slice(ranges[0]![0], ranges[0]![1])).toBe(exact256)

    // Deleting the ;base64, marker must clear the decoration instead of leaving a stale badge
    const deleted = state.update({ changes: { from: 0, to: 8, insert: '' } }).state
    expect(collectBase64Ranges(deleted)).toHaveLength(0)

    // Shrinking the payload below 256 chars must also clear the decoration
    const shrunk = state.update({ changes: { from: 8, to: 108, insert: '' } }).state
    expect(collectBase64Ranges(shrunk)).toHaveLength(0)
  })

  it('renders base64 badge text and tooltip through i18n and updates on language change', () => {
    const b64 = 'B'.repeat(400)
    const src = `<p>Before</p><img src="data:image/png;base64,${b64}"><p>After</p>`
    const host = document.createElement('div')
    document.body.appendChild(host)
    cleanups.push(() => host.remove())

    const view = new EditorView({
      parent: host,
      state: EditorState.create({
        doc: src,
        extensions: [base64FoldExtension()],
      }),
    })
    views.push(view)

    const badge = host.querySelector('.cm-base64-badge') as HTMLElement | null
    expect(badge).not.toBeNull()
    // Default moduleLang is 'zh': must use translated strings, not hard-coded English
    expect(badge!.textContent).toBe(t('base64Badge', { size: '1 KB' }))
    expect(badge!.textContent).toBe(zh.base64Badge.replace('{size}', '1 KB'))
    expect(badge!.getAttribute('title')).toBe(zh.base64Tooltip.replace('{size}', '1 KB'))
    expect(badge!.getAttribute('title')).not.toBe(en.base64Tooltip.replace('{size}', '1 KB'))

    // Live language switch via LocaleProvider updates the rendered badge
    let onLangChange: ((next: Lang) => void) | null = null
    vi.stubGlobal('htmlApi', {
      onLanguageChanged: (cb: (next: Lang) => void) => {
        onLangChange = cb
        return () => {
          onLangChange = null
        }
      },
    })
    const ref = { current: null as SourceEditorHandle | null }
    const { container } = mount(
      createElement(
        LocaleProvider,
        { initial: 'en' },
        createElement(SourceEditor, {
          ref,
          className: 'source-editor',
          initialText: src,
          onChange: () => {},
          onCursor: () => {},
        }),
      ),
    )

    const enBadge = container.querySelector('.cm-base64-badge') as HTMLElement | null
    expect(enBadge).not.toBeNull()
    expect(enBadge!.textContent).toBe(en.base64Badge.replace('{size}', '1 KB'))
    expect(enBadge!.getAttribute('title')).toBe(en.base64Tooltip.replace('{size}', '1 KB'))

    act(() => {
      onLangChange?.('ko')
    })
    const koBadge = container.querySelector('.cm-base64-badge') as HTMLElement | null
    expect(koBadge).not.toBeNull()
    expect(koBadge!.textContent).toBe(ko.base64Badge.replace('{size}', '1 KB'))
    expect(koBadge!.getAttribute('title')).toBe(ko.base64Tooltip.replace('{size}', '1 KB'))

    // Direct refreshBase64Decorations effect also picks up the current language
    view.dispatch({ effects: refreshBase64Decorations.of(null) })
    expect(host.querySelector('.cm-base64-badge')?.textContent).toBe(
      ko.base64Badge.replace('{size}', '1 KB'),
    )
  })

  it('defers heavy extensions and base64 folding when visible={false} and switches to large-doc mode at CM_LARGE_DOC_BYTES', async () => {
    const ref = { current: null as SourceEditorHandle | null }
    const b64 = 'C'.repeat(400)
    const smallDoc = `<div>\n  <img src="data:image/png;base64,${b64}">\n</div>`
    const props = {
      ref,
      className: 'source-editor',
      initialText: smallDoc,
      onChange: () => {},
      onCursor: () => {},
    }

    const { container, root } = mount(createElement(SourceEditor, { ...props, visible: false }))
    expect(container.querySelector('.cm-foldGutter')).toBeNull()
    expect(container.querySelector('.cm-base64-badge')).toBeNull()

    // Revealing the source pane enables full HTML/chrome extensions and base64 folding
    act(() => {
      root.render(createElement(SourceEditor, { ...props, visible: true }))
    })
    expect(container.querySelector('.cm-foldGutter')).not.toBeNull()
    expect(container.querySelector('.cm-base64-badge')).not.toBeNull()

    // Growing past CM_LARGE_DOC_BYTES switches to large-document mode (drops foldGutter, keeps base64 folding)
    const largeDoc = `<div class="big">\n<img src="data:image/png;base64,${b64}">\n${'<p>line</p>\n'.repeat(Math.ceil(CM_LARGE_DOC_BYTES / 12))}\n</div>`
    act(() => {
      ref.current?.setDoc(largeDoc)
    })
    await act(async () => {
      await Promise.resolve()
    })
    expect(container.querySelector('.cm-foldGutter')).toBeNull()
    expect(container.querySelector('.cm-base64-badge')).not.toBeNull()

    // Shrinking back below CM_LARGE_DOC_BYTES restores full extensions
    act(() => {
      ref.current?.setDoc(smallDoc)
    })
    await act(async () => {
      await Promise.resolve()
    })
    expect(container.querySelector('.cm-foldGutter')).not.toBeNull()
  })

  it('preserves undo cleanly after setDoc adopts save-time image rewrites', () => {
    const ref = { current: null as SourceEditorHandle | null }
    const initial = '<p>Hello</p><img src="data:image/png;base64,AAAA">'
    const changes: string[] = []
    mount(
      createElement(SourceEditor, {
        ref,
        className: 'source-editor',
        initialText: initial,
        onChange: (next) => changes.push(next),
        onCursor: () => {},
      }),
    )

    // Simulate a user edit (Hello -> World)
    act(() => {
      ref.current?.applyPatches([{ from: 3, to: 8, text: 'World' }], false)
    })
    expect(ref.current?.canUndo()).toBe(true)

    // Simulate doSave adopting an image rewrite via setDoc
    const adopted = '<p>World</p><img src="assets/img.png">'
    act(() => {
      ref.current?.setDoc(adopted)
    })
    expect(ref.current?.canUndo()).toBe(true)

    // Undo must cleanly restore the prior state without corrupting/appending text
    act(() => {
      while (ref.current?.canUndo()) {
        if (!ref.current.undo()) break
      }
    })
    expect(changes.at(-1)).toBe(initial)
    expect(changes.at(-1)).not.toContain('assets/img.pngHello')
  })

  it('measures the large-document threshold without folded base64 payloads', () => {
    const b64 = 'D'.repeat(250_000)
    const markup = '<p>line</p>\n'.repeat(5_000)
    const doc = `<img src="data:image/png;base64,${b64}">\n${markup}`
    expect(doc.length).toBeGreaterThan(CM_LARGE_DOC_BYTES)
    const state = EditorState.create({ doc, extensions: [base64FoldExtension()] })
    expect(effectiveDocLength(state)).toBe(doc.length - b64.length)
    expect(isLargeDoc(state)).toBe(false)

    const { container } = mount(
      createElement(SourceEditor, {
        className: 'source-editor',
        initialText: doc,
        onChange: () => {},
        onCursor: () => {},
      }),
    )
    expect(container.querySelector('.cm-foldGutter')).not.toBeNull()
  })

  it('does not leave large-document mode until the document is clearly smaller', () => {
    const at = (n: number) => EditorState.create({ doc: 'x'.repeat(n) })
    const justBelow = at(CM_LARGE_DOC_BYTES - 1)
    expect(isLargeDoc(justBelow)).toBe(false)
    expect(isLargeDoc(justBelow, true)).toBe(true)
    expect(isLargeDoc(at(CM_LARGE_DOC_BYTES - CM_LARGE_DOC_HYSTERESIS - 1), true)).toBe(false)
  })

  it('keeps folds across hiding and re-showing the source pane', () => {
    const doc = '<div>\n  <p>a</p>\n  <p>b</p>\n</div>\n'
    const props = {
      className: 'source-editor',
      initialText: doc,
      onChange: () => {},
      onCursor: () => {},
    }
    const { container, root } = mount(createElement(SourceEditor, { ...props, visible: true }))
    const view = EditorView.findFromDOM(container.querySelector('.cm-editor') as HTMLElement)!
    act(() => view.dispatch({ effects: foldEffect.of({ from: 5, to: doc.indexOf('</div>') - 1 }) }))
    expect(foldedRanges(view.state).size).toBe(1)

    act(() => root.render(createElement(SourceEditor, { ...props, visible: false })))
    act(() => root.render(createElement(SourceEditor, { ...props, visible: true })))
    expect(container.querySelector('.cm-foldGutter')).not.toBeNull()
    expect(foldedRanges(view.state).size).toBe(1)
  })

  it('withholds the text that was selected when the menu opened, even if the document moved', () => {
    const ref = { current: null as SourceEditorHandle | null }
    const redacted: SourceRange[] = []
    const doc = '<p>secret-token</p>'
    const { container } = mount(
      createElement(SourceEditor, {
        ref,
        className: 'source-editor',
        initialText: doc,
        onChange: () => {},
        onCursor: () => {},
        onRedact: (range: SourceRange) => redacted.push(range),
      }),
    )
    const from = doc.indexOf('secret')
    const to = from + 'secret-token'.length
    act(() => ref.current?.revealRange(from, to, false))
    const host = container.querySelector('.source-editor') as HTMLElement
    act(() => {
      host.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, clientX: 10, clientY: 10 }))
    })
    act(() => {
      ref.current?.applyPatches([{ from: 0, to: 0, text: '<h1>x</h1>' }], false)
    })
    act(() => (container.querySelector('.source-ctx-item') as HTMLElement).click())
    expect(redacted).toEqual([{ from, to, text: 'secret-token' }])
  })
})
