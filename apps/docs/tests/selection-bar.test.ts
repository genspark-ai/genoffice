import { Editor } from '@tiptap/core'
import { expect, it, vi } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { installSelectionBar } from '../src/renderer/editor/selection-bar'

it.each([
  ['down', 298, 'mouseup'],
  ['up', 80, 'blur'],
] as const)('extends a margin drag %s at y=%i and stops on %s', (direction, clientY, end) => {
  const pane = document.createElement('div')
  pane.className = 'editor-scroll'
  pane.getBoundingClientRect = () => new DOMRect(0, 100, 400, 200)
  Object.defineProperty(pane, 'clientHeight', { value: 200 })
  const editor = new Editor({
    element: pane,
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: Array.from({ length: 40 }, () => ({
        type: 'docParagraph',
        content: [{ type: 'text', text: 'line' }],
      })),
    },
  })
  const { view } = editor
  // jsdom has no layout. Ten lines fit in the pane, starting at line 11.
  pane.scrollTop = 200
  view.dom.style.padding = '0px 40px'
  Object.defineProperty(view.dom, 'offsetWidth', { value: 400 })
  view.dom.getBoundingClientRect = () => new DOMRect(0, 100 - pane.scrollTop, 400, 800)
  vi.spyOn(view, 'posAtCoords').mockImplementation(({ left, top }) => {
    if (top < 100 || top >= 300) return null
    const row = Math.floor((top - 100 + pane.scrollTop) / 20)
    return { pos: row * 6 + (left < 200 ? 1 : 5), inside: -1 }
  })
  vi.useFakeTimers({ toFake: ['requestAnimationFrame', 'cancelAnimationFrame', 'performance'] })
  const dispose = installSelectionBar(editor)
  try {
    view.dom.dispatchEvent(new MouseEvent('mousedown', { clientX: 10, clientY: 190, buttons: 1 }))
    window.dispatchEvent(new MouseEvent('mousemove', { clientY, buttons: 1 }))
    const initial = editor.state.selection
    expect(initial.$head.index(0)).toBe(direction === 'down' ? 19 : 10)
    vi.advanceTimersByTime(120)
    const extended = editor.state.selection
    expect(extended.anchor).toBe(initial.anchor)
    if (direction === 'down') {
      expect(pane.scrollTop).toBeGreaterThan(200)
      expect(extended.$head.index(0)).toBeGreaterThan(19)
    } else {
      expect(pane.scrollTop).toBeLessThan(200)
      expect(extended.$head.index(0)).toBeLessThan(10)
    }
    window.dispatchEvent(new Event(end))
    const stopped = pane.scrollTop
    vi.advanceTimersByTime(120)
    expect(pane.scrollTop).toBe(stopped)
    expect(editor.state.selection.eq(extended)).toBe(true)
  } finally {
    dispose()
    vi.useRealTimers()
    editor.destroy()
  }
})
