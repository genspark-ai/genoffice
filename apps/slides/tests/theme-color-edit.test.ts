import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { HeuristicMetrics, layoutText, makeViewport } from '@genoffice/pptx-render'
import type { Paragraph } from '@genoffice/pptx-engine'
import type { ShapeRenderNode } from '@genoffice/pptx-render'
import { TextEditOverlay, markSelectionColorScheme } from '../src/renderer/TextEditOverlay'
import type { EditParagraph } from '../src/shared/ipc'

const vp = makeViewport({ cx: 12192000, cy: 6858000 }, 1280)
const roots: Array<{ root: Root; container: HTMLElement }> = []
const THEME = { scheme: 'accent1', lumMod: 60000, lumOff: 40000 }

function textNode(paragraphs: Paragraph[]): ShapeRenderNode {
  const { lines } = layoutText({
    body: { paragraphs, insets: { l: 0, t: 0, r: 0, b: 0 } },
    boxWidthPx: 900,
    boxHeightPx: 400,
    metrics: new HeuristicMetrics(),
    vp,
  })
  return {
    type: 'text',
    id: 'r1',
    sourceId: 's1',
    box: { x: 0, y: 0, w: 600, h: 60 },
    text: { lines },
  } as unknown as ShapeRenderNode
}

function mountEditor(onCommit: (paragraphs: EditParagraph[]) => void): HTMLElement {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  act(() =>
    root.render(
      createElement(TextEditOverlay, {
        node: textNode([{ runs: [{ text: 'Hello world', color: '#000000' }] }]),
        scale: 1,
        onCommit,
        onCancel: vi.fn(),
        onContextMenu: vi.fn(),
      }),
    ),
  )
  roots.push({ root, container })
  const editor = container.querySelector('.slide-text-editor') as HTMLElement
  editor.tabIndex = 0
  Object.defineProperty(editor, 'isContentEditable', { value: true })
  return editor
}

/** What foreColor leaves behind (jsdom has no execCommand): the word in a coloured span, selected. */
function recolorWord(editor: HTMLElement, word: string, hex: string): HTMLElement {
  editor.focus()
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT)
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    const text = n as Text
    const at = text.data.indexOf(word)
    if (at === -1) continue
    const range = document.createRange()
    range.setStart(text, at)
    range.setEnd(text, at + word.length)
    const span = document.createElement('span')
    span.style.color = hex
    range.surroundContents(span)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    const inner = document.createRange()
    inner.selectNodeContents(span)
    sel.addRange(inner)
    return span
  }
  throw new Error(`no editor text holds ${word}`)
}

const commitRuns = (
  editor: HTMLElement,
  onCommit: ReturnType<typeof vi.fn<(p: EditParagraph[]) => void>>,
) => {
  act(() => {
    editor.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
  })
  return (onCommit.mock.calls.at(-1)![0] as EditParagraph[]).flatMap((p) => p.runs)
}

afterEach(() => {
  for (const { root, container } of roots.splice(0)) {
    act(() => root.unmount())
    container.remove()
  }
  window.getSelection()?.removeAllRanges()
})

describe('a theme colour picked while editing text', () => {
  it('commits the picked words with their theme link', () => {
    const onCommit = vi.fn<(p: EditParagraph[]) => void>()
    const editor = mountEditor(onCommit)
    recolorWord(editor, 'world', '#8FAADC')
    markSelectionColorScheme('#8FAADC', THEME)
    const runs = commitRuns(editor, onCommit)
    expect(runs.find((r) => r.text.includes('world'))?.colorScheme).toEqual(THEME)
    expect(runs.find((r) => r.text.includes('Hello'))?.colorScheme).toBeUndefined()
  })

  it('a later plain colour on the same words drops the link', () => {
    const onCommit = vi.fn<(p: EditParagraph[]) => void>()
    const editor = mountEditor(onCommit)
    const span = recolorWord(editor, 'world', '#8FAADC')
    markSelectionColorScheme('#8FAADC', THEME)
    span.style.color = '#FF0000'
    const runs = commitRuns(editor, onCommit)
    const world = runs.find((r) => r.text.includes('world'))!
    expect(world.color).toBe('#FF0000')
    expect(world.colorScheme).toBeUndefined()
  })
})
