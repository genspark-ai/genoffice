import type { EditorState } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import {
  captureHtmlParagraphs,
  captureStandaloneHtml,
  type HtmlExportOptions,
  type HtmlParagraphSlot,
} from '../html-export'
import { readNaturalModelWindow, type ModelFlowSource } from '../pagination-model'
import { cjkPunctShrinkPluginKey, isCjkShrinkCandidate } from './cjk-punct-shrink'
import { columnLayoutKey } from './column-layout'
import { tabStopPluginKey } from './decoration-extensions'
import { justifyShrinkPluginKey } from './justify-shrink'
import { measurementHost } from './model-viewport-session'

export type HtmlFlowFactory = (
  state: EditorState,
  host: HTMLElement,
  signal: AbortSignal,
  purpose?: 'output' | 'html-typography',
) => ModelFlowSource

/** Screen zoom, page-gap widgets and prior line-break decisions must not
 * determine the punctuation spacing embedded in a reflowable document. */
export async function exportWithNaturalTypography(
  view: EditorView,
  state: EditorState,
  options: HtmlExportOptions,
  createFlow: HtmlFlowFactory,
  signal: AbortSignal,
  editable: boolean,
  releaseBody?: () => void,
) {
  const elements = new Map<Element, HtmlParagraphSlot>()
  const targets: { block: number; pos: number; slot: HtmlParagraphSlot }[] = []
  state.doc.forEach((node, pos, block) => {
    const collect = (paragraph: typeof node, at: number) => {
      if (!paragraph.isTextblock) return true
      if (isCjkShrinkCandidate(paragraph)) {
        const el = view.nodeDOM(at)
        if (el instanceof HTMLElement) {
          const slot: HtmlParagraphSlot = {}
          elements.set(el, slot)
          targets.push({ block, pos: at, slot })
        }
      }
      return false
    }
    if (collect(node, pos)) node.descendants((inner, offset) => collect(inner, pos + 1 + offset))
  })
  const html = captureStandaloneHtml(view.dom, options, elements)
  elements.clear()
  if (!targets.length) return html()
  const scroller = view.dom.closest<HTMLElement>('.editor-scroll')!
  const host = view.dom.closest<HTMLElement>('.page-wrap')!
  const paper = measurementHost(host, scroller)
  paper.root.style.removeProperty('visibility')
  paper.host.contentEditable = String(editable)
  let source: ModelFlowSource | undefined
  try {
    // The strings and slots are now independent of the full projection. Keep
    // only this window on the paper while Chromium resolves its typography.
    releaseBody?.()
    signal.throwIfAborted()
    source = createFlow(state, paper.host, signal, 'html-typography')
    let target = 0
    for (let first = 0; target < targets.length;) {
      const { window, end } = await readNaturalModelWindow(source, first, true)
      const chunks = new Map<HTMLElement, HtmlParagraphSlot>()
      while (target < targets.length && targets[target].block < end) {
        const { pos, slot } = targets[target++]
        const el = window.view.nodeDOM(pos - window.sourceFrom)
        if (el instanceof HTMLElement) chunks.set(el, slot)
      }
      captureHtmlParagraphs(window.view.dom, chunks)
      first = end
    }
    signal.throwIfAborted()
    return html()
  } finally {
    try {
      source?.window.destroy()
    } finally {
      paper.root.remove()
    }
  }
}

/** Measurement installs these plugins after the unscaled paper and its column
 * widths exist. A live editor state's screen decorations must not be projected
 * alongside the freshly measured decorations. */
export function withoutScreenTypography(state: EditorState): EditorState {
  const measured = new Set(
    [cjkPunctShrinkPluginKey, justifyShrinkPluginKey, tabStopPluginKey, columnLayoutKey].map(
      (key) => key.get(state),
    ),
  )
  return state.reconfigure({ plugins: state.plugins.filter((plugin) => !measured.has(plugin)) })
}
