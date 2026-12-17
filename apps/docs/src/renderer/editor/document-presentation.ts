import type { Editor } from '@tiptap/core'
import type { Selection } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'

/** Positions exposed by the visible editing surface are in the full document. */
export interface DocumentPresentation {
  readonly dom: HTMLElement
  readonly editorView: Partial<Omit<EditorView, 'state' | 'updateState' | 'dispatch'>>
  boundsAt?(position: number): ReturnType<EditorView['coordsAtPos']> | undefined
  hitTest?(point: { left: number; top: number }): ReturnType<EditorView['posAtCoords']>
  scrollTo?(from: number, to: number): void
  select?(selection: Selection, centerCaret: boolean): void
  revealSelection?(selection: Selection, focus: boolean, align?: ScrollLogicalPosition): void
  focus(): void
}

/** Navigate in document coordinates, across paper and presentation boundaries. */
export function revealDocumentSelection(
  editor: Editor,
  selection: Selection,
  { focus = false, align = 'center' }: { focus?: boolean; align?: ScrollLogicalPosition } = {},
) {
  const { state, view } = editor
  if (selection.$from.doc !== state.doc) return
  const body = mountedDocumentPresentation(editor)
  if (body?.revealSelection) {
    body.revealSelection(selection, focus, align)
    return
  }
  view.dispatch(state.tr.setSelection(selection))
  const { node } = view.domAtPos(selection.from)
  const element = node instanceof Element ? node : node.parentElement
  element?.scrollIntoView({ block: align })
  if (focus) view.focus()
}

/** The page overview reads one completed layout of the full source document. */
export interface DocumentPageOverview {
  readonly pages: readonly { width: number; height: number }[]
  preview(
    index: number,
    target: HTMLElement,
    signal: AbortSignal,
  ): Promise<(() => void) | undefined>
  containing(positions: readonly number[], signal: AbortSignal): Promise<Set<number>>
  reveal(index: number, focus: boolean): void
}

const bodies = new WeakMap<Editor, DocumentPresentation>()
const languages = new WeakMap<Editor, string>()

export function mountedDocumentPresentation(editor: Editor) {
  return bodies.get(editor)
}

export function mountDocumentPresentation(editor: Editor, body: DocumentPresentation) {
  bodies.set(editor, body)
  if (languages.has(editor)) setBodyLanguage(editor, languages.get(editor))
  return () => {
    if (bodies.get(editor) === body) bodies.delete(editor)
  }
}

export function setBodyLanguage(editor: Editor, language?: string): void {
  languages.set(editor, language ?? '')
  const dom = bodies.get(editor)?.dom ?? ('dom' in editor.view ? editor.view.dom : undefined)
  if (language) dom?.setAttribute('lang', language)
  else dom?.removeAttribute('lang')
}
