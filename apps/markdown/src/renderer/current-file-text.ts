import type { Editor } from '@tiptap/core'
import { isSourceMode, type TextMode } from '../shared/text-mode'
import { writeSourceText, type SourceTextFormat } from '../shared/source-text'
import type { DocEnvelope } from './markdown/docText'
import { serializeMarkdown, type MarkdownSourceSnapshot } from './markdown/roundtripSerializer'

export interface CurrentDocumentState {
  status: 'loading' | 'ready' | 'error'
  textMode: TextMode
  sourceText: string
  sourceFormat: SourceTextFormat
  editor: Editor | null
  /** Read via getter so any envelope update from flushPendingSource is observed. */
  getEnvelope: () => DocEnvelope
  bodyMarkdown: (editor: Editor) => string
  getOriginalSource?: () => MarkdownSourceSnapshot | undefined
  flushPendingSource?: () => void
}

/**
 * Serialize the live document exactly as a save would write it, or null while
 * the document is not yet ready.
 */
export function serializeCurrentDocument(state: CurrentDocumentState): string | null {
  if (state.status !== 'ready') return null
  if (isSourceMode(state.textMode)) {
    return writeSourceText(state.sourceText, state.sourceFormat)
  }
  const editor = state.editor
  if (!editor) return null
  state.flushPendingSource?.()
  return serializeMarkdown(
    state.getEnvelope(),
    editor.state.doc,
    () => state.bodyMarkdown(editor),
    state.getOriginalSource?.(),
  )
}
