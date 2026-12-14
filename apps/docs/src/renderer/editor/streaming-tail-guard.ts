import { Extension, type Editor } from '@tiptap/core'
import { Plugin, type EditorState, type Transaction } from '@tiptap/pm/state'
import { PHASED_CONTENT_SETTLED_EVENT, isPhasedContentPending } from '../phased-content'

/** set on the transactions that append a streamed chunk */
export const PHASED_APPEND = 'phasedAppend'

/**
 * A phased open streams the document tail in behind the first screens. The
 * editor stays editable meanwhile; only the append boundary is off limits:
 * an edit inside or after the last mounted block would land in front of the
 * blocks still to come. Saves already wait for the full content.
 *
 * Refusing that position must not swallow the keystroke with it. A filtered
 * transaction leaves nothing behind — no state change, no undo step, nothing
 * on screen — so a character typed at the boundary simply disappeared and
 * Ctrl+Z had nothing to bring back. Typed text is therefore held here until
 * the tail has landed and then inserted as an ordinary, undoable edit at the
 * position it was typed. Everything else still goes through the guard as
 * before.
 */
export function touchesStreamingTail(tr: Transaction): boolean {
  if (!tr.docChanged || tr.getMeta(PHASED_APPEND)) return false
  const last = tr.before.lastChild
  const tailStart = tr.before.content.size - (last?.nodeSize ?? 0)
  let touches = false
  // only the first step's ranges are in `before` coordinates; a multi-step
  // transaction is judged on its earliest step (later steps build on it)
  tr.mapping.maps[0]?.forEach((_oldStart, oldEnd) => {
    if (oldEnd >= tailStart) touches = true
  })
  if (tr.mapping.maps.length === 0 && tr.steps.length > 0) touches = true
  return touches
}

/** text typed at the boundary while the tail was still streaming */
export interface HeldText {
  /** insertion point, remapped as later edits shift the document */
  at: number
  text: string
}

export const STREAMING_TAIL_INPUT_EVENT = 'docs-streaming-tail-input'
const heldByEditor = new WeakMap<Editor, HeldText>()

export function heldStreamingText(editor: Editor): HeldText | undefined {
  return heldByEditor.get(editor)
}

/** Native and paged input both submit full document positions here. */
export function bufferStreamingText(editor: Editor, from: number, to: number, text: string) {
  if (!isPhasedContentPending() || from !== to) return false
  if (!touchesStreamingTail(editor.state.tr.insertText(text, from, to))) return false
  const held = heldByEditor.get(editor)
  heldByEditor.set(editor, { at: from, text: held?.at === from ? held.text + text : text })
  document.dispatchEvent(new Event(STREAMING_TAIL_INPUT_EVENT))
  return true
}

export function insertStreamingText(state: EditorState, pending: HeldText): Transaction {
  return state.tr.insertText(pending.text, Math.min(pending.at, state.doc.content.size))
}

export function resumeStreamingText(editor: Editor): void {
  const pending = heldByEditor.get(editor)
  heldByEditor.delete(editor)
  if (pending && !editor.isDestroyed)
    editor.view.dispatch(insertStreamingText(editor.state, pending))
}

/**
 * True when a step replaces the whole document — a remount after a refused
 * chunk, or a different file. Typed text cannot survive one of those, and
 * replaying it would paste it into whatever document took its place. An
 * insert at the document start also has from = 0, so the step must reach the
 * end of the document it was applied to.
 */
function replacesWholeDocument(tr: Transaction): boolean {
  return tr.steps.some((step, i) => {
    const s = step as { from?: unknown; to?: unknown }
    return (
      typeof s.from === 'number' &&
      typeof s.to === 'number' &&
      s.from === 0 &&
      s.to >= tr.docs[i]!.content.size
    )
  })
}

export const StreamingTailGuardExtension = Extension.create({
  name: 'streamingTailGuard',
  addProseMirrorPlugins() {
    const owner = this.editor
    return [
      new Plugin({
        filterTransaction: (tr) => !isPhasedContentPending() || !touchesStreamingTail(tr),
        appendTransaction: (trs) => {
          const held = heldByEditor.get(owner)
          if (!held) return null
          for (const tr of trs) {
            if (!tr.docChanged) continue
            if (replacesWholeDocument(tr)) {
              heldByEditor.delete(owner)
              return null
            }
            // Appended body blocks are behind the held input.
            if (!tr.getMeta(PHASED_APPEND)) held.at = tr.mapping.map(held.at)
          }
          return null
        },
        props: {
          handleTextInput: (_view, from, to, text) => {
            if (!isPhasedContentPending()) {
              // A cancelled stream does not announce itself.
              resumeStreamingText(owner)
              return false
            }
            return bufferStreamingText(owner, from, to, text)
          },
        },
        view: () => {
          const onSettled = () => resumeStreamingText(owner)
          document.addEventListener(PHASED_CONTENT_SETTLED_EVENT, onSettled)
          return {
            destroy: () => document.removeEventListener(PHASED_CONTENT_SETTLED_EVENT, onSettled),
          }
        },
      }),
    ]
  },
})
