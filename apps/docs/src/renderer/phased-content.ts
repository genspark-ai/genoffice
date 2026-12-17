import type { Transaction } from '@tiptap/pm/state'
import type { Editor } from '@tiptap/core'
import type { PmNode } from './editor/convert'

/**
 * Word-style progressive open for large documents.
 *
 * Mounting a 60-page document in one setContent keeps the "Opening…" screen up
 * until the whole ProseMirror DOM is built and laid out — the dominant share of
 * cold-open time. Instead, mount enough blocks to overfill the first screens,
 * let the browser paint them, then append the tail in frame-sized chunks while
 * the user already reads page 1 (the page count in the status bar grows as the
 * tail streams in, like Word's background pagination).
 *
 * While the tail streams the document is incomplete, so:
 * - the editor stays editable except at the append boundary (the streaming
 *   tail guard refuses edits in or after the last mounted block),
 * - saves must wait on waitForFullContent() — a mid-stream save would
 *   serialize, and write to disk, a truncated document,
 * - appends bypass undo history and restore the dirty flag, so streaming is
 *   not an edit; history resets once the tail lands unless the user edited
 *   meanwhile (their undo stack must survive).
 */
export interface PhasedContentHost {
  /** full replace (Tiptap setContent) */
  setContent(doc: PmNode): void
  /** append top-level nodes at the document end, outside undo history */
  appendNodes(nodes: PmNode[]): void
  isDestroyed(): boolean
  resetHistory(): void
  /** read-only + save-gate flag while the tail streams */
  setLoading(loading: boolean): void
  getDirty(): boolean
  setDirty(dirty: boolean): void
}

/** dispatched on document once a streamed tail has fully landed (layout
 *  measurers skip the tail's chunks and measure the whole document once) */
export const PHASED_CONTENT_SETTLED_EVENT = 'genoffice:phased-content-settled'

/** blocks in the first synchronous mount: overfills the first screens at any zoom */
export const PHASE1_BLOCKS = 64
/** blocks appended per scheduled chunk while the tail streams in */
export const PHASE_CHUNK_BLOCKS = 128
/** documents at or below this many top-level blocks mount in one pass as before */
export const PHASED_MIN_BLOCKS = 192

/** bumping the token cancels the pending tail (its chunks become no-ops) */
let token = 0
let settled: Promise<void> = Promise.resolve()
/** clears the loading flag / resolves settled when a load is cancelled mid-stream */
let cancelPending: (() => void) | null = null

/** Resolves when the streaming tail has fully landed (immediately when none is pending). */
export function waitForFullContent(): Promise<void> {
  return settled
}

/** true while a phased open still has tail chunks to append */
export function isPhasedContentPending(): boolean {
  return cancelPending !== null
}

/** Whole-document consumers observe source changes, including non-edit hydration. */
export function observeCompleteDocument(editor: Editor, changed: () => void): () => void {
  const onTransaction = ({ transaction }: { transaction: Transaction }) => {
    if (transaction.docChanged && !isPhasedContentPending()) changed()
  }
  editor.on('transaction', onTransaction)
  document.addEventListener(PHASED_CONTENT_SETTLED_EVENT, changed)
  return () => {
    editor.off('transaction', onTransaction)
    document.removeEventListener(PHASED_CONTENT_SETTLED_EVENT, changed)
  }
}

/** A committed opening may remain visible after a failure. Wake waiters
 * without advertising complete content in that case. */
export function beginContentHydration() {
  cancelPhasedContent()
  let settle!: () => void
  settled = new Promise<void>((resolve) => (settle = resolve))
  cancelPending = settle
  let failed = false
  return {
    complete() {
      if (failed || cancelPending !== settle) return
      cancelPending = null
      settle()
      document.dispatchEvent(new Event(PHASED_CONTENT_SETTLED_EVENT))
    },
    fail() {
      if (cancelPending !== settle) return
      failed = true
      settle()
    },
  }
}

/** Any full content replacement outside the phased path must drop a pending tail. */
export function cancelPhasedContent(): void {
  token++
  cancelPending?.()
  cancelPending = null
  settled = Promise.resolve()
}

/**
 * Double-rAF: the browser paints the previous mount between the two callbacks.
 * A timer races the frames: a background tab (a hidden shell view keeps
 * document.hidden false but is handed about one frame a second) would
 * otherwise stretch a long open into hours, one chunk per second.
 */
export const PAINTED_FRAME_FALLBACK_MS = 80
const nextPaintedFrame = (cb: () => void): void => {
  let done = false
  let raf2 = 0
  const fire = (): void => {
    if (done) return
    done = true
    clearTimeout(timer)
    cancelAnimationFrame(raf1)
    cancelAnimationFrame(raf2)
    cb()
  }
  const raf1 = requestAnimationFrame(() => {
    raf2 = requestAnimationFrame(fire)
  })
  const timer = setTimeout(fire, PAINTED_FRAME_FALLBACK_MS)
}

export function setContentPhased(
  host: PhasedContentHost,
  pmDoc: PmNode,
  schedule: (cb: () => void) => void = nextPaintedFrame,
): void {
  cancelPhasedContent()
  const content = pmDoc.content ?? []
  const my = ++token
  if (content.length <= PHASED_MIN_BLOCKS) {
    host.setContent(pmDoc)
    return
  }
  host.setContent({ ...pmDoc, content: content.slice(0, PHASE1_BLOCKS) })
  let settle!: () => void
  settled = new Promise<void>((resolve) => (settle = resolve))
  host.setLoading(true)
  cancelPending = () => {
    host.setLoading(false)
    settle()
  }
  let index = PHASE1_BLOCKS
  // a refused chunk remounted the whole document: whatever the user typed
  // before is gone with it, and an undo must not bring the truncated
  // pre-remount document back
  let remounted = false
  const finish = () => {
    if (my !== token) return
    // still "pending" through the history reset: it re-creates the plugin
    // views, whose constructors would otherwise measure the whole document
    // once before the settled event asks for the same pass again
    if (!host.isDestroyed() && (remounted || !host.getDirty())) host.resetHistory()
    cancelPending = null
    host.setLoading(false)
    settle()
    if (typeof document !== 'undefined')
      document.dispatchEvent(new Event(PHASED_CONTENT_SETTLED_EVENT))
  }
  const appendChunk = () => {
    if (my !== token) return
    if (host.isDestroyed()) return finish()
    const chunk = content.slice(index, index + PHASE_CHUNK_BLOCKS)
    index += chunk.length
    const wasDirty = host.getDirty()
    try {
      host.appendNodes(chunk)
    } catch {
      // a refused chunk falls back to the one-pass mount instead of leaving the file truncated
      remounted = true
      try {
        host.setContent(pmDoc)
      } catch {
        /* same failure as the one-pass path */
      }
      host.setDirty(wasDirty)
      return finish()
    }
    host.setDirty(wasDirty)
    if (index < content.length) schedule(appendChunk)
    else finish()
  }
  schedule(appendChunk)
}
