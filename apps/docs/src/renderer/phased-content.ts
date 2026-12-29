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

/** dispatched on document once a streamed tail has fully landed */
export const PHASED_CONTENT_SETTLED_EVENT = 'genoffice:phased-content-settled'

/**
 * Dispatched on document while the tail streams, when what has landed so far
 * is due a measure. Left to the settled event alone, the shrink loops measured
 * the whole document in one task once the last chunk landed: ten seconds with
 * nothing answering on a 530-page document of tables.
 */
export const PHASED_CONTENT_LANDED_EVENT = 'genoffice:phased-content-landed'

/** a pass over what has landed costs a walk of the whole document on top of
 *  the new paragraphs: kept to a fraction of the streaming time */
const LANDED_MEASURE_GAP_MS = 400
const LANDED_MEASURE_DUTY = 2

/** blocks in the first synchronous mount: overfills the first screens at any zoom */
export const PHASE1_BLOCKS = 64
/** blocks appended per scheduled chunk while the tail streams in */
export const PHASE_CHUNK_BLOCKS = 256
/** documents at or below this many top-level blocks mount in one pass as before */
export const PHASED_MIN_BLOCKS = 192

/** bumping the token cancels the pending tail (its chunks become no-ops) */
let token = 0
let settled: Promise<void> = Promise.resolve()
/** clears the loading flag / resolves settled when a load is cancelled mid-stream */
let cancelPending: (() => void) | null = null
/** top-level blocks of the tail not appended yet (0 when no stream is pending) */
let remainingBlocks = 0

/** Resolves when the streaming tail has fully landed (immediately when none is pending). */
export function waitForFullContent(): Promise<void> {
  return settled
}

/** true while a phased open still has tail chunks to append */
export function isPhasedContentPending(): boolean {
  return cancelPending !== null
}

/** top-level blocks of the streaming tail not appended yet */
export function phasedContentRemaining(): number {
  return remainingBlocks
}

/** which phased open is streaming: a cancelled one never announces that it settled */
export function phasedStream(): number {
  return token
}

let measuringLanded = false

/** true while the tail streams, outside the passes the landed event asks for */
export function isPhasedMeasureHeld(): boolean {
  return cancelPending !== null && !measuringLanded
}

/** Any full content replacement outside the phased path must drop a pending tail. */
export function cancelPhasedContent(): void {
  token++
  cancelPending?.()
  cancelPending = null
  remainingBlocks = 0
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
  // ---- perf instrumentation (GOAL 22): schedule latency per chunk ----
  const tReq = performance.now()
  let tRaf1 = 0
  const fire = (): void => {
    if (done) return
    done = true
    clearTimeout(timer)
    cancelAnimationFrame(raf1)
    cancelAnimationFrame(raf2)
    if (typeof window !== 'undefined') {
      const rec = (window as unknown as { __streamSched?: Array<Record<string, number>> })
        .__streamSched
      rec?.push({
        raf1Ms: tRaf1 === 0 ? -1 : Math.round(tRaf1 - tReq),
        totalMs: Math.round(performance.now() - tReq),
        timerWon: tRaf1 === 0 ? 1 : 0,
      })
    }
    cb()
  }
  const raf1 = requestAnimationFrame(() => {
    tRaf1 = performance.now()
    raf2 = requestAnimationFrame(fire)
  })
  const timer = setTimeout(fire, PAINTED_FRAME_FALLBACK_MS)
}

export function setContentPhased(
  host: PhasedContentHost,
  pmDoc: PmNode,
  schedule: (cb: () => void) => void = nextPaintedFrame,
  now: () => number = () => performance.now(),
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
  remainingBlocks = Math.max(0, content.length - index)
  // ---- perf instrumentation (GOAL 22): per-chunk streaming breakdown,
  // dumped by e2e/perf-startup.spec.ts (streamChunks) ----
  const w = typeof window === 'undefined' ? null : (window as unknown as Record<string, unknown>)
  if (w) {
    w.__streamDebug = []
    w.__streamPasses = []
    w.__streamSched = []
    w.__woDiag = []
  }
  let lastEnd = now()
  const recordChunk = (tStart: number, tAppended: number, tMeasured: number) => {
    const rec = w?.__streamDebug as
      | Array<{ i: number; blocks: number; appendMs: number; measureMs: number; gapMs: number }>
      | undefined
    rec?.push({
      i: rec.length,
      blocks: index,
      appendMs: Math.round(tAppended - tStart),
      measureMs: Math.round(tMeasured - tAppended),
      gapMs: Math.round(tStart - lastEnd),
    })
    lastEnd = tMeasured
  }
  // ---------------------------------------------------------------------------
  // a refused chunk remounted the whole document: whatever the user typed
  // before is gone with it, and an undo must not bring the truncated
  // pre-remount document back
  let remounted = false
  let measuredAt = now()
  let measureMs = 0
  const measureLanded = () => {
    const start = now()
    if (start - measuredAt < Math.max(LANDED_MEASURE_GAP_MS, measureMs * LANDED_MEASURE_DUTY))
      return
    measuringLanded = true
    try {
      document.dispatchEvent(new Event(PHASED_CONTENT_LANDED_EVENT))
    } finally {
      measuringLanded = false
    }
    measuredAt = now()
    measureMs = measuredAt - start
  }
  const finish = () => {
    if (my !== token) return
    // still "pending" through the history reset: it re-creates the plugin
    // views, whose constructors would otherwise measure the whole document
    // once before the settled event asks for the same pass again
    if (!host.isDestroyed() && (remounted || !host.getDirty())) host.resetHistory()
    cancelPending = null
    remainingBlocks = 0
    host.setLoading(false)
    settle()
    if (typeof document !== 'undefined')
      document.dispatchEvent(new Event(PHASED_CONTENT_SETTLED_EVENT))
  }
  const appendChunk = () => {
    if (my !== token) return
    if (host.isDestroyed()) return finish()
    const tStart = now()
    const chunk = content.slice(index, index + PHASE_CHUNK_BLOCKS)
    index += chunk.length
    remainingBlocks = Math.max(0, content.length - index)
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
    const tAppended = now()
    if (index < content.length && typeof document !== 'undefined') measureLanded()
    const tMeasured = now()
    recordChunk(tStart, tAppended, tMeasured)
    if (index >= content.length) return finish()
    if (my === token) schedule(appendChunk)
  }
  schedule(appendChunk)
}
