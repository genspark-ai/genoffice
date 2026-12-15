/**
 * AI proofread pass helpers (Review ▸ AI proofread / F7, flow P01-P05).
 *
 * The service reads one textblock at a time and returns whole-sentence
 * suggestions, and landing is deferred: runProofreadDetectPass only collects
 * ProofreadSuggestion rows, and the tracked revision authored
 * PROOFREAD_AUTHOR is created by landProofreadSuggestion when the user
 * accepts a row in the results list — applied with track mode on, so it
 * round-trips through w:ins/w:del like any other tracked change. Accepting
 * that revision later in the revision list is the plain tracked-change machinery: it
 * becomes body text, with no proofread logic and no feedback in it. The
 * legacy LLM path (runProofreadPass) still lands its reply directly. The
 * detect path never needs a OneDesk sign-in (flow X01).
 */
import type { Editor } from '@tiptap/core'
import type { Node } from '@tiptap/pm/model'
import { Mapping } from '@tiptap/pm/transform'
import { streamText, type AgentTransport } from '@onedesk/agent-core'
import type { AiSettings, ProofreadDetectResult } from '../../shared/ipc'
import { AI_PROVIDERS } from '../../shared/ipc'
import {
  detectEdits,
  errorTypeLabelKey,
  minimalEdits,
  proofreadLangHint,
} from '@onedesk/proofread-core'
import type { ProofreadErrorTypeKey, ProofreadFeedbackEdit } from '@onedesk/proofread-core'
import { TRACK_AUTHOR, collectRevisions } from './revisions'

/** the revision author for suggestions that land in the document (flow P03) */
export const PROOFREAD_AUTHOR = 'AI'

/** one-time acknowledgement that a whole-document pass reads the full text (flow P01) */
export const AI_PROOFREAD_ACK_KEY = 'docs-ai-proofread-ack'

/** Review tab's pro-mode switch: an accepted pass lands on a copy tab, not here (flow P06) */
export const AI_PROOFREAD_PRO_KEY = 'docs-ai-proofread-pro'

/** one-time acknowledgement that a pro-mode run creates a copy file to proofread
 *  (flow P06): asked once before the first copy lands on disk */
export const AI_PROOFREAD_COPY_ACK_KEY = 'docs-ai-proofread-copy-ack'

/** idle → running → review (all suggestions landed); stopped = interrupted (X02) */
export type ProofreadPhase = 'idle' | 'running' | 'stopped' | 'review' | 'unavailable'

/** what the AI panel shows for the pass; toast carries the already-translated line */
export interface ProofreadUiState {
  phase: ProofreadPhase
  done: number
  total: number
  toast: string | null
}

export interface ProofreadParagraph {
  from: number
  to: number
}

/**
 * Every non-empty textblock in document order — the paragraphs the pass walks.
 * Body and table cells only: header/footer and text-box sub-editors are
 * separate ProseMirror states and keep their own AI flows.
 */
export function collectProofreadParagraphs(
  doc: Node,
  range?: ProofreadParagraph | null,
): ProofreadParagraph[] {
  const out: ProofreadParagraph[] = []
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true
    const from = pos + 1
    const to = pos + node.nodeSize - 1
    const f = range ? Math.max(from, range.from) : from
    const t = range ? Math.min(to, range.to) : to
    if (t > f && doc.textBetween(f, t).trim() !== '') out.push({ from: f, to: t })
    return false
  })
  return out
}

export {
  detectEdits,
  errorTypeLabelKey,
  matchFeedbackEdit,
  minimalEdits,
  proofreadLangHint,
} from '@onedesk/proofread-core'
export type {
  ProofreadEdit,
  ProofreadErrorTypeKey,
  ProofreadFeedbackEdit,
} from '@onedesk/proofread-core'

/**
 * Whether a model service can answer without a sign-in (flow X01). Mirrors the
 * activeProvider() fallback: a custom or OpenAI-style provider is usable with
 * its own endpoint or key, and the OneDesk cloud only counts when logged in —
 * when it is not, the pass shows the settings row instead of running.
 */
export function proofreadConfigured(settings: AiSettings, loggedIn: boolean): boolean {
  // an explicitly configured proofread service always answers (flow X01)
  if (settings.proofread?.baseUrl?.trim()) return true
  const meta = AI_PROVIDERS.find((p) => p.id === settings.provider) ?? AI_PROVIDERS[0]
  if (meta.id === 'onedesk') return loggedIn
  const config = settings.providers?.[meta.id]
  if (!config) return false
  if (meta.needsBaseUrl) return Boolean(config.baseUrl?.trim())
  return Boolean(config.apiKey?.trim() && config.model.trim())
}

export interface ProofreadPassResult {
  /** stopped when the signal aborted before the last paragraph */
  status: 'done' | 'stopped'
  /** the paragraph to resume from (flow X02) */
  next: number
  /** paragraphs where at least one revision landed */
  applied: number
  /** model calls that returned nothing */
  errors: number
  /** carry into a resumed pass so stored paragraph positions stay valid */
  mapping: Mapping
  /** detect path only: the landed revisions remembered for accept/reject feedback */
  feedback?: ProofreadFeedbackEdit[]
}

export interface ProofreadPassOptions {
  editor: Editor
  paragraphs: ProofreadParagraph[]
  startIndex: number
  /** positions from an earlier pass, so a resume maps through its edits too */
  baseMapping?: Mapping
  transport: AgentTransport
  system: string
  signal: AbortSignal
  /** the paragraph counter, called after every paragraph settles */
  onProgress(done: number, total: number): void
}

/**
 * The reply is the corrected text; a code fence around it is tolerated.
 *
 * Leading blank lines are stripped because the inference chain's reasoning
 * split leaks its `\n\n` separator into the head of every reply (measured
 * 2026-11-25 on the gateway-backed model: `Reply with exactly: up` answers
 * with `'\n\nup'`). A paragraph's text never starts with a newline, so a
 * leading newline is never the correction — landing one would add a phantom
 * insertion at the paragraph start and a blank row to the folded edit list.
 */
export const extractText = (raw: string): { text: string } => ({
  text: raw
    .replace(/^(?:\r?\n)+/, '')
    .replace(/^```[a-zA-Z]*\r?\n?/, '')
    .replace(/\r?\n?```\s*$/, ''),
})

/**
 * Walks the paragraphs in order, asks the model for each one and lands every
 * suggestion as one tracked transaction authored by PROOFREAD_AUTHOR. Editing
 * later paragraphs shifts stored positions, so each paragraph's pair is mapped
 * through everything dispatched before it. An abort keeps every revision that
 * already landed (flow X02); a model that answers nothing is skipped.
 */
export async function runProofreadPass(opts: ProofreadPassOptions): Promise<ProofreadPassResult> {
  const { editor, paragraphs, signal } = opts
  const mapping = new Mapping()
  if (opts.baseMapping) mapping.appendMapping(opts.baseMapping)
  let next = opts.startIndex
  let applied = 0
  let errors = 0
  for (let i = opts.startIndex; i < paragraphs.length; i++) {
    if (signal.aborted) break
    next = i
    const para = paragraphs[i]
    const from = mapping.map(para.from)
    const to = mapping.map(para.to)
    const text = editor.state.doc.textBetween(from, to, '\u2029')
    if (text.trim() === '') {
      next = i + 1
      opts.onProgress(next, paragraphs.length)
      continue
    }
    const outcome = await streamText({
      transport: opts.transport,
      system: opts.system,
      user: text,
      signal,
      maxChars: Math.min(16000, Math.max(400, text.length * 2 + 80)),
      extract: extractText,
    })
    if (signal.aborted) break
    // a partial reply still carries what arrived; only an empty answer is a miss
    if (outcome.status === 'empty') {
      errors++
    } else {
      const edits = minimalEdits(text, outcome.text)
      if (edits.length > 0) {
        const tr = editor.state.tr
        // right-to-left so earlier offsets stay valid for every step in this tr
        for (let k = edits.length - 1; k >= 0; k--) {
          const e = edits[k]
          if (e.end > e.start) tr.delete(from + e.start, from + e.end)
          if (e.text) tr.insertText(e.text, from + e.start)
        }
        tr.setMeta(TRACK_AUTHOR, PROOFREAD_AUTHOR)
        editor.view.dispatch(tr)
        mapping.appendMapping(tr.mapping)
        applied++
      }
    }
    next = i + 1
    opts.onProgress(next, paragraphs.length)
  }
  return { status: signal.aborted ? 'stopped' : 'done', next, applied, errors, mapping }
}

/**
 * One collected suggestion from the detect service. Nothing is written to
 * the document while these are pending: the row shows `original` against
 * `correction`, and accepting it lands a tracked revision (flow P04/P05).
 * The paragraph positions and `paraText` are the scan-time snapshot; the
 * locator finds the text again at accept time, so editing meanwhile is
 * tolerated as long as the quoted span still exists.
 */
export interface ProofreadSuggestion {
  /** row key, unique within one session */
  id: number
  /** 1-based paragraph number for the row caption */
  paraIndex: number
  /** the paragraph's positions when the service saw it */
  paraFrom: number
  paraTo: number
  /** the paragraph text as the service saw it */
  paraText: string
  /** the reported span inside paraText */
  start: number
  end: number
  /** the span as the service quoted it; '' for a pure insertion */
  original: string
  /** the whole-sentence replacement the service proposes */
  correction: string
  /** the service's raw error object, echoed verbatim to /gec/feedback */
  error: unknown
  /** the language hint the service was called with */
  lang: string
  /** precomputed grammar/punctuation key for the row badge */
  typeKey: ProofreadErrorTypeKey
  /** the feedback record for /gec/feedback; `reported` flips once sent */
  feedback: ProofreadFeedbackEdit
  /** the user's decision once the row was worked through; the row stays in
   the list either way, and the other side's button stays live to flip it */
  decision?: 'accepted' | 'rejected'
  /** where an accepted landing sits in current positions: the text there at
   landing time and how many revisions it authored, so 拒绝 can undo exactly
   those or report the row stale, and the merged list can hide the landing's
   own 修订 entry while this row shows it */
  landed?: { from: number; to: number; text: string; revisions: number }
}

export interface ProofreadDetectPassOptions {
  editor: Editor
  paragraphs: ProofreadParagraph[]
  startIndex: number
  signal: AbortSignal
  /** one service call per paragraph; runs in the main process (CORS/CSP) */
  detect: (lang: string, text: string, signal: AbortSignal) => Promise<ProofreadDetectResult>
  /** first service failure (401/429/network) ends the pass; App shows the line */
  onFatal?: (error: string, status: number) => void
  /** every collected suggestion, in document order, as it is found */
  onSuggestion?: (s: ProofreadSuggestion) => void
  /** the paragraph counter, called after every paragraph settles */
  onProgress(done: number, total: number): void
}

export interface ProofreadDetectPassResult {
  /** 'stopped' when the signal aborted or a fatal service error ended the pass */
  status: 'done' | 'stopped'
  /** the paragraph to resume from (flow X02) */
  next: number
  /** suggestions collected; the document has not been touched by this pass */
  found: number
  /** service calls that failed */
  errors: number
}

/**
 * The same paragraph walk as runProofreadPass, but each paragraph goes to
 * the configured proofread service instead of the chat model, and nothing
 * lands: `detect` resolves with the service's raw error list, detectEdits
 * keeps the usable spans, and each one is reported through onSuggestion in
 * document order (flow P04). The document stays untouched — landing waits
 * for the user to accept a row, because the service quotes whole sentences
 * for the feedback loop and the user should confirm the suggestion before
 * anything shows as struck-through in their text. A failed call reports
 * once through onFatal and ends the pass so a resume can pick up after the
 * settings are fixed; an abort simply stops collecting, every suggestion
 * found so far stays in the list (flow X02).
 */
export async function runProofreadDetectPass(
  opts: ProofreadDetectPassOptions,
): Promise<ProofreadDetectPassResult> {
  const { editor, paragraphs, signal } = opts
  let next = opts.startIndex
  let found = 0
  let errors = 0
  let fatal = false
  for (let i = opts.startIndex; i < paragraphs.length; i++) {
    if (signal.aborted) break
    next = i
    const para = paragraphs[i]
    const text = editor.state.doc.textBetween(para.from, para.to, '\u2029')
    if (text.trim() === '') {
      next = i + 1
      opts.onProgress(next, paragraphs.length)
      continue
    }
    const lang = proofreadLangHint(text)
    const result = await opts.detect(lang, text, signal)
    if (signal.aborted) break
    if (!result.ok) {
      errors++
      if (!fatal) {
        fatal = true
        opts.onFatal?.(result.error ?? `HTTP ${result.status}`, result.status)
      }
      break
    }
    for (const e of detectEdits(text, result.errors ?? [])) {
      const raw = (typeof e.error === 'object' && e.error !== null ? e.error : {}) as {
        original?: unknown
        correction?: unknown
      }
      const original = typeof raw.original === 'string' ? raw.original : text.slice(e.start, e.end)
      const correction = typeof raw.correction === 'string' ? raw.correction : e.text
      found++
      opts.onSuggestion?.({
        id: found - 1,
        paraIndex: i + 1,
        paraFrom: para.from,
        paraTo: para.to,
        paraText: text,
        start: e.start,
        end: e.end,
        original,
        correction,
        error: e.error,
        lang,
        typeKey: errorTypeLabelKey(e.error),
        feedback: {
          error: e.error,
          original,
          correction,
          lang,
          paraText: text,
          from: para.from + e.start,
          to: para.from + e.end,
          reported: false,
        },
      })
    }
    next = i + 1
    opts.onProgress(next, paragraphs.length)
  }
  return { status: signal.aborted || fatal ? 'stopped' : 'done', next, found, errors }
}

/** occurrence of `probe` in `text` whose offset sits closest to `want` */
function indexOfNearest(text: string, probe: string, want: number): number {
  let best = -1
  let bestDist = Infinity
  for (let at = text.indexOf(probe); at >= 0; at = text.indexOf(probe, at + 1)) {
    const dist = Math.abs(at - want)
    if (dist < bestDist) {
      bestDist = dist
      best = at
    }
  }
  return best
}

/**
 * Where a suggestion's span lives in the current document, found by text
 * rather than by remembered offsets: earlier accepts and any user editing
 * may have moved everything since the scan. A textblock whose whole text
 * still equals the scanned paragraph wins — nearest to the remembered
 * position first — and the span is the occurrence of its original closest
 * to the remembered start. Failing that, the nearest block containing the
 * original is used. A pure insertion has no text to search for, so it needs
 * its paragraph to match exactly; identical text means the remembered
 * offset still holds. Null means stale: the caller keeps the row and says
 * why the suggestion could not land.
 */
export function locateProofreadLanding(
  doc: Node,
  s: ProofreadSuggestion,
): { from: number; to: number } | null {
  const blocks: { from: number; text: string }[] = []
  doc.descendants((n, p) => {
    if (!n.isTextblock) return true
    // p+1: paragraph text offsets start after the opening token, the same
    // content-start convention collectProofreadParagraphs stores in paraFrom
    blocks.push({ from: p + 1, text: n.textBetween(0, n.content.size, '\u2029') })
    return false
  })
  const nearest = (a: { from: number }, b: { from: number }) =>
    Math.abs(a.from - s.paraFrom) - Math.abs(b.from - s.paraFrom)
  if (!s.original) {
    const hit = blocks.filter((b) => b.text === s.paraText).sort(nearest)[0]
    return hit ? { from: hit.from + s.start, to: hit.from + s.start } : null
  }
  for (const b of blocks.filter((x) => x.text === s.paraText).sort(nearest)) {
    const at = indexOfNearest(b.text, s.original, s.start)
    if (at >= 0) return { from: b.from + at, to: b.from + at + s.original.length }
  }
  for (const b of blocks.filter((x) => x.text.includes(s.original)).sort(nearest)) {
    const at = indexOfNearest(b.text, s.original, s.start)
    if (at >= 0) return { from: b.from + at, to: b.from + at + s.original.length }
  }
  return null
}

/**
 * Land one accepted suggestion as one tracked transaction authored
 * PROOFREAD_AUTHOR: the located span is token-diffed against the whole-
 * sentence correction and only the differing islands are struck and
 * re-inserted — the minimal-edit rule, right-to-left so offsets stay valid.
 * Requires the document's track-changes mode to be on, which the proofread
 * pass guarantees while it runs. Returns the touched span in current doc
 * positions for the feedback record, or null when the suggestion is stale;
 * the record's paragraph coordinates are retargeted to where the edit
 * actually landed. A span that already reads the correction lands nothing
 * and reports its position unchanged.
 */
export function landProofreadSuggestion(
  editor: Editor,
  s: ProofreadSuggestion,
): { from: number; to: number } | null {
  const landed = locateProofreadLanding(editor.state.doc, s)
  if (!landed) return null
  const slice = editor.state.doc.textBetween(landed.from, landed.to, '')
  if (slice === s.correction) return retargetProofreadFeedback(editor, s, landed)
  const parts = minimalEdits(slice, s.correction)
  // the trailing-whitespace guard is the only silent miss: replace the span whole
  const islands = parts.length > 0 ? parts : [{ start: 0, end: slice.length, text: s.correction }]
  const tr = editor.state.tr
  // right-to-left so earlier offsets stay valid for every step in this tr
  for (let j = islands.length - 1; j >= 0; j--) {
    const r = islands[j]
    if (r.end > r.start) tr.delete(landed.from + r.start, landed.from + r.end)
    if (r.text) tr.insertText(r.text, landed.from + r.start)
  }
  if (!tr.docChanged) return retargetProofreadFeedback(editor, s, landed)
  tr.setMeta(TRACK_AUTHOR, PROOFREAD_AUTHOR)
  // the span must describe the FINAL document: the recorder re-inserts deleted
  // text in an appendTransaction after tr, so tr-mapped coordinates fall short
  // of the region the revisions occupy (zero-width or reversed for a replace,
  // missing the tail of an insert) and flipping a landed row back with reject
  // finds no revisions to reject. The revisions overlapping the region this
  // tr touched ARE the landing: the tr removed anything previously overlapping
  // it and pushed later revisions past its end.
  const lo = landed.from + Math.min(...islands.map((r) => r.start))
  const hi = landed.from + Math.max(...islands.map((r) => r.end))
  const inserted = islands.reduce((n, r) => n + r.text.length, 0)
  editor.view.dispatch(tr)
  return retargetProofreadFeedback(
    editor,
    s,
    revisionsInRegion(editor.state.doc, lo, hi + inserted) ?? {
      // tracking off: the tr applied bare, no revisions to union
      from: tr.mapping.map(lo, -1),
      to: tr.mapping.map(lo, -1) + inserted,
    },
  )
}

/** the union of the revisions overlapping region [lo, hi] of the doc, or null */
function revisionsInRegion(doc: Node, lo: number, hi: number): { from: number; to: number } | null {
  const inRegion = collectRevisions(doc).filter((r) => r.from < hi && r.to > lo)
  if (inRegion.length === 0) return null
  return {
    from: Math.min(...inRegion.map((r) => r.from)),
    to: Math.max(...inRegion.map((r) => r.to)),
  }
}

/** point the feedback record at the landed span in the current document */
function retargetProofreadFeedback(
  editor: Editor,
  s: ProofreadSuggestion,
  span: { from: number; to: number },
): { from: number; to: number } {
  const at = editor.state.doc.resolve(span.from)
  s.feedback.paraText = editor.state.doc.textBetween(at.start(), at.end(), '\u2029')
  s.feedback.from = span.from
  s.feedback.to = span.to
  return span
}
