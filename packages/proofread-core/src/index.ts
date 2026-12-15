/**
 * @onedesk/proofread-core — the proofread pass's editor-agnostic half:
 * span mapping, minimal-diff landing, language hints, error-type buckets,
 * feedback matching, and the gec/detect wire types shared by the docs and pdf
 * apps. Everything here is a pure function over strings and plain objects —
 * no ProseMirror, no Electron, no network — so both apps land their own kind
 * of suggestion (tracked revisions in Word, PDF annotations) on one algorithm.
 */

/** one character-level replacement; positions are relative to the paragraph text */
export interface ProofreadEdit {
  start: number
  end: number
  text: string
  /** the detect service's raw error this edit came from (LLM path: absent) */
  error?: unknown
}

/** CJK chars stand alone; Latin/digit runs, whitespace and punctuation stay in one token */
function tokenize(s: string): { t: string; s: number; e: number }[] {
  const out: { t: string; s: number; e: number }[] = []
  const re =
    /[\u2E80-\u9FFF\u3040-\u30FF\uAC00-\uD7AF]|[A-Za-z0-9]+(?:['’\-_.][A-Za-z0-9]+)*|\s+|[^\sA-Za-z0-9\u2E80-\u9FFF\u3040-\u30FF\uAC00-\uD7AF]+/g
  let m: RegExpExecArray | null
  while ((m = re.exec(s)) !== null) out.push({ t: m[0], s: m.index, e: m.index + m[0].length })
  return out
}

/** above this many tokens in either middle, one replace of the whole middle */
const LCS_TOKEN_CAP = 1200

/**
 * The character edits that turn `a` into exactly `b`: trim the common prefix
 * and suffix, then token-LCS the middles so equal islands stay untouched.
 * Applying the edits right-to-left reproduces `b` verbatim.
 */
export function minimalEdits(a: string, b: string): ProofreadEdit[] {
  if (a === b) return []
  // a trailing newline the model adds is not an edit
  if (a.replace(/\s+$/, '') === b.replace(/\s+$/, '')) return []
  let p = 0
  while (p < a.length && p < b.length && a[p] === b[p]) p++
  let sa = a.length
  let sb = b.length
  while (sa > p && sb > p && a[sa - 1] === b[sb - 1]) {
    sa--
    sb--
  }
  const at = tokenize(a.slice(p, sa))
  const bt = tokenize(b.slice(p, sb))
  const n = at.length
  const m = bt.length
  if (n === 0 || m === 0 || n > LCS_TOKEN_CAP || m > LCS_TOKEN_CAP)
    return [{ start: p, end: sa, text: b.slice(p, sb) }]
  const w = m + 1
  const dp = new Uint16Array((n + 1) * w)
  for (let i = n - 1; i >= 0; i--)
    for (let j = m - 1; j >= 0; j--)
      dp[i * w + j] =
        at[i].t === bt[j].t
          ? dp[(i + 1) * w + j + 1] + 1
          : Math.max(dp[(i + 1) * w + j], dp[i * w + j + 1])
  const matches: [number, number][] = []
  {
    let i = 0
    let j = 0
    while (i < n && j < m) {
      if (at[i].t === bt[j].t) {
        matches.push([i, j])
        i++
        j++
      } else if (dp[(i + 1) * w + j] >= dp[i * w + j + 1]) i++
      else j++
    }
  }
  const edits: ProofreadEdit[] = []
  let ai = p
  let bi = p
  for (const [ta, tb] of matches) {
    const aStart = p + at[ta].s
    const bStart = p + bt[tb].s
    // the a-side check alone drops pure insertions: the old side stays put
    // while the new side advances, so either side moving is an edit
    if (aStart > ai || bStart > bi)
      edits.push({ start: ai, end: aStart, text: b.slice(bi, bStart) })
    ai = p + at[ta].e
    bi = p + bt[tb].e
  }
  if (sa > ai || sb > bi) edits.push({ start: ai, end: sa, text: b.slice(bi, sb) })
  return edits
}

/** rough service language for one paragraph: kana reads Japanese, Han reads
 *  Chinese, a Latin letter reads English; anything else goes Chinese */
export function proofreadLangHint(text: string): 'zh' | 'en' | 'ja' {
  if (/[\u3040-\u30FF]/.test(text)) return 'ja'
  if (/[\u2E80-\u9FFF]/.test(text)) return 'zh'
  if (/[A-Za-z]/.test(text)) return 'en'
  return 'zh'
}

/**
 * The detect service reports error spans as BYTE offsets into the submitted text
 * (UTF-8); JS strings index UTF-16 units. Walk the text codepoint by codepoint,
 * counting encoded bytes, until both offsets land; a span past the end clamps to
 * the text end.
 */
export function byteSpanToUtf16(text: string, start: number, end: number): [number, number] | null {
  if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end < start) return null
  let byte = 0
  let s = -1
  let e = -1
  for (let i = 0; i < text.length;) {
    if (byte >= start && s < 0) s = i
    if (byte >= end) {
      e = i
      break
    }
    const cp = text.codePointAt(i) ?? 0
    i += cp > 0xffff ? 2 : 1
    byte += cp <= 0x7f ? 1 : cp <= 0x7ff ? 2 : cp <= 0xffff ? 3 : 4
  }
  return [s < 0 ? text.length : s, e < 0 ? text.length : e]
}

/**
 * The detect service's raw `errors` array as character edits on `text`, in
 * document order. Entries without a correction, or whose correction already
 * equals the slice, are dropped; overlapping spans keep the earlier one (two
 * detectors can report the same spot). Positions are UTF-16 by the time they
 * leave here, so callers slice and delete directly.
 */
export function detectEdits(text: string, errors: unknown[]): ProofreadEdit[] {
  const found: ProofreadEdit[] = []
  for (const raw of errors) {
    if (typeof raw !== 'object' || raw === null) continue
    const e = raw as { span?: unknown; correction?: unknown }
    if (typeof e.correction !== 'string') continue
    const span = e.span
    if (!Array.isArray(span) || typeof span[0] !== 'number' || typeof span[1] !== 'number') continue
    const pair = byteSpanToUtf16(text, span[0], span[1])
    if (!pair) continue
    const [start, end] = pair
    if (end > start ? text.slice(start, end) === e.correction : e.correction === '') continue
    found.push({ start, end, text: e.correction, error: raw })
  }
  found.sort((a, b) => a.start - b.start || a.end - b.end)
  const out: ProofreadEdit[] = []
  let lastEnd = -1
  for (const e of found) {
    if (e.start < lastEnd) continue
    out.push(e)
    lastEnd = e.end
  }
  return out
}

/** i18n keys for the coarse error-type badges on review rows */
export type ProofreadErrorTypeKey =
  | 'aiRevTypeSpelling'
  | 'aiRevTypeGrammar'
  | 'aiRevTypePunctuation'
  | 'aiRevTypeCollocation'
  | 'aiRevTypeAnomaly'
  | 'aiRevTypeNumeral'
  | 'aiRevTypeQuantityUnit'
  | 'aiRevTypeSerialNo'
  | 'aiRevTypeOther'

/**
 * The service's fine-grained error_type folded to the coarse buckets OneDesk
 * labels, mirroring the server's own coarse_error_type for zh (extra_char /
 * missing_char → spelling, the CEC syntax family → grammar); en / ja types all
 * land in grammar or the zh-direct buckets. Anything unknown → other.
 */
export function errorTypeLabelKey(error: unknown): ProofreadErrorTypeKey {
  const t =
    typeof error === 'object' && error !== null
      ? (error as { error_type?: unknown }).error_type
      : undefined
  if (typeof t !== 'string' || !t) return 'aiRevTypeOther'
  switch (t) {
    case 'spelling':
    case 'extra_char':
    case 'missing_char':
      return 'aiRevTypeSpelling'
    case 'punctuation':
      return 'aiRevTypePunctuation'
    case 'collocation':
      return 'aiRevTypeCollocation'
    case 'anomaly':
      return 'aiRevTypeAnomaly'
    case 'numeral':
      return 'aiRevTypeNumeral'
    case 'quantity_unit':
      return 'aiRevTypeQuantityUnit'
    case 'serial_no':
      return 'aiRevTypeSerialNo'
    case 'grammar':
    case 'word_order':
    case 'pos_error':
    case 'missing_component':
    case 'redundant_component':
    case 'blend':
    case 'conjunction':
    case 'reference':
    case 'logic':
    case 'semantic_dup':
    case 'article':
    case 'agreement':
    case 'tense':
    case 'preposition':
    case 'morphology':
    case 'adjective':
    case 'adverb':
    case 'noun':
    case 'pronoun':
    case 'verb':
    case 'infinitive':
    case 'gerund':
    case 'subjunctive':
    case 'negation':
    case 'particle':
    case 'conjugation':
    case 'honorific':
      return 'aiRevTypeGrammar'
    default:
      return 'aiRevTypeOther'
  }
}

/** one landed detect revision remembered for the accept/reject feedback loop:
 *  the raw error travels back to {baseUrl}/gec/feedback verbatim when the user
 *  accepts or rejects, so positions only disambiguate matches and drift after
 *  later edits is tolerated (matching is by text first) */
export interface ProofreadFeedbackEdit {
  /** the detect response's raw error object, for the feedback request body */
  error: unknown
  /** error.original / error.correction when they are strings ('' otherwise) */
  original: string
  correction: string
  /** the service lang code this paragraph was detected with */
  lang: string
  /** the full paragraph text at detect time (feedback src_text) */
  paraText: string
  /** document positions right after the transaction that landed this edit */
  from: number
  to: number
  /** set once a feedback request went out for this error (bulk scope dedup) */
  reported: boolean
}

/**
 * The one feedback edit a revision row refers to: the row's text equals the
 * error's original (w:del row) or correction (w:ins row) whatever the position
 * drift, so text comes first and the recorded span only breaks ties / covers
 * truncated or reformatted text. With no candidate at all the caller skips —
 * a wrong attribution costs more than a missing one.
 */
export function matchFeedbackEdit(
  edits: ProofreadFeedbackEdit[],
  text: string,
  from: number,
  to: number,
  ignoreReported = false,
): ProofreadFeedbackEdit | null {
  let best: ProofreadFeedbackEdit | null = null
  let bestScore = -Infinity
  for (const e of edits) {
    if (e.reported && !ignoreReported) continue
    const textHit = text !== '' && (text === e.original || text === e.correction)
    const overlap = from < e.to && to > e.from
    if (!textHit && !overlap) continue
    const score = (textHit ? 1_000_000 : 0) + (overlap ? 1_000 : 0) - Math.abs(from - e.from)
    if (score > bestScore) {
      bestScore = score
      best = e
    }
  }
  return best
}

// ── the gec/detect wire types: both apps post through their host's main
// process (CORS/CSP), so the request/response shapes are one contract ──

/** one proofread-service detect call: the renderer never touches the network
 *  itself (CORS/CSP) — the main process posts to {baseUrl}/gec/detect. */
export interface ProofreadDetectRequest {
  requestId: string
  baseUrl: string
  token: string
  /** BCP47-ish service lang code ('zh', 'en', 'ja') */
  lang: string
  text: string
  /** detection level: 1 rules+decision, 2 adds the LLM deep-check (deep scan); omitted = server default */
  level?: number
  /** unconditional LLM recheck pass over the whole text (AI recheck) */
  forceLlm?: boolean
}

export interface ProofreadDetectResult {
  ok: boolean
  /** HTTP status; 0 when the request never completed (abort or network error) */
  status: number
  /** raw service `errors` array on success — spans are BYTE offsets into `text` */
  errors?: unknown[]
  /** service `{error}` message or a short local description on failure */
  error?: string
}

/** one accept/reject feedback report for a landed suggestion: the renderer
 *  never touches the network itself — the main process posts to
 *  {baseUrl}/gec/feedback with the same access token as detect. */
export interface ProofreadFeedbackRequest {
  baseUrl: string
  token: string
  /** BCP47-ish service lang code ('zh', 'en', 'ja') */
  lang: string
  /** the detect response's raw error object for this revision, verbatim */
  error: unknown
  /** accept → 'adopt', reject → 'reject' */
  action: 'adopt' | 'reject'
  /** full paragraph text the error was detected in (service src_text) */
  srcText?: string
}

export interface ProofreadFeedbackResult {
  ok: boolean
  /** HTTP status; 0 when the request never completed (abort or network error) */
  status: number
  /** service `{error}` message or a short local description on failure */
  error?: string
}
