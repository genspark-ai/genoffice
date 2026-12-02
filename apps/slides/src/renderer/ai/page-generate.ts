import {
  PAGE_TRUNCATED_ERROR,
  pageRejectedFollowUp,
  pageRepairFollowUp,
  pageTruncatedFollowUp,
  type PagePromptVariant,
} from '@genoffice/pipelines/slides/prompts'
import type { LocalPageResult } from '../../shared/ipc'

export interface PageGenDeps {
  /** One model request for the page's spec; `user` is the page request plus any follow-up */
  llm: (
    user: string,
  ) => Promise<{ ok: boolean; text?: string; error?: string; truncated?: boolean }>
  /** Builds the spec the model wrote; a result with `issues` asks for one corrected spec */
  build: (specJson: string) => Promise<LocalPageResult>
  aborted?: () => boolean
  /** Wait before asking again after a request that failed outright (rate limit, overload, network): asked at once it mostly fails again */
  failedRequestDelayMs?: number
  /** The page prompt the request was made with; the repair speaks of the same kind of spec */
  variant?: PagePromptVariant
  emptyOutputError: string
  unknownError: string
}

/**
 * Which page prompt a generated page is asked for with. `flat` is the page written out in
 * full, without containers or style names: the form a model trained on converted pages
 * writes. Off unless localStorage 'ai-slides-page-variant' is 'flat'.
 */
export function pagePromptVariant(): PagePromptVariant {
  return localStorage.getItem('ai-slides-page-variant') === 'flat' ? 'flat' : 'full'
}

/** Answers that could not be used before the page is given up: the first, and the one asked for in its place */
const MAX_REJECTED = 2

/**
 * Writes one page in three requests at the most: the spec, one more when that
 * could not be used, one repair. A spec the builder rejects gets its error back once, and a
 * spec that builds with defects (dropped elements, text over text, a box past
 * the edge) gets them back once with the measured heights. The corrected page
 * replaces the first only when it has fewer defects, so the round cannot make
 * a page worse or lose it. An answer that stopped at the output limit is not a
 * spec to correct: it is asked for again as that, and never built.
 */
export async function generatePage(userMsg: string, deps: PageGenDeps): Promise<LocalPageResult> {
  let lastErr = ''
  let rejected = 0
  let best: LocalPageResult | undefined
  let followUp = ''
  while (rejected < MAX_REJECTED && !deps.aborted?.()) {
    const r = await deps.llm(userMsg + followUp)
    let res: LocalPageResult
    if (r.truncated) {
      if (best) break
      rejected++
      lastErr = PAGE_TRUNCATED_ERROR
      followUp = pageTruncatedFollowUp()
      continue
    }
    if (!r.ok || !r.text) {
      res = { ok: false, error: r.error ?? deps.emptyOutputError }
      // the request itself failed: give the service a moment before the one that replaces it
      if (!best && rejected + 1 < MAX_REJECTED && deps.failedRequestDelayMs && !deps.aborted?.())
        await new Promise((done) => setTimeout(done, deps.failedRequestDelayMs))
    } else {
      try {
        res = await deps.build(r.text)
      } catch (e) {
        res = { ok: false, error: e instanceof Error ? e.message : String(e) }
      }
    }
    if (!res.ok || !res.marker) {
      if (best) break
      rejected++
      lastErr = res.error ?? deps.unknownError
      followUp = pageRejectedFollowUp(lastErr)
      continue
    }
    const repaired = best !== undefined
    if (!best || (res.issues?.length ?? 0) < (best.issues?.length ?? 0)) best = res
    if (repaired || !res.issues?.length) break
    followUp = pageRepairFollowUp(r.text!, res.issues, res.notes ?? [], deps.variant)
  }
  return best ?? { ok: false, error: lastErr || deps.unknownError }
}
