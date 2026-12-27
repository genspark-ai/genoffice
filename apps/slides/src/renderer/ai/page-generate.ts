import { applyPagePatch } from '@genoffice/pipelines/slides/page-patch'
import {
  PAGE_TRUNCATED_ERROR,
  pagePatchFollowUp,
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
  /** Builds the spec the model wrote; a result with `issues` asks for a patch or a corrected spec */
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

/** A page's reasoning and its spec share one output budget, and a reasoning model can spend the default on reasoning alone */
export const PAGE_MAX_OUTPUT_TOKENS = 65536

/** A cap the user set stands; without one a page asks for more than the default */
export function pageOutputCap(
  settings: { maxOutputTokens?: number | undefined } | null | undefined,
): number | undefined {
  return settings?.maxOutputTokens === undefined ? PAGE_MAX_OUTPUT_TOKENS : undefined
}

/**
 * The requests of one page, each sent with the cap `run` is given: the page cap until a
 * request fails outright, the settings' cap after that. A context window the page cap does
 * not fit rejects the request where the settings' cap is accepted.
 */
export function pageRequestsWithCap<R extends { ok: boolean; truncated?: boolean }>(
  settings: { maxOutputTokens?: number | undefined } | null | undefined,
  run: (user: string, cap: number | undefined) => Promise<R>,
): (user: string) => Promise<R> {
  let cap = pageOutputCap(settings)
  return async (user) => {
    const r = await run(user, cap)
    if (!r.ok && !r.truncated) cap = undefined
    return r
  }
}

/** Answers that could not be used before the page is given up: the first, and the one asked for in its place */
const MAX_REJECTED = 2

/**
 * Writes one page in four requests at the most: the spec, one more when that
 * could not be used, a patch, a corrected spec. A spec the builder rejects gets
 * its error back once. A spec that builds with defects gets them back with the
 * measured heights: a few measured ones are first answered with the fields to
 * change, and what a patch does not clear, or could never clear (dropped
 * elements, many defects), with the whole spec written again. A later page
 * replaces an earlier one only when it has fewer defects, so no round can make
 * a page worse or lose it. An answer that stopped at the output limit is not a
 * spec to correct: it is asked for again as that, and never built.
 */
export async function generatePage(userMsg: string, deps: PageGenDeps): Promise<LocalPageResult> {
  let lastErr = ''
  let rejected = 0
  let best: { res: LocalPageResult; spec: string } | undefined
  let followUp = ''
  let step: 'spec' | 'patch' | 'rewrite' = 'spec'
  const rewriteOf = (from: { res: LocalPageResult; spec: string }) =>
    pageRepairFollowUp(from.spec, from.res.issues ?? [], from.res.notes ?? [], deps.variant)
  while (rejected < MAX_REJECTED && !deps.aborted?.()) {
    const r = await deps.llm(userMsg + followUp)
    let res: LocalPageResult
    let spec = r.text ?? ''
    if (r.truncated) {
      if (best && step === 'patch') {
        step = 'rewrite'
        followUp = rewriteOf(best)
        continue
      }
      if (best) break
      rejected++
      lastErr = PAGE_TRUNCATED_ERROR
      followUp = pageTruncatedFollowUp()
      continue
    }
    if (!r.ok || !r.text) {
      res = { ok: false, error: r.error ?? deps.emptyOutputError }
      // the request itself failed: give the service a moment before the one that replaces it
      const another = best ? step === 'patch' : rejected + 1 < MAX_REJECTED
      if (another && deps.failedRequestDelayMs && !deps.aborted?.())
        await new Promise((done) => setTimeout(done, deps.failedRequestDelayMs))
    } else {
      const patched = best && step === 'patch' ? applyPagePatch(best.spec, r.text) : undefined
      if (patched?.ok) spec = patched.spec
      try {
        res = patched && !patched.ok ? patched : await deps.build(spec)
      } catch (e) {
        res = { ok: false, error: e instanceof Error ? e.message : String(e) }
      }
    }
    if (!res.ok || !res.marker) {
      if (best && step === 'patch') {
        step = 'rewrite'
        followUp = rewriteOf(best)
        continue
      }
      if (best) break
      rejected++
      lastErr = res.error ?? deps.unknownError
      followUp = pageRejectedFollowUp(lastErr)
      continue
    }
    if (!best || (res.issues?.length ?? 0) < (best.res.issues?.length ?? 0)) best = { res, spec }
    if (!best.res.issues?.length || step === 'rewrite') break
    if (step === 'spec' && res.patchFirst) {
      step = 'patch'
      followUp = pagePatchFollowUp(spec, res.issues ?? [], res.notes ?? [], deps.variant)
    } else {
      step = 'rewrite'
      followUp = rewriteOf(best)
    }
  }
  return best?.res ?? { ok: false, error: lastErr || deps.unknownError }
}
