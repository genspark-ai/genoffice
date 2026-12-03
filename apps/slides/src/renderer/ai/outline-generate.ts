import { outlineDefects } from '@genoffice/pipelines/slides/outline'
import { outlineRepairFollowUp } from '@genoffice/pipelines/slides/prompts'
import { extractJsonObject, parseOutlineJson, type OutlineJson } from './outline-json'

export interface OutlineGenDeps {
  llm: (user: string) => Promise<{ ok: boolean; text?: string; error?: string; errKind?: string }>
  aborted?: () => boolean
  /** A later batch of a long deck repeats the hook it was given, so a missing one is not a defect */
  laterBatch?: boolean
  emptyOutputError: string
  stoppedError: string
}

function parseError(text: string): string {
  let detail = 'output is not valid JSON'
  try {
    JSON.parse(extractJsonObject(text))
  } catch (e) {
    detail = e instanceof Error ? e.message : String(e)
  }
  return 'outline JSON parse failed: ' + detail
}

/**
 * Plans one batch of the outline: an answer that does not parse is asked for
 * again, and one that parses with defects (a page without a brief, a
 * placeholder in the copy) gets them back once. The corrected outline replaces
 * the first only when it has fewer defects and has not lost pages.
 */
export async function generateOutline(
  userMsg: string,
  deps: OutlineGenDeps,
): Promise<{ ok: true; outline: OutlineJson } | { ok: false; error: string }> {
  let lastErr = deps.emptyOutputError
  let best: { outline: OutlineJson; defects: number; pages: number } | undefined
  let followUp = ''
  let unread = 0
  for (;;) {
    if (deps.aborted?.()) {
      if (best) break
      return { ok: false, error: deps.stoppedError }
    }
    const r = await deps.llm(userMsg + followUp)
    const outline = r.ok && r.text ? parseOutlineJson(r.text) : null
    if (!outline) {
      const failed = !r.ok || !r.text
      lastErr = failed ? (r.error ?? deps.emptyOutputError) : parseError(r.text!)
      const final = r.errKind === 'timeout' || r.errKind === 'empty' || r.errKind === 'stopped'
      if ((failed && final) || followUp || ++unread >= 2) break
      continue
    }
    const { usable, defects } = outlineDefects(outline, { firstBatch: !deps.laterBatch })
    const count = usable ? defects.length : Infinity
    const pages = usable && Array.isArray(outline.pages) ? outline.pages.length : 0
    if (!best || (count < best.defects && pages >= best.pages)) {
      best = { outline, defects: count, pages }
    }
    if (count === 0 || followUp) break
    followUp = outlineRepairFollowUp(JSON.stringify(outline), defects)
  }
  return best ? { ok: true, outline: best.outline } : { ok: false, error: lastErr }
}
