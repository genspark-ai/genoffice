/**
 * Post-generation layout QC: each generated page gets one focused pass. Vision-capable
 * models receive screenshot + element inventory; text-only models receive deterministic
 * geometry evidence only. Runs in its own AgentLoop per page (fresh context, so the QC
 * cost doesn't ride on the main conversation), orchestrated by AiPanel.
 */
import {
  AgentLoop,
  type AgentImage,
  type AgentSkill,
  type AgentTransport,
} from '@genoffice/agent-core'
import { endpointSupportsVision, type AiSettings } from '@genoffice/ai-provider/browser'
import { auditSlideLayout } from '@genoffice/pipelines/slides/layout-audit'
import { createSlidesSkill, formatSlideDump, type DeckAccess } from './slides-skill'
import { DESIGN_PARTS, fillTemplate } from '@genoffice/pipelines/slides/design-parts'
import qcLookMd from './prompts/qc-look.md?raw'
import qcVisualMd from './prompts/qc-visual.md?raw'
import qcGeometryPrompt from './prompts/qc-geometry.md?raw'
import { redactionCount } from './redact-view'

/** Kill switch: localStorage 'ai-slides-qc' = '0' disables the automatic pass */
/**
 * Whether a rendered picture of this slide may go to the model.
 *
 * A screenshot is the one outbound path no text projection can reach: the
 * renderer tints a withheld run rather than replacing it, so the words are in
 * the bitmap. There is no mask for that — a picture has no spans to cover — so
 * a slide that withholds anything gets no picture at all.
 */
export function screenshotAllowed(slide: { nodes: unknown[] }): boolean {
  return redactionCount(slide as Parameters<typeof redactionCount>[0]) === 0
}

/**
 * What to say instead of attaching a picture.
 *
 * Said rather than omitted: a model told nothing assumes it is looking at the
 * rendering, and reasons about text it cannot see.
 */
export const NO_SCREENSHOT_NOTE =
  'No image of this slide: it contains text withheld from you, and a picture is not something the withholding can cover. Work from the element inventory.'

export function isQcEnabled(): boolean {
  return localStorage.getItem('ai-slides-qc') !== '0'
}

/** Pages in a row whose check ended at the output cap with nothing done, after which the pass stops: each is two full caps spent for no answer */
export const QC_MAX_TRUNCATED_IN_A_ROW = 2

/**
 * Whether a rendered picture of this slide may go to the model.
 *
 * A custom endpoint answers from its own declaration (compat.vision, or a
 * per-model override); everything else keeps the provider capability plus the
 * shipped text-only model list. Unknown providers are treated as text-only:
 * omitting an image is safer than a user-visible 400.
 */
export function settingsSupportVision(
  settings: Pick<AiSettings, 'provider' | 'providers'>,
): boolean {
  return endpointSupportsVision(settings)
}

/** Custom/OpenAI-compatible endpoints can still reject images despite optimistic metadata. */
export function isUnsupportedImageInputError(error: string): boolean {
  return /(?:does not support|doesn't support|unsupported).{0,40}(?:image|vision)|(?:image|vision).{0,40}(?:not supported|unsupported)/i.test(
    error,
  )
}

/**
 * Pages produced by a landGeneratedPages/regenerateSlide call, as 0-based indexes.
 * replace lands a whole new deck; append starts at appendedFrom; insert_at/replace_at touch one page.
 */
export function generatedPageRange(
  mode: 'replace' | 'append' | 'insert_at' | 'replace_at',
  r: { pages?: number; appendedFrom?: number; insertedIndex?: number },
): number[] {
  const total = r.pages ?? 0
  switch (mode) {
    case 'replace':
      return Array.from({ length: total }, (_, i) => i)
    case 'append': {
      const from = r.appendedFrom ?? 0
      return Array.from({ length: Math.max(0, total - from) }, (_, i) => from + i)
    }
    case 'insert_at':
    case 'replace_at':
      return typeof r.insertedIndex === 'number' ? [r.insertedIndex] : []
  }
}

/**
 * Fold one landing's pages into the run's pending-QC set.
 * replace discards earlier pendings (whole new deck); insert_at shifts pendings at/after
 * the insertion point before adding it, keeping indexes valid.
 */
export function mergeQcPages(
  prev: number[],
  mode: 'replace' | 'append' | 'insert_at' | 'replace_at',
  r: { pages?: number; appendedFrom?: number; insertedIndex?: number },
): number[] {
  const range = generatedPageRange(mode, r)
  const sortDedupe = (pages: number[]) => [...new Set(pages)].sort((a, b) => a - b)
  switch (mode) {
    case 'replace':
      return range
    case 'append':
    case 'replace_at':
      return sortDedupe([...prev, ...range])
    case 'insert_at': {
      const at = r.insertedIndex
      if (typeof at !== 'number') return prev
      return sortDedupe([...prev.map((p) => (p >= at ? p + 1 : p)), at])
    }
  }
}

/** What a second script gets back after one has changed the page */
export const QC_FIX_REFUSAL =
  'This page has had its fix; nothing more is changed. Reply with one short line saying what you fixed and what is left.'

/** What a script's audit says in place of "write another" once the page has no fix left */
export const QC_LAST_FIX_NOTE =
  '→ That was the last fix for this page. Reply with one short line saying what you fixed and what is left.'

/** The one tool the fix has: an atomic layout script. The inventory in the request is fresh, and a read would spend one of the fix's tool turns. */
const QC_TOOL_ALLOWLIST = new Set(['execute_slide_script'])

export interface QcPageResult {
  /** page still exists and the pass ran */
  ok: boolean
  /** at least one mutating tool call was applied */
  edited: boolean
  /** model's final one-liner ('OK' when clean) */
  reply: string
  /** deterministic audit issue counts before/after (rollback signal: after > before) */
  preIssues: number
  postIssues: number
  /** the run ended at the output cap: an empty reply is then no verdict on the page */
  truncated?: boolean
  error?: string
}

/** A page whose check gave no verdict: the run stopped at the output cap before it changed or said anything. */
export function qcGaveNoVerdict(r: Pick<QcPageResult, 'truncated' | 'edited'>): boolean {
  return r.truncated === true && !r.edited
}

export interface QcPageOptions {
  access: DeckAccess
  transport: AgentTransport
  pageIndex: number
  /** pixelRatio-1 PNG of the page's current rendering; null runs a geometry-only pass */
  screenshot: AgentImage | null
  systemSuffix?: () => string
  signal?: AbortSignal
}

/** Wrap createSlidesSkill with the appropriate QC prompt and two-tool allowlist (executor shared). */
/**
 * A page takes one fix, and one more when the audit still measures a defect after it:
 * a fix cannot turn into a run of them. The loop gives two tool turns, so a script that
 * failed has spent one: the second script is the last, whatever the first one did.
 */
export function boundedFix(execute: AgentSkill['executeTool']): AgentSkill['executeTool'] {
  let scripts = 0
  let open = true
  return async (call, signal) => {
    if (call.name !== 'execute_slide_script') return execute(call, signal)
    if (!open) return { output: QC_FIX_REFUSAL, isError: true, mutated: false, summary: '' }
    scripts += 1
    const last = scripts >= 2
    const execution = await execute(call, signal)
    if (!execution.mutated) {
      open = !last
      return execution
    }
    const measured = execution.output.includes('<layout-audit>⚠️')
    open = measured && !last
    if (!measured || open) return execution
    return {
      ...execution,
      output: execution.output.replace(/\n→[^\n]*(?=\n<\/layout-audit>)/, `\n${QC_LAST_FIX_NOTE}`),
    }
  }
}

export function createSlideFixSkill(access: DeckAccess, hasScreenshot = true): AgentSkill {
  const full = createSlidesSkill(access)
  return {
    id: 'slides-qc',
    systemPrompt: hasScreenshot ? fillTemplate(qcVisualMd, DESIGN_PARTS) : qcGeometryPrompt,
    tools: full.tools.filter((tool) => QC_TOOL_ALLOWLIST.has(tool.name)),
    executeTool: boundedFix(full.executeTool),
  }
}

/** The kinds of defect, as the fixer's own list names them: one list for the look and the fix */
const QC_DEFECT_KINDS = DESIGN_PARTS.qc_defects!.split('\n')
  .filter((line) => line.startsWith('- '))
  .join('\n')

/**
 * The look that comes before any fix: the picture and the kinds of defect, no
 * inventory and no tools. A page the audit measured nothing on is first only
 * looked at, and most pages end there. Handing a model the coordinates and the
 * tools to hunt for defects that may not exist is what kept one reasoning to
 * its output cap without an answer.
 */
export function createSlideLookSkill(access: DeckAccess): AgentSkill {
  return {
    id: 'slides-qc-look',
    systemPrompt: fillTemplate(qcLookMd, { qc_defect_kinds: QC_DEFECT_KINDS }),
    tools: [],
    executeTool: createSlidesSkill(access).executeTool,
  }
}

/** Whether the look found the page clean: "OK", whatever quotes or full stop came with it */
export function lookIsClean(reply: string): boolean {
  return /^["'`\s]*ok["'`.!\s]*$/i.test(reply)
}

function buildQcInstruction(
  pageIndex: number,
  dump: string,
  issues: string[],
  hasScreenshot: boolean,
  seen = '',
): string {
  const auditStr = seen
    ? `A look at the screenshot found:\n${seen
        .split('\n')
        .map((s) => s.trim().replace(/^[-*]\s*/, ''))
        .filter(Boolean)
        .map((s) => `- ${s}`)
        .join('\n')}\n(Fix these and only these; the screenshot is the ground truth.)`
    : issues.length
      ? hasScreenshot
        ? `Deterministic geometry audit already flags:\n${issues.map((s) => `- ${s}`).join('\n')}\n(These are hints — the screenshot is the ground truth; it may show more or reveal a flagged item is fine.)`
        : `Deterministic geometry audit flags:\n${issues.map((s) => `- ${s}`).join('\n')}\n(Only make changes supported by these findings and the inventory; no screenshot is available.)`
      : 'The deterministic geometry audit found nothing — trust the screenshot for the defects it cannot measure (unreadable contrast, a badly cropped picture, text under a shape).'
  const rendering = hasScreenshot
    ? 'The attached image is its current rendering.'
    : 'No image is attached; inspect only the inventory and deterministic audit.'
  const task = hasScreenshot
    ? 'Inspect the screenshot and fix the objective layout defects; leave the design as it is.'
    : 'Fix only objective geometry defects established by the audit and inventory.'
  return `Slide ${pageIndex + 1} (slideIndex ${pageIndex}) was just auto-generated. ${rendering}

Element inventory:
${dump}

${auditStr}

${task}`
}

/**
 * One page, one focused QC run. The caller owns history batching (rollback via
 * aiSnapshotRestore) and deciding what to do with the result.
 */
export function qcSlidePage(opts: QcPageOptions): Promise<QcPageResult> {
  const { access, transport, pageIndex, screenshot, systemSuffix, signal } = opts
  const slide = access.getSlides()[pageIndex]
  if (!slide) {
    return Promise.resolve({
      ok: false,
      edited: false,
      reply: '',
      preIssues: 0,
      postIssues: 0,
      error: `slideIndex ${pageIndex} out of range`,
    })
  }
  const preIssues = auditSlideLayout(slide)
  // A text-only model has no additional evidence to inspect when the deterministic
  // audit is already clean. Avoid an unnecessary request and any chance of speculative edits.
  if (!screenshot && preIssues.length === 0) {
    return Promise.resolve({
      ok: true,
      edited: false,
      reply: 'OK',
      preIssues: 0,
      postIssues: 0,
    })
  }
  const fix = (seen = ''): Promise<QcPageResult> => {
    const instruction = buildQcInstruction(
      pageIndex,
      formatSlideDump(slide),
      preIssues,
      screenshot !== null,
      seen,
    )
    return runFix(instruction)
  }
  // The audit measured a defect, or there is no picture to look at: straight to the fix
  if (!screenshot || preIssues.length > 0) return fix()
  return look(screenshot, 1)

  /** A look that ends at the output cap with nothing said is taken once more: the same picture often gets its answer the second time. */
  function look(shot: AgentImage, attemptsLeft: number): Promise<QcPageResult> {
    return new Promise((resolve) => {
      const none = (r: Partial<QcPageResult>) =>
        resolve({ ok: true, edited: false, reply: '', preIssues: 0, postIssues: 0, ...r })
      const loop = new AgentLoop({
        transport,
        skill: createSlideLookSkill(access),
        maxTurns: 1,
        ...(systemSuffix ? { systemSuffix } : {}),
        events: {
          onDone: ({ text, truncated, cancelled }) => {
            const reply = text.trim()
            // stopped mid-look: what it had said so far is not a finding to act on
            if (cancelled || signal?.aborted) none({})
            else if (truncated && !reply) {
              if (attemptsLeft > 0) void look(shot, attemptsLeft - 1).then(resolve)
              else none({ truncated: true })
            } else if (!reply || lookIsClean(reply)) none({ reply: 'OK' })
            else void fix(reply).then(resolve)
          },
          onError: (error) => none({ error }),
        },
      })
      const onAbort = () => loop.cancel()
      signal?.addEventListener('abort', onAbort, { once: true })
      loop.run(
        `Slide ${pageIndex + 1} was just auto-generated. The attached image is its current rendering.`,
        [shot],
      )
    })
  }

  function runFix(instruction: string): Promise<QcPageResult> {
    return new Promise((resolve) => {
      let edited = false
      const finish = (r: { reply: string; error?: string; truncated?: boolean }) => {
        const after = access.getSlides()[pageIndex]
        resolve({
          ok: true,
          edited,
          reply: r.reply.trim(),
          preIssues: preIssues.length,
          postIssues: after ? auditSlideLayout(after).length : 0,
          ...(r.truncated ? { truncated: true } : {}),
          ...(r.error !== undefined ? { error: r.error } : {}),
        })
      }
      const loop = new AgentLoop({
        transport,
        skill: createSlideFixSkill(access, screenshot !== null),
        // three requests at the most: the script, one more when the audit asks, the closing line
        maxTurns: 2,
        ...(systemSuffix ? { systemSuffix } : {}),
        events: {
          onToolExecuted: ({ execution }) => {
            if (execution.mutated) edited = true
          },
          onDone: ({ text, truncated }) =>
            finish({ reply: text, ...(truncated ? { truncated } : {}) }),
          onError: (error) => finish({ reply: '', error }),
        },
      })
      const onAbort = () => loop.cancel()
      signal?.addEventListener('abort', onAbort, { once: true })
      loop.run(instruction, screenshot ? [screenshot] : undefined)
    })
  }
}
