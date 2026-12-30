/**
 * The narration requests as the text a model is sent. The app's "Generate narration" builds
 * its requests here and `genoffice guide slides narration` prints the same rules, so the two
 * cannot drift.
 *
 * Free of the pptx engine: the renderer imports this file on its own.
 */
import { fillTemplate } from './design-parts'
import narrationLengthMd from './guides/parts/narration-length.md?raw'
import narrationLinkingMd from './guides/parts/narration-linking.md?raw'
import narrationOccasionsMd from './guides/parts/narration-occasions.md?raw'
import narrationPacingMd from './guides/parts/narration-pacing.md?raw'
import narrationRewritesMd from './guides/parts/narration-rewrites.md?raw'
import narrationSpeakingMd from './guides/parts/narration-speaking.md?raw'
import narrationThreadMd from './guides/parts/narration-thread.md?raw'
import narrationWritingMd from './guides/parts/narration-writing.md?raw'
import narrationPlanMd from './prompts/narration-plan.md?raw'
import narrationRewriteMd from './prompts/narration-rewrite.md?raw'
import narrationMd from './prompts/narration.md?raw'

export const NARRATION_REWRITES = ['spoken', 'shorter', 'longer'] as const
export type NarrationRewrite = (typeof NARRATION_REWRITES)[number]

/** The `- key: text` lines of a part, by key. */
function keyed<K extends string>(md: string, keys: readonly K[]): Record<K, string> {
  const found = new Map(
    [...md.matchAll(/^- (\w+): (.+)$/gm)].map((m) => [m[1]!, m[2]!.trim()] as const),
  )
  return Object.fromEntries(
    keys.map((key) => {
      const text = found.get(key)
      if (!text) throw new Error(`narration prompt part has no "${key}" line`)
      return [key, text]
    }),
  ) as Record<K, string>
}

const LENGTH = keyed(narrationLengthMd, ['timed', 'free'])

/** Narration text the app's prompts and the CLI guide both quote. */
export const NARRATION_PARTS: Readonly<Record<string, string>> = {
  narration_thread: narrationThreadMd.trimEnd(),
  narration_writing: narrationWritingMd.trimEnd(),
  narration_speaking: narrationSpeakingMd.trimEnd(),
  narration_linking: narrationLinkingMd.trimEnd(),
  narration_pacing: narrationPacingMd.trimEnd(),
  narration_occasions: narrationOccasionsMd.trimEnd(),
  narration_length: narrationLengthMd
    .trimEnd()
    .replace('{{duration}}', 'the time asked for')
    .replace(
      'which is {{words}} English words or {{chars}} CJK characters in all',
      'at about 140 English words or 250 CJK characters a minute',
    ),
}

/** The instruction of each one-click rewrite. */
export const NARRATION_REWRITE: Readonly<Record<NarrationRewrite, string>> = keyed(
  narrationRewritesMd,
  NARRATION_REWRITES,
)

export const NARRATION_PROMPT = fillTemplate(narrationMd.trimEnd(), NARRATION_PARTS)

export const NARRATION_REWRITE_PROMPT = fillTemplate(narrationRewriteMd.trimEnd(), NARRATION_PARTS)

export const NARRATION_PLAN_PROMPT = fillTemplate(narrationPlanMd.trimEnd(), NARRATION_PARTS)

/** What a talk argues and how it moves, decided before a sentence of it is written. */
export interface NarrationPlan {
  line: string
  /** How the talk is spoken, in the model's word: the caller keeps it when the voices have it */
  tone: string
  opening: string
  closing: string
  /** By slide number, 1-based */
  slides: Map<number, { job: string; handover: string }>
}

const said = (v: unknown): string => (typeof v === 'string' ? v.replace(/\s+/g, ' ').trim() : '')

/** The model's plan; null when it holds no line to write to. */
export function narrationPlanOf(reply: unknown): NarrationPlan | null {
  const data = (reply ?? {}) as Record<string, unknown>
  const line = said(data.line)
  if (!line) return null
  const slides = new Map<number, { job: string; handover: string }>()
  for (const raw of Array.isArray(data.slides) ? data.slides : []) {
    const item = (raw ?? {}) as Record<string, unknown>
    const slide = Number(item.slide)
    const job = said(item.job)
    if (Number.isInteger(slide) && slide > 0 && job)
      slides.set(slide, { job, handover: said(item.handover) })
  }
  return {
    line,
    tone: said(data.tone).toLowerCase(),
    opening: said(data.opening),
    closing: said(data.closing),
    slides,
  }
}

export interface NarrationPlanRow {
  /** The slide's number in the deck as it is now */
  slide: number
  job: string
  handover: string
}

/**
 * The plan as a request for some of the talk's slides quotes it: their jobs, the slide the
 * first of them picks up from, and whether the talk opens or closes among them.
 */
export function narrationPlanFor(
  plan: Pick<NarrationPlan, 'line' | 'opening' | 'closing'>,
  at: { slides: NarrationPlanRow[]; before?: NarrationPlanRow; opens: boolean; closes: boolean },
): string {
  const row = (r: NarrationPlanRow, label = ''): string =>
    `- ${label}slide ${r.slide}: ${r.job}${r.handover ? `; hands over: ${r.handover}` : ''}`
  return [
    'The plan of the talk:',
    `Its line: ${plan.line}`,
    ...(at.opens && plan.opening ? [`The talk opens here, with: ${plan.opening}`] : []),
    ...(at.closes && plan.closing ? [`The talk closes here, on: ${plan.closing}`] : []),
    ...(at.before ? [row(at.before, 'The slide before, ')] : []),
    ...at.slides.map((r) => row(r)),
  ].join('\n')
}

const tens = (n: number): string => String(Math.max(10, Math.round(n / 10) * 10))

/** How much to write: for a share of a talk of `minutes`, or left to the content when 0. */
export function narrationLength(minutes: number): string {
  if (!(minutes > 0)) return LENGTH.free
  const duration =
    minutes < 1 ? `${Math.round(minutes * 60)} seconds` : `${Math.round(minutes * 10) / 10} minutes`
  return fillTemplate(LENGTH.timed, {
    duration,
    words: tens(minutes * 140),
    chars: tens(minutes * 250),
  })
}
