/**
 * Writing a deck's narration with the model: what each slide shows goes in, the sentences to
 * say come back, each with the object it is about. A slide that has speaker notes is read as
 * written unless the user asks for a rewrite; the model only says what its sentences point at.
 */
import type { AiSettings } from '@genoffice/ai-provider'
import type { RenderNode, RenderSlide } from '@genoffice/pptx-render'
import { splitSentences, toneTag } from '@genoffice/pptx-engine/narration-text'
import type { NarrationEdit } from '../../shared/ipc'
import {
  NARRATION_PLAN_PROMPT,
  NARRATION_PROMPT,
  NARRATION_REWRITE,
  NARRATION_REWRITE_PROMPT,
  narrationLength,
  narrationPlanFor,
  narrationPlanOf,
  type NarrationPlan,
  type NarrationPlanRow,
  type NarrationRewrite,
} from '@genoffice/pipelines/slides/narration-prompts'
import { lineTextForModel, textForModel } from '../ai/redact-view'
import { askModel, replyJson } from './llm'

export interface GenerateOptions {
  /** 'notes': slides with speaker notes are read as written; 'ai': every slide is written anew */
  source: 'notes' | 'ai'
  /** 0 leaves the length to the content */
  minutes: number
  /** The questions the user answered about the talk, one a line (videoAnswers) */
  answers: string
  /** What to dwell on, in the user's words */
  focus: string
  /** Only these slides; all visible ones when left out */
  slideIndexes?: number[]
}

interface SlideBrief {
  index: number
  ids: string[]
  brief: Record<string, unknown>
  /** The sentences of a slide that is read as written */
  fixed?: string[]
}

const SLIDES_PER_CALL = 12
const MAX_TEXT = 600
// the notes are what the slide's talk is written from: only a runaway length is cut
const MAX_NOTES = 12000

const clip = (s: string, max = MAX_TEXT): string => (s.length > max ? `${s.slice(0, max)}…` : s)

function paragraphs(node: RenderNode): string[] {
  if (node.type !== 'shape' && node.type !== 'text') return []
  const out: string[] = []
  for (const [i, line] of (node.text?.lines ?? []).entries()) {
    const text = line.runs.filter((r) => !r.isBullet).length
      ? lineTextForModel({ ...line, runs: line.runs.filter((r) => !r.isBullet) })
      : ''
    if (i === 0 || line.paraStart) out.push(text)
    else out[out.length - 1] += text
  }
  return out
}

function textOf(node: RenderNode): string {
  if (node.type === 'group') return node.children.map(textOf).filter(Boolean).join(' / ')
  return textForModel(node).trim()
}

function describe(node: RenderNode, id: string): Record<string, unknown> | null {
  if (node.decoration || node.background) return null
  if (node.type === 'picture' && node.media === 'audio') return null
  const text = textOf(node)
  const paras = paragraphs(node)
  const kind =
    node.type === 'picture'
      ? (node.media ?? 'picture')
      : (node.type === 'shape' || node.type === 'text') && node.placeholder
        ? node.placeholder
        : node.type
  if (!text && (node.type === 'shape' || node.type === 'text')) return null
  return {
    id,
    kind,
    ...(paras.filter((p) => p.trim()).length > 1
      ? { paragraphs: paras.map((p, i) => `${i}: ${clip(p)}`) }
      : text
        ? { text: clip(text) }
        : {}),
  }
}

export function slideBrief(slide: RenderSlide, index: number, notes: string): SlideBrief {
  const ids: string[] = []
  const elements = slide.nodes.flatMap((node) => {
    const d = describe(node, `e${ids.length + 1}`)
    if (!d) return []
    ids.push(node.sourceId)
    return [d]
  })
  return {
    index,
    ids,
    brief: {
      slide: index + 1,
      elements,
      ...(notes.trim() ? { notes: clip(notes.trim(), MAX_NOTES) } : {}),
    },
  }
}

const asked = (opts: GenerateOptions): string[] => [
  opts.answers.trim() ? `What the presenter answered about this talk:\n${opts.answers.trim()}` : '',
  opts.focus.trim() ? `The presenter wants: ${opts.focus.trim()}` : '',
]

/** The plan of the open deck's talk; each slide's job goes by the slide itself, not its number */
interface Talk {
  plan: Pick<NarrationPlan, 'line' | 'opening' | 'closing'> & { tone?: string }
  jobs: Map<string, { job: string; handover: string }>
}

let held: Talk | null = null
let opened = 0

/** Another deck was opened: the plan of the last one's talk is not this one's. */
export function forgetNarrationPlan(): void {
  held = null
  opened++
}

/** The plan for the slides of one request, in the deck as it stands now. */
export function talkFor(talk: Talk, slides: RenderSlide[], batch: number[]): string {
  const shown = slides.flatMap((s, i) => (s.hidden ? [] : [i]))
  const row = (i: number | undefined): NarrationPlanRow | undefined => {
    const at = i == null ? undefined : talk.jobs.get(slides[i]?.partPath ?? '')
    return at && { slide: i! + 1, ...at }
  }
  const before = row(shown[shown.indexOf(batch[0]!) - 1])
  return narrationPlanFor(talk.plan, {
    slides: batch.flatMap((i) => row(i) ?? []),
    ...(before ? { before } : {}),
    opens: batch[0] === shown[0],
    closes: batch[batch.length - 1] === shown[shown.length - 1],
  })
}

export function userPrompt(
  batch: SlideBrief[],
  opts: GenerateOptions,
  share: number,
  plan = '',
): string {
  const [answers, focus] = asked(opts)
  return [
    answers,
    narrationLength(opts.minutes * share),
    focus,
    plan,
    'Slides:',
    JSON.stringify(
      batch.map((b) =>
        b.fixed
          ? { ...b.brief, notes: undefined, sentences: b.fixed.map((s, i) => `${i}: ${s}`) }
          : b.brief.notes
            ? { slide: b.brief.slide, talk: b.brief.notes, elements: b.brief.elements }
            : b.brief,
      ),
    ),
  ]
    .filter(Boolean)
    .join('\n\n')
}

type Sentence = NonNullable<NarrationEdit['sentences']>[number]

/** The model's answer for a batch as edits; a slide it left out, or answered wrongly, is skipped. */
// how a sentence is spoken, when that is not how it is written
const spoken = (say: unknown, text: string): Partial<Sentence> => {
  const said = typeof say === 'string' ? say.replace(/\s+/g, ' ').trim() : ''
  return said && said !== text ? { say: said } : {}
}

/** An item of a reply as the sentences it holds: each is voiced and timed by itself. */
const sentencesIn = (
  raw: Record<string, unknown> | undefined,
): Array<Pick<Sentence, 'text' | 'say'>> => {
  const parts = splitSentences(typeof raw?.text === 'string' ? raw.text.trim() : '')
  const said = typeof raw?.say === 'string' ? splitSentences(raw.say.trim()) : []
  return parts.map((text, k) => ({
    text,
    ...(said.length === parts.length ? spoken(said[k], text) : {}),
  }))
}

export function editsOf(reply: unknown, batch: SlideBrief[]): NarrationEdit[] {
  if (!Array.isArray(reply)) throw new Error('the reply is not a list of slides')
  const edits: NarrationEdit[] = []
  for (const item of reply as Array<Record<string, unknown>>) {
    const brief = batch.find((b) => b.index + 1 === Number(item?.slide))
    if (!brief || !Array.isArray(item.sentences)) continue
    const appeared = new Set<string>()
    const targetOf = (raw: unknown): { sourceId: string; paragraph?: number } | null => {
      const ref = (typeof raw === 'string' ? { el: raw } : raw) as Record<string, unknown> | null
      const at = /^e(\d+)$/.exec(String(ref?.el ?? ''))
      const sourceId = at ? brief.ids[Number(at[1]) - 1] : undefined
      if (!sourceId) return null
      const paragraph = ref!.paragraph
      return Number.isInteger(paragraph) && (paragraph as number) >= 0
        ? { sourceId, paragraph: paragraph as number }
        : { sourceId }
    }
    const link = (raw: Record<string, unknown>): Partial<Sentence> => {
      const first = targetOf(raw)
      if (!first) return {}
      const keyOf = (t: { sourceId: string; paragraph?: number }): string =>
        `${t.sourceId}/${t.paragraph ?? ''}`
      const kept = [first]
      // a whole element and a paragraph of it are one thing to show: the one named first stays
      const covered = (t: { sourceId: string; paragraph?: number }): boolean =>
        kept.some(
          (k) =>
            k.sourceId === t.sourceId &&
            (k.paragraph == null || t.paragraph == null || k.paragraph === t.paragraph),
        )
      for (const r of Array.isArray(raw.also) ? raw.also : []) {
        const t = targetOf(r)
        if (t && !covered(t)) kept.push(t)
      }
      const also = kept.slice(1)
      const all = [first, ...also]
      let action: 'appear' | 'highlight' = raw.action === 'highlight' ? 'highlight' : 'appear'
      // an object comes onto the slide once; said again, it is pointed at. A sentence about
      // several brings in the ones not there yet
      if (
        action === 'appear' &&
        all.every((t) => appeared.has(keyOf(t)) || appeared.has(`${t.sourceId}/`))
      )
        action = 'highlight'
      if (action === 'appear') for (const t of all) appeared.add(keyOf(t))
      return { ...first, action, ...(also.length ? { also } : {}) }
    }
    const items = item.sentences as Array<Record<string, unknown>>
    // a model that answers a slide read as written with the sentences themselves, not their
    // numbers, has still answered them in order
    const numbered = items.some((s) => s?.i != null)
    const inOrder = !numbered && items.length === brief.fixed?.length
    const sentences = brief.fixed
      ? brief.fixed.map((text, i): Sentence => {
          const raw = numbered
            ? items.find((s) => Number(s?.i) === i)
            : inOrder
              ? items[i]
              : items.find((s) => typeof s?.text === 'string' && s.text.trim() === text)
          return { text, ...(raw ? { ...link(raw), ...spoken(raw.say, text) } : {}) }
        })
      : items.flatMap((raw): Sentence[] =>
          sentencesIn(raw).map((part, k) => ({ ...part, ...(k ? {} : link(raw)) })),
        )
    const language = typeof item.language === 'string' ? item.language.trim() : ''
    if (sentences.length)
      edits.push({
        slideIndex: brief.index,
        ...(/^[a-z]{2,3}(-[a-z0-9]+)*$/i.test(language) ? { language } : {}),
        sentences,
      })
  }
  return edits
}

export async function generateNarration(
  slides: RenderSlide[],
  settings: AiSettings,
  opts: GenerateOptions,
  onProgress: (done: number, total: number) => void,
  signal?: AbortSignal,
): Promise<{ edits: NarrationEdit[]; failed?: string }> {
  const wanted = (opts.slideIndexes ?? slides.map((_, i) => i)).filter(
    (i) => slides[i] && !slides[i].hidden,
  )
  const briefs = await Promise.all(
    wanted.map(async (i) => {
      const notes = await window.slidesApi.getNotes(i).catch(() => '')
      const brief = slideBrief(slides[i]!, i, notes)
      const fixed = opts.source === 'notes' ? splitSentences(notes.trim()) : []
      return fixed.length ? { ...brief, fixed } : brief
    }),
  )
  // a slide read as written with nothing on it to point at needs no model
  const edits: NarrationEdit[] = []
  const ask = briefs.filter((b) => {
    if (!b.fixed || b.ids.length) return true
    edits.push({ slideIndex: b.index, sentences: b.fixed.map((text) => ({ text })) })
    return false
  })
  const batches: SlideBrief[][] = []
  for (let i = 0; i < ask.length; i += SLIDES_PER_CALL)
    batches.push(ask.slice(i, i + SLIDES_PER_CALL))
  let done = 0
  let failed: string | undefined
  onProgress(0, ask.length)
  // the whole talk is planned once; one slide written later is written to the same plan
  const deck = opened
  let talk = opts.slideIndexes ? held : null
  if (!opts.slideIndexes && ask.some((b) => !b.fixed)) {
    try {
      const reply = await askModel(
        settings,
        NARRATION_PLAN_PROMPT,
        [...asked(opts), 'Slides:', JSON.stringify(briefs.map((b) => b.brief))]
          .filter(Boolean)
          .join('\n\n'),
        signal,
      )
      const plan = narrationPlanOf(replyJson(reply))
      if (plan)
        talk = {
          plan,
          jobs: new Map(
            [...plan.slides].flatMap(([n, at]) => {
              const path = slides[n - 1]?.partPath
              return path ? [[path, at] as const] : []
            }),
          ),
        }
    } catch (err) {
      // a talk that could not be planned is still written, slide by slide
      if (signal?.aborted) throw err
    }
  }
  // kept for one slide written later, unless another deck was opened meanwhile
  if (!opts.slideIndexes && deck === opened) held = talk
  for (const batch of batches) {
    let got: NarrationEdit[] = []
    try {
      const reply = await askModel(
        settings,
        NARRATION_PROMPT,
        userPrompt(
          batch,
          opts,
          batch.length / Math.max(1, briefs.length),
          talk
            ? talkFor(
                talk,
                slides,
                batch.map((b) => b.index),
              )
            : '',
        ),
        signal,
      )
      got = editsOf(replyJson(reply), batch)
    } catch (err) {
      if (signal?.aborted) throw err
      // notes are still read as written when the model could not be asked
      if (!batch.some((b) => b.fixed)) throw err
      if (batch.some((b) => !b.fixed)) failed ??= (err as Error).message
    }
    edits.push(...got)
    for (const b of batch) {
      if (b.fixed && !got.some((e) => e.slideIndex === b.index))
        edits.push({ slideIndex: b.index, sentences: b.fixed.map((text) => ({ text })) })
    }
    done += batch.length
    onProgress(done, ask.length)
  }
  edits.sort((a, b) => a.slideIndex - b.slideIndex)
  // the talk is spoken one way from its first slide to its last
  const tone = talk && toneTag(talk.plan.tone) ? talk.plan.tone : undefined
  return {
    edits: tone ? edits.map((e) => ({ ...e, tone })) : edits,
    ...(failed ? { failed } : {}),
  }
}

export type RewriteKind = NarrationRewrite

/** The slide's sentences reworded; each keeps the link of the sentence it took the place of. */
export async function rewriteNarration(
  settings: AiSettings,
  slide: RenderSlide,
  slideIndex: number,
  sentences: Sentence[],
  kind: RewriteKind,
  signal?: AbortSignal,
): Promise<Sentence[]> {
  const brief = slideBrief(slide, slideIndex, '')
  const reply = replyJson(
    await askModel(
      settings,
      NARRATION_REWRITE_PROMPT,
      [
        `Instruction: ${NARRATION_REWRITE[kind]}`,
        `The slide: ${JSON.stringify(brief.brief)}`,
        `Sentences:\n${sentences.map((s, i) => `${i}: ${s.text}`).join('\n')}`,
      ].join('\n\n'),
      signal,
    ),
  )
  if (!Array.isArray(reply)) throw new Error('the reply is not a list of sentences')
  const used = new Set<number>()
  const out = (reply as Array<Record<string, unknown>>).flatMap((raw): Sentence[] => {
    const parts = sentencesIn(raw)
    if (!parts.length) return []
    const i = Number.isInteger(raw.i) ? (raw.i as number) : -1
    const old = !used.has(i) ? sentences[i] : undefined
    if (old) used.add(i)
    const { sourceId, paragraph, action, also } = old ?? {}
    return parts.map((part, k) => ({
      ...part,
      ...(!k && sourceId
        ? {
            sourceId,
            ...(paragraph != null ? { paragraph } : {}),
            action,
            ...(also?.length ? { also } : {}),
          }
        : {}),
    }))
  })
  if (!out.length) throw new Error('the reply has no sentences')
  return out
}
