/**
 * The questions put to the person before a deck is made into a narrated video or a short
 * film: the model reads the deck and asks what it cannot tell from it, and the answers go
 * into the request that writes the video.
 *
 * Free of the pptx engine: the renderer imports this file on its own.
 */
import { fillTemplate } from './design-parts'
import videoQuestionsMd from './prompts/video-questions.md?raw'

export type VideoKind = 'narration' | 'film'

export interface VideoQuestion {
  question: string
  options: string[]
  /** Several of the options can hold at once */
  multi: boolean
}

export interface VideoQuestions {
  questions: VideoQuestion[]
  /** Narration: how long a video of the deck runs when it keeps moving */
  minutes?: number
}

const MAX_QUESTIONS = 4
const MAX_OPTIONS = 4
const MAX_MINUTES = 120

const KIND: Record<VideoKind, { kind: string; aim: string; shape: string }> = {
  narration: {
    kind: 'a narrated video: a presenter talks through every slide from the first to the last',
    aim: `What decides how the talk is written: who listens and what they already know; what the presenter wants them to take away or to do; which parts deserve the time and which can be passed quickly; the stance the presenter takes toward the material.

Also estimate "minutes": how long a narrated video of this deck runs when it keeps moving, as a number. A slide with substance takes ten to fifteen seconds, one dense with figures up to twenty, a cover or closing slide about five.`,
    shape: '{"questions": [{"q": "…", "options": ["…", "…"], "multi": false}], "minutes": 4}',
  },
  film: {
    kind: 'a short film: one continuous piece of 20 to 40 seconds that makes a single point, with most of the deck left out',
    aim: `What decides the film, most important first: which one line it argues (offer the strongest lines this deck supports as the options, each worded as the film would say it); who will watch it and where; which figure or picture has to be in it.`,
    shape: '{"questions": [{"q": "…", "options": ["…", "…"], "multi": false}]}',
  },
}

export function videoQuestionsPrompt(kind: VideoKind, language: string): string {
  return fillTemplate(videoQuestionsMd.trimEnd(), { ...KIND[kind], language })
}

export const videoQuestionsRequest = (brief: unknown): string =>
  `The deck:\n\n${JSON.stringify(brief)}`

const line = (v: unknown): string => (typeof v === 'string' ? v.replace(/\s+/g, ' ').trim() : '')

/** The questions in a reply; one without a question or two options to choose from is left out. */
export function videoQuestionsOf(reply: unknown): VideoQuestions {
  const data = (reply ?? {}) as { questions?: unknown; minutes?: unknown }
  const questions = (Array.isArray(data.questions) ? data.questions : [])
    .flatMap((raw): VideoQuestion[] => {
      const item = (raw ?? {}) as { q?: unknown; options?: unknown; multi?: unknown }
      const question = line(item.q)
      const options = [
        ...new Set((Array.isArray(item.options) ? item.options : []).map(line).filter(Boolean)),
      ].slice(0, MAX_OPTIONS)
      return question && options.length >= 2
        ? [{ question, options, multi: item.multi === true }]
        : []
    })
    .slice(0, MAX_QUESTIONS)
  const minutes = Number(data.minutes)
  return {
    questions,
    ...(minutes > 0 && minutes <= MAX_MINUTES ? { minutes: Math.round(minutes * 2) / 2 } : {}),
  }
}

/** The answered questions as the lines a request quotes; '' when none is answered. */
export function videoAnswers(answered: ReadonlyArray<{ q: string; a: string }>): string {
  return answered
    .flatMap(({ q, a }) => (line(q) && line(a) ? [`- ${line(q)} — ${line(a)}`] : []))
    .join('\n')
}
