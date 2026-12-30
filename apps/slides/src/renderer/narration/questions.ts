/**
 * The questions asked before a narrated video or a short film is made: the model reads the
 * deck and asks what it cannot tell from it. What was asked and answered is kept for the
 * open deck, so making the video again does not ask again.
 */
import { useEffect, useMemo, useRef, useSyncExternalStore } from 'react'
import type { AiSettings } from '@genoffice/ai-provider'
import {
  videoAnswers,
  videoQuestionsOf,
  videoQuestionsPrompt,
  videoQuestionsRequest,
  type VideoKind,
  type VideoQuestions,
} from '@genoffice/pipelines/slides/video-questions'
import type { RenderNode, RenderSlide } from '@genoffice/pptx-render'
import { filmBrief } from '../film/brief'
import { askModel, replyJson } from './llm'

export interface VideoAnswer {
  q: string
  a: string
}

interface Asked extends VideoQuestions {
  /** The deck as it was read: asked again once it says something else */
  deck: string
  language: string
  /** What was answered; empty when the questions were skipped, null until either */
  answered: VideoAnswer[] | null
  /** The model did not answer: the dialog goes on without questions and asks when next opened */
  failed?: boolean
}

interface Reading {
  deck: string
  language: string
  /** The model asked: one that hangs is not waited for once another is set */
  model: string
  /** The user did not wait: the questions count as skipped when they arrive */
  skipped: boolean
}

const asked = new Map<VideoKind, Asked>()
const reading = new Map<VideoKind, Reading>()
const listeners = new Set<() => void>()
let version = 0
let target = 0

const changed = (): void => {
  version++
  for (const l of listeners) l()
}
const subscribe = (l: () => void): (() => void) => {
  listeners.add(l)
  return () => listeners.delete(l)
}

/** Minutes the narration of the open deck was last asked to run; 0 when left to the content. */
export const narrationTarget = (): number => target

export function setNarrationTarget(minutes: number): void {
  target = minutes
}

/** Another deck was opened: what was asked of the last one is not about this one. */
export function forgetVideoQuestions(): void {
  asked.clear()
  reading.clear()
  target = 0
  changed()
}

const languageName = (lang: string): string => {
  try {
    return new Intl.DisplayNames(['en'], { type: 'language' }).of(lang) ?? lang
  } catch {
    return lang
  }
}

const pictureCount = (nodes: RenderNode[]): number =>
  nodes.reduce(
    (n, node) =>
      n +
      (node.type === 'group'
        ? pictureCount(node.children)
        : node.type === 'picture' && !node.redact && !node.media
          ? 1
          : 0),
    0,
  )

/** The deck as the model asking about it reads it: what each slide says and how many pictures it has. */
export function videoQuestionsBrief(slides: RenderSlide[]): { slides: Record<string, unknown>[] } {
  const shown = slides.filter((s) => !s.hidden)
  return {
    slides: filmBrief(shown, new Map()).brief.slides.map((slide, i) => {
      const pictures = pictureCount(shown[i]!.nodes)
      return pictures ? { ...slide, pictures } : slide
    }),
  }
}

/** What the deck was asked, once its questions are in. */
export const heldVideoQuestions = (kind: VideoKind): Readonly<Asked> | undefined => asked.get(kind)

export function readVideoQuestions(
  kind: VideoKind,
  deck: string,
  language: string,
  brief: object,
  settings: AiSettings,
): void {
  // questions that arrived since the caller last looked are the ones to answer
  const have = asked.get(kind)
  if (have?.deck === deck && have.language === language && !have.failed) return
  const now = reading.get(kind)
  const model = JSON.stringify(settings)
  if (now?.deck === deck && now.language === language && now.model === model) return
  const mine: Reading = { deck, language, model, skipped: false }
  reading.set(kind, mine)
  changed()
  void askModel(
    settings,
    videoQuestionsPrompt(kind, language),
    videoQuestionsRequest(brief),
    new AbortController().signal,
  )
    .then((reply): VideoQuestions & { failed?: boolean } => videoQuestionsOf(replyJson(reply)))
    .catch(() => ({ questions: [], failed: true }))
    .then((got) => {
      // another deck, or the deck as it now reads, was asked about meanwhile
      if (reading.get(kind) !== mine) return
      reading.delete(kind)
      asked.set(kind, { ...got, deck, language, answered: mine.skipped ? [] : null })
      changed()
    })
}

export interface VideoQuestionsState extends VideoQuestions {
  /** The model is reading the deck and the user is waiting for its questions */
  asking: boolean
  answered: VideoAnswer[] | null
  /** The answers given, none for a skip, null to be asked again */
  setAnswered: (answered: VideoAnswer[] | null) => void
  /** Go on without waiting for the questions */
  skip: () => void
  /** The answers as a request quotes them */
  text: string
}

export function useVideoQuestions(
  kind: VideoKind,
  slides: RenderSlide[],
  settings: AiSettings | null,
  lang: string,
  /** false where nothing is asked (one slide, a film being played): what was answered still holds */
  wanted: boolean,
): VideoQuestionsState {
  useSyncExternalStore(subscribe, () => version)
  const brief = useMemo(() => videoQuestionsBrief(slides), [slides])
  const deck = useMemo(() => JSON.stringify(brief), [brief])
  const language = languageName(lang)
  const about = <T extends { deck: string; language: string }>(x: T | undefined): T | null =>
    x?.deck === deck && x.language === language ? x : null
  const current = about(asked.get(kind))
  const now = about(reading.get(kind))
  const latest = useRef({ brief, settings })
  latest.current = { brief, settings }
  const need = wanted && !!settings && !current

  useEffect(() => {
    if (!asked.get(kind)?.failed) return
    asked.delete(kind)
    changed()
  }, [kind])

  const model = useMemo(() => JSON.stringify(settings), [settings])
  useEffect(() => {
    const { brief, settings } = latest.current
    if (need && settings) readVideoQuestions(kind, deck, language, brief, settings)
  }, [need, kind, language, deck, model])

  return {
    questions: current?.questions ?? [],
    ...(current?.minutes != null ? { minutes: current.minutes } : {}),
    asking: need && !now?.skipped,
    answered: current?.answered ?? null,
    setAnswered: (answered) => {
      const kept = about(asked.get(kind))
      if (!kept) return
      asked.set(kind, { ...kept, answered })
      changed()
    },
    skip: () => {
      if (!now) return
      now.skipped = true
      changed()
    },
    text: videoAnswers(current?.answered ?? []),
  }
}
