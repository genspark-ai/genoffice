/**
 * The questions the model asks of the deck before its video is made, in the dialog that
 * makes it: the survey card of the AI panel while they are open, what was answered after.
 */
import React from 'react'
import { ClarifyCard } from '../ai/ClarifyCard'
import { useI18n } from '../i18n/locale'
import type { VideoQuestionsState } from '../narration/questions'

export type VideoQuestionsStep = 'asking' | 'ask' | 'form'

/** `ask` is false where the dialog asks nothing of its own (one slide of the deck). */
export const videoQuestionsStep = (asked: VideoQuestionsState, ask = true): VideoQuestionsStep =>
  !ask
    ? 'form'
    : asked.asking
      ? 'asking'
      : asked.questions.length && asked.answered == null
        ? 'ask'
        : 'form'

export function VideoQuestionsAsk({
  asked,
  titleId,
}: {
  asked: VideoQuestionsState
  titleId: string
}) {
  const { t } = useI18n()
  if (asked.asking)
    return (
      <>
        <p className="export-video-status">{t('videoQAsking')}</p>
        <div
          className="export-video-track film-working"
          role="progressbar"
          aria-labelledby={titleId}
        >
          <div />
        </div>
      </>
    )
  const decide = t('aiClarifyDecideAnswer')
  return (
    <ClarifyCard
      questions={asked.questions.map((q, i) => ({
        id: `q${i}`,
        label: q.question,
        options: q.options,
        multi: q.multi,
      }))}
      title={t('videoQTitle')}
      submitLabel={t('videoQDone')}
      // a question left to the model is not an answer to quote
      onSubmit={(_text, qa) => asked.setAnswered(qa.filter((x) => x.a !== decide))}
      onSkip={() => asked.setAnswered([])}
    />
  )
}

/** What was answered, with the way back to the questions. */
export function VideoQuestionsAnswered({ asked }: { asked: VideoQuestionsState }) {
  const { t } = useI18n()
  if (!asked.questions.length) return null
  return (
    <div className="video-q-answered">
      {(asked.answered ?? []).map((x) => (
        <div key={x.q} className="ai-clarify-answered-row">
          <div className="ai-clarify-answered-q">{x.q}</div>
          <div className="ai-clarify-answered-a">{x.a}</div>
        </div>
      ))}
      <button onClick={() => asked.setAnswered(null)}>
        {t(asked.answered?.length ? 'videoQAgain' : 'videoQAnswer')}
      </button>
    </div>
  )
}
