/**
 * Generate narration: where the script comes from, the questions the model asks of this
 * deck, how long it should run, what to dwell on and the voice; then the script is written
 * and voiced. Exporting is a step of its own, after the script has been looked over.
 */
import React, { useEffect, useState } from 'react'
import { Dropdown } from '@genoffice/ui'
import type { AiSettings } from '@genoffice/ai-provider'
import type { RenderSlide } from '@genoffice/pptx-render'
import { useModalDialog } from './modal-dialog'
import { VideoQuestionsAnswered, VideoQuestionsAsk, videoQuestionsStep } from './VideoQuestions'
import { VoicePicker } from './VoicePicker'
import { useI18n } from '../i18n/locale'
import type { GenerateOptions } from '../narration/generate'
import { setNarrationTarget, useVideoQuestions } from '../narration/questions'
import { NARRATION_MAX_MINUTES } from '../narration/prefs'
import type { NarrationState } from '../narration/use-narration'

export type NarrationDialogMode = { slide?: number }

type Length = 'auto' | 'short' | 'long' | 'custom'
/** A brief and an in-depth talk, as shares of the length the deck takes by itself */
const LENGTH_SHARE = { auto: 1, short: 0.6, long: 1.6 } as const
const halves = (minutes: number): number => Math.max(0.5, Math.round(minutes * 2) / 2)

export function NarrationDialog({
  mode,
  slides,
  aiSettings,
  narration,
  onDone,
  onClose,
}: {
  mode: NarrationDialogMode
  slides: RenderSlide[]
  /** The model the script is written by; null when none is set up */
  aiSettings: AiSettings | null
  narration: NarrationState
  /** The script is written and voiced */
  onDone: () => void
  onClose: () => void
}) {
  const { t, lang } = useI18n()
  const { busy, overview } = narration
  const canWrite = !!aiSettings
  const slideCount = slides.length
  const [chosen, setSource] = useState<GenerateOptions['source'] | null>(null)
  // the model's settings may arrive after the dialog opens
  const source = chosen ?? (aiSettings ? 'ai' : 'notes')
  const [focus, setFocus] = useState('')
  const [length, setLength] = useState<Length>('auto')
  const [custom, setCustom] = useState(3)
  const whole = mode.slide == null
  // one slide asks nothing: it is written the way the deck's talk was asked for
  const asked = useVideoQuestions('narration', slides, aiSettings, lang, whole)
  const step = videoQuestionsStep(asked, whole)
  const natural = asked.minutes
  const minutes =
    length === 'custom' ? custom : natural == null ? 0 : halves(natural * LENGTH_SHARE[length])
  const [withNotes, setWithNotes] = useState(0)
  const { titleId, dialogProps } = useModalDialog(() => {
    if (!busy) onClose()
  })
  const indexes =
    mode.slide != null ? [mode.slide] : Array.from({ length: slideCount }, (_, i) => i)
  const key = indexes.join(',')

  useEffect(() => {
    let gone = false
    void Promise.all(indexes.map((i) => window.slidesApi.getNotes(i).catch(() => ''))).then(
      (notes) => {
        if (!gone) setWithNotes(notes.filter((n) => n.trim()).length)
      },
    )
    return () => {
      gone = true
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [key])

  const scripted = indexes.filter((i) => (overview[i]?.sentences ?? 0) > 0).length
  const run = async (): Promise<void> => {
    const ok = await narration.generate(
      {
        source,
        minutes: mode.slide != null ? 0 : minutes,
        answers: asked.text,
        focus,
        ...(mode.slide != null ? { slideIndexes: [mode.slide] } : {}),
      },
      true,
    )
    if (ok && mode.slide == null) setNarrationTarget(minutes)
    if (ok) onDone()
  }
  const about = (share: number): string => String(halves((natural ?? 0) * share))

  return (
    <div className="modal-backdrop">
      <div className="modal dlg narr-dlg" {...dialogProps}>
        <h2 id={titleId}>{t(mode.slide != null ? 'narrWrite' : 'narrDlgTitle')}</h2>
        <div className="dlg-body">
          {busy ? (
            <>
              <p className="export-video-status">
                {busy.kind === 'voice'
                  ? t('narrVoicing', { slide: busy.slide, slides: busy.slides })
                  : busy.kind === 'write'
                    ? t('narrWriting', { done: busy.done, total: busy.total })
                    : t('narrRewriting')}
              </p>
              <div className="export-video-track" role="progressbar" aria-labelledby={titleId}>
                <div
                  style={{
                    width: `${
                      busy.kind === 'voice'
                        ? 50 +
                          (50 * (busy.slide - 1 + (busy.total ? busy.done / busy.total : 0))) /
                            Math.max(1, busy.slides)
                        : busy.kind === 'write' && busy.total
                          ? (50 * busy.done) / busy.total
                          : 4
                    }%`,
                  }}
                />
              </div>
            </>
          ) : step !== 'form' ? (
            <VideoQuestionsAsk asked={asked} titleId={titleId} />
          ) : (
            <div className="dlg-panel">
              <p className="narr-dlg-lead">{t('narrDlgLead')}</p>
              {whole && <VideoQuestionsAnswered asked={asked} />}
              <section className="dlg-group">
                <div className="dlg-grid">
                  <div className="dlg-field">
                    <span className="dlg-label">{t('narrDlgSource')}</span>
                    <div className="dlg-check-list">
                      <label className="dlg-check">
                        <input
                          type="radio"
                          name="narr-source"
                          checked={source === 'notes'}
                          onChange={() => setSource('notes')}
                        />
                        <span>
                          {t('narrDlgSourceNotes')}
                          <small>
                            {t('narrDlgCount', {
                              notes: withNotes,
                              ai: indexes.length - withNotes,
                            })}
                          </small>
                        </span>
                      </label>
                      <label className="dlg-check">
                        <input
                          type="radio"
                          name="narr-source"
                          checked={source === 'ai'}
                          onChange={() => setSource('ai')}
                        />
                        {t('narrDlgSourceAi')}
                      </label>
                    </div>
                  </div>
                  {mode.slide == null && (
                    <div className="dlg-field">
                      <span className="dlg-label">{t('narrDlgMinutes')}</span>
                      <div className="narr-dlg-length">
                        <Dropdown<Length>
                          value={natural == null && length !== 'custom' ? 'auto' : length}
                          ariaLabel={t('narrDlgMinutes')}
                          options={[
                            {
                              value: 'auto',
                              label:
                                natural == null
                                  ? t('narrDlgMinutesAny')
                                  : t('narrLenAuto', { n: about(1) }),
                            },
                            ...(natural == null
                              ? []
                              : ([
                                  {
                                    value: 'short',
                                    label: t('narrLenShort', { n: about(LENGTH_SHARE.short) }),
                                  },
                                  {
                                    value: 'long',
                                    label: t('narrLenLong', { n: about(LENGTH_SHARE.long) }),
                                  },
                                ] as const)),
                            { value: 'custom', label: t('narrLenCustom') },
                          ]}
                          onPick={setLength}
                        />
                        {length === 'custom' && (
                          <>
                            <input
                              className="dlg-input"
                              type="number"
                              min={0.5}
                              max={NARRATION_MAX_MINUTES}
                              step={0.5}
                              value={custom}
                              aria-label={t('narrLenCustom')}
                              onChange={(e) =>
                                setCustom(
                                  Math.min(
                                    NARRATION_MAX_MINUTES,
                                    Math.max(0.5, Number(e.target.value) || 0.5),
                                  ),
                                )
                              }
                            />
                            <span>{t('narrDlgMinutesN', { n: '' }).trim()}</span>
                          </>
                        )}
                      </div>
                    </div>
                  )}
                  <label className="dlg-field">
                    <span className="dlg-label">{t('narrDlgFocus')}</span>
                    <textarea
                      className="dlg-input"
                      rows={2}
                      value={focus}
                      placeholder={t('narrDlgFocusPlaceholder')}
                      onChange={(e) => setFocus(e.target.value)}
                    />
                  </label>
                  <label className="dlg-field">
                    <span className="dlg-label">{t('narrVoiceLabel')}</span>
                    <VoicePicker narration={narration} />
                  </label>
                </div>
              </section>
              <p className="narr-dlg-note">
                {canWrite
                  ? `${scripted ? `${t('narrDlgReplace')} ` : ''}${t('narrDlgNote')}`
                  : t('narrDlgNoModel')}
              </p>
            </div>
          )}
        </div>
        <div className="modal-actions">
          <button onClick={() => (busy ? narration.cancel() : onClose())}>{t('paneCancel')}</button>
          {!busy && step === 'asking' && <button onClick={asked.skip}>{t('aiClarifySkip')}</button>}
          {!busy && step === 'form' && (
            <button className="primary" disabled={!canWrite} onClick={() => void run()}>
              {t('aiClarifySubmit')}
            </button>
          )}
        </div>
      </div>
    </div>
  )
}
