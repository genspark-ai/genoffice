/**
 * Export as Video: quality, whether saved timings and narrations drive the show, seconds per
 * slide; then the encoding progress with a cancel button, in the same sheet.
 */
import React, { useEffect, useId, useRef, useState } from 'react'
import { Dropdown, NumberSpin } from '@genoffice/ui'
import { FieldError } from './FieldError'
import { useModalDialog } from './modal-dialog'
import { onEnter } from './PickList'
import { fieldReason, typedNumber, wrongNumber } from '../field-reason'
import { useI18n } from '../i18n/locale'
import { pointerOptions } from '../narration/pointer-options'
import { MUSIC, type NarrationPrefs } from '../narration/prefs'
import type { VideoMusic } from '../video-export/music'
import type { VideoExportOptions, VideoExportResult } from '../video-export/export-video'
import type { NarrationPointer } from '../video-export/narration-overlay'

const DEFAULT_SECONDS = 5
const SECONDS = { min: 1, max: 600 }

export function ExportVideoDialog({
  slideCount,
  narration,
  run,
  onClose,
}: {
  slideCount: number
  /** How the Narrate tab is set to show what is being said */
  narration?: Pick<NarrationPrefs, 'pointer' | 'subtitles' | 'music'>
  /** Starts the export once the user confirms; resolves when it ends however it ends */
  run: (
    opts: VideoExportOptions,
    onProgress: (fraction: number) => void,
    signal: AbortSignal,
  ) => Promise<VideoExportResult>
  onClose: () => void
}) {
  const { t } = useI18n()
  const [height, setHeight] = useState<1080 | 720>(1080)
  const [seconds, setSeconds] = useState(String(DEFAULT_SECONDS))
  const [useTimings, setUseTimings] = useState(true)
  const [hasTimings, setHasTimings] = useState(false)
  const [hasScript, setHasScript] = useState(false)
  const [subtitles, setSubtitles] = useState(narration?.subtitles ?? true)
  const [pointer, setPointer] = useState<NarrationPointer>(narration?.pointer ?? 'cursor')
  const [music, setMusic] = useState<VideoMusic>(narration?.music ?? 'none')
  const [progress, setProgress] = useState<number | null>(null)
  const abortRef = useRef<AbortController | null>(null)
  // a stray Escape must not throw away a long encoding: only Cancel stops that
  const { titleId, dialogProps } = useModalDialog(() => {
    if (progress == null) onClose()
  })

  // what the deck holds, as Export waits for it: a click ahead of the answer exports the same
  const deckRef = useRef<Promise<{ timings: boolean; script: boolean }> | null>(null)
  const knownRef = useRef<{ timings: boolean; script: boolean } | null>(null)
  useEffect(() => {
    let cancelled = false
    const timings = Promise.all(
      Array.from({ length: slideCount }, (_, i) => window.slidesApi.getShowTiming(i)),
    ).then((list) => list.some((x) => x.advanceMs != null || x.narrationIds.length > 0))
    const script = (window.slidesApi.getNarrationOverview?.() ?? Promise.resolve([])).then((list) =>
      list.some((o) => o.sentences > 0 && o.audioMs != null),
    )
    void timings.then((v) => !cancelled && setHasTimings(v))
    void script.then((v) => !cancelled && setHasScript(v))
    const both = Promise.all([timings, script]).then(([timed, voiced]) => ({
      timings: timed,
      script: voiced,
    }))
    deckRef.current = both
    void both.then((v) => !cancelled && (knownRef.current = v))
    return () => {
      cancelled = true
    }
  }, [slideCount])

  const secondsWrong = wrongNumber(seconds, String(DEFAULT_SECONDS), SECONDS)
  const secs = typedNumber(seconds) ?? DEFAULT_SECONDS
  const errorId = useId()
  // the script's times are the narration's: without it there is nothing to follow
  const narrated = hasScript && hasTimings && useTimings

  const start = async () => {
    if (secondsWrong) return
    const ac = new AbortController()
    abortRef.current = ac
    setProgress(0)
    try {
      const deck = knownRef.current ??
        (await deckRef.current?.catch(() => null)) ?? { timings: hasTimings, script: hasScript }
      const timed = deck.timings && useTimings
      const follows = deck.script && timed
      await run(
        {
          height,
          defaultSlideMs: secs * 1000,
          useTimings: timed,
          subtitles: follows && subtitles,
          pointer: follows ? pointer : 'none',
          music,
        },
        setProgress,
        ac.signal,
      )
    } finally {
      onClose()
    }
  }

  const cancel = () => {
    if (progress == null) onClose()
    else abortRef.current?.abort()
  }

  return (
    <div className="modal-backdrop">
      <div className="modal dlg export-video-dialog" {...dialogProps}>
        <h2 id={titleId}>{t('appExportVideoTitle')}</h2>
        <div className="dlg-body" onKeyDown={onEnter(() => void start())}>
          {progress == null ? (
            <div className="dlg-panel">
              <section className="dlg-group">
                <div className="dlg-grid">
                  <label className="dlg-field">
                    <span className="dlg-label">{t('appExportVideoResolution')}</span>
                    <Dropdown
                      value={height === 720 ? '720' : '1080'}
                      ariaLabel={t('appExportVideoResolution')}
                      options={[
                        { value: '1080', label: 'Full HD (1080p)' },
                        { value: '720', label: 'HD (720p)' },
                      ]}
                      onPick={(v) => setHeight(v === '720' ? 720 : 1080)}
                    />
                  </label>
                  <div className="dlg-field">
                    <span className="dlg-label">{t('appExportVideoTiming')}</span>
                    <label className="dlg-check">
                      <input
                        type="checkbox"
                        disabled={!hasTimings}
                        checked={hasTimings && useTimings}
                        onChange={(e) => setUseTimings(e.target.checked)}
                      />
                      {t('appExportVideoUseTimings')}
                    </label>
                  </div>
                  <label className="export-video-under export-video-seconds">
                    <span className="dlg-label">{t('appExportVideoSeconds')}</span>
                    <NumberSpin>
                      <input
                        type="number"
                        min={SECONDS.min}
                        max={SECONDS.max}
                        aria-invalid={secondsWrong}
                        aria-describedby={secondsWrong ? errorId : undefined}
                        step={1}
                        value={seconds}
                        onChange={(e) => setSeconds(e.target.value)}
                      />
                    </NumberSpin>
                  </label>
                  <FieldError
                    id={errorId}
                    error={secondsWrong ? fieldReason(t, typedNumber(seconds), SECONDS) : null}
                    place="last"
                  />
                  {hasScript && (
                    <>
                      <div className="dlg-field">
                        <span className="dlg-label">{t('narrSubtitles')}</span>
                        <label className="dlg-check">
                          <input
                            type="checkbox"
                            disabled={!narrated}
                            checked={narrated && subtitles}
                            onChange={(e) => setSubtitles(e.target.checked)}
                          />
                          {t('narrSubtitlesBurn')}
                        </label>
                      </div>
                      <label className="dlg-field">
                        <span className="dlg-label">{t('narrPointer')}</span>
                        <Dropdown<NarrationPointer>
                          disabled={!narrated}
                          value={pointer}
                          ariaLabel={t('narrPointer')}
                          options={pointerOptions(t)}
                          onPick={setPointer}
                        />
                      </label>
                    </>
                  )}
                  <label className="dlg-field">
                    <span className="dlg-label">{t('narrMusic')}</span>
                    <Dropdown<VideoMusic>
                      value={music}
                      ariaLabel={t('narrMusic')}
                      options={MUSIC.map(([value, key]) => ({ value, label: t(key) }))}
                      onPick={setMusic}
                    />
                  </label>
                </div>
              </section>
            </div>
          ) : (
            <>
              <p className="export-video-status">
                {t('appExportVideoProgress', { percent: Math.floor(progress * 100) })}
              </p>
              <div
                className="export-video-track"
                role="progressbar"
                aria-labelledby={titleId}
                aria-valuenow={progress * 100}
              >
                <div style={{ width: `${progress * 100}%` }} />
              </div>
            </>
          )}
        </div>
        <div className="modal-actions">
          <button onClick={cancel}>{t('appExportVideoCancel')}</button>
          {progress == null && (
            <button className="primary" disabled={secondsWrong} onClick={() => void start()}>
              {t('appExportVideoCreate')}
            </button>
          )}
        </div>
      </div>
    </div>
  )
}
