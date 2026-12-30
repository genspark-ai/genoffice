/**
 * Short film: asks its format, length, voice and what to bring out, has the film made (a
 * storyboard, the voice, the pictures, the drawing), then plays it here beside the lines it
 * speaks. From the player the lines are edited and voiced again, the film is changed in the
 * user's words, made anew, or exported.
 */
import React, { useCallback, useEffect, useRef, useState } from 'react'
import type { AiSettings } from '@genoffice/ai-provider'
import { FILM_SECONDS, FILM_SIZE, type FilmShape } from '@genoffice/pipelines/slides/film-prompts'
import { NARRATION_REWRITE } from '@genoffice/pipelines/slides/narration-prompts'
import type { RenderSlide } from '@genoffice/pptx-render'
import { Dropdown } from '@genoffice/ui'
import { FilmScript, filmLines, filmLinesDue, type FilmLineDraft } from './FilmScript'
import { useModalDialog } from './modal-dialog'
import { VideoQuestionsAnswered, VideoQuestionsAsk, videoQuestionsStep } from './VideoQuestions'
import { VoicePicker } from './VoicePicker'
import { showToast } from './toast-bus'
import { filmPictures } from '../film/pictures'
import { generateFilm, type Film, type FilmRevise, type FilmStage } from '../film/generate'
import { FILM_AUDIO_RATE } from '../film/loudness'
import { FilmRunner } from '../film/runner'
import { filmSound } from '../film/voice'
import { useI18n } from '../i18n/locale'
import { useVideoQuestions } from '../narration/questions'
import type { NarrationState } from '../narration/use-narration'
import type { VideoExportResult } from '../video-export/export-video'

const PREVIEW_SCALE = 0.5
const STAGE_KEY = {
  plan: 'filmPlanning',
  produce: 'filmProducing',
  write: 'filmWriting',
  check: 'filmChecking',
  fix: 'filmFixing',
} as const
const SHAPES: FilmShape[] = ['landscape', 'portrait']
const SHAPE_KEY = { portrait: 'filmShapePortrait', landscape: 'filmShapeLandscape' } as const

const clock = (s: number): string =>
  `${Math.floor(s / 60)}:${String(Math.floor(s % 60)).padStart(2, '0')}`

interface Player {
  runner: FilmRunner
  audio: AudioContext | null
  buffer: AudioBuffer | null
  source: AudioBufferSourceNode | null
  /** Wall-clock second the film's zero sits at while playing */
  zero: number
  raf: number
  drawing: boolean
  /** The time asked for while a frame was being drawn */
  wanted: number | null
}

export function FilmDialog({
  film,
  slides,
  images,
  aiSettings,
  narration,
  onFilm,
  runExport,
  onClose,
}: {
  /** The film made for this deck earlier in the session */
  film: Film | null
  slides: RenderSlide[]
  images: Map<string, HTMLImageElement>
  aiSettings: AiSettings | null
  /** The film speaks in the narration voice, at its speed */
  narration: NarrationState
  onFilm: (film: Film) => void
  runExport: (
    film: Film,
    pictures: Record<string, ImageBitmap>,
    height: 1080 | 720,
    onProgress: (fraction: number) => void,
    signal: AbortSignal,
  ) => Promise<VideoExportResult>
  onClose: () => void
}) {
  const { t, lang } = useI18n()
  const [seconds, setSeconds] = useState<number>(30)
  const [shape, setShape] = useState<FilmShape>(film?.shape ?? 'landscape')
  const [focus, setFocus] = useState('')
  const [change, setChange] = useState('')
  // the film's lines as edited in the player; null while they are the film's own
  const [draft, setDraft] = useState<FilmLineDraft[][] | null>(null)
  const [stage, setStage] = useState<FilmStage | null>(null)
  const [setup, setSetup] = useState(!film)
  const [height, setHeight] = useState<1080 | 720>(1080)
  const [progress, setProgress] = useState<number | null>(null)
  const [playing, setPlaying] = useState(false)
  const [at, setAt] = useState(0)
  const [ready, setReady] = useState(false)
  const abortRef = useRef<AbortController | null>(null)
  const canvasRef = useRef<HTMLCanvasElement | null>(null)
  const playerRef = useRef<Player | null>(null)
  const atRef = useRef(0)
  const busy = stage != null || progress != null
  // asked while the film is being set up, not while one is played or changed
  const asked = useVideoQuestions('film', slides, aiSettings, lang, setup || !film)
  const step = videoQuestionsStep(asked)
  // a stray Escape must not throw away a film being written or encoded
  const { titleId, dialogProps } = useModalDialog(() => {
    if (!busy) onClose()
  })

  // the deck was closed under the dialog: what is being written is for a deck that is gone
  const goneRef = useRef(false)
  useEffect(() => {
    goneRef.current = false
    return () => {
      goneRef.current = true
      abortRef.current?.abort()
    }
  }, [])

  const show = useCallback(async (time: number): Promise<void> => {
    const p = playerRef.current
    const canvas = canvasRef.current
    if (!p || !canvas) return
    if (p.drawing) {
      p.wanted = time
      return
    }
    p.drawing = true
    try {
      // the frame last asked for is the one left on screen, however fast the asking
      for (let next: number | null = time; next != null;) {
        p.wanted = null
        const frame = await p.runner.frame(next)
        canvas.getContext('2d')?.drawImage(frame, 0, 0, canvas.width, canvas.height)
        frame.close()
        next = p.wanted
      }
    } catch {
      // the player was closed under the request
    } finally {
      p.drawing = false
    }
  }, [])

  const pause = useCallback((): void => {
    const p = playerRef.current
    if (!p) return
    cancelAnimationFrame(p.raf)
    try {
      p.source?.stop()
    } catch {
      // not started
    }
    p.source = null
    setPlaying(false)
  }, [])

  const play = useCallback((): void => {
    const p = playerRef.current
    if (!p) return
    const from = atRef.current >= p.runner.seconds - 0.05 ? 0 : atRef.current
    cancelAnimationFrame(p.raf)
    try {
      p.source?.stop()
    } catch {
      // not started
    }
    const now = (): number => (p.audio ? p.audio.currentTime : performance.now() / 1000)
    if (p.audio && p.buffer) {
      void p.audio.resume()
      p.source = p.audio.createBufferSource()
      p.source.buffer = p.buffer
      p.source.connect(p.audio.destination)
      p.source.start(0, from)
    }
    p.zero = now() - from
    setPlaying(true)
    const tick = (): void => {
      const time = now() - p.zero
      if (time >= p.runner.seconds) {
        atRef.current = p.runner.seconds
        setAt(p.runner.seconds)
        pause()
        return
      }
      atRef.current = time
      setAt(time)
      void show(time)
      p.raf = requestAnimationFrame(tick)
    }
    p.raf = requestAnimationFrame(tick)
  }, [pause, show])

  // the player lives while a film is shown: its worker, and the soundtrack as it will export
  const shown = !setup && !stage ? film : null
  useEffect(() => {
    if (!shown) return
    let gone = false
    let made: Player | null = null
    void (async () => {
      try {
        const runner = await FilmRunner.open(
          { script: shown.script, plan: shown.plan, size: FILM_SIZE[shown.shape] },
          await filmPictures(shown.pictures),
          PREVIEW_SCALE,
        )
        if (gone) return runner.close()
        made = {
          runner,
          audio: null,
          buffer: null,
          source: null,
          zero: 0,
          raf: 0,
          drawing: false,
          wanted: null,
        }
        playerRef.current = made
        atRef.current = 0
        setAt(0)
        void show(0)
        const sound = await filmSound(runner, shown.voice)
        if (gone) return
        if (sound) {
          made.audio = new AudioContext({ sampleRate: FILM_AUDIO_RATE })
          made.buffer = made.audio.createBuffer(2, sound.left.length, FILM_AUDIO_RATE)
          made.buffer.copyToChannel(sound.left, 0)
          made.buffer.copyToChannel(sound.right, 1)
        }
        // playing waits for the soundtrack, so a film never starts without it
        setReady(true)
      } catch (e) {
        if (!gone) showToast(t('filmFailed', { error: String(e) }), 'error')
      }
    })()
    return () => {
      gone = true
      setReady(false)
      pause()
      made?.runner.close()
      void made?.audio?.close()
      playerRef.current = null
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [shown])

  const write = async (revise?: FilmRevise): Promise<void> => {
    if (!aiSettings) return
    const ac = new AbortController()
    abortRef.current = ac
    setStage(revise?.lines && !revise.change?.trim() ? 'produce' : 'plan')
    try {
      // a deck written here was written around a core hook: the film starts from the same one
      const hook = (await window.slidesApi.loadStyleSidecar().catch(() => null))?.coreHook
      const made = await generateFilm(
        {
          slides,
          images,
          settings: aiSettings,
          ask: {
            seconds,
            shape: revise?.film.shape ?? shape,
            focus,
            answers: asked.text,
            ...(hook ? { hook } : {}),
            voice: { voice: narration.prefs.voice, speed: narration.prefs.speed },
          },
          ...(revise ? { revise } : {}),
        },
        setStage,
        ac.signal,
      )
      if (goneRef.current) return
      onFilm(made)
      setDraft(null)
      setChange('')
      setSetup(false)
    } catch (e) {
      if (!ac.signal.aborted)
        showToast(t('filmFailed', { error: e instanceof Error ? e.message : String(e) }), 'error')
    } finally {
      setStage(null)
    }
  }

  const voiceNow = { voice: narration.prefs.voice, speed: narration.prefs.speed }
  const rows = film ? (draft ?? filmLines(film)) : []
  const due = !!film && filmLinesDue(film, rows, voiceNow)
  // what the film is changed from: its lines as they read here, when they differ from its own
  const from = (f: Film): FilmRevise => ({ film: f, ...(due ? { lines: rows } : {}) })

  const exportIt = async (): Promise<void> => {
    if (!film) return
    pause()
    const ac = new AbortController()
    abortRef.current = ac
    setProgress(0)
    try {
      const r = await runExport(
        film,
        await filmPictures(film.pictures),
        height,
        setProgress,
        ac.signal,
      )
      if (r.ok && !goneRef.current) onClose()
    } finally {
      setProgress(null)
    }
  }

  const cancel = (): void => {
    if (busy) abortRef.current?.abort()
    else onClose()
  }

  return (
    <div className="modal-backdrop">
      <div className={`modal dlg film-dlg${shown ? ' film-dlg-player' : ''}`} {...dialogProps}>
        <h2 id={titleId}>{t('filmDlgTitle')}</h2>
        <div className="dlg-body">
          {stage ? (
            <>
              <p className="export-video-status">{t(STAGE_KEY[stage])}</p>
              <div
                className="export-video-track film-working"
                role="progressbar"
                aria-labelledby={titleId}
              >
                <div />
              </div>
            </>
          ) : (setup || !film) && step !== 'form' ? (
            <VideoQuestionsAsk asked={asked} titleId={titleId} />
          ) : setup || !film ? (
            <div className="dlg-panel">
              <p className="narr-dlg-lead">{t('filmDlgLead')}</p>
              <VideoQuestionsAnswered asked={asked} />
              <section className="dlg-group">
                <div className="dlg-grid">
                  <div className="dlg-field">
                    <span className="dlg-label">{t('filmDlgShape')}</span>
                    <div className="film-seg" role="radiogroup" aria-label={t('filmDlgShape')}>
                      {SHAPES.map((s) => (
                        <button
                          key={s}
                          role="radio"
                          aria-checked={shape === s}
                          className={shape === s ? 'active' : ''}
                          onClick={() => setShape(s)}
                        >
                          {t(SHAPE_KEY[s])}
                        </button>
                      ))}
                    </div>
                  </div>
                  <div className="dlg-field">
                    <span className="dlg-label">{t('filmDlgSeconds')}</span>
                    <div className="film-seg" role="radiogroup" aria-label={t('filmDlgSeconds')}>
                      {FILM_SECONDS.map((n) => (
                        <button
                          key={n}
                          role="radio"
                          aria-checked={seconds === n}
                          className={seconds === n ? 'active' : ''}
                          onClick={() => setSeconds(n)}
                        >
                          {t('filmDlgSecondsN', { n })}
                        </button>
                      ))}
                    </div>
                  </div>
                  <div className="dlg-field">
                    <span className="dlg-label">{t('narrVoiceLabel')}</span>
                    <VoicePicker narration={narration} />
                  </div>
                  <label className="dlg-field">
                    <span className="dlg-label">{t('narrDlgFocus')}</span>
                    <textarea
                      className="dlg-input"
                      rows={2}
                      value={focus}
                      placeholder={t('filmDlgFocusPlaceholder')}
                      onChange={(e) => setFocus(e.target.value)}
                    />
                  </label>
                </div>
              </section>
              <p className="narr-dlg-note">{aiSettings ? t('filmDlgNote') : t('narrDlgNoModel')}</p>
            </div>
          ) : (
            <div className="film-stage">
              <div className="film-player">
                <canvas
                  ref={canvasRef}
                  className={`film-screen film-screen-${film.shape}`}
                  width={FILM_SIZE[film.shape].width * PREVIEW_SCALE}
                  height={FILM_SIZE[film.shape].height * PREVIEW_SCALE}
                />
                {progress != null ? (
                  <>
                    <p className="export-video-status">
                      {t('filmExporting', { percent: Math.round(progress * 100) })}
                    </p>
                    <div
                      className="export-video-track"
                      role="progressbar"
                      aria-labelledby={titleId}
                    >
                      <div style={{ width: `${Math.round(progress * 100)}%` }} />
                    </div>
                  </>
                ) : (
                  <>
                    <div className="film-transport">
                      <button
                        className="film-play"
                        disabled={!ready}
                        aria-label={t(playing ? 'filmPause' : 'filmPlay')}
                        onClick={() => (playing ? pause() : play())}
                      >
                        {playing ? '❚❚' : '▶'}
                      </button>
                      <input
                        type="range"
                        min={0}
                        max={film.seconds}
                        step={0.01}
                        value={Math.min(at, film.seconds)}
                        aria-label={t('filmDlgSeconds')}
                        onChange={(e) => {
                          pause()
                          const v = Number(e.target.value)
                          atRef.current = v
                          setAt(v)
                          void show(v)
                        }}
                      />
                      <span className="film-clock">
                        {clock(at)} / {clock(film.seconds)}
                      </span>
                    </div>
                    <label className="dlg-field film-change">
                      <span className="dlg-label">{t('filmChange')}</span>
                      <textarea
                        className="dlg-input"
                        rows={2}
                        value={change}
                        placeholder={t('filmChangePlaceholder')}
                        onChange={(e) => setChange(e.target.value)}
                      />
                    </label>
                  </>
                )}
              </div>
              <FilmScript
                film={film}
                rows={rows}
                at={at}
                playing={playing}
                ready={ready}
                working={busy}
                canWrite={!!aiSettings}
                narration={narration}
                onRows={setDraft}
                onListen={(second) => {
                  if (second == null) return playing ? pause() : play()
                  atRef.current = second
                  setAt(second)
                  play()
                }}
                onVoice={() => void write({ film, lines: rows })}
                onRewrite={(kind) =>
                  void write({
                    ...from(film),
                    change: `Reword the lines the film speaks, and nothing else. ${NARRATION_REWRITE[kind]}`,
                  })
                }
              />
            </div>
          )}
        </div>
        <div className="modal-actions">
          <button onClick={cancel}>{t('paneCancel')}</button>
          {!busy && (setup || !film) && step === 'asking' && (
            <button onClick={asked.skip}>{t('aiClarifySkip')}</button>
          )}
          {!busy && (setup || !film) && step === 'form' && (
            <button className="primary" disabled={!aiSettings} onClick={() => void write()}>
              {t('filmDlgGenerate')}
            </button>
          )}
          {!busy && !setup && film && (
            <>
              <button
                onClick={() => {
                  pause()
                  setSetup(true)
                }}
              >
                {t('filmRedo')}
              </button>
              <button
                disabled={!aiSettings || !change.trim()}
                onClick={() => void write({ ...from(film), change })}
              >
                {t('filmRevise')}
              </button>
              <Dropdown
                className="film-height"
                value={String(height)}
                ariaLabel={t('appExportVideoResolution')}
                options={[
                  { value: '1080', label: '1080p' },
                  { value: '720', label: '720p' },
                ]}
                onPick={(v) => setHeight(v === '720' ? 720 : 1080)}
              />
              <button className="primary" onClick={() => void exportIt()}>
                {t('filmExport')}
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  )
}
