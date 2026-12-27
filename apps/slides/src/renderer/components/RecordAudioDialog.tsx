/** Insert › Audio › Record Audio…: record from the microphone, listen, insert as an audio object */
import { useEffect, useId, useRef, useState } from 'react'
import { fieldLabel } from '@genoffice/ui'
import { useI18n } from '../i18n/locale'
import { takeAsWav } from '../narration/encode'
import { NarrationRecorder } from '../narration/recorder'
import { FieldError } from './FieldError'
import { useModalDialog } from './modal-dialog'
import { onEnter } from './PickList'

type Phase = 'idle' | 'starting' | 'recording' | 'recorded' | 'denied' | 'failed'

const clock = (ms: number): string => {
  const s = Math.floor(ms / 1000)
  return `${Math.floor(s / 60)}:${String(s % 60).padStart(2, '0')}`
}

export function RecordAudioDialog({
  onInsert,
  onClose,
}: {
  onInsert: (name: string, wavBase64: string) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [name, setName] = useState(() => t('ribbonRecordedSound'))
  const [phase, setPhase] = useState<Phase>('idle')
  const [elapsed, setElapsed] = useState(0)
  const [busy, setBusy] = useState(false)
  const recorderRef = useRef<NarrationRecorder | null>(null)
  const takeRef = useRef<Blob | null>(null)
  const playerRef = useRef<HTMLAudioElement | null>(null)

  const stopPlayback = () => {
    const player = playerRef.current
    if (!player) return
    player.pause()
    URL.revokeObjectURL(player.src)
    playerRef.current = null
  }
  const release = () => {
    recorderRef.current?.dispose()
    recorderRef.current = null
    stopPlayback()
  }
  // the microphone and the player are let go however the dialog goes away
  useEffect(() => release, []) // eslint-disable-line react-hooks/exhaustive-deps
  const close = () => {
    release()
    onClose()
  }
  const { titleId, dialogProps } = useModalDialog(close)
  const errorId = useId()
  const failed = phase === 'denied' || phase === 'failed'

  useEffect(() => {
    if (phase !== 'recording') return
    const timer = window.setInterval(() => setElapsed(recorderRef.current?.elapsedMs() ?? 0), 200)
    return () => window.clearInterval(timer)
  }, [phase])

  const record = async () => {
    stopPlayback()
    takeRef.current = null
    setElapsed(0)
    setPhase('starting')
    if (!(await window.slidesApi.microphoneAccess())) return setPhase('denied')
    try {
      recorderRef.current = await NarrationRecorder.start()
      setPhase('recording')
    } catch {
      setPhase('failed')
    }
  }

  const stop = async () => {
    const recorder = recorderRef.current
    if (!recorder) return
    recorderRef.current = null
    const { audio, endMs } = await recorder.stop()
    takeRef.current = audio.size > 0 ? audio : null
    setElapsed(endMs)
    setPhase(takeRef.current ? 'recorded' : 'failed')
  }

  const play = () => {
    stopPlayback()
    if (!takeRef.current) return
    playerRef.current = new Audio(URL.createObjectURL(takeRef.current))
    void playerRef.current.play().catch(() => {})
  }

  const insert = async () => {
    if (!takeRef.current || busy) return
    setBusy(true)
    try {
      const wav = await takeAsWav(takeRef.current)
      release()
      onInsert(name.trim() || t('ribbonRecordedSound'), wav)
    } catch {
      setBusy(false)
      setPhase('failed')
    }
  }

  return (
    <div className="modal-backdrop">
      <div className="modal dlg ins ins-one record-audio-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonRecordAudioTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <label className="dlg-field">
              <span className="dlg-label">{fieldLabel(t('ribbonRecordAudioName'))}</span>
              <input
                type="text"
                value={name}
                onChange={(e) => setName(e.target.value)}
                onKeyDown={onEnter(() => {
                  if (phase === 'recorded') void insert()
                })}
              />
            </label>
            <div className="record-audio-row">
              <button
                type="button"
                className="dlg-options"
                disabled={phase === 'recording' || phase === 'starting'}
                aria-describedby={failed ? errorId : undefined}
                onClick={() => void record()}
              >
                {t('ribbonRecord')}
              </button>
              <button
                type="button"
                className="dlg-options"
                disabled={phase !== 'recording'}
                onClick={() => void stop()}
              >
                {t('ribbonAnimMediaStop')}
              </button>
              <button
                type="button"
                className="dlg-options"
                disabled={phase !== 'recorded'}
                onClick={play}
              >
                {t('ribbonAnimMediaPlay')}
              </button>
              <span className="record-audio-time" role="timer" aria-live="off">
                {clock(elapsed)}
              </span>
            </div>
            <FieldError
              id={errorId}
              error={
                failed
                  ? t(phase === 'denied' ? 'ribbonRecordAudioDenied' : 'ribbonRecordAudioFailed')
                  : null
              }
              sentences={[t('ribbonRecordAudioDenied'), t('ribbonRecordAudioFailed')]}
            />
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={close}>{t('ribbonCancel')}</button>
          <button
            className="primary"
            disabled={phase !== 'recorded' || busy}
            onClick={() => void insert()}
          >
            {t('ribbonInsert')}
          </button>
        </div>
      </div>
    </div>
  )
}
