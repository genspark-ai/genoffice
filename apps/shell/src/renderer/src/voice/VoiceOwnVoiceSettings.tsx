import { useEffect, useRef, useState } from 'react'
import { Dropdown } from '@genoffice/ui'
import { htmlDir, htmlLang, isLang, type Lang } from '@genoffice/i18n'
import {
  OWN_VOICE_MIN_SECONDS,
  OWN_VOICE_SAMPLE_RATE,
  type OwnVoiceState,
  type VoiceShellApi,
} from '../../../shared/voice-shell-api'
import { useI18n } from '../locale'
import { voiceUiStrings } from './i18n/strings-voice-ui'
import { ownVoiceSample } from './own-voice-sample'
import { Row } from './VoiceModelsSettings'

// A voice made of a recording of the user reading a set passage, in the language they pick.
// Whatever speaks for the user can use it, so it stands apart from voice control.

const MAX_RECORD_SECONDS = 60

type Step =
  | { kind: 'idle' }
  | { kind: 'recording'; seconds: number }
  | { kind: 'sample'; pcm: ArrayBuffer }
  | { kind: 'making' }

type ErrorKey =
  | 'micDenied'
  | 'micMissing'
  | 'micBusy'
  | 'ownVoiceTooShort'
  | 'ownVoiceBadFile'
  | 'ownVoiceNoPreview'

function micErrorKey(error: unknown): ErrorKey {
  const name = error instanceof DOMException ? error.name : ''
  if (name === 'NotFoundError' || name === 'OverconstrainedError') return 'micMissing'
  if (name === 'NotReadableError' || name === 'AbortError') return 'micBusy'
  return 'micDenied'
}

export function VoiceOwnVoiceSettings({
  api,
  languages,
}: {
  api: VoiceShellApi
  languages: ReadonlyArray<{ value: string; label: string }>
}) {
  const { lang } = useI18n()
  const s = voiceUiStrings(lang)
  // the passage is read in the language the user speaks, which need not be the app's
  const [readLang, setReadLang] = useState<Lang>(lang)
  const passage = voiceUiStrings(readLang)
  const [state, setState] = useState<OwnVoiceState | null>(null)
  const [step, setStep] = useState<Step>({ kind: 'idle' })
  const [replacing, setReplacing] = useState(false)
  // a key is translated when shown; the service's own words are shown as they came
  const [error, setError] = useState<{ key: ErrorKey } | { text: string } | null>(null)
  const [playing, setPlaying] = useState(false)
  const [busy, setBusy] = useState(false)
  const recorder = useRef<MediaRecorder | null>(null)
  // ends the recording without keeping it: the page can close while the microphone is open
  const dropRecording = useRef<(() => void) | null>(null)
  const mounted = useRef(true)
  // a second click before the first one's answer shows does not start a second one
  const starting = useRef(false)
  const makingNow = useRef(false)
  // a voice the page did not wait for (it was left meanwhile) is still being made
  const madeElsewhere = useRef(false)
  // played through Web Audio: the page's content policy loads no media from a blob
  const player = useRef<AudioContext | null>(null)

  const stopPlaying = () => {
    void player.current?.close()
    player.current = null
    setPlaying(false)
  }

  useEffect(() => {
    mounted.current = true
    let told = false
    void api.getOwnVoice().then((loaded) => {
      if (!mounted.current || told) return
      madeElsewhere.current = loaded.making
      setState(loaded)
    })
    const off = api.onOwnVoiceChanged((next) => {
      told = true
      setState(next)
      if (madeElsewhere.current && !next.making) {
        setReplacing(false)
        setStep({ kind: 'idle' })
        setError(null)
      }
      madeElsewhere.current = next.making && !makingNow.current
    })
    return () => {
      mounted.current = false
      off()
      dropRecording.current?.()
      void player.current?.close()
      player.current = null
    }
  }, [api])

  if (!state) return null
  if (!state.signedIn) {
    return (
      <div className="set-voice-own" data-own-voice="signed-out">
        <div className="set-pane-subhead set-voice-models-head">
          <h4 className="set-pane-subtitle">{s.ownVoice}</h4>
        </div>
        <div className="set-field-desc set-ai-note">{s.ownVoiceSignIn}</div>
      </div>
    )
  }

  const play = async (audio: { pcm: ArrayBuffer } | { mp3: ArrayBuffer }) => {
    if (!mounted.current) return
    stopPlaying()
    const context = new AudioContext()
    player.current = context
    setPlaying(true)
    const ended = () => {
      if (player.current === context) stopPlaying()
    }
    try {
      let buffer: AudioBuffer
      if ('pcm' in audio) {
        const samples = new Int16Array(audio.pcm)
        buffer = context.createBuffer(1, samples.length, OWN_VOICE_SAMPLE_RATE)
        const channel = buffer.getChannelData(0)
        for (let i = 0; i < samples.length; i++) channel[i] = samples[i]! / 0x8000
      } else {
        buffer = await context.decodeAudioData(audio.mp3)
      }
      if (player.current !== context) return
      const source = context.createBufferSource()
      source.buffer = buffer
      source.connect(context.destination)
      source.onended = ended
      source.start()
    } catch {
      ended()
    }
  }

  const take = async (audio: Blob) => {
    try {
      const { pcm, seconds } = await ownVoiceSample(audio)
      if (seconds < OWN_VOICE_MIN_SECONDS) {
        setError({ key: 'ownVoiceTooShort' })
        return setStep({ kind: 'idle' })
      }
      setStep({ kind: 'sample', pcm })
    } catch {
      setError({ key: 'ownVoiceBadFile' })
      setStep({ kind: 'idle' })
    }
  }

  const record = async () => {
    if (starting.current || recorder.current) return
    starting.current = true
    setError(null)
    stopPlaying()
    let stream: MediaStream
    try {
      if (!(await api.ownVoiceMicAccess())) return setError({ key: 'micDenied' })
      stream = await navigator.mediaDevices.getUserMedia({ audio: { channelCount: 1 } })
    } catch (failure) {
      return setError({ key: micErrorKey(failure) })
    } finally {
      starting.current = false
    }
    const release = () => stream.getTracks().forEach((track) => track.stop())
    if (!mounted.current) return release()
    const chunks: Blob[] = []
    const next = new MediaRecorder(stream)
    const began = Date.now()
    const timer = setInterval(() => {
      const seconds = Math.floor((Date.now() - began) / 1000)
      setStep({ kind: 'recording', seconds })
      if (seconds >= MAX_RECORD_SECONDS && next.state === 'recording') next.stop()
    }, 250)
    const done = () => {
      clearInterval(timer)
      release()
      recorder.current = null
      dropRecording.current = null
    }
    next.ondataavailable = (event) => chunks.push(event.data)
    next.onstop = () => {
      done()
      void take(new Blob(chunks, { type: next.mimeType }))
    }
    dropRecording.current = () => {
      next.onstop = null
      done()
    }
    recorder.current = next
    setStep({ kind: 'recording', seconds: 0 })
    next.start()
  }

  const make = async (pcm: ArrayBuffer) => {
    if (makingNow.current) return
    makingNow.current = true
    stopPlaying()
    setError(null)
    setStep({ kind: 'making' })
    const result = await api.createOwnVoice(pcm).finally(() => (makingNow.current = false))
    setState(result)
    if (result.error) {
      setError({ text: result.error })
      return setStep({ kind: 'sample', pcm })
    }
    setReplacing(false)
    setStep({ kind: 'idle' })
  }

  const remove = async () => {
    stopPlaying()
    setError(null)
    setBusy(true)
    try {
      const result = await api.removeOwnVoice()
      setState(result)
      if (result.error) setError({ text: result.error })
    } finally {
      setBusy(false)
    }
  }

  const preview = async () => {
    if (playing) return stopPlaying()
    setError(null)
    setBusy(true)
    try {
      const audio = await api.previewOwnVoice(passage.ownVoicePreviewText)
      if (!audio) return setError({ key: 'ownVoiceNoPreview' })
      void play({ mp3: audio })
    } finally {
      setBusy(false)
    }
  }

  const startOver = () => {
    stopPlaying()
    setError(null)
    setStep({ kind: 'idle' })
  }

  const ready = state.status === 'ready' && !replacing && !state.making
  const making = step.kind === 'making' || state.making
  const kind = making ? 'making' : step.kind
  const shown = error ? ('key' in error ? s[error.key] : error.text) : ''

  return (
    <div className="set-voice-own" data-own-voice={state.status}>
      <div className="set-pane-subhead set-voice-models-head">
        <h4 className="set-pane-subtitle">{s.ownVoice}</h4>
      </div>
      <div
        className={`set-field-desc set-ai-note${state.status === 'lost' ? ' set-voice-warn' : ''}`}
      >
        {state.status === 'lost' ? s.ownVoiceLost : ready ? s.ownVoiceReady : s.ownVoiceDesc}
      </div>
      {ready && (
        <Row label={s.ownVoiceCurrent}>
          <span className="set-voice-own-actions">
            <button className="set-btn" disabled={busy || making} onClick={() => void preview()}>
              {playing ? s.ownVoiceStopListening : s.ownVoiceListen}
            </button>
            <button
              className="set-btn"
              disabled={busy || making}
              onClick={() => setReplacing(true)}
            >
              {s.ownVoiceReplace}
            </button>
            <button className="set-btn" disabled={busy || making} onClick={() => void remove()}>
              {s.ownVoiceDelete}
            </button>
          </span>
        </Row>
      )}
      {!ready && kind === 'idle' && (
        <Row label={s.ownVoiceLanguage}>
          <Dropdown
            className="set-dd"
            value={readLang}
            ariaLabel={s.ownVoiceLanguage}
            options={languages.map(({ value, label }) => ({ value, label }))}
            onPick={(value) => isLang(value) && setReadLang(value)}
          />
        </Row>
      )}
      {!ready && (kind === 'idle' || kind === 'recording') && (
        <>
          <div className="set-field-desc">{s.ownVoiceReadThis}</div>
          <div className="set-voice-own-script" lang={htmlLang(readLang)} dir={htmlDir(readLang)}>
            {passage.ownVoiceScript}
          </div>
        </>
      )}
      {!ready && kind === 'idle' && (
        <Row label={s.ownVoiceNew} desc={s.ownVoiceCost}>
          <span className="set-voice-own-actions">
            <button className="set-btn primary" onClick={() => void record()}>
              {s.ownVoiceRecord}
            </button>
            {replacing && (
              <button className="set-btn" onClick={() => setReplacing(false)}>
                {s.confirmNo}
              </button>
            )}
          </span>
        </Row>
      )}
      {!ready && kind === 'recording' && step.kind === 'recording' && (
        <Row label={s.ownVoiceRecording.replace('{seconds}', String(step.seconds))}>
          <button className="set-btn primary" onClick={() => recorder.current?.stop()}>
            {s.ownVoiceStop}
          </button>
        </Row>
      )}
      {!ready && (kind === 'sample' || making) && (
        <Row label={making ? s.ownVoiceMaking : s.ownVoiceSample} desc={s.ownVoiceCost}>
          <span className="set-voice-own-actions">
            {!making && step.kind === 'sample' && (
              <>
                <button
                  className="set-btn"
                  onClick={() => (playing ? stopPlaying() : void play({ pcm: step.pcm }))}
                >
                  {playing ? s.ownVoiceStopListening : s.ownVoiceListen}
                </button>
                <button className="set-btn" onClick={startOver}>
                  {s.ownVoiceAgain}
                </button>
                <button className="set-btn primary" onClick={() => void make(step.pcm)}>
                  {s.ownVoiceMake}
                </button>
              </>
            )}
            {making && <span className="set-ai-spin" aria-hidden="true" />}
          </span>
        </Row>
      )}
      {shown && (
        <div className="set-field-desc set-ai-note set-voice-warn" role="alert">
          {shown}
        </div>
      )}
    </div>
  )
}
