import { useEffect, useRef, useState, type KeyboardEvent } from 'react'
import { Dropdown } from '@genoffice/ui'
import { NOTES_MAX, shortcutFromKey, shortcutLabel } from '../../../shared/voice-prefs'
import {
  VOICE_SUMMON_SHORTCUT,
  type OwnVoiceState,
  type VoicePace,
  type VoicePrefs,
  type VoicePrefsState,
  type VoiceShellApi,
} from '../../../shared/voice-shell-api'
import { useI18n } from '../locale'
import { voiceUiStrings } from './i18n/strings-voice-ui'
import { Row } from './VoiceModelsSettings'

// Under the voice models: the voice of the replies, the shortcut, the pace in other applications,
// and what to keep in mind.

const mac = navigator.platform.startsWith('Mac')

export function VoicePrefsSettings({ api }: { api: VoiceShellApi }) {
  const s = voiceUiStrings(useI18n().lang)
  const [state, setState] = useState<VoicePrefsState | null>(null)
  const [recording, setRecording] = useState(false)
  // null: the box shows what is stored, a line kept by voice included
  const [notes, setNotes] = useState<string | null>(null)
  const notesFrom = useRef('')
  const [ownVoice, setOwnVoice] = useState<OwnVoiceState | null>(null)

  useEffect(() => {
    let alive = true
    void api.getOwnVoice().then((loaded) => {
      if (alive) setOwnVoice(loaded)
    })
    const off = api.onOwnVoiceChanged(setOwnVoice)
    return () => {
      alive = false
      off()
    }
  }, [api])

  useEffect(() => {
    let alive = true
    void api.getPrefs().then((loaded) => {
      if (alive) setState(loaded)
    })
    const off = api.onPrefsChanged((next) =>
      setState((before) => {
        // notes changed by voice while the box is open: the box shows them, so leaving it cannot undo that
        if (before && before.notes !== next.notes) setNotes(null)
        return next
      }),
    )
    return () => {
      alive = false
      off()
    }
  }, [api])

  if (!state) return null
  const save = (change: Partial<VoicePrefs>, notesFrom?: string) =>
    void api.setPrefs(change, notesFrom).then(setState)

  const onKey = (event: KeyboardEvent<HTMLInputElement>) => {
    if (event.key === 'Tab') return
    event.preventDefault()
    if (event.key === 'Escape') return event.currentTarget.blur()
    const shortcut = shortcutFromKey(event.nativeEvent, mac)
    if (!shortcut) return
    save({ shortcut })
    event.currentTarget.blur()
  }

  return (
    <div className="set-voice-prefs">
      {ownVoice?.status === 'ready' && ownVoice.speaksReplies && (
        <Row label={s.ownVoiceUse}>
          <button
            className="set-switch"
            role="switch"
            aria-checked={state.ownVoice}
            aria-label={s.ownVoiceUse}
            onClick={() => save({ ownVoice: !state.ownVoice })}
          />
        </Row>
      )}
      <div className="set-pane-subhead set-voice-models-head">
        <h4 className="set-pane-subtitle">{s.prefsTitle}</h4>
      </div>
      <Row label={s.shortcut} desc={state.shortcutBound ? s.shortcutHint : undefined}>
        <span className="set-voice-shortcut">
          <input
            className="set-input"
            readOnly
            aria-label={s.shortcut}
            aria-invalid={!state.shortcutBound}
            value={recording ? '' : shortcutLabel(state.shortcut, mac)}
            placeholder={s.shortcutPress}
            onFocus={() => setRecording(true)}
            onBlur={() => setRecording(false)}
            onKeyDown={onKey}
          />
          {state.shortcut !== VOICE_SUMMON_SHORTCUT && (
            <button className="set-btn" onClick={() => save({ shortcut: VOICE_SUMMON_SHORTCUT })}>
              {s.shortcutReset}
            </button>
          )}
        </span>
      </Row>
      {!state.shortcutBound && (
        <div className="set-field-desc set-ai-note set-voice-warn" role="alert">
          {s.shortcutTaken}
        </div>
      )}
      <Row label={s.pace} desc={s.paceHint}>
        <Dropdown
          className="set-dd"
          value={state.pace}
          ariaLabel={s.pace}
          options={[
            { value: 'normal', label: s.paceNormal },
            { value: 'slow', label: s.paceSlow },
          ]}
          onPick={(value) => save({ pace: value as VoicePace })}
        />
      </Row>
      <Row label={s.notes} desc={s.notesHint}>
        <textarea
          className="set-input-multiline set-voice-notes"
          aria-label={s.notes}
          rows={4}
          maxLength={NOTES_MAX}
          value={notes ?? state.notes}
          onChange={(event) => {
            // the edit begins from what the box showed at its first keystroke, not at focus
            if (notes === null) notesFrom.current = state.notes
            setNotes(event.target.value)
          }}
          onBlur={() => {
            if (notes !== null && notes !== state.notes) save({ notes }, notesFrom.current)
            setNotes(null)
          }}
        />
      </Row>
    </div>
  )
}
