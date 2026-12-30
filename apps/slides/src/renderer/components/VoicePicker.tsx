/**
 * The narration voice list with a button to hear each voice, and one beside the control for
 * the voice that is chosen: a clip the app carries, or a sentence spoken on request for the
 * user's own voice and for a voice with no clip.
 */
import React, { useEffect, useRef, useState } from 'react'
import { Dropdown } from '@genoffice/ui'
import { NARRATION_OWN_VOICE } from '@genoffice/pptx-engine/narration-text'
import { useI18n } from '../i18n/locale'
import type { NarrationState } from '../narration/use-narration'
import { voiceOptions } from '../narration/voices'

const clips = import.meta.glob<string>('../assets/voice-samples/*.ogg', {
  query: '?url',
  import: 'default',
  eager: true,
})
const clipOf = (voice: string): string | undefined =>
  clips[`../assets/voice-samples/${voice || 'default'}.ogg`]

function useVoiceSample(): { heard: string | null; listen: (voice: string) => void } {
  const [heard, setHeard] = useState<string | null>(null)
  const audio = useRef<HTMLAudioElement | null>(null)
  const asked = useRef(0)
  const stop = (): void => {
    asked.current++
    audio.current?.pause()
    audio.current = null
    setHeard(null)
  }
  useEffect(() => stop, [])
  const listen = (voice: string): void => {
    const again = heard === voice
    stop()
    if (again) return
    const ask = asked.current
    setHeard(voice)
    const clip = clipOf(voice)
    void (clip ? Promise.resolve(clip) : window.slidesApi.narrationVoiceSample(voice))
      .then((url) => {
        if (ask !== asked.current) return
        if (!url) return stop()
        const player = new Audio(url)
        audio.current = player
        player.onended = player.onerror = () => ask === asked.current && stop()
        return player.play()
      })
      .catch(() => ask === asked.current && stop())
  }
  return { heard, listen }
}

function ListenGlyph({ on }: { on: boolean }) {
  return (
    <svg width="12" height="12" viewBox="0 0 12 12" aria-hidden="true">
      {on ? (
        <rect x="2.5" y="2.5" width="7" height="7" rx="1" fill="currentColor" />
      ) : (
        <path d="M3 1.8v8.4L10 6z" fill="currentColor" />
      )}
    </svg>
  )
}

export function VoicePicker({ narration }: { narration: NarrationState }) {
  const { t } = useI18n()
  const { heard, listen } = useVoiceSample()
  const { ownVoice } = narration
  const chosen = narration.prefs.voice
  const heardBy = (voice: string): boolean => voice !== NARRATION_OWN_VOICE || ownVoice === 'ready'
  const options = voiceOptions(narration.voices, chosen, ownVoice, {
    default: t('narrVoiceDefault'),
    own: t('narrVoiceOwn'),
    ownSetup: t('narrVoiceOwnSetup'),
  }).map((o) => ({
    ...o,
    render: (
      <span className="narr-voice-opt">
        <span>{o.label}</span>
        {heardBy(o.value) && (
          // the rows never take the focus: the keyboard hears the chosen voice beside the control
          <span
            className={`narr-voice-listen${heard === o.value ? ' on' : ''}`}
            data-tip={t('narrVoiceListen')}
            onMouseDown={(e) => e.preventDefault()}
            onClick={(e) => {
              e.stopPropagation()
              listen(o.value)
            }}
          >
            <ListenGlyph on={heard === o.value} />
          </span>
        )}
      </span>
    ),
  }))
  return (
    <span className="narr-voice-picker">
      <Dropdown
        value={chosen}
        ariaLabel={t('narrVoiceLabel')}
        searchPlaceholder={t('narrVoiceLabel')}
        options={options}
        onPick={narration.pickVoice}
      />
      <button
        type="button"
        className={`narr-voice-listen${heard === chosen ? ' on' : ''}`}
        disabled={!heardBy(chosen)}
        aria-label={t('narrVoiceListen')}
        aria-pressed={heard === chosen}
        data-tip={t('narrVoiceListen')}
        onClick={(e) => {
          // inside a label the click would go on to the list
          e.preventDefault()
          listen(chosen)
        }}
      >
        <ListenGlyph on={heard === chosen} />
      </button>
    </span>
  )
}
