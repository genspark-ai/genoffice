import { NARRATION_OWN_VOICE } from '@genoffice/pptx-engine/narration-text'
import type { NarrationOwnVoice, NarrationVoice } from '../../shared/ipc'

/**
 * The voices as a list to pick from: the user's own first, named for what picking it does
 * while there is none; a chosen voice the service no longer lists stays in the list.
 */
export function voiceOptions(
  voices: NarrationVoice[],
  chosen: string,
  ownVoice: NarrationOwnVoice,
  labels: { default: string; own: string; ownSetup: string },
): Array<{ value: string; label: string }> {
  const options = [
    { value: '', label: labels.default },
    ...(ownVoice === 'unavailable'
      ? []
      : [
          {
            value: NARRATION_OWN_VOICE,
            label: ownVoice === 'ready' ? labels.own : labels.ownSetup,
          },
        ]),
    ...voices.map((v) => ({ value: v.id, label: `${v.name} · ${v.language}` })),
  ]
  return chosen && !options.some((o) => o.value === chosen)
    ? [...options, { value: chosen, label: chosen }]
    : options
}
