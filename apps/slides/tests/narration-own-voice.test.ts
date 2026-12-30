/** The user's own voice among the voices of a narration: its place in the list and its speeds. */
import { beforeEach, describe, expect, it } from 'vitest'
import { NARRATION_OWN_VOICE } from '@genoffice/pptx-engine/narration-text'
import {
  loadNarrationPrefs,
  narrationSpeeds,
  saveNarrationPrefs,
} from '../src/renderer/narration/prefs'
import { voiceOptions } from '../src/renderer/narration/voices'

const labels = { default: 'Default', own: 'Mine', ownSetup: 'Mine (record)' }
const service = [{ id: 'v1', name: 'One', gender: 'female', language: 'English' }]

describe('own voice in a narration', () => {
  beforeEach(() => localStorage.clear())

  it('is listed after the default, named for recording it while there is none', () => {
    expect(voiceOptions(service, '', 'ready', labels).map((o) => o.label)).toEqual([
      'Default',
      'Mine',
      'One \u00b7 English',
    ])
    expect(voiceOptions(service, '', 'unavailable', labels).map((o) => o.value)).toEqual(['', 'v1'])
    for (const state of ['none', 'lost'] as const) {
      const own = voiceOptions(service, NARRATION_OWN_VOICE, state, labels)
      expect(own.filter((o) => o.value === NARRATION_OWN_VOICE)).toEqual([
        { value: NARRATION_OWN_VOICE, label: 'Mine (record)' },
      ])
    }
  })

  it('offers the speeds it can speak at, and reads a stored choice within them', () => {
    expect(Math.max(...narrationSpeeds(NARRATION_OWN_VOICE))).toBe(1.2)
    expect(Math.max(...narrationSpeeds('v1'))).toBe(1.5)
    saveNarrationPrefs({ ...loadNarrationPrefs(), voice: NARRATION_OWN_VOICE, speed: 1.5 })
    expect(loadNarrationPrefs().speed).toBe(1.2)
    saveNarrationPrefs({ ...loadNarrationPrefs(), voice: 'v1', speed: 1.5 })
    expect(loadNarrationPrefs().speed).toBe(1.5)
  })
})
