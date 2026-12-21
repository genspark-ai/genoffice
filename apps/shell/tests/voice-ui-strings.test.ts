import { describe, expect, it } from 'vitest'
import { LANGS } from '@genoffice/i18n'
import { voiceUiStrings } from '../src/renderer/src/voice/i18n/strings-voice-ui'

const placeholders = (text: string): string[] => (text.match(/\{[a-z]+\}/g) ?? []).sort()

describe('voice control UI strings', () => {
  const en = voiceUiStrings('en')
  const keys = Object.keys(en) as Array<keyof typeof en>

  it.each(LANGS)('%s keeps every placeholder', (lang) => {
    const dict = voiceUiStrings(lang)
    for (const key of keys) expect(placeholders(dict[key]), key).toEqual(placeholders(en[key]))
  })

  it.each(LANGS)('%s points the setup hints at the pane by its own title', (lang) => {
    const dict = voiceUiStrings(lang)
    for (const key of ['fastNotReady', 'asrNotReady', 'ttsNotReady'] as const)
      expect(dict[key], key).toContain(dict.title)
  })
})
