import { describe, expect, it } from 'vitest'
import { voiceSampleText } from '../src/shared/voice-sample'

describe('voiceSampleText', () => {
  it('speaks in the language the voice is listed under', () => {
    expect(voiceSampleText('German').language).toBe('de')
    expect(voiceSampleText('Mexican Spanish').language).toBe('es-MX')
  })

  it('goes by the locale for a voice with no language of its own', () => {
    expect(voiceSampleText(undefined, 'pt-BR').language).toBe('pt-BR')
    expect(voiceSampleText(undefined, 'fr-CA').language).toBe('fr')
    expect(voiceSampleText('Klingon', 'ja').language).toBe('ja')
    expect(voiceSampleText(undefined, 'pt-PT').language).toBe('pt-BR')
    expect(voiceSampleText(undefined, 'pt').language).toBe('pt-BR')
  })

  it('falls back to English', () => {
    expect(voiceSampleText().language).toBe('en')
    expect(voiceSampleText('Klingon', 'xx-YY').language).toBe('en')
  })
})
