import texts from './voice-sample-text.json'

export interface VoiceSampleText {
  /** Language code the voice service is told */
  language: string
  text: string
}

const byName: Record<string, VoiceSampleText> = texts
const DEFAULT = byName.English!

/**
 * The sentence a voice is heard by: in the voice's own language when it has one listed,
 * otherwise in the language of `locale`, otherwise in English.
 */
export function voiceSampleText(nativeLanguage?: string, locale?: string): VoiceSampleText {
  const named = nativeLanguage ? byName[nativeLanguage] : undefined
  if (named) return named
  const code = (locale ?? '').toLowerCase()
  const primary = (tag: string): string => tag.toLowerCase().split('-')[0]!
  const all = Object.values(byName)
  return (
    all.find((s) => s.language.toLowerCase() === code) ??
    all.find((s) => s.language.toLowerCase() === primary(code)) ??
    // a regional sentence (pt-BR) still serves the rest of its language
    all.find((s) => primary(s.language) === primary(code)) ??
    DEFAULT
  )
}
