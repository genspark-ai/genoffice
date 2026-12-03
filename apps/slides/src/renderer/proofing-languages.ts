/** the languages Tools > Set Proofing Language… offers, as the tags PowerPoint writes in a:rPr lang */
export const PROOFING_LANGUAGES = [
  'en-US',
  'en-GB',
  'zh-CN',
  'zh-TW',
  'ja-JP',
  'ko-KR',
  'fr-FR',
  'de-DE',
  'es-ES',
  'pt-BR',
  'pt-PT',
  'it-IT',
  'nl-NL',
  'pl-PL',
  'cs-CZ',
  'hu-HU',
  'ru-RU',
  'uk-UA',
  'tr-TR',
  'el-GR',
  'sv-SE',
  'da-DK',
  'nb-NO',
  'fi-FI',
  'ar-SA',
  'he-IL',
  'hi-IN',
  'th-TH',
  'vi-VN',
  'id-ID',
  'ms-MY',
] as const

/** a language's name in the UI language, falling back to its tag */
export function languageName(tag: string, uiLang: string): string {
  try {
    return (
      new Intl.DisplayNames([uiLang], { type: 'language', languageDisplay: 'standard' }).of(tag) ??
      tag
    )
  } catch {
    return tag
  }
}
