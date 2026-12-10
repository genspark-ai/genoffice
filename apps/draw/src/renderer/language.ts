import { languages } from '@excalidraw/excalidraw'

// Excalidraw uses region-qualified codes. GenOffice stores the shell language
// as zh/en/... (or zh-TW), so map it and fall back to English for locales
// Excalidraw does not ship.
const EXCALIDRAW_LANGUAGES: Record<string, string> = {
  ar: 'ar-SA',
  cs: 'cs-CZ',
  de: 'de-DE',
  en: 'en',
  es: 'es-ES',
  fr: 'fr-FR',
  he: 'he-IL',
  hi: 'hi-IN',
  hu: 'hu-HU',
  id: 'id-ID',
  it: 'it-IT',
  ja: 'ja-JP',
  ko: 'ko-KR',
  ms: 'ms-MY',
  nl: 'nl-NL',
  pl: 'pl-PL',
  pt: 'pt-BR',
  ru: 'ru-RU',
  th: 'th-TH',
  tr: 'tr-TR',
  vi: 'vi-VN',
  zh: 'zh-CN',
  'zh-tw': 'zh-TW',
}

export function excalidrawLanguage(language: string): string {
  const lower = language.replace(/_/g, '-').toLowerCase()
  const wanted = EXCALIDRAW_LANGUAGES[lower] ?? EXCALIDRAW_LANGUAGES[lower.split('-')[0]] ?? 'en'
  return languages.some((item) => item.code.toLowerCase() === wanted.toLowerCase()) ? wanted : 'en'
}
