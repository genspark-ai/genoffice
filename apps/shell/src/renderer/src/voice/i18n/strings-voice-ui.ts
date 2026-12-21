import { defineStrings, htmlDir, htmlLang, normalizeLang, type Lang } from '@genoffice/i18n'
import { zh } from './ui/zh'
import { en } from './ui/en'
import { ja } from './ui/ja'
import { ko } from './ui/ko'
import { fr } from './ui/fr'
import { de } from './ui/de'
import { es } from './ui/es'
import { th } from './ui/th'
import { id } from './ui/id'
import { ru } from './ui/ru'
import { ar } from './ui/ar'
import { pt } from './ui/pt'
import { it } from './ui/it'
import { pl } from './ui/pl'
import { cs } from './ui/cs'
import { nl } from './ui/nl'
import { ms } from './ui/ms'
import { he } from './ui/he'
import { hi } from './ui/hi'
import { zhTW } from './ui/zh-TW'
import { vi } from './ui/vi'
import { tr } from './ui/tr'
import { hu } from './ui/hu'

const dicts = defineStrings({
  zh,
  en,
  ja,
  ko,
  fr,
  de,
  es,
  th,
  id,
  ru,
  ar,
  pt,
  it,
  pl,
  cs,
  nl,
  ms,
  he,
  hi,
  'zh-TW': zhTW,
  vi,
  tr,
  hu,
})

export type VoiceUiStrings = Record<keyof typeof zh, string>

export const voiceUiStrings = (lang: Lang): VoiceUiStrings => dicts[lang] ?? dicts.en

/** The app's language as the main process put it in the window's address. */
export function windowLang(): Lang {
  return normalizeLang(new URLSearchParams(location.search).get('lang') ?? navigator.language)
}

export function applyDocumentLang(lang: Lang): void {
  document.documentElement.lang = htmlLang(lang)
  document.documentElement.dir = htmlDir(lang)
}
