import { createI18n, getUiLang } from '@genoffice/i18n'
import { zh } from './menu/zh'
import { en } from './menu/en'
import { ja } from './menu/ja'
import { ko } from './menu/ko'
import { fr } from './menu/fr'
import { de } from './menu/de'
import { es } from './menu/es'
import { th } from './menu/th'
import { id } from './menu/id'
import { ru } from './menu/ru'
import { ar } from './menu/ar'
import { pt } from './menu/pt'
import { it } from './menu/it'
import { pl } from './menu/pl'
import { cs } from './menu/cs'
import { nl } from './menu/nl'
import { ms } from './menu/ms'
import { he } from './menu/he'
import { hi } from './menu/hi'
import { zhTW } from './menu/zh-TW'
import { vi } from './menu/vi'
import { tr } from './menu/tr'
import { hu } from './menu/hu'

/** Labels of the native menu bar */
const tMenuFor = createI18n({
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

export type MenuStringKey = keyof typeof zh

export function isMenuStringKey(key: string): key is MenuStringKey {
  return Object.hasOwn(zh, key)
}

export const tMenu = (key: MenuStringKey): string => tMenuFor(getUiLang(), key)
