/**
 * Univer UI locale wiring. createUniver boots with en-US (the packs
 * are needed synchronously); once the runtime exists, the app language picks
 * the matching Univer language packs — every preset ships all 19 — and
 * switches LocaleService, which re-renders the whole Univer React tree
 * (rule-management panels, dialogs, menus). Languages Univer has no pack for
 * (cs/he/hi/ms/nl/th/tr/zh-TW, plus en, which boots directly) stay English.
 */
import { LocaleService, LocaleType, mergeLocales, type ILocales } from '@univerjs/core'
import type { Lang } from '@genoffice/i18n'

import { translateFor } from './i18n/locale'
import { parameterName } from './parameter-name'
import type { UniverRuntime } from './univer-state'

type LocalePack = Record<string, unknown>

const UNIVER_LOCALES: Record<
  string,
  { type: LocaleType; load(): Promise<{ default: LocalePack }[]> }
> = {
  zh: {
    type: LocaleType.ZH_CN,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/zh-CN'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/zh-CN'),
        import('@univerjs/preset-sheets-data-validation/locales/zh-CN'),
        import('@univerjs/preset-sheets-drawing/locales/zh-CN'),
        import('@univerjs/preset-sheets-filter/locales/zh-CN'),
        import('@univerjs/preset-sheets-find-replace/locales/zh-CN'),
        import('@univerjs/preset-sheets-note/locales/zh-CN'),
        import('@univerjs/preset-sheets-sort/locales/zh-CN'),
        import('@univerjs/preset-sheets-table/locales/zh-CN'),
      ]),
  },
  ja: {
    type: LocaleType.JA_JP,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/ja-JP'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/ja-JP'),
        import('@univerjs/preset-sheets-data-validation/locales/ja-JP'),
        import('@univerjs/preset-sheets-drawing/locales/ja-JP'),
        import('@univerjs/preset-sheets-filter/locales/ja-JP'),
        import('@univerjs/preset-sheets-find-replace/locales/ja-JP'),
        import('@univerjs/preset-sheets-note/locales/ja-JP'),
        import('@univerjs/preset-sheets-sort/locales/ja-JP'),
        import('@univerjs/preset-sheets-table/locales/ja-JP'),
      ]),
  },
  ko: {
    type: LocaleType.KO_KR,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/ko-KR'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/ko-KR'),
        import('@univerjs/preset-sheets-data-validation/locales/ko-KR'),
        import('@univerjs/preset-sheets-drawing/locales/ko-KR'),
        import('@univerjs/preset-sheets-filter/locales/ko-KR'),
        import('@univerjs/preset-sheets-find-replace/locales/ko-KR'),
        import('@univerjs/preset-sheets-note/locales/ko-KR'),
        import('@univerjs/preset-sheets-sort/locales/ko-KR'),
        import('@univerjs/preset-sheets-table/locales/ko-KR'),
      ]),
  },
  fr: {
    type: LocaleType.FR_FR,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/fr-FR'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/fr-FR'),
        import('@univerjs/preset-sheets-data-validation/locales/fr-FR'),
        import('@univerjs/preset-sheets-drawing/locales/fr-FR'),
        import('@univerjs/preset-sheets-filter/locales/fr-FR'),
        import('@univerjs/preset-sheets-find-replace/locales/fr-FR'),
        import('@univerjs/preset-sheets-note/locales/fr-FR'),
        import('@univerjs/preset-sheets-sort/locales/fr-FR'),
        import('@univerjs/preset-sheets-table/locales/fr-FR'),
      ]),
  },
  de: {
    type: LocaleType.DE_DE,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/de-DE'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/de-DE'),
        import('@univerjs/preset-sheets-data-validation/locales/de-DE'),
        import('@univerjs/preset-sheets-drawing/locales/de-DE'),
        import('@univerjs/preset-sheets-filter/locales/de-DE'),
        import('@univerjs/preset-sheets-find-replace/locales/de-DE'),
        import('@univerjs/preset-sheets-note/locales/de-DE'),
        import('@univerjs/preset-sheets-sort/locales/de-DE'),
        import('@univerjs/preset-sheets-table/locales/de-DE'),
      ]),
  },
  es: {
    type: LocaleType.ES_ES,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/es-ES'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/es-ES'),
        import('@univerjs/preset-sheets-data-validation/locales/es-ES'),
        import('@univerjs/preset-sheets-drawing/locales/es-ES'),
        import('@univerjs/preset-sheets-filter/locales/es-ES'),
        import('@univerjs/preset-sheets-find-replace/locales/es-ES'),
        import('@univerjs/preset-sheets-note/locales/es-ES'),
        import('@univerjs/preset-sheets-sort/locales/es-ES'),
        import('@univerjs/preset-sheets-table/locales/es-ES'),
      ]),
  },
  id: {
    type: LocaleType.ID_ID,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/id-ID'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/id-ID'),
        import('@univerjs/preset-sheets-data-validation/locales/id-ID'),
        import('@univerjs/preset-sheets-drawing/locales/id-ID'),
        import('@univerjs/preset-sheets-filter/locales/id-ID'),
        import('@univerjs/preset-sheets-find-replace/locales/id-ID'),
        import('@univerjs/preset-sheets-note/locales/id-ID'),
        import('@univerjs/preset-sheets-sort/locales/id-ID'),
        import('@univerjs/preset-sheets-table/locales/id-ID'),
      ]),
  },
  ru: {
    type: LocaleType.RU_RU,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/ru-RU'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/ru-RU'),
        import('@univerjs/preset-sheets-data-validation/locales/ru-RU'),
        import('@univerjs/preset-sheets-drawing/locales/ru-RU'),
        import('@univerjs/preset-sheets-filter/locales/ru-RU'),
        import('@univerjs/preset-sheets-find-replace/locales/ru-RU'),
        import('@univerjs/preset-sheets-note/locales/ru-RU'),
        import('@univerjs/preset-sheets-sort/locales/ru-RU'),
        import('@univerjs/preset-sheets-table/locales/ru-RU'),
      ]),
  },
  ar: {
    type: LocaleType.AR_SA,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/ar-SA'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/ar-SA'),
        import('@univerjs/preset-sheets-data-validation/locales/ar-SA'),
        import('@univerjs/preset-sheets-drawing/locales/ar-SA'),
        import('@univerjs/preset-sheets-filter/locales/ar-SA'),
        import('@univerjs/preset-sheets-find-replace/locales/ar-SA'),
        import('@univerjs/preset-sheets-note/locales/ar-SA'),
        import('@univerjs/preset-sheets-sort/locales/ar-SA'),
        import('@univerjs/preset-sheets-table/locales/ar-SA'),
      ]),
  },
  pt: {
    type: LocaleType.PT_BR,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/pt-BR'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/pt-BR'),
        import('@univerjs/preset-sheets-data-validation/locales/pt-BR'),
        import('@univerjs/preset-sheets-drawing/locales/pt-BR'),
        import('@univerjs/preset-sheets-filter/locales/pt-BR'),
        import('@univerjs/preset-sheets-find-replace/locales/pt-BR'),
        import('@univerjs/preset-sheets-note/locales/pt-BR'),
        import('@univerjs/preset-sheets-sort/locales/pt-BR'),
        import('@univerjs/preset-sheets-table/locales/pt-BR'),
      ]),
  },
  it: {
    type: LocaleType.IT_IT,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/it-IT'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/it-IT'),
        import('@univerjs/preset-sheets-data-validation/locales/it-IT'),
        import('@univerjs/preset-sheets-drawing/locales/it-IT'),
        import('@univerjs/preset-sheets-filter/locales/it-IT'),
        import('@univerjs/preset-sheets-find-replace/locales/it-IT'),
        import('@univerjs/preset-sheets-note/locales/it-IT'),
        import('@univerjs/preset-sheets-sort/locales/it-IT'),
        import('@univerjs/preset-sheets-table/locales/it-IT'),
      ]),
  },
  pl: {
    type: LocaleType.PL_PL,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/pl-PL'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/pl-PL'),
        import('@univerjs/preset-sheets-data-validation/locales/pl-PL'),
        import('@univerjs/preset-sheets-drawing/locales/pl-PL'),
        import('@univerjs/preset-sheets-filter/locales/pl-PL'),
        import('@univerjs/preset-sheets-find-replace/locales/pl-PL'),
        import('@univerjs/preset-sheets-note/locales/pl-PL'),
        import('@univerjs/preset-sheets-sort/locales/pl-PL'),
        import('@univerjs/preset-sheets-table/locales/pl-PL'),
      ]),
  },
  vi: {
    type: LocaleType.VI_VN,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/vi-VN'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/vi-VN'),
        import('@univerjs/preset-sheets-data-validation/locales/vi-VN'),
        import('@univerjs/preset-sheets-drawing/locales/vi-VN'),
        import('@univerjs/preset-sheets-filter/locales/vi-VN'),
        import('@univerjs/preset-sheets-find-replace/locales/vi-VN'),
        import('@univerjs/preset-sheets-note/locales/vi-VN'),
        import('@univerjs/preset-sheets-sort/locales/vi-VN'),
        import('@univerjs/preset-sheets-table/locales/vi-VN'),
      ]),
  },
  'zh-TW': {
    type: LocaleType.ZH_TW,
    load: () =>
      Promise.all([
        import('@univerjs/preset-sheets-core/locales/zh-TW'),
        import('@univerjs/preset-sheets-conditional-formatting/locales/zh-TW'),
        import('@univerjs/preset-sheets-data-validation/locales/zh-TW'),
        import('@univerjs/preset-sheets-drawing/locales/zh-TW'),
        import('@univerjs/preset-sheets-filter/locales/zh-TW'),
        import('@univerjs/preset-sheets-find-replace/locales/zh-TW'),
        import('@univerjs/preset-sheets-note/locales/zh-TW'),
        import('@univerjs/preset-sheets-sort/locales/zh-TW'),
        import('@univerjs/preset-sheets-table/locales/zh-TW'),
      ]),
  },
}

const NUMBER_AS_TEXT_MESSAGE =
  'The value in this cell is stored as text — it will not be treated as a number in formulas.'

/**
 * Both "number stored as text" alerts title themselves "Error" (and sheets-ui
 * 0.25.1 references info keys no pack ships). Title with the numfmt pack's
 * localized "Number stored as text"; spread the namespaces because mergeLocales
 * merges shallowly.
 */
export function numberAsTextAlertLocale(pack: LocalePack): LocalePack {
  const ns = (name: string) => (pack[name] ?? {}) as Record<string, unknown>
  const info = (name: string) => (ns(name).info ?? {}) as Record<string, string>
  const title = info('sheets-numfmt-ui').forceStringInfo ?? 'Number stored as text'
  const patched = (name: string) => ({
    ...ns(name),
    info: { ...info(name), error: title, forceStringInfo: NUMBER_AS_TEXT_MESSAGE },
  })
  return { 'sheets-ui': patched('sheets-ui'), 'sheets-numfmt-ui': patched('sheets-numfmt-ui') }
}

/**
 * Excel wording for the insert-rows context entries: the upstream en pack
 * pairs "Insert N rows above" with "Insert N rows AFTER" (feedback #302 —
 * "it should be below, not after"; the insert itself lands directly under
 * the selection, only the label misleads). Non-English packs already say
 * below (the zh pack reads "insert below"), so the guard keys the patch to
 * the English text.
 */
export function insertRowsBelowLocale(pack: LocalePack): LocalePack {
  const sheetsUi = (pack['sheets-ui'] ?? {}) as Record<string, unknown>
  const rightClick = (sheetsUi.rightClick ?? {}) as Record<string, string>
  if (rightClick.insertRowsAfterSuffix !== 'rows after') return { 'sheets-ui': sheetsUi }
  return {
    'sheets-ui': {
      ...sheetsUi,
      rightClick: { ...rightClick, insertRowsAfterSuffix: 'rows below' },
    },
  }
}

/**
 * The right-click item that withholds the selected cells from the AI.
 *
 * It is a Univer menu item, so its label is a Univer locale key resolved at
 * render — the app's own `t()` cannot be used for a menu `title`. The pack,
 * however, is built here, so the wording is read straight out of the app's
 * `redactMenuLabel`: one definition, all 22 languages, and the same gesture
 * reads identically in markdown, slides, docs and html. A second hand-written
 * table could only ever drift from it.
 *
 * Languages Univer has no pack for (th/nl/ms/he/hi/cs/tr/zh-TW) keep the English
 * pack the runtime booted with, where every other right-click item is English;
 * the redaction item follows that rather than being the one entry in the menu
 * with a language of its own. `applyUniverLocale` returns before reaching here
 * for those languages, so this is belt and braces — but it keeps the rule a
 * property of this function rather than of its caller.
 */
export function hideFromAiLocale(pack: LocalePack, lang: Lang): LocalePack {
  const label = translateFor(UNIVER_LOCALES[lang] ? lang : 'en')('redactMenuLabel')
  const sheetsUi = (pack['sheets-ui'] ?? {}) as Record<string, unknown>
  const rightClick = (sheetsUi.rightClick ?? {}) as Record<string, string>
  return {
    'sheets-ui': {
      ...sheetsUi,
      rightClick: { ...rightClick, hideSelectionFromAi: label },
    },
  }
}

/** The formula pack with every argument name in one spelling. */
export function parameterNameLocale(pack: LocalePack): LocalePack {
  const formula = pack['sheets-formula']
  if (!isBranch(formula) || !isBranch(formula.functionList)) return {}
  const functionList: LocalePack = {}
  for (const [name, entry] of Object.entries(formula.functionList)) {
    if (!isBranch(entry) || !isBranch(entry.functionParameter)) {
      functionList[name] = entry
      continue
    }
    const functionParameter = Object.fromEntries(
      Object.entries(entry.functionParameter).map(([key, param]) => [
        key,
        isBranch(param) && typeof param.name === 'string'
          ? { ...param, name: parameterName(param.name) }
          : param,
      ]),
    )
    functionList[name] = { ...entry, functionParameter }
  }
  return { 'sheets-formula': { ...formula, functionList } }
}

interface LocaleOverride {
  default: LocalePack
  functionLinkTitle?: string
}

/// Keys a Univer pack ships untranslated, supplied here per language.
const UNIVER_LOCALE_OVERRIDES: Record<string, (() => Promise<LocaleOverride>) | undefined> = {
  ko: () => import('./i18n/univer-overrides/ko'),
}

const isBranch = (value: unknown): value is LocalePack =>
  typeof value === 'object' && value !== null && !Array.isArray(value)

function mergeDeep(base: LocalePack, patch: LocalePack): LocalePack {
  const out: LocalePack = { ...base }
  for (const [key, value] of Object.entries(patch)) {
    const existing = out[key]
    out[key] = isBranch(value) && isBranch(existing) ? mergeDeep(existing, value) : value
  }
  return out
}

const UNTRANSLATED_LINK_TITLE = 'Instruction'

/** The pack with a language's override layer on top; the pack itself is not mutated. */
export function overrideLocale(pack: LocalePack, override: LocaleOverride): LocalePack {
  const merged = mergeDeep(pack, override.default)
  const title = override.functionLinkTitle
  const formula = merged['sheets-formula']
  if (!title || !isBranch(formula) || !isBranch(formula.functionList)) return merged
  const functionList: LocalePack = {}
  for (const [name, entry] of Object.entries(formula.functionList)) {
    const links = isBranch(entry) ? entry.links : undefined
    functionList[name] =
      isBranch(entry) && Array.isArray(links)
        ? {
            ...entry,
            links: links.map((link: unknown) =>
              isBranch(link) && link.title === UNTRANSLATED_LINK_TITLE ? { ...link, title } : link,
            ),
          }
        : entry
  }
  return { ...merged, 'sheets-formula': { ...formula, functionList } }
}

/// The engine asks its sheets-ui pack for the words of "this splits a merged cell", but ships them
/// in its sheets pack: without this the box shows the bare keys.
export function movedConfirmLocale(pack: LocalePack): LocalePack {
  const ui = pack['sheets-ui']
  const merge = isBranch(pack.sheets) ? pack.sheets.merge : undefined
  if (!isBranch(ui) || !isBranch(merge)) return {}
  return { 'sheets-ui': { ...ui, merge: { ...merge, ...(isBranch(ui.merge) ? ui.merge : {}) } } }
}

/// Our words for the engine's boxes, laid over its packs: OK and Cancel as in our dialogs, a title
/// for "cannot sort", which it calls "Tooltip", the two texts of the filter box it lacks, and its
/// sort question ("Sort Reminder") in the words of our Sort Warning, which asks the same.
export function engineBoxWords(lang: Lang): LocalePack {
  const t = translateFor(lang)
  const ok = t('dlgOk')
  const cancel = t('dlgCancel')
  return {
    'sheets-ui': {
      button: { confirm: ok, cancel },
      filter: {
        confirm: { error: t('dlgProblemTitle'), notAllowedToInsertRange: t('dlgInsertInFilter') },
      },
    },
    'sheets-sort-ui': {
      dialog: {
        confirm: ok,
        cancel,
        'sort-reminder': t('dlgSortWarningTitle'),
        'sort-reminder-desc': t('dlgSortWarningText'),
        'sort-reminder-ext': t('dlgSortWarningExpand'),
        'sort-reminder-no': t('dlgSortWarningKeep'),
      },
      info: { tooltip: t('dlgProblemTitle') },
    },
    'sheets-formula-ui': { rangeSelector: { confirm: ok, cancel } },
    'sheets-data-validation-ui': { alert: { ok } },
  }
}

export function univerLocaleFor(lang: string): LocaleType | null {
  return UNIVER_LOCALES[lang]?.type ?? null
}

/** A language's Univer packs merged, with its override layer; null without packs. */
export async function loadUniverLocale(lang: string, overrides = true): Promise<LocalePack | null> {
  const entry = UNIVER_LOCALES[lang]
  if (!entry) return null
  const packs = (await entry.load()).map((mod) => mod.default)
  const base = mergeLocales(...packs) as LocalePack
  const override = overrides ? await UNIVER_LOCALE_OVERRIDES[lang]?.() : undefined
  const merged = override ? overrideLocale(base, override) : base
  return { ...merged, ...parameterNameLocale(merged) }
}

export async function applyUniverLocale(runtime: UniverRuntime, lang: Lang): Promise<void> {
  const entry = UNIVER_LOCALES[lang]
  const localeService = runtime.univer.__getInjector().get(LocaleService)
  // a language without a pack keeps the engine's English, which boots first
  localeService.load({ [LocaleType.EN_US]: engineBoxWords(lang) } as unknown as ILocales)
  const merged = await loadUniverLocale(lang)
  if (!entry || !merged) return
  Object.assign(merged, numberAsTextAlertLocale(merged))
  Object.assign(merged, insertRowsBelowLocale(merged))
  Object.assign(merged, hideFromAiLocale(merged, lang))
  Object.assign(merged, movedConfirmLocale(merged))
  localeService.load({ [entry.type]: merged } as unknown as ILocales)
  localeService.load({ [entry.type]: engineBoxWords(lang) } as unknown as ILocales)
  localeService.setLocale(entry.type)
}
