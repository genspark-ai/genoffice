/**
 * Excel coerces text numbers with the session's own separators: in a pt-BR
 * session "15,68" is 15.68 and "=C6/5" computes, in an en-US session the same
 * text is not a number at all. Univer's engine parses text numbers with the
 * en-US rules only — a comma never reads as a decimal separator, so a
 * comma-decimal workbook's formulas refuse to compute at all ("15,68" →
 * #VALUE! everywhere; genoffice#2883).
 *
 * The wrap re-parses the strict comma-decimal shapes by the app language's
 * decimal separator before the engine sees the value. A lone "1,234" is part
 * of that: under a comma-decimal session Excel reads the comma as the decimal
 * separator (1.234), and so does the wrap; under a dot-decimal session the
 * language test inside the wrap sends every string down the engine's own
 * path, so nothing changes there. Dot decimals and "12,5%" likewise keep the
 * engine's own path in both sessions.
 */
import { NumberValueObject, StringValueObject } from '@univerjs/engine-formula'

import type { Lang } from '@genoffice/i18n'

/** languages whose number formatting uses a comma decimal separator (Excel's
    locale table; conservative — ar/he conventions vary by region and stay out) */
const COMMA_DECIMAL_LANGS = new Set<Lang>([
  'pt',
  'fr',
  'de',
  'es',
  'it',
  'nl',
  'ru',
  'pl',
  'cs',
  'hu',
  'tr',
  'vi',
  'id',
  'ms',
])

/** strict comma-decimal shapes: an integer with a comma fraction ("5,47"),
    optionally with dotted thousands groups in front ("1.234,56"), or a bare
    comma fraction with no grouping ("1,234"), each with an optional sign. That last shape reads as 1.234
    in a comma-decimal session — Excel's own answer ("12,345" is 12.345 there,
    not a grouped 12345) — so the wrap converts it too; the dot-decimal
    sessions never reach the wrap at all (the language test inside). */
const COMMA_DECIMAL = /^[+-]?(?:\d{1,3}(?:\.\d{3})+|\d+),\d+$/

/** the numeric value of a strict comma-decimal string ("15,68" → 15.68) */
export function parseCommaDecimal(raw: string): number {
  return Number(raw.replace(/\./g, '').replace(',', '.'))
}

export function localeUsesCommaDecimal(lang: Lang): boolean {
  return COMMA_DECIMAL_LANGS.has(lang)
}

/** the prototype the wrap replaces, and the reference-counted install state:
    every workbook in the process shares one engine, so nested installs must
    not stack wraps (disposing one editor would strip the other's) */
const proto = StringValueObject.prototype as {
  convertToNumberObjectValue(): unknown
}
let wrapCount = 0
let engineOriginal: (() => unknown) | null = null

/**
 * Arms the locale-aware coercion for the session. The install is
 * reference-counted: the first handle wraps the engine method, further
 * handles share it, and the engine's own method returns when the last handle
 * disposes — so two mounted editors can install and dispose in any order.
 * The session language is tested per call inside the wrap, so a language
 * switch mid-session takes effect without a reinstall.
 */
export function installFormulaLocaleCoercion(lang: () => Lang): { dispose(): void } {
  if (wrapCount === 0) {
    engineOriginal = proto.convertToNumberObjectValue
    proto.convertToNumberObjectValue = function (this: StringValueObject) {
      const fallback = () => engineOriginal!.call(this)
      if (!localeUsesCommaDecimal(lang())) return fallback()
      const raw = this.getValue()
      if (typeof raw === 'string') {
        const candidate = raw.trim()
        if (COMMA_DECIMAL.test(candidate))
          return NumberValueObject.create(parseCommaDecimal(candidate))
      }
      return fallback()
    }
  }
  wrapCount += 1
  let released = false
  return {
    dispose() {
      if (released) return
      released = true
      wrapCount -= 1
      if (wrapCount === 0 && engineOriginal) {
        proto.convertToNumberObjectValue = engineOriginal
        engineOriginal = null
      }
    },
  }
}
