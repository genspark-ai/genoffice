/**
 * genoffice#3221: dates and the default currency follow the UI language's
 * region the way Excel follows the system region. Display only: the format
 * code in the cell and in the file is the same under every language.
 */
import {
  CellValueType,
  getNumfmtParseValueFilter,
  LocaleType,
  LogLevel,
  numfmt,
  Univer,
  UniverInstanceType,
} from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { LANGS } from '@genoffice/i18n'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import {
  SheetsNumfmtCellContentController,
  UniverSheetsNumfmtPlugin,
} from '@univerjs/sheets-numfmt'
import { afterEach, describe, expect, it } from 'vitest'

import {
  accountingStyle,
  formatShortcutCommand,
  ribbonAccountingStyle,
} from '../src/renderer/excel-format-shortcuts'
import { DATE_LOCALES } from '../src/renderer/i18n/locale'
import { cellWithLocalDateNames } from '../src/renderer/local-date-entry'
import { categoryOptionForPattern, numberFormatCategories } from '../src/renderer/number-format'
import {
  CANONICAL_SEPARATORS,
  numfmtDisplayLocale,
  separatorsForLocale,
  setNumberSeparators,
  withCanonicalNumbers,
} from '../src/renderer/number-separators'
import {
  categoryPatch,
  currencySymbols,
  defaultNumfmtOptions,
  numfmtOptionsOf,
  numfmtPattern,
  numfmtPreview,
} from '../src/renderer/numfmt-dialog'
import {
  canonicalDateEditorText,
  fixFormattedValue,
  formatNumberForDisplay,
} from '../src/renderer/numfmt-fix'
import {
  currencyForLocale,
  longDatePatternForLocale,
  regionalCurrency,
  regionalTag,
  setRegionalFormat,
  SYSTEM_LONG_DATE,
} from '../src/renderer/regional-format'

// Wednesday 16 December 2026, 14:24
const SERIAL = 46372.6
const BARE_LONG_DATE = 'dddd, mmmm dd, yyyy'
const WINDOWS_LONG_DATE = '[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy'

const plain = (text: string): string => text.replace(/\u00a0/g, ' ')

const patternOf = (label: string): string =>
  numberFormatCategories().find((category) => category.label === label)!.pattern

afterEach(() => {
  setRegionalFormat(null)
  setNumberSeparators(CANONICAL_SEPARATORS)
})

describe('month, weekday and AM/PM names follow the UI language', () => {
  it('shows Korean names for an untagged code', () => {
    setRegionalFormat('ko-KR', 'ko-KR')
    expect(numfmtPreview(BARE_LONG_DATE, SERIAL)).toBe('\uc218\uc694\uc77c, 12\uc6d4 16, 2026')
    expect(numfmtPreview('h:mm AM/PM', SERIAL)).toBe('2:24 \uc624\ud6c4')
    expect(formatNumberForDisplay('d-mmm-yy', SERIAL)).toBe('16-12\uc6d4-26')
  })

  it('keeps the code of an explicit locale tag in its own language', () => {
    setRegionalFormat('ko-KR', 'ko-KR')
    expect(numfmtPreview('[$-409]dddd, mmmm dd, yyyy', SERIAL)).toBe('Wednesday, December 16, 2026')
    expect(numfmtPreview('[$-407]dddd, mmmm dd, yyyy', SERIAL)).toBe('Mittwoch, Dezember 16, 2026')
    setRegionalFormat('de-DE', 'de-DE')
    expect(numfmtPreview('[$-ko-KR]mmmm', SERIAL)).toBe('12\uc6d4')
  })

  it('leaves the separators to the region, not to the language', () => {
    setRegionalFormat('de-DE', 'en-US')
    expect(numfmtPreview('mmmm', SERIAL)).toBe('Dezember')
    expect(numfmtPreview('#,##0.00', 1234.5)).toBe('1,234.50')
    setNumberSeparators(separatorsForLocale('de-DE'))
    setRegionalFormat('ko-KR', 'de-DE')
    expect(numfmtPreview('mmmm d', SERIAL)).toBe('12\uC6D4 16')
    expect(numfmtPreview('#,##0.00', 1234.5)).toBe('1.234,50')
    setRegionalFormat('en-US', 'de-DE')
    expect(numfmtPreview('mmmm d', SERIAL)).toBe('December 16')
    expect(numfmtPreview('#,##0.00', 1234.5)).toBe('1.234,50')
  })

  it('covers every language the app ships', () => {
    for (const lang of LANGS) {
      setRegionalFormat(DATE_LOCALES[lang], DATE_LOCALES[lang])
      const month = numfmtPreview('mmmm', SERIAL)
      const weekday = numfmtPreview('dddd', SERIAL)
      expect(month === 'December', lang).toBe(lang === 'en')
      expect(weekday === 'Wednesday', lang).toBe(lang === 'en')
      expect(month, lang).not.toBe('')
      expect(weekday, lang).not.toBe('')
    }
  })

  it('stays English for files and machine readers', () => {
    setRegionalFormat('ko-KR', 'ko-KR')
    expect(numfmtDisplayLocale()).not.toBe('en')
    withCanonicalNumbers(() => {
      expect(numfmtDisplayLocale()).toBe('en')
      expect(numfmtPreview(BARE_LONG_DATE, SERIAL)).toBe('Wednesday, December 16, 2026')
      expect(numfmtPreview(SYSTEM_LONG_DATE, SERIAL)).toBe('Wednesday, December 16, 2026')
    })
    setRegionalFormat(null)
    expect(numfmtDisplayLocale()).toBe('en')
  })
})

describe('Long Date', () => {
  it('stores the code Excel stores, under every language', () => {
    for (const lang of LANGS) {
      setRegionalFormat(DATE_LOCALES[lang], DATE_LOCALES[lang])
      expect(patternOf('Long Date'), lang).toBe('[$-x-sysdate]dddd, mmmm dd, yyyy')
    }
    expect(categoryOptionForPattern(SYSTEM_LONG_DATE)).toBe('Long Date')
    expect(numfmtOptionsOf(SYSTEM_LONG_DATE)).toMatchObject({
      category: 'date',
      datePattern: SYSTEM_LONG_DATE,
    })
  })

  it.each([
    ['ko-KR', '2026\ub144 12\uc6d4 16\uc77c \uc218\uc694\uc77c'],
    ['ja-JP', '2026\u5E7412\u670816\u65E5\u6C34\u66DC\u65E5'],
    ['zh-CN', '2026\u5E7412\u670816\u65E5\u661F\u671F\u4E09'],
    ['en-US', 'Wednesday, December 16, 2026'],
    ['en-GB', 'Wednesday, 16 December 2026'],
    ['de-DE', 'Mittwoch, 16. Dezember 2026'],
    ['fr-FR', 'mercredi 16 décembre 2026'],
    ['hu-HU', '2026. december 16., szerda'],
  ])('shows the long date of %s', (tag, text) => {
    setRegionalFormat(tag, tag)
    expect(numfmtPreview(SYSTEM_LONG_DATE, SERIAL)).toBe(text)
    expect(numfmtPreview(WINDOWS_LONG_DATE, SERIAL)).toBe(text)
    expect(formatNumberForDisplay(SYSTEM_LONG_DATE, SERIAL)).toBe(text)
    // the grid: Univer rendered the stored code, the display pass corrects it
    const english = 'Wednesday, December 16, 2026'
    expect(plain(fixFormattedValue(SYSTEM_LONG_DATE, SERIAL, english) ?? english)).toBe(text)
  })

  it('builds a date code for every language the app ships', () => {
    for (const lang of LANGS) {
      const pattern = longDatePatternForLocale(DATE_LOCALES[lang])
      expect(numfmt.getFormatInfo(pattern).type, lang).toBe('date')
      expect(pattern, lang).toMatch(/yyyy/)
      expect(pattern, lang).toMatch(/dddd/)
    }
  })

  it('leaves a bare long date code in its stored order', () => {
    setRegionalFormat('ko-KR', 'ko-KR')
    const shown = '\uC218\uC694\uC77C, 12\uC6D4 16, 2026'
    expect(plain(fixFormattedValue(BARE_LONG_DATE, SERIAL, shown) ?? shown)).toBe(shown)
  })
})

describe('the editor text of a date parses back', () => {
  it('hands the editor English text the parser reads', () => {
    for (const lang of LANGS) {
      setRegionalFormat(DATE_LOCALES[lang], DATE_LOCALES[lang])
      for (const pattern of [SYSTEM_LONG_DATE, BARE_LONG_DATE, 'd-mmm-yy', 'mmmm d, yyyy']) {
        const text = canonicalDateEditorText(Math.floor(SERIAL), pattern)
        if (lang === 'en' && pattern !== SYSTEM_LONG_DATE) {
          expect(text, pattern).toBeNull()
          continue
        }
        expect(numfmt.parseValue(text!)?.v, `${lang} ${pattern}`).toBe(Math.floor(SERIAL))
      }
      expect(numfmt.parseValue(canonicalDateEditorText(0.6, 'h:mm AM/PM') ?? '2:24 PM')?.v).toBe(
        0.6,
      )
    }
  })

  it('leaves numbers, text and formats without a date alone', () => {
    setRegionalFormat('ko-KR', 'ko-KR')
    expect(canonicalDateEditorText(1234.5, '#,##0.00')).toBeNull()
    expect(canonicalDateEditorText('2026', BARE_LONG_DATE)).toBeNull()
    expect(canonicalDateEditorText(SERIAL, undefined)).toBeNull()
    expect(canonicalDateEditorText(-1, BARE_LONG_DATE)).toBeNull()
  })
})

describe("dates typed with the UI language's names", () => {
  const SERIAL = 46372
  const typed = (text: string, pattern?: string) => cellWithLocalDateNames({ v: text }, pattern)
  const parsed = (text: string) => {
    const cell = typed(text)
    return typeof cell?.v === 'string' ? getNumfmtParseValueFilter(cell.v) : null
  }

  it('reads month, weekday and AM/PM names in ko, ja, de and fr', () => {
    setRegionalFormat('ko-KR')
    expect(parsed('16-12\uc6d4-26')).toEqual({ v: SERIAL, z: 'd-mmm-yy' })
    expect(parsed('\uc624\ud6c4 2:24')).toEqual({ v: 0.6, z: 'h:mm AM/PM' })
    expect(parsed('\uc624\ud6c42:24')?.v).toBe(0.6)
    expect(parsed('2:24 \uc624\ud6c4')?.v).toBe(0.6)
    expect(parsed('2026-12-16 \uc624\ud6c4 2:24')?.v).toBe(SERIAL + 0.6)
    expect(parsed('12\uc6d4 16, 2026')?.v).toBe(SERIAL)
    setRegionalFormat('ja-JP')
    expect(parsed('16-12\u6708-26')?.v).toBe(SERIAL)
    expect(parsed('\u5348\u5f8c 2:24')?.v).toBe(0.6)
    setRegionalFormat('de-DE')
    expect(parsed('16-Dez.-26')).toEqual({ v: SERIAL, z: 'd-mmm-yy' })
    expect(parsed('16-Dez-26')?.v).toBe(SERIAL)
    expect(parsed('16. dezember 2026')?.v).toBe(SERIAL)
    expect(parsed('5. Mai 2026')?.v).toBe(numfmt.parseDate('May 5, 2026')?.v)
    expect(parsed('16. M\u00c4RZ 2026')?.v).toBe(numfmt.parseDate('March 16, 2026')?.v)
    setRegionalFormat('fr-FR')
    expect(parsed('16 d\u00e9cembre 2026')?.v).toBe(SERIAL)
    expect(parsed('16 d\u00e9c. 2026')?.v).toBe(SERIAL)
    expect(parsed('5 mars 2026')?.v).toBe(numfmt.parseDate('March 5, 2026')?.v)
    expect(parsed('mercredi 16 d\u00e9cembre 2026')).toBeNull()
  })

  it("gives the date back for the region's long date exactly as displayed", () => {
    for (const tag of ['ko-KR', 'ja-JP', 'de-DE', 'fr-FR', 'es-ES', 'zh-CN', 'ru-RU', 'pt-BR']) {
      setRegionalFormat(tag)
      const shown = String(formatNumberForDisplay(SYSTEM_LONG_DATE, SERIAL))
      const cell = typed(shown)
      expect(cell?.v, `${tag} ${shown}`).toBe(SERIAL)
      expect(cell?.s, tag).toEqual({ n: { pattern: SYSTEM_LONG_DATE } })
      expect(typed(shown, 'yyyy-mm-dd')?.s, tag).toBeUndefined()
    }
    setRegionalFormat('ko-KR')
    expect(typed('2026\ub144 12\uc6d4 16\uc77c \uc218\uc694\uc77c')?.v).toBe(SERIAL)
    expect(typed('2026\ub14412\uc6d416\uc77c\uc218\uc694\uc77c')?.v).toBe(SERIAL)
    expect(typed('2026\ub144 2\uc6d4 30\uc77c \uc218\uc694\uc77c')?.v).toBe(
      '2026\ub144 2\uc6d4 30\uc77c \uc218\uc694\uc77c',
    )
    setRegionalFormat('de-DE')
    expect(typed('Mittwoch, 16. Dezember 2026')?.v).toBe(SERIAL)
  })

  it('folds case the way the UI language does', () => {
    const april = numfmt.parseDate('April 15, 2026')?.v
    const november = numfmt.parseDate('November 15, 2026')?.v
    setRegionalFormat('tr-TR')
    expect(parsed('15 N\u0130SAN 2026')?.v).toBe(april)
    expect(parsed('15 nisan 2026')?.v).toBe(april)
    expect(parsed('15 Nisan 2026')?.v).toBe(april)
    expect(parsed('15 KASIM 2026')?.v).toBe(november)
    expect(parsed('15 Kas\u0131m 2026')?.v).toBe(november)
    expect(typed('15 N\u0130SAN 2026 \u00c7AR\u015eAMBA')?.v).toBe(april)
    expect(typed('15 KAS\u0130M 2026')).toEqual({ v: '15 KAS\u0130M 2026' })
    expect(typed('15 NISAN 2026')).toEqual({ v: '15 NISAN 2026' })
    setRegionalFormat('de-DE')
    expect(parsed('16. dEZEMBER 2026')?.v).toBe(SERIAL)
    expect(parsed('16-dEz.-26')?.v).toBe(SERIAL)
    expect(typed('mITTWOCH, 16. DEZEMBER 2026')?.v).toBe(SERIAL)
  })

  it('takes its serial from the edit parser, like the same date typed in English', () => {
    const english = getNumfmtParseValueFilter('December 16, 2026')?.v
    setRegionalFormat('ko-KR')
    expect(typed('2026\ub144 12\uc6d4 16\uc77c \uc218\uc694\uc77c')?.v).toBe(english)
    expect(parsed('16-12\uc6d4-26')?.v).toBe(english)
    expect(getNumfmtParseValueFilter('16-Dec-26')?.v).toBe(english)
  })

  it('stores everything else exactly as typed', () => {
    const untouched = (text: string) => expect(typed(text), text).toEqual({ v: text })
    setRegionalFormat('ko-KR')
    for (const text of [
      '\uc218\uc694\uc77c',
      '12\uc6d4',
      '\uc624\ud6c4',
      '\ud68c\uc758 12\uc6d4 16\uc77c',
      '112\uc6d4-26',
      '\uc624\ud6c4\ubc18 2:24',
      'hello',
    ])
      untouched(text)
    setRegionalFormat('ja-JP')
    for (const text of ['\u6c34\u66dc\u65e5', '12\u6708', '\u5348\u5f8c', '\u4f1a\u8b70'])
      untouched(text)
    setRegionalFormat('de-DE')
    for (const text of ['Mai', 'Maier 5', 'Marsch 2026', 'Dezember', '16 Dezembers 2026'])
      untouched(text)
    setRegionalFormat('fr-FR')
    for (const text of ['mars', 'marshal 5', 'mardi', 'maison 2026']) untouched(text)
    setRegionalFormat('es-ES')
    for (const text of ['mar', 'martes', 'marea 5 2026']) untouched(text)
  })

  it('leaves English names, text cells, formulas and canonical reads alone', () => {
    setRegionalFormat('ko-KR')
    for (const text of ['16-Dec-26', 'December 16, 2026', '2:24 PM', '12/16/2026', '1,234.5'])
      expect(typed(text), text).toEqual({ v: text })
    expect(typed('16-12\uc6d4-26', '@')).toEqual({ v: '16-12\uc6d4-26' })
    expect(
      cellWithLocalDateNames({ v: '16-12\uc6d4-26', t: CellValueType.FORCE_STRING }, undefined)?.v,
    ).toBe('16-12\uc6d4-26')
    expect(cellWithLocalDateNames({ v: '16-12\uc6d4-26', f: '=A1' }, undefined)?.v).toBe(
      '16-12\uc6d4-26',
    )
    expect(withCanonicalNumbers(() => typed('16-12\uc6d4-26'))).toEqual({ v: '16-12\uc6d4-26' })
    setRegionalFormat(null)
    expect(typed('16-12\uc6d4-26')).toEqual({ v: '16-12\uc6d4-26' })
  })
})

describe('default currency', () => {
  it.each([
    ['ko-KR', '₩', 0],
    ['ja-JP', '¥', 0],
    ['zh-CN', '¥', 2],
    ['zh-TW', 'NT$', 2],
    ['en-US', '$', 2],
    ['en-GB', '£', 2],
    ['de-DE', '€', 2],
    ['fr-FR', '€', 2],
    ['pt-BR', 'R$', 2],
    ['pl-PL', 'zł', 2],
    ['hi-IN', '₹', 2],
    ['xx', '$', 2],
  ])('%s → %s', (tag, symbol, decimals) => {
    expect(currencyForLocale(tag)).toEqual({ symbol, decimals })
  })

  it('has a currency for every language the app ships', () => {
    const dollar = ['en', 'es'].map((lang) => DATE_LOCALES[lang as 'en'])
    for (const lang of LANGS) {
      const tag = DATE_LOCALES[lang]
      const { symbol } = currencyForLocale(tag)
      if (!dollar.includes(tag) && tag !== 'es-ES') expect(symbol, lang).not.toBe('$')
    }
    expect(currencyForLocale('es-ES').symbol).toBe('€')
  })

  it('takes the OS region only when the OS speaks the UI language', () => {
    expect(regionalTag('en-US', 'en-GB')).toBe('en-GB')
    expect(regionalTag('en-US', 'ko-KR')).toBe('en-US')
    expect(regionalTag('ko-KR', 'en-US')).toBe('ko-KR')
    expect(regionalTag('zh-CN', 'zh-TW')).toBe('zh-CN')
    expect(regionalTag('pt-BR', 'pt-PT')).toBe('pt-PT')
    expect(regionalTag('ko-KR', undefined)).toBe('ko-KR')
  })

  it('drives the ribbon, the shortcut and the dialog default', () => {
    setRegionalFormat('ko-KR', 'en-US')
    expect(regionalCurrency()).toEqual({ symbol: '₩', decimals: 0 })
    expect(patternOf('Currency')).toBe('₩#,##0')
    expect(patternOf('Accounting')).toBe('_(₩* #,##0_);_(₩* (#,##0);_(₩* "-"_);_(@_)')
    expect(ribbonAccountingStyle()).toBe(accountingStyle('₩', 0))
    expect(ribbonAccountingStyle()).toBe('_("₩"* #,##0_);_("₩"* \\(#,##0\\);_("₩"* "-"_);_(@_)')
    expect(
      formatShortcutCommand({
        code: 'Digit4',
        ctrlKey: true,
        shiftKey: true,
        metaKey: false,
        altKey: false,
      }),
    ).toBe('format:₩#,##0_);(₩#,##0)')
    expect(defaultNumfmtOptions().symbol).toBe('₩')
    expect(numfmtPreview(patternOf('Currency'), 1234.56)).toBe('₩1,235')
  })

  it('starts the dialog Currency and Accounting categories at the region decimals', () => {
    setRegionalFormat('ko-KR', 'ko-KR')
    const general = numfmtOptionsOf('General')
    expect(categoryPatch(general, 'currency', '')).toEqual({ category: 'currency', decimals: 0 })
    expect(numfmtPattern({ ...general, ...categoryPatch(general, 'currency', '') })).toBe(
      '\u20A9#,##0',
    )
    expect(categoryPatch(general, 'accounting', '')).toEqual({
      category: 'accounting',
      decimals: 0,
    })
    expect(categoryPatch(general, 'number', '')).toEqual({ category: 'number' })
    expect(categoryPatch(general, 'custom', '0.0')).toEqual({ category: 'custom', custom: '0.0' })
    // a cell that already has a currency format keeps its own decimals
    const dollars = numfmtOptionsOf('$#,##0.00')
    expect(categoryPatch(dollars, 'accounting', '')).toEqual({ category: 'accounting' })
    setRegionalFormat('de-DE', 'de-DE')
    expect(categoryPatch(general, 'currency', '')).toEqual({ category: 'currency', decimals: 2 })
  })

  it('round-trips through the dialog and the ribbon echo for every language', () => {
    for (const lang of LANGS) {
      setRegionalFormat(DATE_LOCALES[lang], DATE_LOCALES[lang])
      const { symbol, decimals } = regionalCurrency()
      expect(currencySymbols(), lang).toContain(symbol)
      for (const label of ['Currency', 'Accounting']) {
        const pattern = patternOf(label)
        expect(categoryOptionForPattern(pattern), `${lang} ${pattern}`).toBe(label)
        const options = numfmtOptionsOf(pattern)
        expect(options, `${lang} ${pattern}`).toMatchObject({
          category: label.toLowerCase(),
          symbol,
          decimals,
        })
        expect(numfmtPattern(options)).toBe(pattern)
      }
      expect(categoryOptionForPattern(ribbonAccountingStyle()), lang).toBe('Accounting')
      expect(numfmtOptionsOf(ribbonAccountingStyle()), lang).toMatchObject({
        category: 'accounting',
        symbol,
      })
    }
  })

  it('reads an existing currency format as it is', () => {
    setRegionalFormat('ko-KR', 'ko-KR')
    expect(numfmtOptionsOf('$#,##0.00')).toMatchObject({ category: 'currency', symbol: '$' })
    expect(numfmtPreview('$#,##0.00', 1234.5)).toBe('$1,234.50')
  })
})

describe('a workbook that is only viewed keeps its format codes', () => {
  const PATTERNS = [
    BARE_LONG_DATE,
    SYSTEM_LONG_DATE,
    WINDOWS_LONG_DATE,
    '[$-409]mmmm d, yyyy',
    'h:mm AM/PM',
    '$#,##0.00',
    '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
    'm/d/yyyy',
  ]

  async function viewed(uiTag: string | null): Promise<{ shown: unknown[]; saved: string }> {
    setRegionalFormat(uiTag, uiTag)
    const univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsNumfmtPlugin)
    const styles = Object.fromEntries(
      PATTERNS.map((pattern, index) => [`s${index}`, { n: { pattern } }]),
    )
    const cellData = Object.fromEntries(
      PATTERNS.map((_, index) => [index, { 0: { v: SERIAL, t: 2, s: `s${index}` } }]),
    )
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      styles,
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'S1', rowCount: 20, columnCount: 4, cellData } },
    })
    await new Promise((resolve) => setTimeout(resolve, 200))
    const controller = univer.__getInjector().get(SheetsNumfmtCellContentController)
    controller.setNumfmtLocal(
      numfmtDisplayLocale() as Parameters<typeof controller.setNumfmtLocal>[0],
    )
    const workbook = FUniver.newAPI(univer).getActiveWorkbook()!
    const sheet = workbook.getActiveSheet()
    const shown = PATTERNS.map((_, row) => sheet.getRange(row, 0).getValue())
    const snapshot = workbook.save()
    const saved = JSON.stringify({ styles: snapshot.styles, cells: snapshot.sheets.s1?.cellData })
    univer.dispose()
    return { shown, saved }
  }

  it('saves the same model under every language while showing different text', async () => {
    const english = await viewed(null)
    expect(english.shown[0]).toBe('Wednesday, December 16, 2026')
    const stored = JSON.parse(english.saved) as {
      styles: Record<string, { n: { pattern: string } }>
    }
    expect(Object.values(stored.styles).map((style) => style.n.pattern)).toEqual(PATTERNS)
    for (const tag of ['ko-KR', 'ja-JP', 'de-DE', 'ar-SA']) {
      const other = await viewed(tag)
      expect(other.shown[0], tag).not.toBe(english.shown[0])
      expect(other.shown[3], tag).toBe('December 16, 2026')
      expect(other.shown[5], tag).toBe(english.shown[5])
      expect(other.saved, tag).toBe(english.saved)
    }
  }, 30_000)
})
