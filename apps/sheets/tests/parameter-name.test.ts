import coreEnUS from '@univerjs/preset-sheets-core/locales/en-US'
import { describe, expect, it } from 'vitest'

import { LANGS } from '@genoffice/i18n'

import { parameterName } from '../src/renderer/parameter-name'
import {
  loadUniverLocale,
  parameterNameLocale,
  univerLocaleFor,
} from '../src/renderer/univer-locales'

interface FormulaPack {
  functionList: Record<string, { functionParameter?: Record<string, { name?: string }> }>
}

function names(pack: Record<string, unknown>): { fn: string; name: string }[] {
  const { functionList } = pack['sheets-formula'] as FormulaPack
  return Object.entries(functionList).flatMap(([fn, entry]) =>
    Object.values(entry.functionParameter ?? {}).flatMap(({ name }) =>
      name === undefined ? [] : [{ fn, name }],
    ),
  )
}

describe('parameterName', () => {
  it('writes every mixed spelling the way Excel does', () => {
    expect(parameterName('criteriaRange2')).toBe('criteria_range2')
    expect(parameterName('degFreedom')).toBe('deg_freedom')
    expect(parameterName('lookup_vectorOrArray')).toBe('lookup_vector_or_array')
    expect(parameterName('Number 1')).toBe('number1')
    expect(parameterName('column number')).toBe('column_number')
    expect(parameterName('\u6761\u4ef6\u8303\u56f4 2')).toBe('\u6761\u4ef6\u8303\u56f42')
  })

  it('keeps names that are right already', () => {
    for (const name of [
      'criteria_range1',
      "known_x's",
      'col_index_num',
      '\u5982\u679c\u4e3a#N/A\u7684\u503c',
    ]) {
      expect(parameterName(name)).toBe(name)
    }
  })
})

describe('argument names of the function catalogue', () => {
  const languages = LANGS.filter((lang) => univerLocaleFor(lang) !== null)

  it.each(['en', ...languages])('are in one spelling in %s', async (lang) => {
    const pack =
      lang === 'en'
        ? parameterNameLocale(coreEnUS as unknown as Record<string, unknown>)
        : ((await loadUniverLocale(lang)) ?? {})
    const list = names(pack)
    expect(list.length).toBeGreaterThan(500)
    const wrong = list.filter(
      ({ name }) => /\s/.test(name) || /\p{Lu}/u.test(name.replace('#N/A', '')),
    )
    expect(wrong).toEqual([])
  })

  it('SUMIFS continues criteria_range1 with criteria_range2', () => {
    const pack = parameterNameLocale(coreEnUS as unknown as Record<string, unknown>)
    const sumifs = names(pack).filter(({ fn }) => fn === 'SUMIFS')
    expect(sumifs.map(({ name }) => name)).toEqual([
      'sum_range',
      'criteria_range1',
      'criteria1',
      'criteria_range2',
      'criteria2',
    ])
  })
})
