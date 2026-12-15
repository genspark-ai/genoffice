import { LocaleType } from '@univerjs/core'
import { describe, expect, it } from 'vitest'

import {
  insertRowsBelowLocale,
  loadUniverLocale,
  numberAsTextAlertLocale,
  overrideLocale,
  univerLocaleFor,
} from '../src/renderer/univer-locales'

describe('univerLocaleFor', () => {
  it('maps every app language Univer has packs for', () => {
    expect(univerLocaleFor('zh')).toBe(LocaleType.ZH_CN)
    expect(univerLocaleFor('zh-TW')).toBe(LocaleType.ZH_TW)
    expect(univerLocaleFor('ja')).toBe(LocaleType.JA_JP)
    expect(univerLocaleFor('ko')).toBe(LocaleType.KO_KR)
    expect(univerLocaleFor('ar')).toBe(LocaleType.AR_SA)
  })

  it('falls back to English where Univer ships no pack', () => {
    for (const lang of ['en', 'th', 'nl', 'ms', 'he', 'hi', 'tr', 'hu']) {
      expect(univerLocaleFor(lang)).toBeNull()
    }
  })

  it('zh packs resolve and localize the DV rule name', async () => {
    const pack = (await import('@univerjs/preset-sheets-data-validation/locales/zh-CN')) as {
      default: Record<string, { list?: { name?: string } }>
    }
    expect(pack.default['sheets-data-validation']?.list?.name).toBe('值必须是列表中的值')
  })
})

describe('numberAsTextAlertLocale', () => {
  it('replaces the "Error" titles and keeps the rest of the namespaces', async () => {
    const core = (await import('@univerjs/preset-sheets-core/locales/en-US')).default as Record<
      string,
      Record<string, unknown>
    >
    const coreUi = core['sheets-ui'] as { info: Record<string, string> }
    const patched = numberAsTextAlertLocale(core)
    const numfmt = patched['sheets-numfmt-ui'] as { info: Record<string, string> }
    const ui = patched['sheets-ui'] as { info: Record<string, string> }
    expect(numfmt.info.error).toBe('Number stored as text')
    expect(ui.info.error).toBe('Number stored as text')
    expect(numfmt.info.forceStringInfo).toMatch(/stored as text/)
    expect(ui.info.forceStringInfo).toBe(numfmt.info.forceStringInfo)
    expect(Object.keys(numfmt).length).toBe(Object.keys(core['sheets-numfmt-ui'] ?? {}).length)
    expect(Object.keys(ui).length).toBe(Object.keys(coreUi).length)
    for (const key of Object.keys(coreUi.info)) {
      expect(ui.info).toHaveProperty(key)
    }
  })

  it('localizes the title from the numfmt pack', async () => {
    const core = (await import('@univerjs/preset-sheets-core/locales/zh-CN')).default as Record<
      string,
      Record<string, unknown>
    >
    const patched = numberAsTextAlertLocale(core)
    const coreNumfmt = core['sheets-numfmt-ui'] as { info: Record<string, string> }
    const title = (patched['sheets-numfmt-ui'] as { info: Record<string, string> }).info.error
    expect(title).not.toBe(coreNumfmt.info.error)
    expect(title).toBe(coreNumfmt.info.forceStringInfo)
    expect((patched['sheets-ui'] as { info: Record<string, string> }).info.error).toBe(title)
  })
})

describe('insertRowsBelowLocale', () => {
  it('rewords the English insert-rows-after entry to "rows below"', async () => {
    const core = (await import('@univerjs/preset-sheets-core/locales/en-US')).default as Record<
      string,
      Record<string, unknown>
    >
    const patched = insertRowsBelowLocale(core)
    const rightClick = (patched['sheets-ui'] as { rightClick: Record<string, string> }).rightClick
    const coreRightClick = (core['sheets-ui'] as { rightClick: Record<string, string> }).rightClick
    expect(rightClick.insertRowsAfterSuffix).toBe('rows below')
    expect(rightClick.insertRowsAboveSuffix).toBe(coreRightClick.insertRowsAboveSuffix)
    expect(Object.keys(rightClick).length).toBe(Object.keys(coreRightClick).length)
  })

  it('composes with the number-as-text patch (both survive the shallow merge)', async () => {
    const core = (await import('@univerjs/preset-sheets-core/locales/en-US')).default as Record<
      string,
      Record<string, unknown>
    >
    const patched = insertRowsBelowLocale(numberAsTextAlertLocale(core))
    const ui = patched['sheets-ui'] as {
      info: Record<string, string>
      rightClick: Record<string, string>
    }
    expect(ui.info.error).toBe('Number stored as text')
    expect(ui.rightClick.insertRowsAfterSuffix).toBe('rows below')
  })

  it('leaves translated packs untouched', async () => {
    const core = (await import('@univerjs/preset-sheets-core/locales/zh-CN')).default as Record<
      string,
      Record<string, unknown>
    >
    const patched = insertRowsBelowLocale(core)
    expect(patched['sheets-ui']).toBe(core['sheets-ui'])
  })
})

type Flat = Record<string, string>

function flatten(node: unknown, prefix = '', out: Flat = {}): Flat {
  if (typeof node === 'string') out[prefix] = node
  else if (node && typeof node === 'object')
    for (const [key, value] of Object.entries(node)) flatten(value, `${prefix}/${key}`, out)
  return out
}

describe('Korean override layer (genoffice#3221)', () => {
  const load = async () => ({
    raw: flatten(await loadUniverLocale('ko', false)),
    ko: flatten(await loadUniverLocale('ko')),
  })

  it('leaves no zh text and no English function help in the ko pack', async () => {
    const { raw, ko } = await load()
    expect(Object.values(raw).some((text) => /\p{Script=Han}/u.test(text))).toBe(true)
    const leaked = Object.entries(ko).filter(([, text]) => /\p{Script=Han}/u.test(text))
    expect(leaked).toEqual([])
    const help = /\/functionList\/.*\/(description|abstract|detail|title)$/
    const english = Object.entries(ko).filter(
      ([key, text]) => help.test(key) && !/\p{Script=Hangul}/u.test(text),
    )
    expect(english).toEqual([])
  })

  it('translates the status bar, table menu and protection entries', async () => {
    const { ko } = await load()
    for (const key of [
      '/sheets-ui/statusbar/sum',
      '/sheets-ui/statusbar/average',
      '/sheets-ui/statusbar/min',
      '/sheets-ui/statusbar/max',
      '/sheets-ui/statusbar/count',
      '/sheets-ui/statusbar/countA',
      '/sheets-ui/rightClick/editProtectRange',
      '/sheets-ui/info/noName',
      '/sheets-ui/info/wait',
      '/sheets-table-ui/renamePlaceholder',
      '/sheets-table-ui/columnMenu/insert-left',
      '/sheets-table-ui/columnMenu/insert-right',
      '/sheets-table-ui/columnMenu/delete',
    ]) {
      expect(ko[key], key).toMatch(/\p{Script=Hangul}/u)
    }
  })

  it('only overrides keys the pack has, and keeps argument names', async () => {
    const { raw, ko } = await load()
    expect(Object.keys(ko).sort()).toEqual(Object.keys(raw).sort())
    const names = Object.keys(raw).filter((key) => key.endsWith('/name'))
    for (const key of names) expect(ko[key]).toBe(raw[key])
  })

  it('does not mutate the pack it is laid over', () => {
    const pack = { ns: { a: 'A', list: [{ title: 'Instruction' }] } }
    const merged = overrideLocale(pack, { default: { ns: { a: 'B' } } })
    expect(pack.ns.a).toBe('A')
    expect(merged.ns).toEqual({ a: 'B', list: [{ title: 'Instruction' }] })
  })
})
