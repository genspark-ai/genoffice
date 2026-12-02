import { describe, it, expect } from 'vitest'
import { createBlankPptx, openPptx, readThemeScheme, savePptx } from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const SLOTS = [
  'dk1',
  'lt1',
  'dk2',
  'lt2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
]
const colors = Object.fromEntries(SLOTS.map((k, i) => [k, `1${(i + 16).toString(16)}0AB`]))

const themeXml = (opened: Awaited<ReturnType<typeof openPptx>>) =>
  opened.archive.readText('ppt/theme/theme1.xml')!
const outsideScheme = (xml: string) => xml.replace(/<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/, '')

describe('setThemeColors', () => {
  it('swaps the colour scheme of the theme and leaves the rest of the package as it was', async () => {
    const opened = await openPptx(await createBlankPptx())
    const before = new Map([...opened.archive.entries].map(([k, v]) => [k, Buffer.from(v)]))

    const r = runTxn(opened, { ops: [{ op: 'setThemeColors', name: 'Probe 2', colors }] })
    expect(r.applied).toBe(true)

    const reopened = await openPptx(await savePptx(opened))
    expect(readThemeScheme(reopened)).toEqual({
      name: 'Probe 2',
      colors: Object.fromEntries(SLOTS.map((k) => [k, colors[k]!.toUpperCase()])),
    })
    // fonts, format scheme and every other part are untouched
    expect(outsideScheme(themeXml(reopened))).toBe(
      outsideScheme(before.get('ppt/theme/theme1.xml')!.toString('utf8')),
    )
    for (const [path, bytes] of before) {
      if (path === 'ppt/theme/theme1.xml') continue
      expect(Buffer.from(reopened.archive.entries.get(path)!).equals(bytes), path).toBe(true)
    }
  })

  it('refuses a scheme with a slot missing, and one the deck already has', async () => {
    const opened = await openPptx(await createBlankPptx())
    const { accent3: _dropped, ...partial } = colors
    const missing = runTxn(opened, { ops: [{ op: 'setThemeColors', name: 'x', colors: partial }] })
    expect(missing.applied).toBe(false)
    expect(missing.failures![0]!.error).toContain('colors.accent3')

    const current = readThemeScheme(opened)!
    const same = runTxn(opened, { ops: [{ op: 'setThemeColors', ...current }] })
    expect(same.applied).toBe(false)
    expect(same.failures![0]!.error).toContain('already has these theme colours')
  })
})
