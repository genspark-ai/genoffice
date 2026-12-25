import type { ParsedDocFull, StyleInfo, TableStyleDisplay } from '@genoffice/docx-engine'
import { beforeEach, describe, expect, it, vi } from 'vitest'
import { docStyleCss } from '../src/renderer/doc-style-css'
import {
  noteTableStyleDrawn,
  onTableStyleFirstDrawn,
  resetTableStyleUseForTests,
  tableStylesInUse,
} from '../src/renderer/table-style-use'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const tableStyle = (styleId: string, display: Partial<TableStyleDisplay>): StyleInfo =>
  ({ styleId, name: styleId, type: 'table', tableDisplay: display }) as StyleInfo

const parsedWith = (blocks: unknown[]): ParsedDocFull => {
  const styles = new Map<string, StyleInfo>()
  styles.set('Banded', tableStyle('Banded', { band1Fill: 'd9d9d9', firstRow: { bold: true } }))
  styles.set('Dark', tableStyle('Dark', { fill: '000000' }))
  styles.set(
    'Spaced',
    tableStyle('Spaced', {
      paraSpacing: { lineRule: 'auto', lineRawTwips: 360, lineSpacing: 1.5 },
    }),
  )
  return { styles, docDefaults: {}, blocks } as unknown as ParsedDocFull
}

const table = (tblStyleId: string | undefined, nested: unknown[] = []) => ({
  type: 'table',
  table: { tblStyleId, rows: [[{ paras: [''] }, { paras: [''], nestedTables: nested }]] },
})

const rulesOf = (css: string) => css.split('\n').filter((line) => line.includes('data-tbl-style'))
const flush = () => new Promise<void>((resolve) => queueMicrotask(resolve))

beforeEach(() => resetTableStyleUseForTests())

describe('table styles in the document stylesheet', () => {
  it('names the styles of body tables and of the tables nested in their cells', () => {
    const parsed = parsedWith([
      { type: 'paragraph' },
      table('Banded', [{ tblStyleId: 'Dark', rows: [[{ paras: [''] }]] }]),
      table(undefined),
    ])
    expect([...tableStylesInUse(parsed)].sort()).toEqual(['Banded', 'Dark'])
  })

  it('writes rules only for the styles in use, the same ones as without the filter', () => {
    const parsed = parsedWith([])
    const all = docStyleCss(parsed)
    const some = docStyleCss(parsed, { tableStyles: new Set(['Banded', 'Spaced']) })
    expect(some).toContain('table[data-tbl-style="Banded"]')
    expect(some).toContain('table[data-tbl-style="Spaced"]')
    expect(some).not.toContain('data-tbl-style="Dark"')
    const kept = rulesOf(all).filter((rule) => !rule.includes('data-tbl-style="Dark"'))
    expect(kept.length).toBeGreaterThan(0)
    for (const rule of kept) expect(some).toContain(rule)
    expect(docStyleCss(parsed, { tableStyles: new Set(['Banded', 'Dark', 'Spaced']) })).toBe(all)
    expect(docStyleCss(parsed, { tableStyles: new Set() })).not.toContain('data-tbl-style')
  })

  it('asks for a rebuild once when a style the stylesheet lacks is drawn', async () => {
    const rebuilt = vi.fn()
    const off = onTableStyleFirstDrawn(rebuilt)
    tableStylesInUse(parsedWith([table('Banded')]))
    noteTableStyleDrawn('Banded')
    await flush()
    expect(rebuilt).not.toHaveBeenCalled()
    noteTableStyleDrawn('Dark')
    noteTableStyleDrawn('Spaced')
    noteTableStyleDrawn('Dark')
    await flush()
    expect(rebuilt).toHaveBeenCalledTimes(1)
    expect([...tableStylesInUse(parsedWith([]))].sort()).toEqual(['Banded', 'Dark', 'Spaced'])
    off()
    noteTableStyleDrawn('Later')
    await flush()
    expect(rebuilt).toHaveBeenCalledTimes(1)
  })

  it('tells a listener that arrives late about a style drawn before it', async () => {
    tableStylesInUse(parsedWith([]))
    noteTableStyleDrawn('Dark')
    await flush()
    const rebuilt = vi.fn()
    onTableStyleFirstDrawn(rebuilt)
    await flush()
    expect(rebuilt).toHaveBeenCalledTimes(1)
  })

  it('stays quiet when a stylesheet built in the same task already has the style', async () => {
    const rebuilt = vi.fn()
    onTableStyleFirstDrawn(rebuilt)
    noteTableStyleDrawn('Banded')
    tableStylesInUse(parsedWith([]))
    await flush()
    expect(rebuilt).not.toHaveBeenCalled()
  })
})
