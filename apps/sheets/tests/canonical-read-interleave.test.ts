/**
 * A canonical read (AI, MCP, CSV) between two grid reads: each side sees its
 * own text, and the grid's display caches survive the canonical read.
 */
import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { FontCache } from '@univerjs/engine-render'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsConditionalFormattingPlugin } from '@univerjs/sheets-conditional-formatting'
import {
  SheetsNumfmtCellContentController,
  UniverSheetsNumfmtPlugin,
} from '@univerjs/sheets-numfmt'
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest'

import {
  CANONICAL_SEPARATORS,
  separatorsForLocale,
  setNumberSeparators,
  withCanonicalNumbers,
} from '../src/renderer/number-separators'
import { installNumberSeparators } from '../src/renderer/number-separators-runtime'
import { installNumberFormatFix } from '../src/renderer/numfmt-fix'
import { setRegionalFormat, SYSTEM_LONG_DATE } from '../src/renderer/regional-format'
import type { UniverRuntime } from '../src/renderer/univer-state'

const SERIAL = 46372
const plain = (value: unknown): string => String(value).replace(/\u00a0/g, ' ')

describe('canonical reads interleaved with grid reads', () => {
  let univer: Univer
  let read: (cell: string) => string
  let localeEmits = 0

  beforeAll(async () => {
    vi.spyOn(FontCache, 'getMeasureText').mockImplementation(
      (text: string) => ({ width: text.length }) as ReturnType<typeof FontCache.getMeasureText>,
    )
    setNumberSeparators(separatorsForLocale('de-DE'))
    setRegionalFormat('ko-KR', 'ko-KR')
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsNumfmtPlugin)
    univer.registerPlugin(UniverSheetsConditionalFormattingPlugin)
    const patterns = [SYSTEM_LONG_DATE, 'd-mmm-yy', '#,##0.00', 'mmmm d, yyyy']
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      styles: Object.fromEntries(patterns.map((pattern, row) => [`s${row}`, { n: { pattern } }])),
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'S1',
          rowCount: 20,
          columnCount: 4,
          defaultColumnWidth: 400,
          cellData: Object.fromEntries(
            patterns.map((_, row) => [
              row,
              { 0: { v: SERIAL + 0.5 * (row === 2 ? 1 : 0), t: 2, s: `s${row}` } },
            ]),
          ),
        },
      },
    })
    await new Promise((resolve) => setTimeout(resolve, 200))
    const univerAPI = FUniver.newAPI(univer)
    const runtime = { univer, univerAPI } as unknown as UniverRuntime
    installNumberFormatFix(runtime)
    installNumberSeparators(runtime)
    univer
      .__getInjector()
      .get(SheetsNumfmtCellContentController)
      .locale$.subscribe(() => {
        localeEmits += 1
      })
    const sheet = univerAPI.getActiveWorkbook()!.getActiveSheet()
    read = (cell) => plain(sheet.getRange(cell).getValue())
  }, 30_000)

  afterAll(() => {
    univer.dispose()
    setRegionalFormat(null)
    setNumberSeparators(CANONICAL_SEPARATORS)
    vi.restoreAllMocks()
  })

  const GRID = {
    A1: '2026\ub144 12\uc6d4 16\uc77c \uc218\uc694\uc77c',
    A2: '16-12\uc6d4-26',
    A3: '46.372,50',
    A4: '12\uc6d4 16, 2026',
  }
  const CANONICAL = {
    A1: 'Wednesday, December 16, 2026',
    A2: '16-Dec-26',
    A3: '46,372.50',
    A4: 'December 16, 2026',
  }
  const all = (): Record<string, string> =>
    Object.fromEntries(Object.keys(GRID).map((cell) => [cell, read(cell)]))

  it('gives each reader its own text without touching the grid locale', () => {
    const emitsBefore = localeEmits
    expect(all()).toEqual(GRID)
    expect(withCanonicalNumbers(all)).toEqual(CANONICAL)
    expect(all()).toEqual(GRID)
    expect(withCanonicalNumbers(() => read('A1'))).toBe(CANONICAL.A1)
    expect(read('A1')).toBe(GRID.A1)
    expect(localeEmits).toBe(emitsBefore)
  })

  it('does not carry the mode across an await', async () => {
    const paints: Record<string, string>[] = []
    const aiRead = async (): Promise<Record<string, string>[]> => {
      const first = withCanonicalNumbers(all)
      await new Promise((resolve) => setTimeout(resolve, 5))
      const second = withCanonicalNumbers(all)
      return [first, second]
    }
    const pending = aiRead()
    // a paint lands while the AI read is waiting
    paints.push(all())
    await new Promise((resolve) => setTimeout(resolve, 1))
    paints.push(all())
    expect(await pending).toEqual([CANONICAL, CANONICAL])
    expect(paints).toEqual([GRID, GRID])
    expect(all()).toEqual(GRID)
  })

  it('restores the mode when the read throws, and rejects an async read', () => {
    expect(() =>
      withCanonicalNumbers(() => {
        throw new Error('read failed')
      }),
    ).toThrow('read failed')
    expect(read('A1')).toBe(GRID.A1)
    // @ts-expect-error a promise would resolve outside the canonical mode
    void withCanonicalNumbers(async () => read('A1'))
  })
})
