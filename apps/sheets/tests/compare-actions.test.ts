import { FConditionalFormattingBuilder } from '@univerjs/sheets-conditional-formatting/facade'
import { describe, expect, it, vi } from 'vitest'
import { runDataCompare, runHighlightDuplicates } from '../src/renderer/compare-actions'
import { t } from '../src/renderer/i18n/locale'
import type { RibbonCommandContext } from '../src/renderer/ribbon-actions'

function sheet(name: string, names: string[], filterStart: number) {
  const filter = {
    getRange: () => ({
      getRange: () => ({
        startRow: filterStart,
        endRow: filterStart + 2,
        startColumn: 0,
        endColumn: 1,
      }),
    }),
    removeColumnFilterCriteria: vi.fn(),
    setColumnFilterCriteria: vi.fn(),
  }
  return {
    getSheetName: () => name,
    getSheetId: () => name,
    getFilter: () => filter,
    getSheet: () => ({ getRowFiltered: (row: number) => row === filterStart + 1 }),
    getRange: vi.fn(() => ({ getValues: () => [['Name'], ...names.map((value) => [value])] })),
    hideRows: vi.fn(),
    showRows: vi.fn(),
    newConditionalFormattingRule: () => new FConditionalFormattingBuilder(),
    addConditionalFormattingRule: vi.fn(),
  }
}

function setup() {
  // The first filter is outside the comparison. The second excludes Carol.
  const a = sheet('Sheet A', ['Alice', 'Bob'], 10)
  const b = sheet('Sheet B', ['Carol', 'Alice'], 0)
  const workbook = {
    getActiveSheet: () => a,
    getSheets: () => [a, b],
    getActiveRange: () => ({ getA1Notation: () => 'B2:C4' }),
  }
  const ctx = {
    univerRef: { current: { univerAPI: { getActiveWorkbook: () => workbook } } },
    lazyWorkbookRef: { current: null },
    setMessage: vi.fn(),
  } as unknown as RibbonCommandContext
  return { a, b, ctx }
}

describe('data comparison commands', () => {
  it.each(['highlight', 'filterDiff', 'filterCommon'] as const)(
    'rejects unequal column counts before reading or changing either range in %s',
    async (mode) => {
      const { a, b, ctx } = setup()
      for (const [left, right] of [
        ['A1:B3', 'A1:A3'],
        ['A1:A3', 'A1:B3'],
      ]) {
        const error = await runDataCompare(ctx, {
          rangeA: `'Sheet A'!${left}`,
          rangeB: `'Sheet B'!${right}`,
          caseSensitive: false,
          hasHeaders: true,
          mode,
        })
        expect(error).toBe(t('appCompareColumnMismatch'))
      }
      for (const worksheet of [a, b]) {
        expect(worksheet.getRange).not.toHaveBeenCalled()
        expect(worksheet.hideRows).not.toHaveBeenCalled()
        expect(worksheet.showRows).not.toHaveBeenCalled()
      }
      expect(ctx.setMessage).not.toHaveBeenCalled()
    },
  )

  it('allows different row counts and highlights both columns of a differing row', async () => {
    const { a, b, ctx } = setup()
    const fill = vi.fn().mockReturnThis()
    const font = vi.fn()
    a.getRange.mockReturnValueOnce({
      getValues: () => [
        ['1', 'Alice'],
        ['1', 'Bob'],
      ],
    })
    a.getRange.mockImplementationOnce(() => ({
      getValues: () => [],
      setBackground: fill,
      setFontColor: font,
    }))
    b.getRange.mockReturnValueOnce({ getValues: () => [['1', 'Alice']] })
    expect(
      await runDataCompare(ctx, {
        rangeA: "'Sheet A'!A1:B2",
        rangeB: "'Sheet B'!C1:D1",
        caseSensitive: false,
        hasHeaders: false,
        mode: 'highlight',
      }),
    ).toBeNull()
    expect(a.getRange.mock.calls).toEqual([
      [0, 0, 2, 2],
      [1, 0, 1, 2],
    ])
    expect(b.getRange.mock.calls).toEqual([[0, 2, 1, 2]])
    expect(fill).toHaveBeenCalledOnce()
    expect(font).toHaveBeenCalledOnce()
  })

  it.each(['filterDiff', 'filterCommon'] as const)(
    'preserves both AutoFilters in %s',
    async (mode) => {
      const { a, b, ctx } = setup()
      const error = await runDataCompare(ctx, {
        rangeA: "'Sheet A'!A1:A3",
        rangeB: "'Sheet B'!A1:A3",
        caseSensitive: false,
        hasHeaders: true,
        mode,
      })
      expect(error).toBeNull()
      for (const worksheet of [a, b]) {
        expect(worksheet.getFilter().removeColumnFilterCriteria).not.toHaveBeenCalled()
        expect(worksheet.getFilter().setColumnFilterCriteria).not.toHaveBeenCalled()
      }
      const diff = mode === 'filterDiff'
      expect(a.hideRows.mock.calls).toEqual([[diff ? 1 : 2, 1]])
      expect(b.hideRows.mock.calls).toEqual([[diff ? 2 : 1, 1]])
      expect(ctx.setMessage).toHaveBeenCalledWith(
        diff
          ? t('appCompareFilteredDiff', { count: 1 })
          : t('appCompareFilteredCommon', { count: 2 }),
      )
    },
  )

  it('creates a duplicate rule on the selected cells of the active worksheet', () => {
    const { a, ctx } = setup()
    runHighlightDuplicates(ctx, false)
    expect(a.addConditionalFormattingRule).toHaveBeenCalledWith(
      expect.objectContaining({
        ranges: [{ startRow: 1, endRow: 3, startColumn: 1, endColumn: 2 }],
      }),
    )
  })
})
