/**
 * WPS-style data comparison actions for genoffice#3556:
 * one-click duplicate/unique highlighting and a two-column comparison that
 * highlights or filters out differences. All edits go through Univer's
 * conditional-formatting / filter / cell-style mutations so they journal and
 * round-trip through xlsx save like any other ribbon edit.
 */
import type { ICellData } from '@univerjs/core'
import { columnLabel, parseRange } from '@genoffice/xlsx-gateway/domain/cell-address'
import { splitSheetRef } from '@genoffice/xlsx-gateway/domain/chart-visual'
import { t } from './i18n/locale'
import { compareRangeMatrices, compareVisibility } from './compare-ranges'
import { applyAiConditionalFormat } from './univer-sync'
import { applyFilterCriteria } from './univer-sync'
import { reorderVerdict } from './ribbon-actions'
import type { RibbonCommandContext } from './ribbon-actions'
import type { UniverWorksheet } from './univer-state'

export type CompareMode = 'highlight' | 'filterDiff' | 'filterCommon'

export interface DataCompareConfig {
  /** A1 or 'Sheet'!A1 reference to the first key column/range */
  rangeA: string
  /** A1 or 'Sheet'!A1 reference to the second key column/range */
  rangeB: string
  caseSensitive: boolean
  hasHeaders: boolean
  mode: CompareMode
}

const MAX_COMPARE_CELLS = 200_000
const DIFF_FILL = '#FFC7CE'
const DIFF_FONT = '#9C0006'

/** Default first range: the active non-single-cell selection, sheet-qualified. */
export function defaultCompareRangeA(ctx: RibbonCommandContext): string {
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  const range = workbook?.getActiveRange()
  if (!worksheet || !range || (range.getHeight() === 1 && range.getWidth() === 1)) return ''
  const name = worksheet.getSheetName()
  const prefix = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replaceAll("'", "''")}'`
  return `${prefix}!${range.getA1Notation()}`
}

/** One-click Highlight Duplicates / Unique Values on the current selection. */
export function runHighlightDuplicates(ctx: RibbonCommandContext, unique: boolean): void {
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  const range = workbook?.getActiveRange()
  if (!workbook || !range) {
    ctx.setMessage(t('appCompareSelectRange'))
    return
  }
  const sheetName = workbook.getActiveSheet()?.getSheetName() ?? ''
  const prefix = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheetName)
    ? sheetName
    : `'${sheetName.replaceAll("'", "''")}'`
  try {
    applyAiConditionalFormat(workbook.getActiveSheet(), {
      op: 'add_conditional_format',
      sheetId: workbook.getActiveSheet().getSheetId(),
      range: `${prefix}!${range.getA1Notation()}`,
      rule: {
        kind: 'duplicate',
        unique,
        format: unique
          ? { fillColor: '#C6EFCE', fontColor: '#006100' }
          : { fillColor: DIFF_FILL, fontColor: DIFF_FONT },
      },
    })
    ctx.setMessage(unique ? t('appHighlightUniqueDone') : t('appHighlightDuplicatesDone'))
  } catch (error: unknown) {
    ctx.setMessage(error instanceof Error ? error.message : t('appCompareFailed'))
  }
}

interface ResolvedRange {
  worksheet: UniverWorksheet
  startRow: number
  startColumn: number
  rows: number
  cols: number
}

function resolveRange(ctx: RibbonCommandContext, ref: string): ResolvedRange | string {
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  if (!workbook) return t('appWorkbookNotReady')
  const split = splitSheetRef(ref)
  const worksheet = split
    ? workbook.getSheets().find((s) => s.getSheetName() === split.sheetName)
    : workbook.getActiveSheet()
  if (!worksheet) return t('appCompareInvalidRange')
  let bounds: ReturnType<typeof parseRange>
  try {
    bounds = parseRange(split?.range ?? ref)
  } catch {
    return t('appCompareInvalidRange')
  }
  const rows = bounds.endRow - bounds.startRow + 1
  const cols = bounds.endColumn - bounds.startColumn + 1
  if (rows * cols > MAX_COMPARE_CELLS) return t('appCompareTooLarge')
  return {
    worksheet,
    startRow: bounds.startRow,
    startColumn: bounds.startColumn,
    rows,
    cols,
  }
}

/** Apply the comparison; returns an error message, or null on success. */
export async function runDataCompare(
  ctx: RibbonCommandContext,
  config: DataCompareConfig,
): Promise<string | null> {
  const runtime = ctx.univerRef.current
  if (!runtime) return t('appWorkbookNotReady')
  const a = resolveRange(ctx, config.rangeA)
  if (typeof a === 'string') return a
  const b = resolveRange(ctx, config.rangeB)
  if (typeof b === 'string') return b
  const aCols = Math.min(a.cols, b.cols)
  const bCols = aCols
  // Comparison reads cells through the view model: refuse streamed workbooks
  // whose compared ranges are not fully resident.
  const state = ctx.lazyWorkbookRef.current
  if (state) {
    for (const r of [a, b]) {
      const verdict = reorderVerdict(state, r.worksheet.getSheetId(), [
        {
          startRow: r.startRow,
          endRow: r.startRow + r.rows - 1,
          startColumn: r.startColumn,
          endColumn: r.startColumn + r.cols - 1,
        },
      ])
      if (verdict !== 'allow') {
        ctx.reportFullLoadGate(verdict, t('appCompareNeedsFullLoad'))
        return null
      }
    }
  }
  const valuesA = a.worksheet
    .getRange(a.startRow, a.startColumn, a.rows, aCols)
    .getValues() as unknown[][]
  const valuesB = b.worksheet
    .getRange(b.startRow, b.startColumn, b.rows, bCols)
    .getValues() as unknown[][]
  const asCells = (rows: unknown[][]): (ICellData | null)[][] =>
    rows.map((row) => row.map((value) => (value == null ? null : ({ v: value } as ICellData))))
  const result = compareRangeMatrices(asCells(valuesA), asCells(valuesB), {
    caseSensitive: config.caseSensitive,
    skipRows: config.hasHeaders ? 1 : 0,
  })

  if (config.mode === 'highlight') {
    const paint = (r: ResolvedRange, indices: readonly number[]) => {
      for (const i of indices) {
        r.worksheet
          .getRange(r.startRow + i, r.startColumn, 1, aCols)
          .setBackground(DIFF_FILL)
          .setFontColor(DIFF_FONT)
      }
    }
    paint(a, result.onlyInA)
    paint(b, result.onlyInB)
    ctx.setMessage(
      t('appCompareHighlighted', { a: result.onlyInA.length, b: result.onlyInB.length }),
    )
    return null
  }

  // Exact whole-row filtering: visibility is decided per row from the full-row
  // comparison, never by a first-column whitelist (which would keep rows whose
  // key repeats with different other columns). Clear any auto-filter criteria
  // first so they cannot override the hidden rows we set below.
  const sheets = [a.worksheet, b.worksheet].filter(
    (ws, i, list) => list.findIndex((x) => x.getSheetId() === ws.getSheetId()) === i,
  )
  for (const sheet of sheets) {
    const filter = sheet.getFilter()
    if (!filter) continue
    const bounds = filter.getRange().getRange()
    for (let col = bounds.startColumn; col <= bounds.endColumn; col++) {
      applyFilterCriteria(sheet, columnLabel(col), null)
    }
  }
  const skipRows = config.hasHeaders ? 1 : 0
  const vis = compareVisibility(
    { sheetId: a.worksheet.getSheetId(), startRow: a.startRow, rows: a.rows, skipRows },
    { sheetId: b.worksheet.getSheetId(), startRow: b.startRow, rows: b.rows, skipRows },
    result,
    config.mode,
  )
  const setRows = (r: ResolvedRange, offsets: readonly number[], hidden: boolean): void => {
    const rows = [...offsets].sort((x, y) => x - y)
    let start = -1
    let prev = -2
    const flush = () => {
      if (start < 0) return
      if (hidden) r.worksheet.hideRows(start, prev - start + 1)
      else r.worksheet.showRows(start, prev - start + 1)
    }
    for (const i of rows) {
      const row = r.startRow + i
      if (row === prev + 1) prev = row
      else {
        flush()
        start = row
        prev = row
      }
    }
    flush()
  }
  setRows(a, vis.showA, false)
  setRows(a, vis.hideA, true)
  setRows(b, vis.showB, false)
  setRows(b, vis.hideB, true)
  const shownCount = a.rows - vis.hideA.length + (b.rows - vis.hideB.length)
  ctx.setMessage(
    t(config.mode === 'filterDiff' ? 'appCompareFilteredDiff' : 'appCompareFilteredCommon', {
      count: shownCount,
    }),
  )
  return null
}
