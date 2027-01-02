import JSZip from 'jszip'
import { loadUserZip } from './gated-zip'
import { neutralizeCsvFormulaField } from '@genoffice/xlsx-gateway/domain/csv-formula-guard'
import * as numfmt from 'numfmt'
import {
  decodeCsvBuffer,
  isNumericCell,
  parseCsv,
} from '@genoffice/xlsx-gateway/gateway/csv-import'
import { blankXlsxBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'
import { columnLabel, parseAddress } from '@genoffice/xlsx-gateway/domain/cell-address'
import {
  assembleWithJsZip,
  createBufferEntrySource,
  planCellEditsToXlsx,
  toA1Address,
  type CellEdit,
  type FormulaCachedValue,
  type SheetFormulaValues,
  type SheetStructuralOps,
  type XlsxMutation,
} from '@genoffice/xlsx-gateway/gateway/xlsx-gateway'
import {
  nextFreeRelationshipId,
  parseRelationships,
  parseSheetElements,
  type SheetEditPlan,
} from '@genoffice/xlsx-gateway/gateway/xlsx-sheets'
import { EMPTY_PAYLOADS, type GatewayPayloads } from './xlsx-gateway-ops'
import type { WorkbookStyleEdit } from '@genoffice/xlsx-gateway/shared/edit-schemas'
import {
  echoStyleColor,
  fillDisplayColor,
  isGradientFill,
  isThemeColor,
  resolveStyleColor,
  type StyleColor,
  type StyleColorEcho,
} from '@genoffice/xlsx-gateway/domain/style-color'
import {
  parseStylesheetFormats,
  type StylesheetFormats,
} from '@genoffice/xlsx-gateway/gateway/xlsx-style-read'
import { access, readFile } from 'node:fs/promises'
import { z } from 'zod'
import { atomicWriteFile } from '../../../../apps/sheets/src/main/atomic-write'
import {
  WorkbookPasswordError,
  XlsxSidecarClient,
} from '../../../../apps/sheets/src/main/xlsx-sidecar-client'
import { planExternalLinkBreak } from '@genoffice/xlsx-gateway/gateway/xlsx-external-links'
import { CliError, EXIT } from '../result'
import { sheetNotFoundHints } from '../suggest'
import { xlsxSidecarPath } from '../resources'
import { refreshChartCaches, type ChartCell, type TouchedCells } from './xlsx-chart-caches'

export type Scalar = string | number | boolean | null

interface CellArea {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/** The subset of the sidecar's workbook file model (apps/sheets desktop-api) the CLI reads. */
interface OpenedWorkbook {
  sessionId: string
  sheets: {
    id: string
    name: string
    rowCount: number
    columnCount: number
    columnWidths?: {
      startColumn: number
      endColumn: number
      width?: number
      hidden: boolean
      styleIndex?: number
    }[]
    freeze?: { frozenRows: number; frozenColumns: number } | null
    hidden?: boolean
    tables?: { range: CellArea; name?: string }[]
    comments?: OpenedNote[]
    pivotTables?: { path: string; outputRef: string }[]
  }[]
  activeTab: number
  definedNames?: unknown[]
  styles?: CellStyle[]
  /** #RRGGBB in theme index order [lt1, dk1, lt2, dk2, accent1-6, hlink, folHlink] */
  themeColors?: string[]
  visuals?: {
    id: string
    sheetId: string
    kind: string
    anchor: { fromRow: number; fromColumn: number }
    chart?: { chartTypes: string[]; title: string; series: unknown[] }
  }[]
  date1904?: boolean
}

interface OpenedNoteThreadReply {
  id: string
  author: string
  dT: string
  text: string
}

interface OpenedNoteThread {
  id: string
  author: string
  dT: string
  done: boolean
  text: string
  replies: OpenedNoteThreadReply[]
}

/** A cell note or threaded comment as the sidecar's workbook model carries it. */
interface OpenedNote {
  row: number
  column: number
  author: string
  text: string
  thread?: OpenedNoteThread
}

interface CellStyle {
  fontFamily?: string
  fontSize?: number
  bold: boolean
  italic: boolean
  underline: boolean
  strikethrough: boolean
  wrapText: boolean
  fontColor?: string
  fillColor?: string
  horizontalAlignment?: string
  verticalAlignment?: string
  numberFormat?: string
}

interface RangeResult {
  cells: { row: number; column: number; value?: Scalar; formula?: string; styleIndex?: number }[]
  rows?: { row: number; styleIndex?: number; height?: number; hidden?: boolean }[]
  merges?: CellArea[]
  hyperlinks?: unknown[]
  conditionalRules?: unknown[]
  autoFilter?: CellArea | null
  dataValidations?: unknown[]
  /** the sidecar indexes worksheets in the background and answers with what is ready so far */
  indexingComplete?: boolean
  indexedThroughRow?: number | null
}

const INDEXING_DEADLINE_MS = 120_000

/**
 * read_range answers after at most 750ms of indexing and expects the caller
 * to poll (the app's merge-workbooks loop); a band read once could come back
 * with rows still missing and no error.
 */
async function readRangeIndexed(
  client: XlsxSidecarClient,
  sessionId: string,
  sheetId: string,
  range: Bounds,
  /** sheet-wide features (filter, rules, links) arrive only with the finished index */
  complete = false,
): Promise<RangeResult> {
  const deadline = Date.now() + INDEXING_DEADLINE_MS
  for (;;) {
    const r = (await client.readRange({ sessionId, sheetId, range })) as RangeResult
    if (
      r.indexingComplete ||
      r.indexedThroughRow === undefined ||
      (!complete && r.indexedThroughRow !== null && r.indexedThroughRow >= range.endRow)
    ) {
      return r
    }
    if (Date.now() > deadline) {
      throw new CliError(EXIT.conversion, 'the workbook did not finish indexing in time', {
        indexed_through_row: r.indexedThroughRow,
        wanted_through_row: range.endRow,
      })
    }
    await new Promise((resolve) => setTimeout(resolve, 400))
  }
}

type SheetMeta = OpenedWorkbook['sheets'][number]

function pickSheet(wb: OpenedWorkbook, name: string | undefined): SheetMeta {
  const meta = name
    ? wb.sheets.find((s) => s.name === name)
    : (wb.sheets[wb.activeTab] ?? wb.sheets[0])
  if (!meta) {
    throw new CliError(
      EXIT.usage,
      `sheet not found: ${name}`,
      { sheets: wb.sheets.map((s) => s.name) },
      sheetNotFoundHints(
        name ?? '',
        wb.sheets.map((s) => s.name),
      ),
    )
  }
  return meta
}

interface RecalcCell {
  sheet: string
  row: number
  column: number
  formatted: string
  number?: number
  boolean?: boolean
  isError?: boolean
}

/** Why the engine skipped a requested stale-cache audit (recalc.rs `AuditSkipReason`). */
type RecalcAuditSkip = 'date1904'

interface RecalcResult {
  cells: RecalcCell[]
  /** formula cells whose cached `<v>` disagreed with the engine (reportStale) */
  stale?: RecalcCell[]
  /**
   * Array-formula spill cells whose cached `<v>` disagreed with the engine.
   * They carry no formula of their own, so the cached-value save cannot
   * rewrite them; the caller reports them instead of claiming success.
   */
  staleSpillCells?: RecalcCell[]
  /**
   * Cells whose cache the audit kept although the engine now computes an
   * error (a changed input turned the dependent into `#DIV/0!`, or the engine
   * errs where Excel does not). They were not refreshed, so they must be
   * reported rather than counted as current.
   */
  staleUnrefreshed?: RecalcCell[]
  /** set when the engine declined the audit; `stale` is then absent */
  auditSkipped?: RecalcAuditSkip
}

/** One short-lived sidecar process per call; the CLI has no session to keep alive. */
async function withSidecar<T>(fn: (client: XlsxSidecarClient) => Promise<T>): Promise<T> {
  const binary = xlsxSidecarPath()
  if (!binary) {
    throw new CliError(EXIT.conversion, 'xlsx engine (xlsx-sidecar) not found', {
      hint: 'set XLSX_SIDECAR_PATH or run a packaged GenOffice',
    })
  }
  const client = new XlsxSidecarClient(binary)
  try {
    return await fn(client)
  } finally {
    client.stop()
  }
}

async function withOpenWorkbook<T>(
  path: string,
  fn: (client: XlsxSidecarClient, wb: OpenedWorkbook) => Promise<T>,
): Promise<T> {
  return withSidecar(async (client) => {
    const wb = (await client.open(path, 'en')) as OpenedWorkbook
    try {
      return await fn(client, wb)
    } finally {
      await client.close(wb.sessionId)
    }
  })
}

export interface SheetSummary {
  name: string
  rows: number
  columns: number
}

export interface WorkbookSummary {
  sheets: SheetSummary[]
  definedNames: number
  activeSheet: string | null
}

export async function workbookSummary(path: string): Promise<WorkbookSummary> {
  return withOpenWorkbook(path, async (_client, wb) => ({
    sheets: wb.sheets.map((s) => ({ name: s.name, rows: s.rowCount, columns: s.columnCount })),
    definedNames: wb.definedNames?.length ?? 0,
    activeSheet: wb.sheets[wb.activeTab]?.name ?? null,
  }))
}

/** Legacy spreadsheet formats (xls, xlsb, ods) → xlsx with values and formulas. */
export async function convertLegacyWorkbook(
  path: string,
  targetPath: string,
  password?: string,
): Promise<{ sheets: number; cells: number }> {
  return withSidecar(async (client) => {
    try {
      return (await client.convertWorkbook({ path, targetPath, password })) as {
        sheets: number
        cells: number
      }
    } catch (error) {
      if (!(error instanceof WorkbookPasswordError)) throw error
      throw password === undefined
        ? new CliError(EXIT.usage, 'the workbook is encrypted', undefined, {
            reason: 'missing_argument',
            suggestion: 'pass --password <pw>',
          })
        : new CliError(EXIT.usage, 'wrong password for this workbook', undefined, {
            reason: 'invalid_argument',
            suggestion: 'check the --password value',
          })
    }
  })
}

// ── reading ────────────────────────────────────────────────────────────

const READ_ROW_CAP = 500
const READ_COL_CAP = 100

export interface SheetFeatures {
  frozen: { rows: number; columns: number } | null
  filter: string | null
  /** merged ranges that touch the read range */
  merges: string[]
  charts: { id: string; title: string; types: string[]; series: number; anchor: string }[]
  tables: { name: string | null; range: string }[]
  /** output ranges of the sheet's pivot tables */
  pivots: string[]
  conditionalFormats: number
  dataValidations: number
  /** links on cells of the read range */
  hyperlinks: number
  notes: number
  hiddenColumns: number
  hiddenSheet: boolean
}

export interface CellFormat {
  bold?: true
  italic?: true
  underline?: true
  strikethrough?: true
  wrapText?: true
  fontFamily?: string
  fontSize?: number
  fontColor?: string
  /** when the font color is a theme slot: the slot and tint behind `fontColor` */
  fontColorTheme?: { theme: string; tint?: number }
  fillColor?: string
  /** pattern / gradient / theme-slot fills as stored, with each color resolved to rgb */
  fill?: FillEcho
  horizontalAlign?: string
  verticalAlign?: string
  numberFormat?: string
}

export type FillEcho =
  | { pattern: string; fg: StyleColorEcho; bg?: StyleColorEcho }
  | {
      gradient: {
        type?: 'linear' | 'path'
        angle?: number
        left?: number
        right?: number
        top?: number
        bottom?: number
        stops: { position: number; color: StyleColorEcho }[]
      }
    }
export type ReadWhere = 'formula' | 'error' | 'empty' | 'number' | 'text'
export const READ_WHERE: readonly ReadWhere[] = ['formula', 'error', 'empty', 'number', 'text']

const ERROR_VALUE = /^#(N\/A|REF!|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!|SPILL!|CALC!|GETTING_DATA)$/

export interface ReadOptions {
  sheet?: string
  range?: string
  formats?: boolean
  /** columns to keep, `A,C,E:G` */
  cols?: string
  /** stop after this many rows of the range */
  maxRows?: number
  where?: ReadWhere
  stats?: boolean
  notes?: boolean
}

export interface MatchedCell {
  ref: string
  value: Scalar
  formula?: string
}

export interface SheetStats {
  sheets: { name: string; rows: number; columns: number }[]
  usedRange: string | null
  rows: number
  columns: number
  /** the range the counts below were taken over (the whole used area unless capped or --range) */
  scanned: string
  nonEmpty: number
  formulas: number
  errors: number
  numbers: number
  text: number
  booleans: number
  merges: number
}

export interface SheetRead {
  sheet: string
  range: string
  rows: Scalar[][]
  formulas: Record<string, string>
  truncated: boolean
  rowsShown: number
  rowsTotal: number
  /** with `cols`: the column of each entry of every row */
  columns?: string[]
  /** with `where`: only the matching cells */
  cells?: MatchedCell[]
  matches?: number
  stats?: SheetStats
  features: SheetFeatures
  /** with `formats`: styled cells of the range, by A1 address */
  formats?: Record<string, CellFormat>
  /** with `formats`: column widths in px (Calibri 11 characters × 7) for columns the file sizes */
  columnWidths?: Record<string, number>
  /** with `formats`: row heights in points for rows the file sizes */
  rowHeights?: Record<string, number>
  /** with `notes`: every note on the sheet, threads flattened to a root entry plus reply entries */
  notes?: SheetNoteInfo[]
}

/** A note or threaded-comment entry as `sheet read --notes` reports it (fields shared with docs_read comments). */
export interface SheetNoteInfo {
  sheet: string
  address: string
  author: string
  text: string
  /** threaded comments and their replies: the comment id (the reply's own id on a reply) */
  id?: string
  /** replies: the id of the thread root */
  parentId?: string
  date?: string
  /** threaded comments: whether the thread is resolved */
  done?: boolean
}

/** Excel's sheet limits; the gateway would write anything beyond them into a file no reader accepts. */
const MAX_ROWS = 1_048_576
const MAX_COLUMNS = 16_384

export function parseAddressChecked(
  address: string,
  what = 'cell',
): { row: number; column: number } {
  let parsed: { row: number; column: number }
  try {
    parsed = parseAddress(address.toUpperCase())
  } catch {
    throw new CliError(EXIT.usage, `invalid ${what} address: ${address}`, undefined, {
      reason: 'invalid_argument',
    })
  }
  if (parsed.row >= MAX_ROWS || parsed.column >= MAX_COLUMNS) {
    throw new CliError(
      EXIT.usage,
      `${what} address outside the sheet limits (XFD1048576): ${address}`,
    )
  }
  return parsed
}

const MATCH_CAP = 1000

function parseCols(spec: string): number[] {
  const bad = (): CliError =>
    new CliError(EXIT.usage, `--cols must look like A,C,E:G (got ${spec})`, undefined, {
      reason: 'invalid_argument',
    })
  const out = new Set<number>()
  for (const part of spec.split(',')) {
    const m = /^([A-Za-z]{1,3})(?::([A-Za-z]{1,3}))?$/.exec(part.trim())
    if (!m) throw bad()
    const a = parseAddressChecked(`${m[1]}1`, 'column').column
    const b = m[2] ? parseAddressChecked(`${m[2]}1`, 'column').column : a
    for (let c = Math.min(a, b); c <= Math.max(a, b); c++) out.add(c)
  }
  if (!out.size) throw bad()
  return [...out].sort((x, y) => x - y)
}

function parseRangeChecked(range: string): Bounds {
  const parts = range.split(':')
  if (parts.length > 2 || !parts[0])
    throw new CliError(EXIT.usage, `invalid range: ${range}`, undefined, {
      reason: 'invalid_argument',
    })
  const first = parseAddressChecked(parts[0], 'range')
  const second = parts[1] ? parseAddressChecked(parts[1], 'range') : first
  return {
    startRow: Math.min(first.row, second.row),
    startColumn: Math.min(first.column, second.column),
    endRow: Math.max(first.row, second.row),
    endColumn: Math.max(first.column, second.column),
  }
}

export async function readSheet(path: string, opts: ReadOptions): Promise<SheetRead> {
  const cols = opts.cols ? parseCols(opts.cols) : undefined
  return withOpenWorkbook(path, async (client, wb) => {
    const meta = pickSheet(wb, opts.sheet)
    const bounds = opts.range
      ? parseRangeChecked(opts.range)
      : {
          startRow: 0,
          startColumn: 0,
          endRow: Math.max(0, Math.min(meta.rowCount, READ_ROW_CAP) - 1),
          endColumn: Math.max(0, Math.min(meta.columnCount, READ_COL_CAP) - 1),
        }
    const truncated =
      !opts.range && (meta.rowCount > READ_ROW_CAP || meta.columnCount > READ_COL_CAP)
    // a range beyond the used area is simply empty, not an error; the sheet-wide
    // features still come with the read, so the request is clamped, not skipped
    const empty =
      meta.rowCount === 0 ||
      meta.columnCount === 0 ||
      bounds.startRow >= meta.rowCount ||
      bounds.startColumn >= meta.columnCount
    const result: RangeResult = await readRangeIndexed(
      client,
      wb.sessionId,
      meta.id,
      empty
        ? { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }
        : {
            startRow: bounds.startRow,
            endRow: Math.min(bounds.endRow, Math.max(meta.rowCount - 1, bounds.startRow)),
            startColumn: bounds.startColumn,
            endColumn: Math.min(
              bounds.endColumn,
              Math.max(meta.columnCount - 1, bounds.startColumn),
            ),
          },
      true,
    )
    if (empty) {
      // the A1 probe only serves the sheet-wide fields; nothing per-range belongs to the asked area
      result.cells = []
      result.rows = []
      result.merges = []
      result.hyperlinks = []
    }
    const height = bounds.endRow - bounds.startRow + 1
    const width = bounds.endColumn - bounds.startColumn + 1
    const rows: Scalar[][] = Array.from({ length: height }, () => Array<Scalar>(width).fill(null))
    const formulas: Record<string, string> = {}
    const pending: { row: number; column: number }[] = []
    for (const c of result.cells) {
      const r = c.row - bounds.startRow
      const k = c.column - bounds.startColumn
      if (r < 0 || k < 0 || r >= height || k >= width) continue
      rows[r]![k] = c.value ?? null
      if (c.formula) {
        formulas[`${columnLabel(c.column)}${c.row + 1}`] = c.formula.startsWith('=')
          ? c.formula
          : `=${c.formula}`
        if (c.value === undefined || c.value === null)
          pending.push({ row: c.row, column: c.column })
      }
    }
    // formulas written without a cached value (e.g. by genoffice itself) are evaluated on the fly
    if (pending.length) {
      const box = boundingBox(pending)
      const { cells } = await recalcRange(client, path, meta.name, box)
      for (const cell of cells) {
        const r = cell.row - bounds.startRow
        const k = cell.column - bounds.startColumn
        if (r < 0 || k < 0 || r >= height || k >= width) continue
        if (rows[r]![k] === null && cell.formatted !== '')
          rows[r]![k] = cell.number ?? cell.formatted
      }
    }
    const rangeLabel = `${columnLabel(bounds.startColumn)}${bounds.startRow + 1}:${columnLabel(bounds.endColumn)}${bounds.endRow + 1}`
    const stats = opts.stats ? sheetStats(wb, meta, result, rows, formulas, rangeLabel) : undefined
    const rowsTotal = opts.range ? height : Math.max(meta.rowCount, height)
    const shownRows =
      opts.maxRows !== undefined && opts.maxRows < rows.length ? rows.slice(0, opts.maxRows) : rows
    const lastRow = bounds.startRow + Math.max(shownRows.length, 1) - 1
    const keptColumns = cols?.filter((c) => c >= bounds.startColumn && c <= bounds.endColumn)
    if (keptColumns && !keptColumns.length) {
      throw new CliError(
        EXIT.usage,
        `--cols ${opts.cols} lies outside ${rangeLabel}`,
        { valid_range: rangeLabel },
        { reason: 'out_of_range', suggestion: 'widen --range or drop --cols' },
      )
    }
    const inScope = (address: string): boolean => {
      const a = parseAddress(address)
      return a.row <= lastRow && (!keptColumns || keptColumns.includes(a.column))
    }
    const pick = <T>(byAddress: Record<string, T>): Record<string, T> =>
      Object.fromEntries(Object.entries(byAddress).filter(([k]) => inScope(k)))
    const read: SheetRead = {
      sheet: meta.name,
      range:
        shownRows.length < rows.length
          ? `${columnLabel(bounds.startColumn)}${bounds.startRow + 1}:${columnLabel(bounds.endColumn)}${lastRow + 1}`
          : rangeLabel,
      rows: keptColumns
        ? shownRows.map((r) => keptColumns.map((c) => r[c - bounds.startColumn] ?? null))
        : shownRows,
      formulas: pick(formulas),
      truncated: truncated || shownRows.length < rowsTotal,
      rowsShown: shownRows.length,
      rowsTotal,
      ...(keptColumns ? { columns: keptColumns.map(columnLabel) } : {}),
      features: sheetFeatures(wb, meta, result),
    }
    if (opts.notes) read.notes = sheetNoteEntries(meta.name, meta.comments)
    if (opts.where) {
      const cells: MatchedCell[] = []
      const columns = keptColumns ?? Array.from({ length: width }, (_, k) => bounds.startColumn + k)
      let matches = 0
      shownRows.forEach((r, i) => {
        columns.forEach((c) => {
          const value = r[c - bounds.startColumn] ?? null
          const ref = `${columnLabel(c)}${bounds.startRow + i + 1}`
          const formula = formulas[ref]
          if (!cellMatches(opts.where!, value, formula)) return
          matches++
          if (cells.length < MATCH_CAP) cells.push({ ref, value, ...(formula ? { formula } : {}) })
        })
      })
      read.cells = cells
      read.matches = matches
    }
    if (stats) read.stats = stats
    if (opts.formats) {
      const formats: Record<string, CellFormat> = {}
      // xf 0 is the workbook default; a style only counts where it differs from it
      const base = wb.styles?.[0]
      const stored = await storedFormats(path)
      for (const c of result.cells) {
        if (!c.styleIndex) continue
        const style = wb.styles?.[c.styleIndex]
        const format = style ? cellFormat(style, base) : undefined
        const echoed = withStoredColors(format, stored, c.styleIndex, wb.themeColors)
        if (echoed) formats[`${columnLabel(c.column)}${c.row + 1}`] = echoed
      }
      read.formats = pick(formats)
      read.columnWidths = Object.fromEntries(
        (meta.columnWidths ?? [])
          .filter((w) => w.width !== undefined)
          .flatMap((w) => {
            const out: [string, number][] = []
            for (let c = w.startColumn; c <= Math.min(w.endColumn, bounds.endColumn); c++) {
              if (c >= bounds.startColumn && (!keptColumns || keptColumns.includes(c)))
                out.push([columnLabel(c), Math.round(w.width! * PX_PER_CHAR)])
            }
            return out
          }),
      )
      read.rowHeights = Object.fromEntries(
        (result.rows ?? [])
          .filter((r) => r.height !== undefined && r.row <= lastRow)
          .map((r) => [String(r.row + 1), r.height!]),
      )
    }
    return read
  })
}

async function hasThemePart(source: Buffer): Promise<boolean> {
  const zip = await loadUserZip(source)
  return zip.file('xl/theme/theme1.xml') !== null
}

function styleHasThemeColor(style: WorkbookStyleEdit): boolean {
  const colors: unknown[] = [style.fontColor, style.fillColor]
  for (const edge of [style.borderTop, style.borderBottom, style.borderLeft, style.borderRight]) {
    if (edge) colors.push(edge.color)
  }
  if (style.fill) {
    if ('gradient' in style.fill) colors.push(...style.fill.gradient.stops.map((s) => s.color))
    else colors.push(style.fill.fg, style.fill.bg)
  }
  return colors.some((c) => isThemeColor(c as StyleColor | null | undefined))
}

function flattenThemeColors(style: WorkbookStyleEdit): WorkbookStyleEdit {
  const rgb = <T extends StyleColor | null | undefined>(c: T): string | T =>
    isThemeColor(c) ? resolveStyleColor(c) : c
  const out: WorkbookStyleEdit = { ...style }
  if (out.fontColor !== undefined) out.fontColor = rgb(out.fontColor)
  if (out.fillColor !== undefined) out.fillColor = rgb(out.fillColor)
  for (const key of ['borderTop', 'borderBottom', 'borderLeft', 'borderRight'] as const) {
    const edge = out[key]
    if (edge && edge.color !== undefined) out[key] = { ...edge, color: rgb(edge.color) }
  }
  if (out.fill) {
    out.fill =
      'gradient' in out.fill
        ? {
            gradient: {
              ...out.fill.gradient,
              stops: out.fill.gradient.stops.map((s) => ({ ...s, color: rgb(s.color) })),
            },
          }
        : {
            ...out.fill,
            fg: rgb(out.fill.fg),
            ...(out.fill.bg === undefined ? {} : { bg: rgb(out.fill.bg) }),
          }
  }
  return out
}

function sameStyleColor(a: StyleColor | undefined, b: StyleColor | undefined): boolean {
  if (typeof a === 'string' || typeof b === 'string' || !a || !b) return a === b
  return a.theme === b.theme && (a.tint ?? 0) === (b.tint ?? 0)
}

async function storedFormats(path: string): Promise<StylesheetFormats | undefined> {
  try {
    const zip = await loadUserZip(path)
    const xml = await zip.file('xl/styles.xml')?.async('string')
    return xml === undefined ? undefined : parseStylesheetFormats(xml)
  } catch {
    return undefined
  }
}

/** the sidecar resolves every color to rgb; styles.xml still knows the theme slot and the pattern */
function withStoredColors(
  format: CellFormat | undefined,
  stored: StylesheetFormats | undefined,
  styleIndex: number,
  palette: readonly string[] | undefined,
): CellFormat | undefined {
  const xf = stored?.xfs[styleIndex]
  if (!stored || !xf) return format
  const out: CellFormat = { ...format }
  // the Normal font is usually theme="1": only a font the cell chose over it is a format
  const baseFont = stored.fontColors[stored.xfs[0]?.fontId ?? 0]
  const fontColor = stored.fontColors[xf.fontId]
  if (isThemeColor(fontColor) && !sameStyleColor(fontColor, baseFont)) {
    const echo = echoStyleColor(fontColor, palette)
    out.fontColor = echo.rgb
    out.fontColorTheme = { theme: echo.theme!, ...(echo.tint ? { tint: echo.tint } : {}) }
  }
  const fill = stored.fills[xf.fillId]
  if (fill) {
    // theme slots resolve here so fillColor and fill.fg.rgb agree byte for byte
    const display = fillDisplayColor(fill)
    if (display && (!out.fillColor || isThemeColor(display))) {
      out.fillColor = echoStyleColor(display, palette).rgb
    }
    if (isGradientFill(fill)) {
      const g = fill.gradient
      out.fill = {
        gradient: {
          ...(g.type ? { type: g.type } : {}),
          ...(g.angle !== undefined ? { angle: g.angle } : {}),
          ...(g.left !== undefined ? { left: g.left } : {}),
          ...(g.right !== undefined ? { right: g.right } : {}),
          ...(g.top !== undefined ? { top: g.top } : {}),
          ...(g.bottom !== undefined ? { bottom: g.bottom } : {}),
          stops: g.stops.map((stop) => ({
            position: stop.position,
            color: echoStyleColor(stop.color, palette),
          })),
        },
      }
    } else if (fill.pattern !== 'solid' || isThemeColor(fill.fg)) {
      out.fill = {
        pattern: fill.pattern,
        fg: echoStyleColor(fill.fg, palette),
        ...(fill.bg === undefined ? {} : { bg: echoStyleColor(fill.bg, palette) }),
      }
    }
  }
  return Object.keys(out).length ? out : undefined
}

function cellMatches(where: ReadWhere, value: Scalar, formula: string | undefined): boolean {
  switch (where) {
    case 'formula':
      return formula !== undefined
    case 'error':
      return typeof value === 'string' && ERROR_VALUE.test(value)
    case 'empty':
      return value === null && formula === undefined
    case 'number':
      return typeof value === 'number'
    case 'text':
      return typeof value === 'string' && !ERROR_VALUE.test(value)
  }
}

function sheetStats(
  wb: OpenedWorkbook,
  meta: SheetMeta,
  result: RangeResult,
  rows: Scalar[][],
  formulas: Record<string, string>,
  scanned: string,
): SheetStats {
  const stats: SheetStats = {
    sheets: wb.sheets.map((s) => ({ name: s.name, rows: s.rowCount, columns: s.columnCount })),
    usedRange:
      meta.rowCount && meta.columnCount
        ? `A1:${columnLabel(meta.columnCount - 1)}${meta.rowCount}`
        : null,
    rows: meta.rowCount,
    columns: meta.columnCount,
    scanned,
    nonEmpty: 0,
    formulas: Object.keys(formulas).length,
    errors: 0,
    numbers: 0,
    text: 0,
    booleans: 0,
    merges: result.merges?.length ?? 0,
  }
  for (const row of rows) {
    for (const v of row) {
      if (v === null) continue
      stats.nonEmpty++
      if (typeof v === 'number') stats.numbers++
      else if (typeof v === 'boolean') stats.booleans++
      else if (ERROR_VALUE.test(v)) stats.errors++
      else stats.text++
    }
  }
  return stats
}

/** OOXML column widths are in characters of the default font; 7 px per character is Calibri 11. */
const PX_PER_CHAR = 7

function areaLabel(a: CellArea): string {
  return `${columnLabel(a.startColumn)}${a.startRow + 1}:${columnLabel(a.endColumn)}${a.endRow + 1}`
}

/** Notes of one sheet as read rows: a legacy note is one entry, a threaded comment adds its replies as parentId entries. */
function sheetNoteEntries(
  sheet: string,
  comments: readonly OpenedNote[] | undefined,
): SheetNoteInfo[] {
  const out: SheetNoteInfo[] = []
  for (const note of comments ?? []) {
    const address = `${columnLabel(note.column)}${note.row + 1}`
    const thread = note.thread
    if (!thread) {
      out.push({ sheet, address, author: note.author, text: note.text })
      continue
    }
    out.push({
      sheet,
      address,
      id: thread.id,
      author: thread.author,
      ...(thread.dT ? { date: thread.dT } : {}),
      text: thread.text,
      done: thread.done,
    })
    for (const reply of thread.replies) {
      out.push({
        sheet,
        address,
        id: reply.id,
        parentId: thread.id,
        author: reply.author,
        ...(reply.dT ? { date: reply.dT } : {}),
        text: reply.text,
        done: false,
      })
    }
  }
  return out
}

/** Structure the values alone do not show: panes, filter, visuals and rule counts for the sheet; merges and links for the range. */
function sheetFeatures(wb: OpenedWorkbook, meta: SheetMeta, result: RangeResult): SheetFeatures {
  return {
    frozen: meta.freeze
      ? { rows: meta.freeze.frozenRows, columns: meta.freeze.frozenColumns }
      : null,
    filter: result.autoFilter ? areaLabel(result.autoFilter) : null,
    merges: (result.merges ?? []).map(areaLabel),
    charts: (wb.visuals ?? [])
      .filter((v) => v.sheetId === meta.id && v.kind === 'chart' && v.chart)
      .map((v) => ({
        id: v.id,
        title: v.chart!.title,
        types: v.chart!.chartTypes,
        series: v.chart!.series.length,
        anchor: `${columnLabel(v.anchor.fromColumn)}${v.anchor.fromRow + 1}`,
      })),
    tables: (meta.tables ?? []).map((t) => ({ name: t.name ?? null, range: areaLabel(t.range) })),
    pivots: (meta.pivotTables ?? []).map((p) => p.outputRef),
    conditionalFormats: result.conditionalRules?.length ?? 0,
    dataValidations: result.dataValidations?.length ?? 0,
    hyperlinks: result.hyperlinks?.length ?? 0,
    notes: meta.comments?.length ?? 0,
    hiddenColumns: (meta.columnWidths ?? [])
      .filter((w) => w.hidden)
      .reduce((n, w) => n + (w.endColumn - w.startColumn + 1), 0),
    hiddenSheet: meta.hidden === true,
  }
}

function cellFormat(style: CellStyle, base: CellStyle | undefined): CellFormat | undefined {
  const out: CellFormat = {}
  if (style.bold) out.bold = true
  if (style.italic) out.italic = true
  if (style.underline) out.underline = true
  if (style.strikethrough) out.strikethrough = true
  if (style.wrapText) out.wrapText = true
  if (style.fontFamily && style.fontFamily !== base?.fontFamily) out.fontFamily = style.fontFamily
  if (style.fontSize !== undefined && style.fontSize !== base?.fontSize)
    out.fontSize = style.fontSize
  if (style.fontColor) out.fontColor = style.fontColor
  if (style.fillColor) out.fillColor = style.fillColor
  if (style.horizontalAlignment) out.horizontalAlign = style.horizontalAlignment
  if (style.verticalAlignment) out.verticalAlign = style.verticalAlignment
  if (style.numberFormat && style.numberFormat !== 'General') out.numberFormat = style.numberFormat
  return Object.keys(out).length ? out : undefined
}

// ── csv ────────────────────────────────────────────────────────────────

/** The sidecar rejects a read_range above this many cells per request (lib.rs MAX_RANGE_CELLS). */
const RANGE_CELL_CAP = 100_000
/** Same ceiling as the app's Export as CSV (MAX_CSV_EXPORT_CHARS in apps/sheets/src/shared/ipc-channels.ts). */
const MAX_CSV_CHARS = 64_000_000

export interface SheetCsv {
  sheet: string
  sheets: number
  rows: number
  columns: number
  formulas: number
  csv: string
}

/**
 * One worksheet as CSV, cell text formatted the way the grid shows it (number
 * formats applied, formulas by their cached or freshly evaluated value); the
 * same shape the app's Export as CSV writes. Rows are produced band by band so
 * a wide, sparse used range never needs a dense grid of the whole sheet.
 */
export async function sheetToCsv(
  path: string,
  opts: { sheet?: string; neutralizeFormulas?: boolean },
): Promise<SheetCsv> {
  return withOpenWorkbook(path, async (client, wb) => {
    const meta = pickSheet(wb, opts.sheet) as SheetMeta
    const styles = wb.styles ?? []
    const date1904 = wb.date1904 === true
    const columnStyles = new Map<number, number>()
    for (const span of meta.columnWidths ?? []) {
      if (span.styleIndex === undefined) continue
      for (let c = span.startColumn; c <= span.endColumn && c < meta.columnCount; c++) {
        columnStyles.set(c, span.styleIndex)
      }
    }
    const lines: string[] = []
    let chars = 0
    let formulas = 0
    if (meta.rowCount > 0 && meta.columnCount > 0) {
      const whole = {
        startRow: 0,
        endRow: meta.rowCount - 1,
        startColumn: 0,
        endColumn: meta.columnCount - 1,
      }
      for (const band of recalcBands(whole, RANGE_CELL_CAP)) {
        const r = await readRangeIndexed(client, wb.sessionId, meta.id, band)
        const height = band.endRow - band.startRow + 1
        const grid: string[][] = Array.from({ length: height }, () =>
          Array<string>(meta.columnCount).fill(''),
        )
        // OOXML precedence: the cell's own xf, then the row default, then the column default
        const rowStyles = new Map((r.rows ?? []).map((row) => [row.row, row.styleIndex]))
        const pending: { row: number; column: number }[] = []
        for (const c of r.cells) {
          if (c.formula) formulas++
          if (c.value === undefined || c.value === null) {
            if (c.formula) pending.push({ row: c.row, column: c.column })
            continue
          }
          const styleIndex = c.styleIndex ?? rowStyles.get(c.row) ?? columnStyles.get(c.column)
          const format = styleIndex === undefined ? undefined : styles[styleIndex]?.numberFormat
          grid[c.row - band.startRow]![c.column] = displayText(c.value, format, date1904)
        }
        if (pending.length) {
          const evaluated = await recalcRange(client, path, meta.name, boundingBox(pending))
          for (const cell of evaluated.cells) {
            const row = grid[cell.row - band.startRow]
            if (row && row[cell.column] === '') row[cell.column] = cell.formatted
          }
        }
        for (const row of grid) {
          const line =
            row.map((cell) => csvField(cell, opts.neutralizeFormulas === true)).join(',') + '\r\n'
          chars += line.length
          if (chars > MAX_CSV_CHARS) {
            throw new CliError(EXIT.conversion, 'sheet is too large to export as CSV', {
              limit_chars: MAX_CSV_CHARS,
            })
          }
          lines.push(line)
        }
      }
    }
    return {
      sheet: meta.name,
      sheets: wb.sheets.length,
      rows: meta.rowCount,
      columns: meta.columnCount,
      formulas,
      csv: lines.join(''),
    }
  })
}

/** Grid text for one value; `format` is the cell's resolved number format. */
export function displayText(value: Scalar, format: string | undefined, date1904: boolean): string {
  if (typeof value === 'string') return value
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (value === null) return ''
  const pattern = format || 'General'
  // 1904-system workbooks store calendar dates 1462 days lower; time-only and
  // elapsed patterns ([h]:mm) show the serial's magnitude and must not shift
  const serial = date1904 && isCalendarDatePattern(pattern) ? value + 1462 : value
  return numfmt.format(pattern, serial, { throws: false })
}

function isCalendarDatePattern(pattern: string): boolean {
  try {
    const type = (numfmt.getFormatInfo(pattern) as { type?: string }).type
    return type === 'date' || type === 'datetime'
  } catch {
    return false
  }
}

// same quoting as the app's csv-export.ts (RFC 4180: quote on comma, quote or
// newline). The formula-injection guard both writers share (xlsx-gateway
// domain/csv-formula-guard) is opt-in (--neutralize-formulas): ordinary data
// never gains the apostrophe Excel does not hide on CSV open; the opt-in
// neutralizes only the shapes the next app actually evaluates (=, a function
// call behind @/+/-, the DDE program|topic!cell form).
function csvField(text: string, neutralizeFormulas = false): string {
  const normalized = text.replace(/\r\n|\r/g, '\n')
  const guarded = neutralizeFormulas ? neutralizeCsvFormulaField(normalized) : normalized
  return /[",\n]/.test(guarded) ? `"${guarded.replace(/"/g, '""')}"` : guarded
}

// ── writing ────────────────────────────────────────────────────────────

export interface CellInput {
  sheet?: string
  cell: string
  value?: Scalar
  formula?: string
  style?: WorkbookStyleEdit
}

export interface TableInput {
  name: string
  rows: Scalar[][]
  /** `row:column` → number format for cells whose value was typed on import (ISO dates) */
  formats?: Record<string, string>
}

export interface CsvTableOptions {
  /** decimal separator used by the file; `,` also accepts `.` as a thousands separator */
  decimal?: '.' | ','
}

const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30)
const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?$/

/** Serial day number Excel stores for an ISO date or date-time; undefined for anything else. */
export function isoDateSerial(value: string): { serial: number; format: string } | undefined {
  const m = ISO_DATE.exec(value.trim())
  if (!m) return undefined
  const [y, mo, d, hh, mm, ss] = m
    .slice(1)
    .map((part) => (part === undefined ? undefined : Number(part)))
  // Keep earlier dates as CSV text. Excel's 1900 date system starts at serial 1.
  if (y === undefined || y < 1900) return undefined
  const utc = Date.UTC(y, mo! - 1, d!, hh ?? 0, mm ?? 0, ss ?? 0)
  const date = new Date(utc)
  if (date.getUTCFullYear() !== y || date.getUTCMonth() !== mo! - 1 || date.getUTCDate() !== d) {
    return undefined
  }
  if ((hh ?? 0) > 23 || (mm ?? 0) > 59 || (ss ?? 0) > 59) return undefined
  const days = (utc - EXCEL_EPOCH_UTC) / 86_400_000
  // Excel's 1900 date system counts a phantom 1900-02-29 (serial 60), so real
  // dates before 1900-03-01 sit one serial higher in plain-epoch arithmetic —
  // shift them back to what Excel stores, mirroring serialDateText's read side
  const serial = days - (utc < Date.UTC(1900, 2, 1) ? 1 : 0)
  const format =
    hh === undefined ? 'yyyy-mm-dd' : ss === undefined ? 'yyyy-mm-dd hh:mm' : 'yyyy-mm-dd hh:mm:ss'
  return { serial, format }
}

/** `1.234,5` → 1234.5 under a comma decimal; plain `1234,5` too. Leading zeros stay text as in isNumericCell. */
function commaDecimalNumber(value: string): number | undefined {
  if (!/^-?(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d+)?$/.test(value)) return undefined
  const normalized = value.replace(/\./g, '').replace(',', '.')
  return isNumericCell(normalized) ? Number(normalized) : undefined
}

const STYLES_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
  '</styleSheet>'

const STYLES_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles'
const STYLES_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'

/**
 * The blank workbook normally ships a stylesheet of its own; this tops one up for a
 * blank that does not, because the formula engine refuses to import such a package.
 * Every part is added only when missing — a second styles Override or Relationship
 * would duplicate a PartName and a Relationship Id, which makes Excel repair the file.
 */
export async function blankWorkbook(sheetName = 'Sheet1'): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await blankXlsxBuffer(sheetName))
  if (!zip.file('xl/styles.xml')) zip.file('xl/styles.xml', STYLES_XML)
  const types = await zip.file('[Content_Types].xml')!.async('string')
  if (!types.includes('PartName="/xl/styles.xml"')) {
    zip.file(
      '[Content_Types].xml',
      types.replace(
        '</Types>',
        `<Override PartName="/xl/styles.xml" ContentType="${STYLES_CONTENT_TYPE}"/></Types>`,
      ),
    )
  }
  const rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string')
  if (!rels.includes(`Type="${STYLES_REL_TYPE}"`)) {
    zip.file(
      'xl/_rels/workbook.xml.rels',
      rels.replace(
        '</Relationships>',
        `<Relationship Id="${nextFreeRelationshipId(rels)}" ` +
          `Type="${STYLES_REL_TYPE}" Target="styles.xml"/></Relationships>`,
      ),
    )
  }
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

/** CSV → table; numeric-looking cells become numbers like the app's importer. */
export function csvTable(bytes: Uint8Array, name: string, opts: CsvTableOptions = {}): TableInput {
  const formats: Record<string, string> = {}
  const rows = parseCsv(decodeCsvBuffer(bytes)).map((r, rowIndex) =>
    r.map((v, columnIndex) => {
      if (opts.decimal === ',') {
        const n = commaDecimalNumber(v)
        if (n !== undefined) return n
      } else if (isNumericCell(v)) {
        return Number(v)
      }
      const date = isoDateSerial(v)
      if (!date) return v
      formats[`${rowIndex}:${columnIndex}`] = date.format
      return date.serial
    }),
  )
  return Object.keys(formats).length ? { name, rows, formats } : { name, rows }
}

export function cellEditsFromTable(
  sheet: string,
  rows: Scalar[][],
  formats: Record<string, string> = {},
): CellEdit[] {
  const edits: CellEdit[] = []
  rows.forEach((row, r) => {
    row.forEach((raw, c) => {
      if (raw === null || raw === undefined || raw === '') return
      const numberFormat = formats[`${r}:${c}`]
      edits.push(cellEdit(sheet, r, c, raw, numberFormat ? { numberFormat } : undefined))
    })
  })
  return edits
}

function cellEdit(
  sheet: string,
  row: number,
  column: number,
  raw: Scalar,
  style?: WorkbookStyleEdit,
): CellEdit {
  const formula = typeof raw === 'string' && raw.startsWith('=') ? raw : undefined
  return {
    sheetName: sheet,
    row,
    column,
    writeValue: true,
    cell: formula ? { value: null, formula } : { value: raw },
    ...(style ? { style } : {}),
  }
}

export function cellEditsFromInputs(inputs: CellInput[], defaultSheet: string): CellEdit[] {
  return inputs.map((input, i) => {
    if (typeof input.cell !== 'string') {
      throw new CliError(EXIT.usage, `cells[${i}]: missing "cell" address (e.g. "B2")`, undefined, {
        reason: 'invalid_argument',
      })
    }
    let coords: { row: number; column: number }
    try {
      coords = parseAddressChecked(input.cell)
    } catch {
      throw new CliError(EXIT.usage, `cells[${i}]: invalid address "${input.cell}"`, undefined, {
        reason: 'invalid_argument',
      })
    }
    const raw: Scalar =
      input.formula !== undefined
        ? input.formula.startsWith('=')
          ? input.formula
          : `=${input.formula}`
        : (input.value ?? null)
    const styleOnly = input.value === undefined && input.formula === undefined
    const edit = cellEdit(input.sheet ?? defaultSheet, coords.row, coords.column, raw, input.style)
    return styleOnly ? { ...edit, writeValue: false } : edit
  })
}

export interface WriteOutcome {
  cells: number
  formulas: number
  /** false when formulas were written but the engine could not fill their cached values */
  cachedValues: boolean
  /** `Sheet!A1` of formulas left without a cached value on purpose */
  uncached?: string[]
  /** `Sheet!A1` of formulas the engine could not parse (a reference it cannot read) */
  unparsed?: string[]
  warning?: string
  /** formulas the engine could not parse — reported apart from `warning`, which is about missing functions */
  formulaError?: string
  /**
   * Formula cells that depend on the edited cells and whose cached value the
   * engine could not refresh; they keep their previous cache and recalculate
   * when the file opens in Excel.
   */
  dependentsWarning?: string
  /** side effects a program should know about that are not formula related */
  notes?: { code: string; message: string }[]
}

interface WriteOptions {
  plan?: SheetEditPlan
  structuralOps?: readonly SheetStructuralOps[]
  /** original → new sheet names applied by `plan`; the written file carries the new ones */
  renames?: Record<string, string>
  /** the declarative save payloads of the DSL ops the in-memory workbook cannot hold */
  gateway?: GatewayPayloads
  /** cached formula results to write as `<v>` (formulas untouched) */
  formulaValues?: readonly SheetFormulaValues[]
}

/**
 * Writes the edits, then evaluates the formulas on the written file and
 * re-applies the same edits with the results as cached values, so readers
 * that trust <v> (openpyxl, pandas, quick previews) see numbers too. The
 * file is complete after the first write; the cached-value pass is best
 * effort and never turns a finished write into a failure.
 */
export async function writeWorkbook(
  source: Buffer,
  edits: readonly CellEdit[],
  outputPath: string,
  opts: WriteOptions = {},
): Promise<WriteOutcome> {
  const touched: TouchedCells = new Map()
  const outcome = await writeCells(source, edits, outputPath, opts, touched)
  try {
    await refreshCharts(outputPath, touched)
  } catch {
    // best effort like the formula caches: the file is complete, and Excel renews a chart on open
  }
  return outcome
}

async function writeCells(
  source: Buffer,
  edits: readonly CellEdit[],
  outputPath: string,
  opts: WriteOptions,
  /** filled with the cells whose value the written file changed */
  touched: TouchedCells,
): Promise<WriteOutcome> {
  const { plan, structuralOps = [], renames = {}, gateway = EMPTY_PAYLOADS } = opts
  const notes: { code: string; message: string }[] = []
  const touch = (sheetName: string, cells: readonly { row: number; column: number }[]) => {
    const name = renames[sheetName] ?? sheetName
    const before = touched.get(name) ?? []
    if (before !== 'all') touched.set(name, [...before, ...cells])
  }
  for (const [sheetName, cells] of Map.groupBy(
    edits.filter((e) => e.writeValue),
    (e) => e.sheetName,
  )) {
    touch(sheetName, cells)
  }
  for (const { sheetName, cells } of opts.formulaValues ?? []) touch(sheetName, cells)
  // moved and hidden rows or columns change what a chart shows as well
  for (const { sheetName } of [...structuralOps, ...gateway.filterStates]) {
    touched.set(renames[sheetName] ?? sheetName, 'all')
  }
  // same rule as the app: a picture placed in a cell is that cell's content
  for (const image of gateway.cellImageAdditions) {
    const replaced = edits.some(
      (e) =>
        e.writeValue &&
        e.row === image.row &&
        e.column === image.column &&
        (e.sheetName === image.sheetName || renames[e.sheetName] === image.sheetName),
    )
    if (!replaced) continue
    notes.push({
      code: 'cell_value_replaced_by_picture',
      message: `${image.sheetName}!${columnLabel(image.column)}${image.row + 1} holds the in-cell picture; the value this batch wrote there was not kept`,
    })
  }
  if (edits.some((e) => e.style && styleHasThemeColor(e.style)) && !(await hasThemePart(source))) {
    // without xl/theme/theme1.xml Excel has no palette to resolve a slot against
    edits = edits.map((e) => (e.style ? { ...e, style: flattenThemeColors(e.style) } : e))
    notes.push({
      code: 'theme_colors_flattened',
      message:
        'the workbook has no theme part, so theme colors were written as their Office-theme rgb values',
    })
  }
  const save = async (formulaValues: readonly SheetFormulaValues[]): Promise<XlsxMutation> => {
    const mutation = await planCellEditsToXlsx(
      await createBufferEntrySource(source),
      edits,
      structuralOps,
      gateway.chartEdits,
      plan,
      gateway.filterStates,
      gateway.hyperlinkEdits,
      gateway.cfStates,
      gateway.dvStates,
      gateway.sheetProtections,
      gateway.definedNamesState,
      gateway.visualAdditions,
      gateway.pageSetupStates,
      gateway.noteStates,
      gateway.tableAdditions,
      gateway.pivotAdditions,
      [],
      [],
      [],
      gateway.sparklineAdditions,
      formulaValues,
      null,
      null,
      [],
      [],
      [],
      [],
      gateway.cellImageAdditions,
    )
    return assembleWithJsZip(source, mutation)
  }
  let first: XlsxMutation
  try {
    first = await save(opts.formulaValues ?? [])
  } catch (err) {
    // the gateway fails closed with a sentence about the file (x14 rules, name clashes, table overlaps)
    throw new CliError(
      EXIT.usage,
      `ops rejected by the workbook writer: ${(err as Error).message}`,
      undefined,
      { reason: 'op_rejected' },
    )
  }
  await atomicWriteFile(outputPath, first.buffer)
  const formulaCells = edits.filter((e) => e.cell.formula)
  const base = {
    cells: edits.length,
    formulas: formulaCells.length,
    ...(notes.length ? { notes } : {}),
  }
  // Style-only edits (and the other value-free payloads) cannot make a
  // formula cache stale; do not start the engine for them.
  const changesCellValues = edits.some((e) => e.writeValue) || structuralOps.length > 0
  if (!changesCellValues) return { ...base, cachedValues: true }
  if (!xlsxSidecarPath()) {
    // Without the engine a value-only edit cannot refresh formula caches.
    // Only a workbook that has formulas carries caches that can go stale;
    // claiming `cached_values: true` unseen would be a guess.
    if (formulaCells.length === 0 && !(await workbookHasFormulas(first.buffer))) {
      return { ...base, cachedValues: true }
    }
    return {
      ...base,
      cachedValues: false,
      ...(formulaCells.length === 0
        ? { dependentsWarning: DEPENDENTS_WITHOUT_ENGINE }
        : { warning: 'xlsx engine not found; formulas recalculate on open' }),
    }
  }
  try {
    const { values, uncached, unparsed, dependents, batchValues, auditSkipped } =
      await evaluateFormulas(outputPath, formulaCells, renames)
    if (values.length) {
      const second = await save(values)
      await atomicWriteFile(outputPath, second.buffer)
      for (const { sheetName, cells } of values) touch(sheetName, cells)
    }
    // A skipped audit (the engine has no 1904 date system support) means no
    // cache was compared, so no cache may be claimed current.
    const dependentsWarning = auditSkipped
      ? DEPENDENTS_NOT_AUDITED_1904
      : dependents.length
        ? `${dependents.length} formula(s) that depend on the edited cells could not be recalculated (${list(dependents)}); they keep their previous cached values and recalculate on open`
        : undefined
    if (formulaCells.length === 0) {
      return {
        ...base,
        cachedValues: !auditSkipped && dependents.length === 0,
        ...(dependentsWarning ? { dependentsWarning } : {}),
      }
    }
    if (batchValues === 0) {
      return {
        ...base,
        cachedValues: false,
        warning:
          'the engine returned no results for the written formulas; the file recalculates on open',
        ...(dependentsWarning ? { dependentsWarning } : {}),
      }
    }
    if (
      !auditSkipped &&
      uncached.length === 0 &&
      unparsed.length === 0 &&
      dependents.length === 0
    ) {
      return { ...base, cachedValues: true }
    }
    const skipped = uncached.length + unparsed.length
    return {
      ...base,
      cachedValues: !auditSkipped && skipped < formulaCells.length && dependents.length === 0,
      ...(uncached.length ? { uncached } : {}),
      ...(unparsed.length ? { unparsed } : {}),
      ...(uncached.length
        ? {
            warning: `${uncached.length} formula(s) use functions the local engine does not evaluate (${list(uncached)}); they have no cached value and recalculate on open`,
          }
        : {}),
      ...(unparsed.length
        ? {
            formulaError: `${unparsed.length} formula(s) the local engine could not parse (${list(unparsed)}); check their references — they have no cached value and recalculate on open`,
          }
        : {}),
      ...(dependentsWarning ? { dependentsWarning } : {}),
    }
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err)
    if (formulaCells.length > 0) {
      return {
        ...base,
        cachedValues: false,
        warning: `formula results not cached (${message}); the file is complete and recalculates on open`,
      }
    }
    // A value-only edit can still leave formula caches stale; without the
    // engine's answer that is only knowable from the saved package.
    if (!(await workbookHasFormulas(first.buffer))) return { ...base, cachedValues: true }
    return {
      ...base,
      cachedValues: false,
      dependentsWarning: `formula caches were not refreshed (${message}); formula cells that depend on the edited cells keep their previous cached values and recalculate on open`,
    }
  }
}

/** Renews the data the charts of a written workbook keep of the cells in `touched`. */
async function refreshCharts(path: string, touched: TouchedCells): Promise<void> {
  if (touched.size === 0 || !xlsxSidecarPath()) return
  const source = await readFile(path)
  const entries = await createBufferEntrySource(source)
  const charts = (await entries.paths()).filter((p) => /^xl\/charts\/chart[^/]*\.xml$/.test(p))
  if (charts.length === 0) return
  const replaced = new Map<string, string>()
  await withOpenWorkbook(path, async (client, wb) => {
    const styles = wb.styles ?? []
    const read = async (sheetName: string, range: Bounds) => {
      const meta = wb.sheets.find((s) => s.name === sheetName)
      if (!meta) return undefined
      const rows = Array.from({ length: range.endRow - range.startRow + 1 }, () =>
        Array<ChartCell | undefined>(range.endColumn - range.startColumn + 1).fill(undefined),
      )
      const hiddenRows = new Set<number>()
      const hiddenColumns = new Set<number>()
      const columnStyles = new Map<number, number>()
      for (const span of meta.columnWidths ?? []) {
        for (
          let c = Math.max(span.startColumn, range.startColumn);
          c <= Math.min(span.endColumn, range.endColumn);
          c++
        ) {
          if (span.hidden) hiddenColumns.add(c)
          if (span.styleIndex !== undefined) columnStyles.set(c, span.styleIndex)
        }
      }
      const pending: { row: number; column: number }[] = []
      // a chart often refers to rows kept free for later, past the last one in use: the engine
      // refuses to read there, and they are blank
      const used = {
        ...range,
        endRow: Math.min(range.endRow, meta.rowCount - 1),
        endColumn: Math.min(range.endColumn, meta.columnCount - 1),
      }
      for (const band of recalcBands(used, RANGE_CELL_CAP)) {
        const r = await readRangeIndexed(client, wb.sessionId, meta.id, band)
        const rowStyles = new Map((r.rows ?? []).map((row) => [row.row, row.styleIndex]))
        for (const row of r.rows ?? []) if (row.hidden) hiddenRows.add(row.row)
        for (const c of r.cells) {
          const row = rows[c.row - range.startRow]
          if (!row || c.column < range.startColumn || c.column > range.endColumn) continue
          if (c.value === undefined || c.value === null) {
            if (c.formula) pending.push({ row: c.row, column: c.column })
            continue
          }
          const style = c.styleIndex ?? rowStyles.get(c.row) ?? columnStyles.get(c.column)
          const format = style === undefined ? undefined : styles[style]?.numberFormat
          const text = displayText(c.value, format, wb.date1904 === true)
          row[c.column - range.startColumn] = { value: c.value, text }
        }
      }
      if (pending.length) {
        // a formula that computes the empty string is saved without a value, like one that could
        // not be computed: only the engine tells them apart
        const open = new Set(pending.map((cell) => `${cell.row} ${cell.column}`))
        const evaluated = await recalcRange(client, path, sheetName, boundingBox(pending))
        for (const cell of evaluated.cells) {
          if (!open.delete(`${cell.row} ${cell.column}`)) continue
          if ([UNKNOWN_FUNCTION_RESULT, UNPARSED_RESULT].includes(cell.formatted)) return undefined
          const value = cell.boolean ?? cell.number ?? cell.formatted
          rows[cell.row - range.startRow]![cell.column - range.startColumn] = {
            value,
            text: cell.formatted,
          }
        }
        if (open.size > 0) return undefined
      }
      return { rows, hiddenRows, hiddenColumns }
    }
    for (const chart of charts) {
      const before = await entries.readText(chart)
      // one chart that cannot be read must not keep the others from it
      const after = await refreshChartCaches(before, touched, read).catch(() => before)
      if (after !== before) replaced.set(chart, after)
    }
  })
  if (replaced.size === 0) return
  const { buffer } = await assembleWithJsZip(source, {
    replaced,
    added: new Map(),
    addedBinary: new Map(),
    touchedEntries: [...replaced.keys()],
    removedEntries: [],
    addedEntries: [],
  })
  await atomicWriteFile(path, buffer)
}

// ── external links (genoffice#2109) ────────────────────────────────────

export interface ExternalLinkInfo {
  index: number
  rawTarget: string
  source: string | null
  reachable: boolean
  sheetNames: string[]
}

/** A worksheet relationship target resolved to a package part path. */
function worksheetPartPath(target: string): string {
  return target.startsWith('/') ? target.slice(1) : 'xl/' + target
}

/** The cached <v> of one formula cell: its type attribute and raw (still escaped) text. */
interface CachedFormulaValue {
  type: string | undefined
  text: string | undefined
}

/** Decodes the entity spelling of an XML text node so cached text compares like display text. */
function decodeXmlText(text: string): string {
  return text
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(
      /&#(?:x([0-9a-fA-F]+)|(\d+));/g,
      (match, hex: string | undefined, dec: string | undefined) => {
        const code = hex === undefined ? Number(dec) : parseInt(hex, 16)
        return code <= 0x10ffff && (code < 0xd800 || code > 0xdfff)
          ? String.fromCodePoint(code)
          : match
      },
    )
}

/**
 * The cached <v> type and text of the formula cells an update report names,
 * keyed sheet|row|column. The report carries display text only, so the file's
 * own cached type is what tells a boolean result from the text "TRUE".
 */
async function cachedFormulaValues(
  source: Buffer,
  cells: readonly { sheet: string; row: number; column: number }[],
): Promise<Map<string, CachedFormulaValue>> {
  const out = new Map<string, CachedFormulaValue>()
  if (cells.length === 0) return out
  const wantedBySheet = new Map<string, Map<string, string>>()
  for (const cell of cells) {
    const wanted = wantedBySheet.get(cell.sheet) ?? new Map<string, string>()
    wanted.set(toA1Address(cell.row, cell.column), cell.sheet + '|' + cell.row + '|' + cell.column)
    wantedBySheet.set(cell.sheet, wanted)
  }
  const zip = await loadUserZip(source)
  const workbook = (await zip.file('xl/workbook.xml')?.async('string')) ?? ''
  const relationships = (await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? ''
  const targets = new Map(
    parseRelationships(relationships)
      .filter((rel) => rel.id !== undefined && !rel.external)
      .map((rel) => [rel.id!, worksheetPartPath(rel.target)]),
  )
  const partBySheet = new Map<string, string>()
  for (const element of parseSheetElements(workbook)) {
    const target = element.relationshipId ? targets.get(element.relationshipId) : undefined
    if (target !== undefined) partBySheet.set(element.name, target)
  }
  const cellPattern = /<c\b[^>]*?(?:\/>|>(?:(?!<\/c>)[\s\S])*<\/c>)/g
  for (const [sheet, wanted] of wantedBySheet) {
    const part = partBySheet.get(sheet)
    if (part === undefined) continue
    const xml = (await zip.file(part)?.async('string')) ?? ''
    for (const match of xml.matchAll(cellPattern)) {
      const opening = /^<c\b([^>]*)>/.exec(match[0])?.[1] ?? ''
      const address = /\br="([^"]+)"/.exec(opening)?.[1]
      const key = address === undefined ? undefined : wanted.get(address)
      if (key === undefined) continue
      out.set(key, {
        type: /\bt="(\w+)"/.exec(opening)?.[1],
        text: /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(match[0])?.[1],
      })
    }
  }
  return out
}

/**
 * The value the update report wants cached: its number when it has one, else
 * text, except where the file's cached type says the formula produced a
 * boolean or an error (display text alone cannot tell those from string
 * results that happen to spell TRUE or #N/A).
 */
function reportCacheValue(
  cell: { formatted: string; number?: number | null },
  existing: CachedFormulaValue | undefined,
): FormulaCachedValue {
  if (cell.number !== undefined && cell.number !== null) return cell.number
  if (existing?.type === 'b' && /^(true|false)$/i.test(cell.formatted)) {
    return /^true$/i.test(cell.formatted)
  }
  if (existing?.type === 'e') return { error: cell.formatted }
  // an empty string is a real result: writing it clears a stale non-empty cache
  return cell.formatted
}

/** True when the file already caches exactly what the report computed. */
function cacheMatches(
  value: FormulaCachedValue,
  existing: CachedFormulaValue | undefined,
): boolean {
  if (existing === undefined || existing.text === undefined) return false
  if (typeof value === 'number') {
    if (existing.type !== undefined && existing.type !== 'n') return false
    const previous = Number(existing.text)
    // the engine and Excel agree to the precision a cached <v> carries; do not
    // rewrite a cell over the last bits of a double
    return (
      Number.isFinite(previous) &&
      Math.abs(previous - value) <= Math.max(Math.abs(previous), Math.abs(value), 1) * 1e-13
    )
  }
  if (typeof value === 'boolean') return existing.type === 'b' && (existing.text === '1') === value
  if (value !== null && typeof value === 'object') {
    return existing.type === 'e' && decodeXmlText(existing.text) === value.error
  }
  return existing.type === 'str' && decodeXmlText(existing.text) === value
}

/** The workbook's external links, as the file stores them: index (the [n]
 * formulas use), the stored source path, the resolved local path, whether
 * that file exists, and the source's sheet names. No source is opened. */
export async function readExternalLinks(path: string): Promise<ExternalLinkInfo[]> {
  // only the existence gate is local: the sidecar reads the package
  await access(path)
  return withSidecar(async (client) => {
    // the sidecar's read command answers the link array itself (the update
    // command is the one that wraps its cells in a report object)
    return (await client.readExternalLinks({ path })) as ExternalLinkInfo[]
  })
}

const updateReportSchema = z.object({
  links: z.array(
    z.object({
      index: z.number(),
      reachable: z.boolean(),
    }),
  ),
  cells: z.array(
    z.object({
      sheet: z.string(),
      row: z.number(),
      column: z.number(),
      formatted: z.string(),
      number: z.number().nullable().optional(),
      formula: z.string(),
    }),
  ),
})

/** Re-reads every reachable source and writes the computed values as the
 * formulas' cached <v> — formula text untouched, unreachable links keep their
 * cache. Returns what changed and what stayed behind. */
export async function updateExternalLinkCaches(
  path: string,
  outputPath: string,
): Promise<{
  updated: number
  kept: number
  reachable: number
  broken: number
}> {
  const source = await readFile(path)
  const report = await withSidecar(async (client) =>
    updateReportSchema.parse(await client.updateExternalLinks({ path })),
  )
  const cached = await cachedFormulaValues(source, report.cells)
  const bySheet = new Map<string, { row: number; column: number; value: FormulaCachedValue }[]>()
  let kept = 0
  for (const cell of report.cells) {
    const existing = cached.get(cell.sheet + '|' + cell.row + '|' + cell.column)
    const value = reportCacheValue(cell, existing)
    // an update only rewrites what actually changed; a live value equal to the
    // cache, and a value that could not go live, both leave the cell alone
    if (cacheMatches(value, existing)) {
      kept += 1
      continue
    }
    const list = bySheet.get(cell.sheet) ?? []
    list.push({ row: cell.row, column: cell.column, value })
    bySheet.set(cell.sheet, list)
  }
  const formulaValues = [...bySheet].map(([sheetName, cells]) => ({ sheetName, cells }))
  if (formulaValues.length > 0) {
    await writeWorkbook(source, [], outputPath, { formulaValues })
  } else if (outputPath !== path) {
    // --out still gets a copy; there is just nothing to recompute in it
    await atomicWriteFile(outputPath, source)
  }
  return {
    updated: report.cells.length - kept,
    kept,
    reachable: report.links.filter((link) => link.reachable).length,
    broken: report.links.filter((link) => !link.reachable).length,
  }
}

/** What a whole-workbook recalculation did, and what it found in the result. */
export interface RecalcReport {
  /** formula cells in the workbook */
  formulas: number
  /** formula cells whose cached value was written */
  recalculated: number
  /** formula cells that cache an error after the recalculation, by error, as Sheet!A1 */
  errors: Record<string, string[]>
  /** formulas the engine could not compute (left without a value, or with the file's) */
  uncomputed: string[]
  /** cells where the engine computes an error but the file caches a value: the file's is kept */
  disagreed: string[]
  /** array spill cells whose value changed but cannot be rewritten (no formula of their own) */
  spills: string[]
}

/**
 * Recalculates every formula in the workbook with the local engine and writes
 * the results as the formulas' cached values, formula text untouched, through
 * the same writer the app saves with: what a workbook made without cached
 * values (by a library, by hand) needs before it is read or sent. A formula
 * with no cached value takes whatever the engine computes, errors included;
 * one that caches a value the engine turns into an error keeps the file's,
 * since the engine is not always right where Excel computed it, and is
 * reported. Then the written file is read back for its formulas and errors.
 */
export async function recalcWorkbook(path: string, outputPath: string): Promise<RecalcReport> {
  const source = await readFile(path)
  if (!xlsxSidecarPath()) {
    throw new CliError(EXIT.app, 'the xlsx formula engine was not found', {
      hint: 'install GenOffice, or set XLSX_SIDECAR_PATH to the xlsx-sidecar executable',
    })
  }
  const r = await withSidecar(
    async (client) =>
      (await client.recalcCells({ path, edits: [], reads: [], reportStale: true })) as RecalcResult,
  )
  if (r.auditSkipped) {
    throw new CliError(
      EXIT.conversion,
      'this workbook uses the 1904 date system, which the local formula engine does not implement; nothing was recalculated',
      undefined,
      { reason: 'unsupported' },
    )
  }
  const stale = r.stale ?? []
  const unrefreshed = r.staleUnrefreshed ?? []
  const cached = await cachedFormulaValues(source, unrefreshed)
  const address = (cell: { sheet: string; row: number; column: number }) =>
    `${cell.sheet}!${toA1Address(cell.row, cell.column)}`
  const bySheet = new Map<string, { row: number; column: number; value: FormulaCachedValue }[]>()
  const write = (cell: RecalcCell) => {
    const list = bySheet.get(cell.sheet) ?? []
    // a formula that computes the empty string (IF(A1="","",…)) caches it as text, not as
    // nothing: an uncached cell is one the engine left without an answer
    const empty =
      !cell.isError && cell.boolean === undefined && cell.number == null && cell.formatted === ''
    list.push({ row: cell.row, column: cell.column, value: empty ? '' : cachedValueFor(cell) })
    bySheet.set(cell.sheet, list)
  }
  const uncomputed: string[] = []
  const disagreed: string[] = []
  for (const cell of stale) {
    // a formula the engine cannot read leaves no result to cache
    if (cell.isError && cell.formatted === UNPARSED_RESULT) uncomputed.push(address(cell))
    else write(cell)
  }
  for (const cell of unrefreshed) {
    const existing = cached.get(cell.sheet + '|' + cell.row + '|' + cell.column)
    // with no cache of its own there is no value Excel computed to protect
    if (holdsValue(existing)) disagreed.push(address(cell))
    else if (cell.formatted === UNPARSED_RESULT) uncomputed.push(address(cell))
    else write(cell)
  }
  const formulaValues = [...bySheet].map(([sheetName, cells]) => ({ sheetName, cells }))
  let written = source
  if (formulaValues.length > 0) {
    await writeWorkbook(source, [], outputPath, { formulaValues })
    written = await readFile(outputPath)
  } else if (outputPath !== path) {
    await atomicWriteFile(outputPath, source)
  }
  let scan = await scanFormulaCaches(written)
  let recalculated = formulaValues.reduce((sum, sheet) => sum + sheet.cells.length, 0)
  // The audit lists the formulas whose result differs from their cache, and the
  // engine reads an empty <v></v> as 0 or as the empty string: a formula that
  // computes just that is not listed and stays uncached. Those are read out
  // one by one and written too.
  const unparsed = new Set(uncomputed)
  const missing = scan.uncached.filter((cell) => !unparsed.has(cell))
  if (missing.length > 0) {
    const wanted = new Map<string, Set<string>>()
    for (const at of missing) {
      const bang = at.lastIndexOf('!')
      const sheet = at.slice(0, bang)
      wanted.set(sheet, (wanted.get(sheet) ?? new Set()).add(at.slice(bang + 1)))
    }
    bySheet.clear()
    await withSidecar(async (client) => {
      for (const [sheet, cells] of wanted) {
        const points = [...cells].map((a1) => parseAddress(a1))
        const read = await recalcRange(client, outputPath, sheet, boundingBox(points))
        for (const cell of read.cells) {
          if (!cells.has(toA1Address(cell.row, cell.column))) continue
          if (cell.isError && cell.formatted === UNPARSED_RESULT) continue
          write(cell)
        }
      }
    })
    const more = [...bySheet].map(([sheetName, cells]) => ({ sheetName, cells }))
    if (more.length > 0) {
      await writeWorkbook(written, [], outputPath, { formulaValues: more })
      written = await readFile(outputPath)
      recalculated += more.reduce((sum, sheet) => sum + sheet.cells.length, 0)
      scan = await scanFormulaCaches(written)
    }
  }
  for (const cell of scan.uncached) if (!unparsed.has(cell)) uncomputed.push(cell)
  return {
    formulas: scan.formulas,
    recalculated,
    errors: scan.errors,
    uncomputed,
    disagreed,
    spills: (r.staleSpillCells ?? []).map(address),
  }
}

/**
 * Whether a formula's cached <v> holds a value. A library that writes formulas
 * without computing them leaves an empty <v></v>: that is no value, unless the
 * cell says it is a string, whose result may be the empty string.
 */
function holdsValue(cached: CachedFormulaValue | undefined): boolean {
  if (cached?.text === undefined) return false
  return cached.text !== '' || cached.type === 'str'
}

/** Every formula cell of the workbook as the file caches it: how many, those caching an error, those caching nothing. */
async function scanFormulaCaches(source: Buffer): Promise<{
  formulas: number
  errors: Record<string, string[]>
  uncached: string[]
}> {
  const zip = await loadUserZip(source)
  const workbook = (await zip.file('xl/workbook.xml')?.async('string')) ?? ''
  const relationships = (await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? ''
  const targets = new Map(
    parseRelationships(relationships)
      .filter((rel) => rel.id !== undefined && !rel.external)
      .map((rel) => [rel.id!, worksheetPartPath(rel.target)]),
  )
  let formulas = 0
  const errors: Record<string, string[]> = {}
  const uncached: string[] = []
  const cellPattern = /<c\b[^>]*?(?:\/>|>(?:(?!<\/c>)[\s\S])*<\/c>)/g
  for (const element of parseSheetElements(workbook)) {
    const part = element.relationshipId ? targets.get(element.relationshipId) : undefined
    if (part === undefined) continue
    const xml = (await zip.file(part)?.async('string')) ?? ''
    for (const match of xml.matchAll(cellPattern)) {
      if (!/<f\b/.test(match[0])) continue
      formulas += 1
      const opening = /^<c\b([^>]*)>/.exec(match[0])?.[1] ?? ''
      const at = `${element.name}!${/\br="([^"]+)"/.exec(opening)?.[1] ?? '?'}`
      const value = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(match[0])?.[1]
      const type = /\bt="(\w+)"/.exec(opening)?.[1]
      if (!holdsValue({ type, text: value })) uncached.push(at)
      else if (type === 'e') (errors[decodeXmlText(value!)] ??= []).push(at)
    }
  }
  return { formulas, errors, uncached }
}

/** Breaks the given 1-based link indices: every formula referencing them
 * becomes the literal its cached value holds, the links' parts disappear,
 * and the surviving [m] indices renumber. */
export async function breakExternalLinks(
  path: string,
  outputPath: string,
  rawIndices: readonly number[],
): Promise<{ removedLinks: number }> {
  // --break 1,1 is one link, not two
  const indices = [...new Set(rawIndices)]
  const source = await readFile(path)
  const mutation = await planExternalLinkBreak(await createBufferEntrySource(source), indices)
  const result = await assembleWithJsZip(source, mutation)
  await atomicWriteFile(outputPath, result.buffer)
  return { removedLinks: indices.length }
}

/**
 * `#NAME?` from the local engine means "a function it does not implement" at
 * least as often as a typo, and `#ERROR!` is the engine's own failure, not an
 * Excel error: neither result is cached. The cell keeps its formula and no
 * <v>, and Excel computes it on open (fullCalcOnLoad).
 */
/** The engine knows the syntax but not the function: Excel computes it on open. */
const UNKNOWN_FUNCTION_RESULT = '#NAME?'
/** The engine could not parse the formula at all — a reference it cannot read, not a missing function. */
const UNPARSED_RESULT = '#ERROR!'
/** Value edit without the engine: formula caches it depends on stay as they are. */
const DEPENDENTS_WITHOUT_ENGINE =
  'the xlsx engine was not found, so formula cells that depend on the edited cells keep their previous cached values; they recalculate when the file opens in Excel'
/**
 * The engine has no 1904 date system support, so it cannot tell whether this
 * workbook's caches are stale: the audit is skipped and nothing is claimed.
 */
const DEPENDENTS_NOT_AUDITED_1904 =
  'this workbook uses the 1904 date system, which the local formula engine does not implement, so it cannot tell which formula caches the edits left stale; cells that depend on the edited cells keep their previous cached values and recalculate when the file opens in Excel'
const list = (cells: readonly string[]) =>
  cells.slice(0, 3).join(', ') + (cells.length > 3 ? ', …' : '')

interface FormulaEvaluation {
  /** cached values to write back: the batch's formulas plus stale dependents */
  values: SheetFormulaValues[]
  uncached: string[]
  unparsed: string[]
  /** `Sheet!A1` of formula cells whose stale cache the engine could not refresh */
  dependents: string[]
  /** how many of the formulas written in this batch produced a value */
  batchValues: number
  /** set when the engine declined the stale-cache audit (see RecalcResult) */
  auditSkipped?: RecalcAuditSkip
}

/**
 * The cached value a cell's result becomes in the `<v>` patch: typed when the
 * engine typed the result (error → `t="e"`, boolean → `t="b"` with the
 * numeric 0/1, number as is), the display string otherwise. A boolean typed
 * as text would cache `TRUE`/`FALSE` as `t="str"`, which Excel shows
 * left-aligned until it recalculates.
 */
function cachedValueFor(cell: RecalcCell): FormulaCachedValue {
  if (cell.isError) return { error: cell.formatted }
  if (cell.boolean !== undefined) return cell.boolean
  return cell.number ?? (cell.formatted === '' ? null : cell.formatted)
}

/**
 * One sidecar process per call: read the batch formulas' results and, from the
 * same import, every other formula cell whose cached `<v>` the edits left
 * stale. The engine evaluates the whole workbook, so dependents are found
 * without walking a reference graph — indirect and cross-sheet references
 * included. Cells whose result the engine cannot express (#NAME?/#ERROR!),
 * exactly like the batch path, keep the file's cached value.
 */
async function evaluateFormulas(
  path: string,
  formulaCells: readonly CellEdit[],
  renames: Record<string, string>,
): Promise<FormulaEvaluation> {
  const bySheet = new Map<string, CellEdit[]>()
  for (const e of formulaCells) bySheet.set(e.sheetName, [...(bySheet.get(e.sheetName) ?? []), e])
  // edits carry the file's original sheet names; the written file has the renamed ones
  const wanted = new Set(formulaCells.map((c) => `${c.sheetName} ${c.row} ${c.column}`))
  const originalName = (written: string) =>
    Object.entries(renames).find(([, after]) => after === written)?.[0] ?? written
  return withSidecar(async (client) => {
    const out: SheetFormulaValues[] = []
    const uncached: string[] = []
    const unparsed: string[] = []
    const dependents: string[] = []
    let stale: RecalcCell[] | undefined
    let staleSpillCells: RecalcCell[] | undefined
    let staleUnrefreshed: RecalcCell[] | undefined
    let auditSkipped: RecalcAuditSkip | undefined
    let batchValues = 0
    if (bySheet.size === 0) {
      // value-only edits: nothing to read, just audit the written file
      const r = (await client.recalcCells({
        path,
        edits: [],
        reads: [],
        reportStale: true,
      })) as RecalcResult
      stale = r.stale
      staleSpillCells = r.staleSpillCells
      staleUnrefreshed = r.staleUnrefreshed
      auditSkipped = r.auditSkipped
    } else {
      let first = true
      for (const [sheet, cells] of bySheet) {
        const evaluated = await recalcRange(
          client,
          path,
          renames[sheet] ?? sheet,
          boundingBox(cells),
          first,
        )
        first = false
        // only the first request carries the audit; keep what it answered
        if (evaluated.stale !== undefined) stale = evaluated.stale
        if (evaluated.staleSpillCells !== undefined) staleSpillCells = evaluated.staleSpillCells
        if (evaluated.staleUnrefreshed !== undefined) {
          staleUnrefreshed = evaluated.staleUnrefreshed
        }
        if (evaluated.auditSkipped) auditSkipped = evaluated.auditSkipped
        const values = evaluated.cells
          .filter((cell) => wanted.has(`${originalName(cell.sheet)} ${cell.row} ${cell.column}`))
          .map((cell) => {
            // Both leave the cell without a cached value — the file is correct
            // and Excel recomputes on open — but they have different causes and
            // the caller reports them apart.
            if (cell.formatted === UNKNOWN_FUNCTION_RESULT) {
              uncached.push(`${sheet}!${toA1Address(cell.row, cell.column)}`)
              return { row: cell.row, column: cell.column, value: null }
            }
            if (cell.formatted === UNPARSED_RESULT) {
              unparsed.push(`${sheet}!${toA1Address(cell.row, cell.column)}`)
              return { row: cell.row, column: cell.column, value: null }
            }
            return { row: cell.row, column: cell.column, value: cachedValueFor(cell) }
          })
        // the refresh is keyed like the edits, by the file's original sheet name
        if (values.length) {
          out.push({ sheetName: sheet, cells: values })
          batchValues += values.length
        }
      }
    }
    // A skipped audit is a normal answer — the engine cannot judge this
    // workbook (a date system it does not implement) — while a missing answer
    // after asking for one is a contract violation.
    if (auditSkipped) {
      return { values: out, uncached, unparsed, dependents, batchValues, auditSkipped }
    }
    if (stale === undefined) throw new Error('the xlsx engine did not report stale formulas')
    // Every other formula cell the import found stale is a dependent of the
    // edit. Refresh the ones with a usable result; report the rest honestly.
    const dependentsBySheet = new Map<string, SheetFormulaValues['cells'][number][]>()
    for (const cell of stale) {
      const sheet = originalName(cell.sheet)
      if (wanted.has(`${sheet} ${cell.row} ${cell.column}`)) continue
      if (cell.formatted === UNKNOWN_FUNCTION_RESULT || cell.formatted === UNPARSED_RESULT) {
        dependents.push(`${sheet}!${toA1Address(cell.row, cell.column)}`)
        continue
      }
      const value: FormulaCachedValue = cachedValueFor(cell)
      const cells = dependentsBySheet.get(sheet) ?? []
      cells.push({ row: cell.row, column: cell.column, value })
      dependentsBySheet.set(sheet, cells)
    }
    for (const [sheet, cells] of dependentsBySheet) out.push({ sheetName: sheet, cells })
    // Spill cells belong to an array formula but carry no formula of their
    // own, so the cached-value patch cannot rewrite them. Report them through
    // the same path as the other unrefreshable dependents.
    for (const cell of staleSpillCells ?? []) {
      const sheet = originalName(cell.sheet)
      if (wanted.has(`${sheet} ${cell.row} ${cell.column}`)) continue
      dependents.push(`${sheet}!${toA1Address(cell.row, cell.column)}`)
    }
    // The audit kept these caches against an engine error (never downgrade a
    // usable cache), so they were not refreshed: a changed input legitimately
    // turns a dependent into #DIV/0!/#N/A. Report them like the other
    // unrefreshable dependents instead of claiming the caches are current.
    for (const cell of staleUnrefreshed ?? []) {
      const sheet = originalName(cell.sheet)
      if (wanted.has(`${sheet} ${cell.row} ${cell.column}`)) continue
      dependents.push(`${sheet}!${toA1Address(cell.row, cell.column)}`)
    }
    return { values: out, uncached, unparsed, dependents, batchValues }
  })
}

interface Bounds {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

function boundingBox(cells: readonly { row: number; column: number }[]): Bounds {
  // a loop, not Math.min(...spread): a large uncached window would overflow the call stack
  const box = { startRow: Infinity, endRow: -Infinity, startColumn: Infinity, endColumn: -Infinity }
  for (const c of cells) {
    if (c.row < box.startRow) box.startRow = c.row
    if (c.row > box.endRow) box.endRow = c.row
    if (c.column < box.startColumn) box.startColumn = c.column
    if (c.column > box.endColumn) box.endColumn = c.column
  }
  return box
}

/** The sidecar rejects a recalc read above this many cells per request (recalc.rs MAX_RECALC_READ_CELLS). */
export const RECALC_CELL_CAP = 20_000

/** Splits a rectangle into row (and, for very wide ranges, column) bands that each fit the cap. */
export function recalcBands(bounds: Bounds, cap = RECALC_CELL_CAP): Bounds[] {
  const width = bounds.endColumn - bounds.startColumn + 1
  const bands: Bounds[] = []
  const colStep = Math.min(width, cap)
  for (let c0 = bounds.startColumn; c0 <= bounds.endColumn; c0 += colStep) {
    const c1 = Math.min(bounds.endColumn, c0 + colStep - 1)
    const rowStep = Math.max(1, Math.floor(cap / (c1 - c0 + 1)))
    for (let r0 = bounds.startRow; r0 <= bounds.endRow; r0 += rowStep) {
      bands.push({
        startRow: r0,
        endRow: Math.min(bounds.endRow, r0 + rowStep - 1),
        startColumn: c0,
        endColumn: c1,
      })
    }
  }
  return bands
}

interface RecalcRangeResult {
  cells: RecalcCell[]
  stale?: RecalcCell[]
  staleSpillCells?: RecalcCell[]
  staleUnrefreshed?: RecalcCell[]
  auditSkipped?: RecalcAuditSkip
}

async function recalcRange(
  client: XlsxSidecarClient,
  path: string,
  sheet: string,
  bounds: Bounds,
  reportStale = false,
): Promise<RecalcRangeResult> {
  const result: RecalcRangeResult = { cells: [] }
  // one band per request: the recalc worker is single-flight
  for (const range of recalcBands(bounds)) {
    const r = (await client.recalcCells({
      path,
      edits: [],
      reads: [{ sheet, range }],
      // the audit compares against the caches a fresh import staged, so only
      // the first request of the sidecar process can carry it
      ...(reportStale && result.stale === undefined && !result.auditSkipped
        ? { reportStale: true }
        : {}),
    })) as RecalcResult
    result.cells.push(...r.cells)
    if (r.stale !== undefined) result.stale = r.stale
    if (r.staleSpillCells !== undefined) result.staleSpillCells = r.staleSpillCells
    if (r.staleUnrefreshed !== undefined) result.staleUnrefreshed = r.staleUnrefreshed
    if (r.auditSkipped) result.auditSkipped = r.auditSkipped
  }
  return result
}

/**
 * Whether the saved package carries any formula at all. Used only when the
 * engine is missing or failed: without it a value-only edit cannot know
 * whether dependent caches may be stale. JSZip is already the writer, so this
 * decompresses the worksheet parts rather than trusting a guess.
 */
async function workbookHasFormulas(buffer: Buffer): Promise<boolean> {
  const zip = await JSZip.loadAsync(buffer)
  for (const name of Object.keys(zip.files)) {
    if (!name.startsWith('xl/worksheets/') || !name.endsWith('.xml')) continue
    const part = zip.file(name)
    if (part && /<f[\s/>]/.test(await part.async('string'))) return true
  }
  return false
}

/** What the workbook engine computes for a range of the file on disk, keyed `row|column` (0-based). */
export async function computedValues(
  path: string,
  sheet: string,
  bounds: Bounds,
): Promise<Map<string, { value: Scalar; isError: boolean }>> {
  const out = new Map<string, { value: Scalar; isError: boolean }>()
  await withSidecar(async (client) => {
    const { cells } = await recalcRange(client, path, sheet, bounds)
    for (const cell of cells) {
      out.set(`${cell.row}|${cell.column}`, {
        value: cell.number ?? (cell.formatted === '' ? null : cell.formatted),
        isError: cell.isError === true,
      })
    }
  })
  return out
}

/** Multi-sheet plan for a fresh workbook whose blank already carries `first`. */
export function additionPlan(first: string, others: readonly string[]): SheetEditPlan | undefined {
  if (others.length === 0) return undefined
  return {
    renames: [],
    additions: others.map((name) => ({ name })),
    removals: [],
    order: [first, ...others],
  }
}
