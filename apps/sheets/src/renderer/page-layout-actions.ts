/**
 * Page Layout commands, header/footer, freeze journaling and PDF export.
 * Extracted from App.tsx; the App component passes a PageLayoutContext built
 * fresh per call so refs and state never go stale. Page-setup edits journal
 * per-sheet print settings; nothing renders in the grid (Univer has no
 * page-layout view), everything lands in the saved file.
 */
import { isMetafileMime, metafileToDataUrl } from '@genoffice/docx-engine/metafile'
import type {
  PrinterInfo,
  WorkbookExportPdfRequest,
  WorkbookExportPdfResult,
} from '../shared/desktop-api'
import type { FWorksheet } from '@univerjs/sheets/facade'
import type { WorkbookOperation } from '@genoffice/xlsx-gateway/domain/workbook-dsl'
import type { ApplyOutcome } from '@genoffice/xlsx-gateway/domain/workbook.types'

import { columnLabel } from '@genoffice/xlsx-gateway/domain/cell-address'
import {
  isSheetRemoved,
  journalSize,
  recordPageSetup,
  recordThemeColors,
  recordThemeFonts,
  type PageSetupJournalState,
} from './edit-journal'
import type { HeaderFooterResult } from './HeaderFooterDialog'
import { t } from './i18n/locale'
import { effectivePageBreaks } from './page-break-preview'
import { COLOR_SCHEMES, FONT_SCHEMES, rethemeStyles, THEME_PRESETS } from './themes'
import { lastEditsCalculated, settleFormulas } from './formula-settle'
import { startFullLoad, startSheetLoad } from './full-load'
import { fitsFullLoad, workbookCellCounts } from './load-budget'
import {
  ensureConditionalRules,
  ensureSheetFileState,
  loadVisibleRange,
  runPayloadWrapMeasuresNow,
  fullyLoadedSheetIds,
  sheetFullyLoaded,
} from './univer-sync'
import {
  layoutSheetPrint,
  PrintError,
  printRequestParts,
  wholePrintRequest,
  type HeaderFooterPictureImage,
  type PrintWorksheet,
  type SheetPrintDocument,
} from './print-html'
import {
  clampTitleRows,
  decodeMargins,
  resolveEffectivePageSetup,
  type EffectivePageSetup,
  type HeaderFooterPictureSlot,
} from './print-settings'
import { settleVisualNodes, snapshotPrintVisuals, type PrintVisualSnapshot } from './print-visuals'
import { cellFontFaceCss, withCanvasScopedFamilies } from './cell-font-fallback'
import {
  installedVisualFrames,
  rereadChartCells,
  type InstalledVisualFrame,
} from './WorkbookVisuals'
import type { LazyWorkbookState, UniverRuntime } from './univer-state'

const PAPER_NAMES: Record<string, string> = {
  1: 'Letter',
  3: 'Tabloid',
  5: 'Legal',
  7: 'Executive',
  8: 'A3',
  9: 'A4',
  11: 'A5',
}

/** The App refs/state the page-layout actions need; built fresh per call. */
export interface PageLayoutContext {
  univerRef: { readonly current: UniverRuntime | null }
  /// The App's live ref (not a snapshot): loadVisibleRange's staleness
  /// guards compare against `.current` after awaits.
  lazyWorkbookRef: { current: LazyWorkbookState | null }
  setMessage: (message: string) => void
  setPendingEdits: (count: number) => void
  /// Re-renders the Page Break Preview overlay when page geometry changed.
  refreshPageBreakPreview?: () => void
  /// Re-queues the floating visuals' install so a print right after load
  /// (headless export) finds their frames; optional for callers without visuals.
  requestVisualInstall?: () => void
  /// Page-setup edits run as set_page_setup ops through the shared executor.
  runOps: (
    ops: readonly WorkbookOperation[],
    successMessage?: string | null,
  ) => Promise<ApplyOutcome>
}

const PAGE_SETUP_OP_FIELDS = new Set([
  'orientation',
  'paperSize',
  'scale',
  'fitToWidth',
  'fitToHeight',
  'fitToPage',
  'margins',
  'printGridlines',
  'printHeadings',
  'printArea',
])

export function handlePageLayoutCommand(ctx: PageLayoutContext, rest: string): void {
  const runtime = ctx.univerRef.current
  const state = ctx.lazyWorkbookRef.current
  if (!runtime) return
  if (!state) {
    ctx.setMessage(t('appPageSetupNeedsFile'))
    return
  }
  const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
  const sheetId = worksheet?.getSheetId()
  if (!sheetId || isSheetRemoved(state.editJournal, sheetId)) return
  const recordDirect = (patch: PageSetupJournalState, note: string): void => {
    recordPageSetup(state.editJournal, sheetId, patch)
    ctx.setPendingEdits(journalSize(state.editJournal))
    ctx.setMessage(t('appPageSetupRecorded', { note }))
    ctx.refreshPageBreakPreview?.()
  }
  // Fields set_page_setup carries (fitToPage is derived by the executor);
  // breaks and print titles have no op yet and journal directly.
  const record = (patch: PageSetupJournalState, note: string): void => {
    if (!Object.keys(patch).every((key) => PAGE_SETUP_OP_FIELDS.has(key))) {
      recordDirect(patch, note)
      return
    }
    const op: WorkbookOperation = {
      op: 'set_page_setup',
      sheetId,
      ...(patch.orientation !== undefined ? { orientation: patch.orientation } : {}),
      ...(patch.paperSize !== undefined ? { paperSize: patch.paperSize } : {}),
      ...(patch.scale !== undefined ? { scale: patch.scale } : {}),
      ...(patch.fitToWidth !== undefined ? { fitToWidth: patch.fitToWidth } : {}),
      ...(patch.fitToHeight !== undefined ? { fitToHeight: patch.fitToHeight } : {}),
      ...(patch.margins !== undefined ? { margins: patch.margins } : {}),
      ...(patch.printGridlines !== undefined ? { printGridlines: patch.printGridlines } : {}),
      ...(patch.printHeadings !== undefined ? { printHeadings: patch.printHeadings } : {}),
      ...(patch.printArea !== undefined ? { printArea: patch.printArea } : {}),
    }
    void ctx
      .runOps([op], t('appPageSetupRecorded', { note }))
      .then((outcome) => outcome.ok && ctx.refreshPageBreakPreview?.())
  }
  const separator = rest.indexOf(':')
  const key = separator === -1 ? rest : rest.slice(0, separator)
  const value = separator === -1 ? '' : rest.slice(separator + 1)
  const prior = state.editJournal.pageSetup.get(sheetId) ?? {}
  switch (key) {
    case 'orientation':
      if (value !== 'portrait' && value !== 'landscape') return
      record(
        { orientation: value },
        value === 'portrait' ? t('appOrientationPortrait') : t('appOrientationLandscape'),
      )
      return
    case 'margins':
      if (value.startsWith('custom:')) {
        const margins = decodeMargins(value.slice('custom:'.length))
        if (margins) record({ margins }, t('appMarginsCustom'))
        return
      }
      if (value !== 'normal' && value !== 'wide' && value !== 'narrow') return
      record(
        { margins: value },
        t(
          value === 'normal'
            ? 'appMarginsNormal'
            : value === 'wide'
              ? 'appMarginsWide'
              : 'appMarginsNarrow',
        ),
      )
      return
    case 'paper': {
      const code = Number(value)
      if (!Number.isInteger(code) || code < 1 || code > 118) return
      record({ paperSize: code }, t('appPaperSizeNote', { name: PAPER_NAMES[value] ?? value }))
      return
    }
    case 'scale': {
      const scale = Number(value)
      if (!Number.isInteger(scale) || scale < 10 || scale > 400) return
      record({ scale, fitToPage: false }, t('appPrintScaleNote', { scale }))
      return
    }
    case 'fit-width':
    case 'fit-height': {
      const pages = Number(value)
      if (!Number.isInteger(pages) || pages < 0 || pages > 1_000) return
      // Excel treats the untouched other axis as Automatic (0) once
      // fit-to-page engages.
      const fitToWidth = key === 'fit-width' ? pages : (prior.fitToWidth ?? 0)
      const fitToHeight = key === 'fit-height' ? pages : (prior.fitToHeight ?? 0)
      const fitValue = pages === 0 ? t('appFitAutomatic') : t('appFitPages', { count: pages })
      record(
        { fitToWidth, fitToHeight, fitToPage: fitToWidth > 0 || fitToHeight > 0 },
        key === 'fit-width'
          ? t('appFitWidthNote', { value: fitValue })
          : t('appFitHeightNote', { value: fitValue }),
      )
      return
    }
    case 'fit': {
      const [width, height] = value.split(',').map(Number)
      if (!Number.isInteger(width) || !Number.isInteger(height)) return
      if (width === undefined || height === undefined || width < 0 || height < 0) return
      record(
        { fitToWidth: width, fitToHeight: height, fitToPage: width > 0 || height > 0 },
        t('appFitWidthNote', {
          value: width === 0 ? t('appFitAutomatic') : t('appFitPages', { count: width }),
        }),
      )
      return
    }
    case 'print-gridlines':
      record(
        { printGridlines: value === '1' },
        value === '1' ? t('appGridlinesWillPrint') : t('appGridlinesWontPrint'),
      )
      return
    case 'print-headings':
      record(
        { printHeadings: value === '1' },
        value === '1' ? t('appHeadingsWillPrint') : t('appHeadingsWontPrint'),
      )
      return
    case 'print-area': {
      if (value === 'clear') {
        record({ printArea: null }, t('appPrintAreaCleared'))
        return
      }
      const range = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!range) {
        ctx.setMessage(t('appSelectPrintRange'))
        return
      }
      const startColumn = range.getColumn()
      const startRow = range.getRow()
      const area =
        `${columnLabel(startColumn)}${startRow + 1}` +
        `:${columnLabel(startColumn + range.getWidth() - 1)}${startRow + range.getHeight()}`
      record({ printArea: area }, t('appPrintAreaNote', { area }))
      return
    }
    case 'theme':
    case 'theme-colors':
    case 'theme-fonts': {
      if (!state.file.themeColors || (key === 'theme-fonts' && !state.file.themeFonts)) {
        ctx.setMessage(t('appThemeNeedsThemePart'))
        return
      }
      const colors =
        key === 'theme-fonts' ? undefined : COLOR_SCHEMES.find((entry) => entry.id === value)
      // A theme without a rewritable fontScheme keeps its fonts: journaling
      // one would poison every subsequent save.
      const fonts =
        key === 'theme-colors' || !state.file.themeFonts
          ? undefined
          : key === 'theme'
            ? THEME_PRESETS.find((entry) => entry.id === value)?.fonts
            : FONT_SCHEMES.find((entry) => entry.id === value)
      if (colors === undefined && fonts === undefined) return
      if (colors !== undefined) {
        recordThemeColors(state.editJournal, colors.name, colors.values)
        state.file.themeColors = [...colors.values]
      }
      if (fonts !== undefined) {
        recordThemeFonts(state.editJournal, fonts.name, fonts.major, fonts.minor)
        state.file.themeFonts = { major: fonts.major, minor: fonts.minor }
      }
      // Live re-resolution: styles carrying theme provenance recolor now;
      // charts/CF colors follow on the save's reopen (which reparses the
      // rewritten theme part).
      state.file.styles = rethemeStyles(
        state.file.styles,
        state.file.themeColors,
        state.file.themeFonts ?? null,
      )
      for (const loadedSheetId of [...state.loadedRanges.keys()]) {
        state.loadedRanges.delete(loadedSheetId)
        state.appliedRowKeys.delete(loadedSheetId)
      }
      ctx.setPendingEdits(journalSize(state.editJournal))
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
      if (active) {
        // Silent repaint: this reload only re-applies the re-themed styles;
        // its async streaming progress would otherwise land after (and wipe)
        // the theme confirmation below.
        void loadVisibleRange(runtime, ctx.lazyWorkbookRef, active, () => undefined)
      }
      ctx.setMessage(t('appThemeApplied', { name: (colors ?? fonts)?.name ?? value }))
      return
    }
    case 'breaks': {
      if (value !== 'insert' && value !== 'remove' && value !== 'reset') return
      const current = effectivePageBreaks(state, sheetId)
      if (current === null) {
        ctx.setMessage(t('appBreaksNeedIndexed'))
        return
      }
      if (value === 'reset') {
        record({ rowBreaks: [], colBreaks: [] }, t('appBreaksReset'))
        return
      }
      const range = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!range || !worksheet) {
        ctx.setMessage(t('appBreaksNeedCell'))
        return
      }
      const row = range.getRow()
      const column = range.getColumn()
      // Excel: a full-row selection places only the horizontal break, a
      // full-column selection only the vertical one; a cell places both.
      const fullRow = range.getWidth() >= worksheet.getMaxColumns()
      const fullColumn = range.getHeight() >= worksheet.getMaxRows()
      const wantRow = !fullColumn && row > 0
      const wantColumn = !fullRow && column > 0
      if (value === 'insert') {
        if (!wantRow && !wantColumn) {
          ctx.setMessage(t('appBreaksNeedCell'))
          return
        }
        const rowBreaks = wantRow
          ? [...new Set([...current.rowBreaks, row])].sort((a, b) => a - b)
          : current.rowBreaks
        const colBreaks = wantColumn
          ? [...new Set([...current.colBreaks, column])].sort((a, b) => a - b)
          : current.colBreaks
        record({ rowBreaks, colBreaks }, t('appBreakInserted'))
        return
      }
      const rowBreaks = current.rowBreaks.filter((id) => !(wantRow && id === row))
      const colBreaks = current.colBreaks.filter((id) => !(wantColumn && id === column))
      if (
        rowBreaks.length === current.rowBreaks.length &&
        colBreaks.length === current.colBreaks.length
      ) {
        ctx.setMessage(t('appBreakNoneHere'))
        return
      }
      record({ rowBreaks, colBreaks }, t('appBreakRemoved'))
      return
    }
    case 'print-titles': {
      if (value === 'clear') {
        record({ printTitles: null }, t('appPrintTitlesCleared'))
        return
      }
      if (value === 'first-row') {
        record({ printTitles: '1:1' }, t('appRow1Repeats'))
        return
      }
      const range = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!range) {
        ctx.setMessage(t('appSelectRepeatRows'))
        return
      }
      const start = range.getRow() + 1
      // Cap at the layout's 21 title rows so a tall selection still repeats
      // its top rows instead of being dropped downstream as an over-cap span.
      const rows = clampTitleRows(start, range.getRow() + range.getHeight())
      record({ printTitles: rows }, t('appRowsRepeat', { rows }))
      return
    }
    default:
      return
  }
}

/// Insert → Header & Footer OK: journals the printed header/footer of the
/// active sheet; the save writes the worksheet's <headerFooter> element.
export function handleApplyHeaderFooter(
  ctx: PageLayoutContext,
  result: HeaderFooterResult,
): string | null {
  const state = ctx.lazyWorkbookRef.current
  if (!state) return t('appHfNeedsFile')
  const sheetId = ctx.univerRef.current?.univerAPI
    .getActiveWorkbook()
    ?.getActiveSheet()
    ?.getSheetId()
  if (!sheetId || isSheetRemoved(state.editJournal, sheetId)) {
    return t('appActiveSheetUnavailable')
  }
  recordPageSetup(state.editJournal, sheetId, { header: result.header, footer: result.footer })
  ctx.setPendingEdits(journalSize(state.editJournal))
  ctx.setMessage(t('appHfUpdated'))
  return null
}

/// The conditional formats of `sheets`, ready to be read from their cells. Once for all sheets of
/// a job: the waits are the same for one sheet and for a hundred.
async function settleHighlights(
  ctx: PageLayoutContext,
  state: LazyWorkbookState | null,
  sheets: readonly FWorksheet[],
): Promise<void> {
  if (state) {
    for (const sheet of sheets) await ensureConditionalRules(state, sheet, ctx.lazyWorkbookRef)
  }
  const rules = sheets.flatMap((sheet) => sheet.getConditionalFormattingRules())
  if (rules.length === 0) return
  // a rule written as a formula (=$B1>30) is calculated by the formula engine once it is
  // installed; until that has ended no cell matches it
  if (rules.some(({ rule }) => 'subType' in rule && rule.subType === 'formula')) {
    await lastEditsCalculated(ctx.univerRef.current)
  }
  // Univer refreshes the highlights in batches of 100 ms after a cell or a rule changed. An
  // export that follows the load closely read the cells before that and printed them without
  // their fill. The batch's timer is already running here, so a longer one started now always
  // ends after it, also on a busy computer.
  await new Promise((resolve) => setTimeout(resolve, CF_REFRESH_MS))
}

/// One sheet laid out as print pages with its Page Layout settings, the
/// dialog's unsaved overrides on top; `selection` prints that range instead
/// of the print area.
async function sheetPrintDocument(
  ctx: PageLayoutContext,
  state: LazyWorkbookState | null,
  worksheet: FWorksheet,
  overrides: PageSetupJournalState,
  selection: string | null,
  now: Date,
  /// Only the active sheet has installed float DOM to snapshot.
  withVisuals: boolean,
): Promise<SheetPrintDocument> {
  const sheetId = worksheet.getSheetId()
  // A sheet the viewport never visited has no captured file state, so its
  // page setup (and manual breaks) would print with the defaults instead of
  // the file's. Index it on demand; when that does not finish in time, the
  // defaults print as before.
  if (state) await ensureSheetFileState(state, sheetId, ctx.lazyWorkbookRef)
  const journal = { ...(state?.editJournal.pageSetup.get(sheetId) ?? {}), ...overrides }
  const fileSetup = state?.sheetFilePageSetups.get(sheetId) ?? null
  const fileSheet = state?.file.sheets.find((sheet) => sheet.id === sheetId)
  const setup = resolveEffectivePageSetup(
    journal,
    fileSetup,
    {
      ...(fileSheet?.printArea === undefined ? {} : { printArea: fileSheet.printArea }),
      ...(fileSheet?.printTitles === undefined ? {} : { printTitles: fileSheet.printTitles }),
    },
    state?.editJournal.structuralOps.get(sheetId) ?? [],
  )
  const baseName = (state?.file.name ?? 'Book1').replace(/\.[^.]+$/, '')
  const pictures = state
    ? await loadHeaderFooterPictures(state.file.sessionId, setup.headerFooterPictures)
    : new Map<string, HeaderFooterPictureImage>()
  const frames = withVisuals ? await settledVisualFrames(ctx, state, sheetId) : []
  return layoutSheetPrint(
    worksheet as unknown as PrintWorksheet,
    setup,
    baseName,
    worksheet.getSheetName(),
    pictures,
    withCellFonts(snapshotPrintVisuals(document, frames)),
    {
      breaks: state ? effectivePageBreaks(state, sheetId) : null,
      selection,
      now,
      measureTextPt: printTextMeasure(),
    },
  )
}

function withCellFonts(snapshot: PrintVisualSnapshot): PrintVisualSnapshot {
  const fonts = cellFontFaceCss(document)
  return fonts ? { ...snapshot, css: `${fonts}\n${snapshot.css}` } : snapshot
}

let measureContext: CanvasRenderingContext2D | null | undefined

function printTextMeasure(): ((text: string, font: string) => number) | undefined {
  measureContext ??= document.createElement('canvas').getContext('2d')
  const context = measureContext
  if (!context) return undefined
  return (text, font) => {
    context.font = withCanvasScopedFamilies(font)
    return context.measureText(text).width * 0.75
  }
}

/// Longer than the 100 ms batch of Univer's ConditionalFormattingViewModel.markRuleDirty.
const CF_REFRESH_MS = 120

export type PrintRange = 'active' | 'workbook' | 'selection'

export interface PrintJob {
  readonly documents: readonly SheetPrintDocument[]
  readonly fileName: string
  readonly pageCount: number
}

export interface PrintOutputSettings {
  readonly deviceName: string | null
  readonly copies: number
  readonly collate: boolean
  /// Which sides of the sheet carry the job; null = the printer's default.
  readonly duplex: 'simplex' | 'longEdge' | 'shortEdge' | null
  /// 1-based inclusive job page range; null prints every page.
  readonly pages: { readonly from: number; readonly to: number } | null
}

/// What the Print dialog needs from the App; built fresh per open.
export interface PrintPreviewHost {
  readonly setup: EffectivePageSetup
  readonly marginsPreset: 'normal' | 'wide' | 'narrow' | 'custom'
  /// Whether the custom margins were set this session rather than read from the file.
  readonly customMarginsFromSession: boolean
  readonly hasSelection: boolean
  readonly sheetCount: number
  buildJob(range: PrintRange, overrides: PageSetupJournalState): Promise<PrintJob>
  listPrinters(): Promise<PrinterInfo[]>
  /// Resolve with the status message to show.
  print(job: PrintJob, output: PrintOutputSettings): Promise<string>
  exportPdf(job: PrintJob, pages: PrintOutputSettings['pages']): Promise<string>
  /// Persists one dialog setting as a Page Layout command (`orientation:landscape`).
  applySetting(rest: string): void
  setMessage(message: string): void
}

/// null (after a status message) when the workbook is not ready to print.
export function createPrintPreviewHost(ctx: PageLayoutContext): PrintPreviewHost | null {
  const runtime = ctx.univerRef.current
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  if (!runtime || !workbook || !worksheet) {
    ctx.setMessage(t('appActiveSheetUnavailable'))
    return null
  }
  const state = ctx.lazyWorkbookRef.current
  const sheetId = worksheet.getSheetId()
  if (state && !sheetFullyLoaded(state, sheetId)) {
    ctx.setMessage(t('appPrintNeedsFullLoad'))
    return null
  }
  const journal = state?.editJournal.pageSetup.get(sheetId) ?? {}
  const fileSetup = state?.sheetFilePageSetups.get(sheetId) ?? null
  const fileSheet = state?.file.sheets.find((sheet) => sheet.id === sheetId)
  const setup = resolveEffectivePageSetup(
    journal,
    fileSetup,
    {
      ...(fileSheet?.printArea === undefined ? {} : { printArea: fileSheet.printArea }),
      ...(fileSheet?.printTitles === undefined ? {} : { printTitles: fileSheet.printTitles }),
    },
    state?.editJournal.structuralOps.get(sheetId) ?? [],
  )
  const activeRange = workbook.getActiveRange()
  const hasSelection =
    activeRange !== null && (activeRange.getWidth() > 1 || activeRange.getHeight() > 1)
  const selectionA1 = (): string | null => {
    const range = workbook.getActiveRange()
    if (!range) return null
    const startColumn = range.getColumn()
    const startRow = range.getRow()
    return (
      `${columnLabel(startColumn)}${startRow + 1}` +
      `:${columnLabel(startColumn + range.getWidth() - 1)}${startRow + range.getHeight()}`
    )
  }
  const printableSheets = () =>
    workbook
      .getSheets()
      .filter(
        (sheet) =>
          !sheet.isSheetHidden() &&
          !(state && isSheetRemoved(state.editJournal, sheet.getSheetId())),
      )
  const baseName = (state?.file.name ?? 'Book1').replace(/\.[^.]+$/, '')
  const include = (pages: PrintOutputSettings['pages']) =>
    pages === null ? undefined : (page: number) => page >= pages.from && page <= pages.to
  return {
    setup,
    marginsPreset:
      typeof journal.margins === 'string'
        ? journal.margins
        : journal.margins !== undefined || fileSetup?.margins !== undefined
          ? 'custom'
          : 'normal',
    customMarginsFromSession: typeof journal.margins === 'object',
    hasSelection,
    sheetCount: printableSheets().length,
    async buildJob(range, overrides) {
      // The dialog opened on the active sheet alone; the others load when
      // the whole workbook is asked for.
      if (range === 'workbook' && state && !state.flags.preloadComplete) {
        let reason = t('appPrintFailed')
        const loaded = await loadWorkbookForPrint(
          { ...ctx, setMessage: (message) => (reason = message) },
          state,
          { notLoaded: t('appPrintNeedsFullLoad'), failed: t('appPrintFailed') },
        )
        if (!loaded) throw new PrintError(reason)
        await settleFormulas(ctx.univerRef.current)
        runPayloadWrapMeasuresNow()
      }
      const now = new Date()
      const sheets = range === 'workbook' ? printableSheets() : [worksheet]
      await settleHighlights(ctx, state, sheets)
      const documents: SheetPrintDocument[] = []
      for (const sheet of sheets) {
        const isActive = sheet.getSheetId() === sheetId
        documents.push(
          await sheetPrintDocument(
            ctx,
            state,
            sheet,
            isActive ? overrides : {},
            range === 'selection' ? selectionA1() : null,
            now,
            isActive,
          ),
        )
      }
      const pageCount = documents.reduce((sum, document) => sum + document.pages.length, 0)
      if (pageCount === 0) throw new PrintError(t('appPrintNothing'))
      return { documents, fileName: `${baseName}.pdf`, pageCount }
    },
    listPrinters: () => window.desktopApi.listPrinters(),
    async print(job, output) {
      const request = wholePrintRequest(job.documents, job.fileName, include(output.pages))
      const result = await window.desktopApi.printWorkbook({
        ...request,
        ...(output.deviceName === null ? {} : { deviceName: output.deviceName }),
        copies: output.copies,
        collate: output.collate,
        ...(output.duplex === null ? {} : { duplex: output.duplex }),
      })
      if (result.ok) return t('appPrintSent')
      return result.error === undefined ? t('appPrintCanceled') : t('appPrintFailed')
    },
    async exportPdf(job, pages) {
      const result = await sendExportParts(
        printRequestParts(job.documents, job.fileName, undefined, include(pages)),
      )
      return result.canceled ? t('appPdfCanceled') : t('appPdfExported', { path: result.path })
    },
    applySetting: (rest) => handlePageLayoutCommand(ctx, rest),
    setMessage: ctx.setMessage,
  }
}

const FULL_LOAD_TIMEOUT_MS = 180_000

/// Print and PDF export lay out every cell of what they print, so a streamed
/// workbook loads it first instead of refusing and leaving the user to wait
/// and retry: the one sheet named by `sheetId` (genoffice#3317: a workbook of
/// 220 sheets took its whole load before the dialog showed the active one),
/// or the whole workbook, the same load as the Load-all prompt, joined if one
/// already runs. `notLoaded` is the status shown while it runs. False (after
/// a status message) when that is too large to load, the load failed or
/// timed out, or the user switched workbooks meanwhile.
async function loadWorkbookForPrint(
  ctx: PageLayoutContext,
  state: LazyWorkbookState,
  messages: { readonly notLoaded: string; readonly failed: string },
  sheetId?: string,
): Promise<boolean> {
  if (state.flags.preloadComplete) return true
  // live formulas calculate across sheets, and a copied sheet streams its
  // source's cells: both load the workbook whole
  const only =
    state.formulaMode || (sheetId !== undefined && state.streamAliases.has(sheetId))
      ? undefined
      : sheetId
  const ready = (): boolean =>
    only === undefined ? state.flags.preloadComplete : sheetFullyLoaded(state, only)
  if (ready()) return true
  // sheets loaded one by one stay in the model: together they keep to the
  // budget the whole workbook would have
  const held = only === undefined ? null : new Set([only, ...fullyLoadedSheetIds(state)])
  const counted = held ? state.file.sheets.filter((sheet) => held.has(sheet.id)) : state.file.sheets
  if (!fitsFullLoad(workbookCellCounts(counted))) {
    ctx.setMessage(t('appPrintWorkbookTooLarge'))
    return false
  }
  const runtime = ctx.univerRef.current
  if (!runtime) {
    ctx.setMessage(messages.failed)
    return false
  }
  ctx.setMessage(messages.notLoaded)
  let timer: ReturnType<typeof setTimeout> | undefined
  const timeout = new Promise<'timeout'>((resolve) => {
    timer = setTimeout(() => resolve('timeout'), FULL_LOAD_TIMEOUT_MS)
  })
  const load =
    only === undefined
      ? startFullLoad(runtime, ctx.lazyWorkbookRef, ctx.setMessage)
      : startSheetLoad(runtime, ctx.lazyWorkbookRef, only, ctx.setMessage)
  const settled = load.then(
    () => 'settled' as const,
    () => 'failed' as const,
  )
  const outcome = await Promise.race([settled, timeout]).finally(() => clearTimeout(timer))
  // The workbook was replaced: whatever replaced it owns the status line.
  if (ctx.lazyWorkbookRef.current !== state) return false
  if (outcome !== 'settled' || !ready()) {
    ctx.setMessage(messages.failed)
    return false
  }
  return true
}

/// File → Print: loads a streamed workbook and settles its formulas first,
/// then opens the Print dialog's host; null (after a status message) when it
/// cannot be opened.
export async function openPrintPreviewHost(
  ctx: PageLayoutContext,
): Promise<PrintPreviewHost | null> {
  const state = ctx.lazyWorkbookRef.current
  const activeSheet = () => ctx.univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
  const messages = { notLoaded: t('appPrintNeedsFullLoad'), failed: t('appPrintFailed') }
  // The dialog opens on the sheet that is active once everything awaited has
  // landed, so a sheet switched to meanwhile is loaded in its turn.
  for (;;) {
    if (state && !state.flags.preloadComplete) {
      const sheetId = activeSheet()?.getSheetId()
      if (sheetId === undefined) {
        ctx.setMessage(t('appActiveSheetUnavailable'))
        return null
      }
      if (!(await loadWorkbookForPrint(ctx, state, messages, sheetId))) return null
      if (ctx.lazyWorkbookRef.current !== state) return null
    }
    await settleFormulas(ctx.univerRef.current)
    runPayloadWrapMeasuresNow()
    if (ctx.lazyWorkbookRef.current !== state) return null
    const current = activeSheet()?.getSheetId()
    if (!state || current === undefined || sheetFullyLoaded(state, current)) break
  }
  return createPrintPreviewHost(ctx)
}

/// The laid-out sheets an export prints, and the PDF's suggested name.
interface ExportPdfJob {
  readonly documents: readonly SheetPrintDocument[]
  readonly fileName: string
}

/// The active sheet laid out with its Page Layout settings, or null (after a
/// status message) when the workbook is not ready for it.
async function activeSheetPrintPayload(
  ctx: PageLayoutContext,
  messages: { readonly notLoaded: string; readonly preparing: string; readonly failed: string },
): Promise<ExportPdfJob | null> {
  const activeSheet = () => ctx.univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
  if (!activeSheet()) {
    ctx.setMessage(t('appActiveSheetUnavailable'))
    return null
  }
  const state = ctx.lazyWorkbookRef.current
  // The sheet exported is the one active once the load and the formula pass
  // have landed, so a sheet switched to meanwhile is loaded in its turn.
  let worksheet = activeSheet()
  for (;;) {
    if (state && !(await loadWorkbookForPrint(ctx, state, messages, worksheet?.getSheetId()))) {
      return null
    }
    await settleFormulas(ctx.univerRef.current)
    runPayloadWrapMeasuresNow()
    worksheet = activeSheet()
    if (!worksheet) {
      ctx.setMessage(t('appActiveSheetUnavailable'))
      return null
    }
    if (ctx.lazyWorkbookRef.current !== state) return null
    if (!state || sheetFullyLoaded(state, worksheet.getSheetId())) break
  }

  ctx.setMessage(messages.preparing)
  const sheetId = worksheet.getSheetId()
  await settleHighlights(ctx, state, [worksheet])
  const document = await sheetPrintDocument(ctx, state, worksheet, {}, null, new Date(), true)
  if (ctx.lazyWorkbookRef.current !== state || activeSheet()?.getSheetId() !== sheetId) return null
  return { documents: [document], fileName: `${document.fileName}.pdf` }
}

/// Every visible, non-removed sheet laid out in order: the headless export's
/// PDF stands for the whole file, so a chart or table on any other sheet must
/// print too. Each sheet is made active before its layout — floating visuals
/// install for the active sheet only — and the originally active sheet is
/// restored afterwards.
async function workbookPrintPayload(
  ctx: PageLayoutContext,
  messages: { readonly notLoaded: string; readonly preparing: string; readonly failed: string },
): Promise<ExportPdfJob | null> {
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  if (!workbook?.getActiveSheet()) {
    ctx.setMessage(t('appActiveSheetUnavailable'))
    return null
  }
  const state = ctx.lazyWorkbookRef.current
  if (state && !(await loadWorkbookForPrint(ctx, state, messages))) return null

  // The load awaited: take the workbook again, it may have changed meanwhile.
  const current = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  if (!current?.getActiveSheet()) {
    ctx.setMessage(t('appActiveSheetUnavailable'))
    return null
  }
  if (ctx.lazyWorkbookRef.current !== state) return null

  ctx.setMessage(messages.preparing)
  await settleFormulas(ctx.univerRef.current)
  runPayloadWrapMeasuresNow()

  const activeId = current.getActiveSheet()?.getSheetId()
  const sheets = current
    .getSheets()
    .filter(
      (sheet) =>
        !sheet.isSheetHidden() && !(state && isSheetRemoved(state.editJournal, sheet.getSheetId())),
    )
  await settleHighlights(ctx, state, sheets)
  const now = new Date()
  const documents: SheetPrintDocument[] = []
  for (const sheet of sheets) {
    if (sheet.getSheetId() !== activeId) sheet.activate()
    if (ctx.lazyWorkbookRef.current !== state) return null
    documents.push(await sheetPrintDocument(ctx, state, sheet, {}, null, now, true))
  }
  if (activeId !== undefined) current.getSheetBySheetId(activeId)?.activate()
  const baseName = (state?.file.name ?? 'Book1').replace(/\.[^.]+$/, '')
  return { documents, fileName: `${baseName}.pdf` }
}

/// Sends an export to the main process, part by part when it is in several: the first part
/// opens the save dialog (or takes `outPath`), the last one writes the joined PDF.
async function sendExportParts(
  parts: readonly WorkbookExportPdfRequest[],
  outPath?: string,
): Promise<WorkbookExportPdfResult> {
  const id = parts.length > 1 ? crypto.randomUUID() : ''
  let result: WorkbookExportPdfResult = { canceled: true }
  for (const [index, request] of parts.entries()) {
    result = await window.desktopApi.exportPdf({
      ...request,
      ...(outPath ? { outPath } : {}),
      ...(parts.length > 1 ? { part: { id, index, count: parts.length } } : {}),
    })
    if (result.canceled) break
  }
  return result
}

/// Lays the active sheet out as HTML with its Page Layout settings and asks
/// the main process to render the PDF (hidden window + save dialog).
/// `outPath` (headless export only) skips the dialog and prints every visible
/// sheet after the formula engine has settled; resolves true when a PDF was
/// written.
export async function handleExportPdf(ctx: PageLayoutContext, outPath?: string): Promise<boolean> {
  try {
    const messages = {
      notLoaded: t('appPdfNeedsFullLoad'),
      preparing: t('appPdfRendering'),
      failed: t('appPdfExportFailed'),
    }
    const payload = outPath
      ? await workbookPrintPayload(ctx, messages)
      : await activeSheetPrintPayload(ctx, messages)
    if (!payload) return false
    const result = await sendExportParts(
      printRequestParts(payload.documents, payload.fileName),
      outPath,
    )
    ctx.setMessage(
      result.canceled ? t('appPdfCanceled') : t('appPdfExported', { path: result.path }),
    )
    return !result.canceled
  } catch (error: unknown) {
    ctx.setMessage(error instanceof Error ? error.message : t('appPdfExportFailed'))
    return false
  }
}

/// The floating visuals of the sheet with their float DOM laid out. Install
/// runs on a timer after load and after viewport changes, so an export that
/// follows the load closely (headless) asks for it and waits for the frames
/// of every visual that is not deleted; visuals without a frame never
/// install, hence the timeout.
async function settledVisualFrames(
  ctx: PageLayoutContext,
  state: LazyWorkbookState | null,
  sheetId: string,
): Promise<readonly InstalledVisualFrame[]> {
  const expected = state
    ? [...state.file.visuals, ...state.editJournal.visualAdds].filter(
        (visual) =>
          visual.sheetId === sheetId && !state.editJournal.visualEdits.get(visual.id)?.remove,
      ).length
    : 0
  if (expected === 0) return []
  if (installedVisualFrames(sheetId).length < expected) {
    ctx.requestVisualInstall?.()
    const deadline = Date.now() + 3000
    while (Date.now() < deadline && installedVisualFrames(sheetId).length < expected) {
      await new Promise((resolve) => setTimeout(resolve, 60))
    }
  }
  const frames = installedVisualFrames(sheetId)
  // The caller settled the formulas, however long that took: a chart that
  // read its cells before then reads them again, and a tick lets it say so.
  rereadChartCells()
  await new Promise((resolve) => setTimeout(resolve, 0))
  await settleVisualNodes(document, frames)
  return frames
}

/// Fetches the file's `&G` header/footer pictures as data URLs, keyed by
/// VML slot. Metafiles rasterize to PNG (Chromium cannot paint EMF/WMF); a
/// picture that fails to load is left out — its `&G` then prints nothing,
/// which is also what Excel shows for a slot without a picture.
async function loadHeaderFooterPictures(
  sessionId: string,
  slots: readonly HeaderFooterPictureSlot[],
): Promise<Map<string, HeaderFooterPictureImage>> {
  const pictures = new Map<string, HeaderFooterPictureImage>()
  await Promise.all(
    slots.map(async (slot) => {
      try {
        const media = await window.desktopApi.readWorkbookMedia({ sessionId, visualId: slot.id })
        const dataUrl = isMetafileMime(media.mediaType)
          ? await metafileToDataUrl(base64ToBytes(media.base64), media.mediaType)
          : `data:${media.mediaType};base64,${media.base64}`
        if (dataUrl) {
          pictures.set(slot.position, { dataUrl, widthPt: slot.widthPt, heightPt: slot.heightPt })
        }
      } catch (reason: unknown) {
        console.warn(`header/footer picture unavailable (${slot.position})`, reason)
      }
    }),
  )
  return pictures
}

function base64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64)
  const bytes = new Uint8Array(binary.length)
  for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index)
  return bytes
}
