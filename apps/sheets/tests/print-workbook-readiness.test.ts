// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import {
  handleExportPdf,
  openPrintPreviewHost,
  type PageLayoutContext,
} from '../src/renderer/page-layout-actions'
import { createEditJournal } from '../src/renderer/edit-journal'
import { startFullLoad } from '../src/renderer/full-load'
import { workbookCellCounts } from '../src/renderer/load-budget'
import { setModuleLang } from '../src/renderer/i18n/locale'
import { fullLoadGate } from '../src/renderer/reorder-gate'
import type { LazyWorkbookState, UniverRuntime } from '../src/renderer/univer-state'
import { preloadEntireWorkbook } from '../src/renderer/univer-sync'

/// Sheets the fake preload loaded on their own.
const loadedSheets = vi.hoisted(() => new Set<string>())

vi.mock('../src/renderer/univer-sync', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../src/renderer/univer-sync')>()
  return {
    ...actual,
    preloadEntireWorkbook: vi.fn(),
    sheetFullyLoaded: (state: LazyWorkbookState, sheetId: string) =>
      state.flags.preloadComplete || loadedSheets.has(sheetId),
    fullyLoadedSheetIds: () => [...loadedSheets],
  }
})

type FileSheet = LazyWorkbookState['file']['sheets'][number]

/// A complete WorkbookRangeResult for a sheet whose file state was never
/// captured: the print paths answer ensureSheetFileState's read with it.
function fileStateResult(pageSetup: unknown = null, indexingComplete = true) {
  return {
    cells: [],
    rows: [],
    indexingComplete,
    indexedThroughRow: 1,
    sheetProtection: null,
    rowBreaks: [],
    colBreaks: [],
    pageSetup,
    protectedRanges: [],
  }
}

/// Behaves like the real preloadEntireWorkbook as far as the callers can see:
/// flags the workbook running, finishes after `ms`, then flags it complete,
/// or only the one sheet it was asked for.
function fakePreload(ms: number) {
  vi.mocked(preloadEntireWorkbook).mockImplementation(async (_runtime, ref, _message, only) => {
    const state = ref.current
    if (!state) return
    state.flags.preloadRunning = true
    await new Promise((resolve) => setTimeout(resolve, ms))
    state.flags.preloadRunning = false
    if (only === undefined) state.flags.preloadComplete = true
    else loadedSheets.add(only)
  })
}

describe('print and PDF workbook readiness coordination', () => {
  let messages: string[] = []
  let activeSheetId = 'sheet-1'
  let printWorkbookMock: ReturnType<typeof vi.fn>
  let exportPdfMock: ReturnType<typeof vi.fn>

  beforeEach(() => {
    vi.mocked(preloadEntireWorkbook).mockReset()
    loadedSheets.clear()
    activeSheetId = 'sheet-1'
    setModuleLang('en')
    messages = []
    printWorkbookMock = vi.fn().mockResolvedValue({ ok: true })
    exportPdfMock = vi.fn().mockResolvedValue({ canceled: false, path: 'D:/test.pdf' })

    vi.stubGlobal('window', {
      desktopApi: {
        printWorkbook: printWorkbookMock,
        exportPdf: exportPdfMock,
        readWorkbookRange: vi.fn().mockResolvedValue(fileStateResult()),
      },
    })
  })

  afterEach(() => {
    vi.useRealTimers()
  })

  function sheet(overrides: Partial<FileSheet> = {}): FileSheet {
    return {
      id: 'sheet-1',
      name: 'Sheet1',
      rowCount: 10,
      columnCount: 10,
      ...overrides,
    } as FileSheet
  }

  function createMockState(
    sheets: readonly FileSheet[] = [sheet()],
    preloadRunning = false,
  ): LazyWorkbookState {
    return {
      file: { name: 'test.xlsx', sessionId: 'session-123', sheets, visuals: [] },
      flags: { preloadComplete: false, preloadRunning },
      editJournal: createEditJournal(),
      sheetFilePageSetups: new Map(),
      sheetPageBreaks: new Map(),
      sheetProtections: new Map(),
      sheetProtectedRanges: new Map(),
      streamAliases: new Map(),
      decorationsPendingSheets: new Set(),
      appliedCfSheets: new Set(),
    } as unknown as LazyWorkbookState
  }

  function createMockContext(state: LazyWorkbookState | null): PageLayoutContext {
    const worksheet = {
      getSheetId: () => activeSheetId,
      getSheetName: () => 'Sheet1',
      getConditionalFormattingRules: () => [],
      getLastRow: () => 1,
      getLastColumn: () => 1,
      getRowHeight: () => 20,
      getColumnWidth: () => 100,
      getMergedRanges: () => [],
      getRange: () => ({
        getValues: () => [['A1']],
        getDisplayValues: () => [['A1']],
        getCellStyleData: () => null,
      }),
      getMaxRows: () => 10,
      getMaxColumns: () => 10,
      isSheetHidden: () => false,
    }
    const workbook = {
      getActiveSheet: () => worksheet,
      getActiveRange: () => null,
      getSheets: () => [worksheet],
      getSheetBySheetId: () => worksheet,
      getSnapshot: () => ({ sheets: {} }),
    }
    const runtime = {
      univerAPI: { getActiveWorkbook: () => workbook },
    } as unknown as UniverRuntime

    return {
      univerRef: { current: runtime },
      lazyWorkbookRef: { current: state },
      setMessage: (message) => {
        messages.push(message)
      },
      setPendingEdits: vi.fn(),
      requestVisualInstall: vi.fn(),
      runOps: () => Promise.reject(new Error('page layout ops are not used here')),
    }
  }

  it('PDF export of a streamed workbook preloads it first and exports', async () => {
    const state = createMockState()
    const ctx = createMockContext(state)
    fakePreload(10)

    expect(await handleExportPdf(ctx)).toBe(true)
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(1)
    expect(exportPdfMock).toHaveBeenCalledTimes(1)
    expect(messages).toContain(
      'PDF export needs the fully loaded workbook — wait for loading to finish.',
    )
    expect(messages).toContain('Exported D:/test.pdf.')
  })

  it('Print of a streamed workbook preloads it first and opens the dialog host', async () => {
    const state = createMockState()
    const ctx = createMockContext(state)
    fakePreload(10)

    const host = await openPrintPreviewHost(ctx)
    expect(host).not.toBeNull()
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(1)
    expect(loadedSheets.has('sheet-1')).toBe(true)
  })

  it('opens the Print dialog at once for a fully loaded workbook', async () => {
    const state = createMockState()
    state.flags.preloadComplete = true

    expect(await openPrintPreviewHost(createMockContext(state))).not.toBeNull()
    expect(preloadEntireWorkbook).not.toHaveBeenCalled()
  })

  it('joins a load the user already started instead of starting a second one', async () => {
    const state = createMockState()
    const ctx = createMockContext(state)
    fakePreload(20)
    const userLoad = startFullLoad(ctx.univerRef.current!, ctx.lazyWorkbookRef, () => undefined)

    expect(await handleExportPdf(ctx)).toBe(true)
    await userLoad
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(1)
    expect(exportPdfMock).toHaveBeenCalledTimes(1)
  })

  it('a Load-all click during a print-triggered load runs after it, not beside it', async () => {
    const state = createMockState()
    const ctx = createMockContext(state)
    fakePreload(20)

    const pdf = handleExportPdf(ctx)
    expect(state.flags.preloadRunning).toBe(true)
    const userLoad = startFullLoad(ctx.univerRef.current!, ctx.lazyWorkbookRef, () => undefined)
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(1)

    expect(await pdf).toBe(true)
    await userLoad
    expect(vi.mocked(preloadEntireWorkbook).mock.calls.map((call) => call[3])).toEqual([
      'sheet-1',
      undefined,
    ])
    expect(state.flags.preloadComplete).toBe(true)
  })

  it('Print and PDF export of the active sheet load that sheet alone', async () => {
    const state = createMockState([sheet(), sheet({ id: 'sheet-2', name: 'Sheet2' })])
    const ctx = createMockContext(state)
    fakePreload(5)

    expect(await openPrintPreviewHost(ctx)).not.toBeNull()
    expect(await handleExportPdf(ctx)).toBe(true)
    expect(vi.mocked(preloadEntireWorkbook).mock.calls.map((call) => call[3])).toEqual(['sheet-1'])
    expect(state.flags.preloadComplete).toBe(false)
  })

  it('a workbook too large to load whole still prints a sheet that fits', async () => {
    const huge = sheet({ id: 'sheet-2', name: 'Big', rowCount: 1_000_000, columnCount: 50 })
    const state = createMockState([sheet(), huge])
    const ctx = createMockContext(state)
    fakePreload(5)

    expect(await openPrintPreviewHost(ctx)).not.toBeNull()
    expect(messages.join('\n')).not.toContain('too large')
  })

  it('sheets loaded one by one keep to the budget of the whole workbook together', async () => {
    const big = (id: string) => sheet({ id, name: id, rowCount: 18_000, columnCount: 50 })
    const state = createMockState([big('sheet-1'), big('sheet-2')])
    const ctx = createMockContext(state)
    fakePreload(5)

    expect(await openPrintPreviewHost(ctx)).not.toBeNull()
    loadedSheets.add('sheet-2')
    loadedSheets.delete('sheet-1')
    messages.length = 0
    expect(await openPrintPreviewHost(ctx)).toBeNull()
    expect(messages.join('\n')).toContain('too large')
  })

  it('Entire Workbook in the Print dialog loads the other sheets then', async () => {
    const state = createMockState([sheet(), sheet({ id: 'sheet-2', name: 'Sheet2' })])
    const ctx = createMockContext(state)
    fakePreload(5)

    const host = await openPrintPreviewHost(ctx)
    expect(state.flags.preloadComplete).toBe(false)
    await host?.buildJob('active', {})
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(1)
    await host?.buildJob('workbook', {})
    expect(state.flags.preloadComplete).toBe(true)
    expect(vi.mocked(preloadEntireWorkbook).mock.calls.map((call) => call[3])).toEqual([
      'sheet-1',
      undefined,
    ])
  })

  it('a copied sheet that streams its source loads the workbook whole', async () => {
    const state = createMockState([sheet({ id: 'source' })])
    state.streamAliases.set('sheet-1', 'source')
    const ctx = createMockContext(state)
    fakePreload(5)

    expect(await openPrintPreviewHost(ctx)).not.toBeNull()
    expect(vi.mocked(preloadEntireWorkbook).mock.calls.map((call) => call[3])).toEqual([undefined])
  })

  it('a sheet switched to while Print loads is loaded too, and the dialog opens on it', async () => {
    const state = createMockState([sheet(), sheet({ id: 'sheet-2', name: 'Sheet2' })])
    const ctx = createMockContext(state)
    fakePreload(10)

    const opening = openPrintPreviewHost(ctx)
    activeSheetId = 'sheet-2'
    expect(await opening).not.toBeNull()
    expect(vi.mocked(preloadEntireWorkbook).mock.calls.map((call) => call[3])).toEqual([
      'sheet-1',
      'sheet-2',
    ])
  })

  it('a workbook with live formulas loads whole for Print', async () => {
    const state = createMockState([sheet(), sheet({ id: 'sheet-2', name: 'Sheet2' })])
    state.formulaMode = true
    const ctx = createMockContext(state)
    fakePreload(5)

    expect(await openPrintPreviewHost(ctx)).not.toBeNull()
    expect(vi.mocked(preloadEntireWorkbook).mock.calls.map((call) => call[3])).toEqual([undefined])
  })

  it('a filter click during a print-triggered preload gets the in-progress notice', async () => {
    const state = createMockState()
    const ctx = createMockContext(state)
    const cellCounts = workbookCellCounts(state.file.sheets)
    const gate = () =>
      fullLoadGate({ formulaMode: false, preloadRunning: state.flags.preloadRunning, cellCounts })
    fakePreload(20)

    expect(gate()).toBe('offerFullLoad')
    const pdf = handleExportPdf(ctx)
    expect(gate()).toBe('loading')
    await pdf
    expect(gate()).toBe('offerFullLoad')
  })

  it('a failed preload cancels the export and the Print dialog with the failure message', async () => {
    const state = createMockState()
    const ctx = createMockContext(state)
    vi.mocked(preloadEntireWorkbook).mockRejectedValue(new Error('Preload disk error'))

    expect(await handleExportPdf(ctx)).toBe(false)
    expect(await openPrintPreviewHost(ctx)).toBeNull()
    expect(exportPdfMock).not.toHaveBeenCalled()
    expect(messages).toContain('Unable to export the PDF.')
    expect(messages).toContain('Unable to print.')
  })

  it('a preload that ends without completing cancels the export', async () => {
    const state = createMockState()
    const ctx = createMockContext(state)
    vi.mocked(preloadEntireWorkbook).mockResolvedValue(undefined)

    expect(await handleExportPdf(ctx)).toBe(false)
    expect(exportPdfMock).not.toHaveBeenCalled()
    expect(messages.at(-1)).toBe('Unable to export the PDF.')
  })

  it('a preload that never finishes gives up after the timeout', async () => {
    vi.useFakeTimers()
    const state = createMockState()
    const ctx = createMockContext(state)
    vi.mocked(preloadEntireWorkbook).mockReturnValue(new Promise(() => undefined))

    const pdf = handleExportPdf(ctx)
    await vi.advanceTimersByTimeAsync(180_000)

    expect(await pdf).toBe(false)
    expect(exportPdfMock).not.toHaveBeenCalled()
    expect(messages.at(-1)).toBe('Unable to export the PDF.')
  })

  it('a workbook over the full-load budget is refused without preloading, with a wording that fits', async () => {
    const state = createMockState([sheet({ rowCount: 10_000, columnCount: 200 })])
    const ctx = createMockContext(state)

    expect(await handleExportPdf(ctx)).toBe(false)
    expect(await openPrintPreviewHost(ctx)).toBeNull()
    expect(preloadEntireWorkbook).not.toHaveBeenCalled()
    expect(exportPdfMock).not.toHaveBeenCalled()
    expect(messages).toEqual([
      'This workbook is too large to load fully into memory, so it cannot be printed or exported to PDF.',
      'This workbook is too large to load fully into memory, so it cannot be printed or exported to PDF.',
    ])
  })

  it('a sparse workbook inside the shared budget is loaded, not refused', async () => {
    // 5M-cell bounding box but only 100k stored cells: the Load-all prompt
    // offers this, so Print and PDF export must too.
    const state = createMockState([
      sheet({ rowCount: 50_000, columnCount: 100, storedCellCount: 100_000 }),
    ])
    const ctx = createMockContext(state)
    fakePreload(5)

    expect(await handleExportPdf(ctx)).toBe(true)
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(1)
  })

  it('switching workbooks while preloading aborts the export quietly', async () => {
    const stateA = createMockState()
    const stateB = createMockState([])
    const ctx = createMockContext(stateA)
    vi.mocked(preloadEntireWorkbook).mockImplementation(async () => {
      await new Promise((resolve) => setTimeout(resolve, 10))
      ctx.lazyWorkbookRef.current = stateB
      stateA.flags.preloadComplete = true
    })
    messages.length = 0

    expect(await handleExportPdf(ctx)).toBe(false)
    expect(exportPdfMock).not.toHaveBeenCalled()
    expect(messages).not.toContain('Unable to export the PDF.')
  })

  it('an untitled workbook (no lazy state) prints and exports without a preload', async () => {
    const ctx = createMockContext(null)

    expect(await openPrintPreviewHost(ctx)).not.toBeNull()
    expect(await handleExportPdf(ctx)).toBe(true)
    expect(exportPdfMock).toHaveBeenCalledTimes(1)
    expect(preloadEntireWorkbook).not.toHaveBeenCalled()
  })

  it('concurrent Print and PDF export share one preload', async () => {
    const state = createMockState()
    const ctx = createMockContext(state)
    fakePreload(30)

    const [host, pdfOk] = await Promise.all([openPrintPreviewHost(ctx), handleExportPdf(ctx)])
    expect(host).not.toBeNull()
    expect(pdfOk).toBe(true)
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(1)
    expect(exportPdfMock).toHaveBeenCalledTimes(1)
  })
})

describe('headless export (outPath): every sheet, formulas settled', () => {
  let messages: string[] = []
  let exportPdfMock: ReturnType<typeof vi.fn>

  beforeEach(() => {
    vi.mocked(preloadEntireWorkbook).mockReset()
    loadedSheets.clear()
    setModuleLang('en')
    messages = []
    exportPdfMock = vi.fn().mockResolvedValue({ canceled: false, path: 'D:/book.pdf' })
    vi.stubGlobal('window', {
      desktopApi: {
        printWorkbook: vi.fn().mockResolvedValue({ ok: true }),
        exportPdf: exportPdfMock,
        readWorkbookRange: vi.fn().mockResolvedValue(fileStateResult()),
      },
    })
  })

  afterEach(() => {
    vi.useRealTimers()
  })

  /** a worksheet mock whose identity answers through `id`; layout reads the same values as the old mock */
  function mockSheet(id: string, name: string, hidden = false) {
    return {
      getSheetId: () => id,
      getSheetName: () => name,
      getConditionalFormattingRules: () => [],
      getLastRow: () => 1,
      getLastColumn: () => 1,
      getRowHeight: () => 20,
      getColumnWidth: () => 100,
      getMergedRanges: () => [],
      getRange: () => ({
        getValues: () => [['A1']],
        getDisplayValues: () => [['A1']],
        getCellStyleData: () => null,
      }),
      getMaxRows: () => 10,
      getMaxColumns: () => 10,
      isSheetHidden: () => hidden,
      activate: vi.fn(),
    }
  }

  function headlessContext(sheetCells: Record<string, unknown> = {}) {
    const sheet1 = mockSheet('sheet-1', 'Data')
    const sheet2 = mockSheet('sheet-2', 'Charts')
    const hidden = mockSheet('sheet-3', 'Hidden', true)
    let snapshot: unknown = {
      sheets: {
        'sheet-1': { name: 'Data', cellData: { 0: { 0: sheetCells } } },
        'sheet-2': { name: 'Charts', cellData: {} },
      },
    }
    const calculate = vi.fn()
    let calculationEnd: ((state: number) => void) | null = null
    const workbook = {
      getActiveSheet: () => sheet1,
      getActiveRange: () => null,
      getSheets: () => [sheet1, sheet2, hidden],
      getSheetBySheetId: (id: string) =>
        id === 'sheet-1' ? sheet1 : id === 'sheet-2' ? sheet2 : hidden,
      getSnapshot: () => snapshot,
    }
    const runtime = {
      univerAPI: {
        getActiveWorkbook: () => workbook,
        getFormula: () => ({
          executeCalculation: calculate,
          calculationEnd: (cb: (state: number) => void) => {
            calculationEnd = cb
            return { dispose: () => undefined }
          },
        }),
      },
    } as unknown as UniverRuntime
    const state = {
      file: {
        name: 'book.xlsx',
        sessionId: 'session-123',
        sheets: [
          { id: 'sheet-1', name: 'Data', rowCount: 10, columnCount: 10 },
          { id: 'sheet-2', name: 'Charts', rowCount: 10, columnCount: 10 },
          { id: 'sheet-3', name: 'Hidden', rowCount: 10, columnCount: 10 },
        ],
        visuals: [],
      },
      flags: { preloadComplete: true, preloadRunning: false },
      editJournal: createEditJournal(),
      sheetFilePageSetups: new Map(),
      sheetPageBreaks: new Map(),
      sheetProtections: new Map(),
      sheetProtectedRanges: new Map(),
      streamAliases: new Map(),
      decorationsPendingSheets: new Set(),
      appliedCfSheets: new Set(),
    } as unknown as LazyWorkbookState
    return {
      ctx: {
        univerRef: { current: runtime },
        lazyWorkbookRef: { current: state },
        setMessage: (message: string) => messages.push(message),
        setPendingEdits: vi.fn(),
        requestVisualInstall: vi.fn(),
        runOps: () => Promise.reject(new Error('not used')),
      } as PageLayoutContext,
      sheet1,
      sheet2,
      calculate,
      formulasComputed: () => {
        snapshot = {
          sheets: {
            'sheet-1': { name: 'Data', cellData: { 0: { 0: { ...sheetCells, v: 42 } } } },
            'sheet-2': { name: 'Charts', cellData: {} },
          },
        }
      },
      fireCalculationEnd: () => calculationEnd?.(1),
    }
  }

  it('prints every visible sheet, each activated for its visuals, and restores the active one', async () => {
    const h = headlessContext()
    expect(await handleExportPdf(h.ctx, 'D:/book.pdf')).toBe(true)
    const request = exportPdfMock.mock.calls[0]?.[0]
    expect(request.fileName).toBe('book.pdf')
    // one page block per sheet: the hidden third sheet is not in the file
    const pages = request.html.match(/<div class="page /g) ?? []
    expect(pages).toHaveLength(2)
    // the non-active sheet was activated before its layout; the active one
    // is re-activated once at the end (the restore), never inside the loop
    expect(h.sheet2.activate).toHaveBeenCalledTimes(1)
    expect(h.sheet1.activate).toHaveBeenCalledTimes(1)
    expect(messages).toContain('Exported D:/book.pdf.')
  })

  it('the ribbon export still prints the active sheet only', async () => {
    const h = headlessContext()
    expect(await handleExportPdf(h.ctx)).toBe(true)
    const request = exportPdfMock.mock.calls[0]?.[0]
    expect(request.html.match(/<div class="page /g) ?? []).toHaveLength(1)
    expect(h.calculate).not.toHaveBeenCalled()
  })

  it('forces a calculation pass and waits for the values before printing', async () => {
    const h = headlessContext({ f: '=B2*C2' })
    const pdf = handleExportPdf(h.ctx, 'D:/book.pdf')
    await new Promise((resolve) => setTimeout(resolve, 0))
    expect(h.calculate).toHaveBeenCalled()
    // the engine finishes: values land, calculationEnd fires
    h.formulasComputed()
    h.fireCalculationEnd()
    expect(await pdf).toBe(true)
    expect(exportPdfMock).toHaveBeenCalledTimes(1)
  })

  it('a formula engine that never settles still exports after the bound', async () => {
    vi.useFakeTimers()
    const h = headlessContext({ f: '=B2*C2' })
    const pdf = handleExportPdf(h.ctx, 'D:/book.pdf')
    await vi.advanceTimersByTimeAsync(61_000)
    expect(await pdf).toBe(true)
    expect(h.calculate).toHaveBeenCalled()
    expect(exportPdfMock).toHaveBeenCalledTimes(1)
  })

  it('an unvisited sheet prints with its file page setup, not the defaults', async () => {
    const h = headlessContext()
    const readWorkbookRange = vi
      .fn()
      .mockImplementation(async (request: { sheetId: string }) =>
        request.sheetId === 'sheet-2'
          ? fileStateResult({ orientation: 'landscape' })
          : fileStateResult(),
      )
    ;(window.desktopApi as unknown as Record<string, unknown>).readWorkbookRange = readWorkbookRange

    expect(await handleExportPdf(h.ctx, 'D:/book.pdf')).toBe(true)
    const html = (exportPdfMock.mock.calls[0]?.[0] as { html: string }).html
    // One page block per sheet, in sheet order; the second (never visited)
    // sheet's landscape A4 swaps the page's inline width and height.
    const pages = html.match(/<div class="page p\d+" style="width:[\d.]+in;height:[\d.]+in"/g) ?? []
    expect(pages).toHaveLength(2)
    expect(pages[1]).toContain('width:11.69in;height:8.27in')
  })

  it('installs the conditional formats a sheet still waits for before printing it', async () => {
    const h = headlessContext()
    const state = h.ctx.lazyWorkbookRef.current!
    state.decorationsPendingSheets.add('sheet-2')
    const rule = {
      ruleType: 'cellIs',
      operator: 'greaterThan',
      formulas: ['30'],
      priority: 1,
      ranges: [{ startRow: 0, endRow: 9, startColumn: 1, endColumn: 1 }],
      cfvos: [],
      colors: [],
    }
    let reads = 0
    const readWorkbookRange = vi.fn().mockImplementation(async () => {
      reads += 1
      // the index of the sheet is ready at the third read only
      return { ...fileStateResult(null, reads > 2), conditionalRules: [rule] }
    })
    ;(window as unknown as { desktopApi: Record<string, unknown> }).desktopApi.readWorkbookRange =
      readWorkbookRange
    const builder: unknown = new Proxy(
      {},
      { get: (_target, key) => (key === 'build' ? () => ({}) : () => builder) },
    )
    const added = vi.fn(() => expect(exportPdfMock).not.toHaveBeenCalled())
    Object.assign(h.sheet2, {
      newConditionalFormattingRule: () => builder,
      addConditionalFormattingRule: added,
    })
    expect(await handleExportPdf(h.ctx, 'D:/book.pdf')).toBe(true)
    expect(added).toHaveBeenCalledTimes(1)
  })

  it('a sheet with captured file state prints without re-reading the file', async () => {
    const h = headlessContext()
    const state = h.ctx.lazyWorkbookRef.current!
    for (const id of ['sheet-1', 'sheet-2']) {
      state.sheetPageBreaks.set(id, { rowBreaks: [], colBreaks: [] })
    }
    const readWorkbookRange = vi.fn()
    ;(window.desktopApi as unknown as Record<string, unknown>).readWorkbookRange = readWorkbookRange

    expect(await handleExportPdf(h.ctx, 'D:/book.pdf')).toBe(true)
    expect(readWorkbookRange).not.toHaveBeenCalled()
  })

  it('an unvisited sheet whose indexing never completes still prints with the defaults', async () => {
    vi.useFakeTimers()
    const h = headlessContext()
    const readWorkbookRange = vi.fn().mockResolvedValue(fileStateResult(null, false))
    ;(window.desktopApi as unknown as Record<string, unknown>).readWorkbookRange = readWorkbookRange

    const pdf = handleExportPdf(h.ctx, 'D:/book.pdf')
    // Both sheets poll for the full ensureSheetFileState bound.
    await vi.advanceTimersByTimeAsync(21_000)
    expect(await pdf).toBe(true)
    const html = (exportPdfMock.mock.calls[0]?.[0] as { html: string }).html
    const pages = html.match(/<div class="page p\d+" style="width:[\d.]+in;height:[\d.]+in"/g) ?? []
    expect(pages).toHaveLength(2)
    expect(pages[1]).toContain('width:8.27in;height:11.69in')
  })
})
