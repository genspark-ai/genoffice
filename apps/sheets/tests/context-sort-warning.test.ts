import {
  CommandType,
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  Univer,
  UniverInstanceType,
} from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { IRenderManagerService } from '@univerjs/engine-render'
import { SheetsSortService, SortType, UniverSheetsSortPlugin } from '@univerjs/preset-sheets-sort'
import { SheetsSelectionsService, UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { NEVER } from 'rxjs'
import { afterEach, describe, expect, it } from 'vitest'

import { installContextSortWarning } from '../src/renderer/context-sort-warning'
import { createEditJournal } from '../src/renderer/edit-journal'
import { UNPROTECTED_SHEET, type SheetProtectionInfo } from '../src/renderer/sheet-protection'
import type { LazyWorkbookState, UniverRuntime } from '../src/renderer/univer-state'

type Cell = string | number | null

const ASC = 'sheet.command.sort-range-asc-ctx'
const DESC = 'sheet.command.sort-range-desc-ctx'
const ASC_EXTENDED = 'sheet.command.sort-range-asc-ext-ctx'

let univer: Univer | null = null
afterEach(() => {
  univer?.dispose()
  univer = null
})

/// Three people in A1:C3; neither the names nor the scores are in order.
const PEOPLE: Cell[][] = [
  ['Cara', 70, 'Rome'],
  ['Ann', 90, 'Oslo'],
  ['Bob', 80, 'Bern'],
]

/// The real engine without its window, the right-click sorts as its window registers them.
function setup(rows: Cell[][], state: LazyWorkbookState | null = null) {
  univer = new Univer({ locale: LocaleType.EN_US, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsSortPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['s1'],
    sheets: {
      s1: {
        id: 's1',
        name: 'Data',
        rowCount: 20,
        columnCount: 10,
        cellData: Object.fromEntries(
          rows.map((row, rowIndex) => [
            rowIndex,
            Object.fromEntries(
              row.flatMap((value, column) => (value === null ? [] : [[column, { v: value }]])),
            ),
          ]),
        ),
      },
    },
  })
  const injector = univer.__getInjector()
  injector.add([IRenderManagerService, { useValue: { created$: NEVER } as never }])
  const api = FUniver.newAPI(univer)
  injector.get(IUniverInstanceService).focusUnit('wb')
  const workbook = api.getActiveWorkbook()!
  const sheet = workbook.getActiveSheet()

  // The engine's own commands come with its window. What they do is short: the last selection
  // is sorted as it is, by the column of its current cell (sheets-sort-ui, triggerSortDirectly).
  const runs: string[] = []
  const engineSort = (id: string, type: SortType): void => {
    injector.get(ICommandService).registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: (accessor) => {
        runs.push(id)
        const selection = accessor.get(SheetsSelectionsService).getCurrentLastSelection()
        if (!selection) return false
        accessor.get(SheetsSortService).applySort(
          {
            range: selection.range,
            orderRules: [{ type, colIndex: selection.primary.actualColumn }],
          },
          'wb',
          's1',
        )
        return true
      },
    })
  }
  engineSort(ASC, SortType.ASC)
  engineSort(DESC, SortType.DESC)
  engineSort(ASC_EXTENDED, SortType.ASC)

  const messages: string[] = []
  const questions: ((expand: boolean) => void)[] = []
  const installed = installContextSortWarning(
    { univer, univerAPI: api } as unknown as UniverRuntime,
    {
      state: () => state,
      askSortExpansion: (answer) => questions.push(answer),
      setMessage: (message) => messages.push(message),
    },
  )
  const width = Math.max(...rows.map((row) => row.length))
  /// the sort the engine's command issues is a command of its own, run a moment later
  const settled = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0))
  return {
    installed,
    messages,
    questions,
    runs,
    /// Selects `a1`; `current` is the cell the selection was started on, its first one if left out.
    select: (a1: string, current?: string): void => {
      sheet.getRange(a1).activate()
      if (current) sheet.getRange(current).activateAsCurrentCell()
    },
    selection: () => workbook.getActiveRange()!.getA1Notation(),
    currentCell: () => workbook.getActiveCell()!.getA1Notation(),
    /// What a click in the right-click menu does.
    click: async (id: string): Promise<void> => {
      await api.executeCommand(id).catch(() => false)
      await settled()
    },
    answer: async (expand: boolean): Promise<void> => {
      questions[questions.length - 1]!(expand)
      await settled()
    },
    values: (): Cell[][] =>
      sheet
        .getRange(0, 0, rows.length, width)
        .getValues()
        .map((row) => row.map((value) => (value ?? null) as Cell)),
  }
}

/// A file-backed workbook as the gates see it.
function fileState(options: {
  preloadComplete?: boolean
  protection?: SheetProtectionInfo | null
}): LazyWorkbookState {
  const protection = options.protection === undefined ? UNPROTECTED_SHEET : options.protection
  return {
    formulaMode: false,
    file: { sheets: [{ id: 's1', name: 'Data', rowCount: 20, columnCount: 10 }] },
    flags: { preloadComplete: options.preloadComplete ?? true, preloadRunning: false },
    editJournal: createEditJournal(),
    sheetProtections: new Map(protection ? [['s1', protection]] : []),
    formulaText: new Map([['s1', new Map()]]),
    formulaTextTruncated: new Set<string>(),
    sharedFormulaGroups: new Map(),
  } as unknown as LazyWorkbookState
}

const column = (rows: Cell[][], index: number): Cell[] => rows.map((row) => row[index] ?? null)

describe('right-click Sort ascending / descending on part of a block of data', () => {
  it('asks first, and sorts nothing until it is answered', async () => {
    const h = setup(PEOPLE)
    h.select('B1:B3')
    await h.click(ASC)
    expect(h.questions).toHaveLength(1)
    expect(h.runs).toEqual([])
    expect(h.values()).toEqual(PEOPLE)
    expect(h.selection()).toBe('B1:B3')
  })

  it('expand: sorts the rows together, by the column that was selected', async () => {
    const h = setup(PEOPLE)
    h.select('B1:B3')
    await h.click(ASC)
    await h.answer(true)
    expect(h.values()).toEqual([
      ['Cara', 70, 'Rome'],
      ['Bob', 80, 'Bern'],
      ['Ann', 90, 'Oslo'],
    ])
    expect(h.selection()).toBe('A1:C3')
    // the engine's own command did the sort, once, and was not asked about again
    expect(h.runs).toEqual([ASC])
    expect(h.questions).toHaveLength(1)
    expect(h.messages).toEqual([])
  })

  it('expand: the current cell stays, and with it the column sorted by', async () => {
    const h = setup(PEOPLE)
    // B1:C3 dragged from C2: the engine sorts by C
    h.select('B1:C3', 'C2')
    await h.click(DESC)
    await h.answer(true)
    expect(h.selection()).toBe('A1:C3')
    expect(h.currentCell()).toBe('C2')
    expect(h.values()).toEqual([
      ['Cara', 70, 'Rome'],
      ['Ann', 90, 'Oslo'],
      ['Bob', 80, 'Bern'],
    ])
  })

  it('continue: sorts the selection alone, as before', async () => {
    const h = setup(PEOPLE)
    h.select('B1:B3')
    await h.click(DESC)
    await h.answer(false)
    expect(column(h.values(), 0)).toEqual(column(PEOPLE, 0))
    expect(column(h.values(), 1)).toEqual([90, 80, 70])
    expect(column(h.values(), 2)).toEqual(column(PEOPLE, 2))
    expect(h.selection()).toBe('B1:B3')
    expect(h.runs).toEqual([DESC])
  })

  it('keeps the selected rows when it expands', async () => {
    const h = setup([['Name', 'Score', 'City'], ...PEOPLE])
    h.select('B2:B4')
    await h.click(DESC)
    await h.answer(true)
    expect(h.selection()).toBe('A2:C4')
    expect(h.values()).toEqual([
      ['Name', 'Score', 'City'],
      ['Ann', 90, 'Oslo'],
      ['Bob', 80, 'Bern'],
      ['Cara', 70, 'Rome'],
    ])
  })

  it('expands whole columns to whole columns', async () => {
    const h = setup(PEOPLE)
    h.select('B:B')
    await h.click(ASC)
    await h.answer(true)
    expect(h.selection()).toBe('A1:C20')
    expect(h.values()).toEqual([
      ['Cara', 70, 'Rome'],
      ['Bob', 80, 'Bern'],
      ['Ann', 90, 'Oslo'],
    ])
  })

  it('sorts nothing when the question is left unanswered (Cancel)', async () => {
    const h = setup(PEOPLE)
    h.select('B1:B3')
    await h.click(ASC)
    // Cancel closes the dialog without an answer
    expect(h.runs).toEqual([])
    expect(h.values()).toEqual(PEOPLE)
    // and the next click asks again
    await h.click(ASC)
    expect(h.questions).toHaveLength(2)
  })
})

describe('right-click sorts that are not asked about', () => {
  it('sorts at once when nothing lies next to the selection', async () => {
    const whole = setup(PEOPLE)
    whole.select('A1:C3')
    await whole.click(ASC)
    expect(whole.questions).toHaveLength(0)
    expect(whole.runs).toEqual([ASC])
    expect(column(whole.values(), 0)).toEqual(['Ann', 'Bob', 'Cara'])

    const apart = setup(PEOPLE.map(([name, score]) => [name!, null, score!]))
    apart.select('C1:C3')
    await apart.click(DESC)
    expect(apart.questions).toHaveLength(0)
    expect(apart.values()).toEqual([
      ['Cara', null, 90],
      ['Ann', null, 80],
      ['Bob', null, 70],
    ])
  })

  it('leaves one row to the engine, which refuses it', async () => {
    const h = setup(PEOPLE)
    h.select('B2')
    await h.click(ASC)
    expect(h.questions).toHaveLength(0)
    expect(h.runs).toEqual([ASC])
  })

  it('leaves "Expand ascending" alone: it already takes the data around it', async () => {
    const h = setup(PEOPLE)
    h.select('B1:B3')
    await h.click(ASC_EXTENDED)
    expect(h.questions).toHaveLength(0)
    expect(h.runs).toEqual([ASC_EXTENDED])
  })

  it('leaves a sort that is going to be refused to what refuses it', async () => {
    const run = async (state: LazyWorkbookState): Promise<ReturnType<typeof setup>> => {
      const h = setup(PEOPLE, state)
      h.select('B1:B3')
      await h.click(ASC)
      return h
    }
    const streamed = await run(fileState({ preloadComplete: false }))
    expect(streamed.questions).toHaveLength(0)
    expect(streamed.runs).toEqual([ASC])

    const locked = await run(fileState({ protection: { ...UNPROTECTED_SHEET, protected: true } }))
    expect(locked.questions).toHaveLength(0)
    expect(locked.runs).toEqual([ASC])

    // where the sort is allowed, a file-backed workbook is asked like any other
    const sortAllowed = { ...UNPROTECTED_SHEET.allow, sort: true }
    const open = await run(
      fileState({ protection: { ...UNPROTECTED_SHEET, protected: true, allow: sortAllowed } }),
    )
    expect(open.questions).toHaveLength(1)
    expect(open.runs).toEqual([])
  })

  it('stops asking once it is taken down', async () => {
    const h = setup(PEOPLE)
    h.installed.dispose()
    h.select('B1:B3')
    await h.click(ASC)
    expect(h.questions).toHaveLength(0)
    expect(h.runs).toEqual([ASC])
  })
})
