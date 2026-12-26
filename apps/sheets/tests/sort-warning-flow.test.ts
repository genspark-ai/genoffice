import {
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  Univer,
  UniverInstanceType,
} from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { IRenderManagerService } from '@univerjs/engine-render'
import { UniverSheetsSortPlugin } from '@univerjs/preset-sheets-sort'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { NEVER } from 'rxjs'
import { afterEach, describe, expect, it } from 'vitest'

import { createEditJournal } from '../src/renderer/edit-journal'
import { t } from '../src/renderer/i18n/locale'
import {
  handleRibbonCommand,
  prepareCustomSort,
  type RibbonCommandContext,
} from '../src/renderer/ribbon-actions'
import { UNPROTECTED_SHEET, type SheetProtectionInfo } from '../src/renderer/sheet-protection'
import type { LazyWorkbookState, UniverRuntime } from '../src/renderer/univer-state'

type Cell = string | number | null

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

/// The real engine without its window, the ribbon's dispatcher on top of it.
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
  // the dispatcher loads the facade of the engine's window too, which looks for its renderer
  injector.add([IRenderManagerService, { useValue: { created$: NEVER } as never }])
  const api = FUniver.newAPI(univer)
  injector.get(IUniverInstanceService).focusUnit('wb')
  const workbook = api.getActiveWorkbook()!
  const sheet = workbook.getActiveSheet()
  const messages: string[] = []
  const questions: ((expand: boolean) => void)[] = []
  const ctx = {
    univerRef: { current: { univer, univerAPI: api } as unknown as UniverRuntime },
    lazyWorkbookRef: { current: state },
    setMessage: (message: string) => messages.push(message),
    askSortExpansion: (answer: (expand: boolean) => void) => questions.push(answer),
  } as unknown as RibbonCommandContext
  const width = Math.max(...rows.map((row) => row.length))
  return {
    ctx,
    messages,
    questions,
    select: (a1: string) => void sheet.getRange(a1).activate(),
    selection: () => workbook.getActiveRange()!.getA1Notation(),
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
  formulaCells?: readonly string[]
}): LazyWorkbookState {
  const protection = options.protection === undefined ? UNPROTECTED_SHEET : options.protection
  return {
    formulaMode: false,
    file: { sheets: [{ id: 's1', name: 'Data', rowCount: 20, columnCount: 10 }] },
    flags: { preloadComplete: options.preloadComplete ?? true, preloadRunning: false },
    editJournal: createEditJournal(),
    sheetProtections: new Map(protection ? [['s1', protection]] : []),
    formulaText: new Map([['s1', new Map((options.formulaCells ?? []).map((key) => [key, '=1']))]]),
    formulaTextTruncated: new Set<string>(),
    sharedFormulaGroups: new Map(),
  } as unknown as LazyWorkbookState
}

const column = (rows: Cell[][], index: number): Cell[] => rows.map((row) => row[index] ?? null)

describe('ribbon Sort A to Z / Z to A on part of a block of data', () => {
  it('asks first, and sorts nothing until it is answered', () => {
    const h = setup(PEOPLE)
    h.select('B1:B3')
    handleRibbonCommand(h.ctx, 'sort:asc')
    expect(h.questions).toHaveLength(1)
    expect(h.values()).toEqual(PEOPLE)
    expect(h.messages).toEqual([])
    expect(h.selection()).toBe('B1:B3')
  })

  it('expand: sorts the rows together, by the column that was selected', () => {
    const h = setup(PEOPLE)
    h.select('B1:B3')
    handleRibbonCommand(h.ctx, 'sort:asc')
    h.questions[0]!(true)
    // by B, not by A, which is now the first column of what was sorted
    expect(h.values()).toEqual([
      ['Cara', 70, 'Rome'],
      ['Bob', 80, 'Bern'],
      ['Ann', 90, 'Oslo'],
    ])
    expect(h.selection()).toBe('A1:C3')
    expect(h.messages).toEqual([t('appSortedAscBy', { col: 'B' })])
  })

  it('expand from the last column of the block, and Z to A from the first', () => {
    const last = setup(PEOPLE)
    last.select('C1:C3')
    handleRibbonCommand(last.ctx, 'sort:asc')
    last.questions[0]!(true)
    expect(last.values()).toEqual([
      ['Bob', 80, 'Bern'],
      ['Ann', 90, 'Oslo'],
      ['Cara', 70, 'Rome'],
    ])
    expect(last.selection()).toBe('A1:C3')
    expect(last.messages).toEqual([t('appSortedAscBy', { col: 'C' })])

    const first = setup(PEOPLE)
    first.select('A1:A3')
    handleRibbonCommand(first.ctx, 'sort:desc')
    first.questions[0]!(true)
    expect(first.values()).toEqual([
      ['Cara', 70, 'Rome'],
      ['Bob', 80, 'Bern'],
      ['Ann', 90, 'Oslo'],
    ])
    expect(first.selection()).toBe('A1:C3')
    expect(first.messages).toEqual([t('appSortedDescBy', { col: 'A' })])
  })

  it('continue: sorts the selection alone, as before', () => {
    const h = setup(PEOPLE)
    h.select('B1:B3')
    handleRibbonCommand(h.ctx, 'sort:asc')
    h.questions[0]!(false)
    expect(column(h.values(), 0)).toEqual(column(PEOPLE, 0))
    expect(column(h.values(), 1)).toEqual([70, 80, 90])
    expect(column(h.values(), 2)).toEqual(column(PEOPLE, 2))
    expect(h.selection()).toBe('B1:B3')
    expect(h.messages).toEqual([t('appSortedAsc')])
  })

  it('keeps the selected rows when it expands', () => {
    const h = setup([['Name', 'Score', 'City'], ...PEOPLE])
    h.select('B2:B4')
    handleRibbonCommand(h.ctx, 'sort:desc')
    h.questions[0]!(true)
    expect(h.selection()).toBe('A2:C4')
    expect(h.values()).toEqual([
      ['Name', 'Score', 'City'],
      ['Ann', 90, 'Oslo'],
      ['Bob', 80, 'Bern'],
      ['Cara', 70, 'Rome'],
    ])
  })

  it('expands whole columns to whole columns', () => {
    const h = setup(PEOPLE)
    h.select('B:B')
    handleRibbonCommand(h.ctx, 'sort:asc')
    h.questions[0]!(true)
    expect(h.selection()).toBe('A1:C20')
    expect(h.values()).toEqual([
      ['Cara', 70, 'Rome'],
      ['Bob', 80, 'Bern'],
      ['Ann', 90, 'Oslo'],
    ])
  })

  it('does not ask when nothing lies next to the selection', () => {
    const whole = setup(PEOPLE)
    whole.select('A1:C3')
    handleRibbonCommand(whole.ctx, 'sort:asc')
    expect(whole.questions).toHaveLength(0)
    expect(column(whole.values(), 0)).toEqual(['Ann', 'Bob', 'Cara'])
    expect(whole.messages).toEqual([t('appSortedAsc')])

    const apart = setup(PEOPLE.map(([name, score]) => [name!, null, score!]))
    apart.select('C1:C3')
    handleRibbonCommand(apart.ctx, 'sort:desc')
    expect(apart.questions).toHaveLength(0)
    expect(apart.values()).toEqual([
      ['Cara', null, 90],
      ['Ann', null, 80],
      ['Bob', null, 70],
    ])
    expect(apart.messages).toEqual([t('appSortedDesc')])
  })

  it('still asks for two rows before anything else', () => {
    const h = setup(PEOPLE)
    h.select('B1')
    handleRibbonCommand(h.ctx, 'sort:asc')
    expect(h.questions).toHaveLength(0)
    expect(h.messages).toEqual([t('appSortSelectRows')])
    expect(h.values()).toEqual(PEOPLE)
  })
})

describe('the Sort Warning and a sort that is going to be refused', () => {
  const asked = (state: LazyWorkbookState): number => {
    const h = setup(PEOPLE, state)
    h.select('B1:B3')
    handleRibbonCommand(h.ctx, 'sort:asc')
    return h.questions.length
  }

  it('asks on a fully loaded, unprotected workbook', () => {
    expect(asked(fileState({}))).toBe(1)
    const sortAllowed = { ...UNPROTECTED_SHEET.allow, sort: true }
    const protection = { ...UNPROTECTED_SHEET, protected: true, allow: sortAllowed }
    expect(asked(fileState({ protection }))).toBe(1)
  })

  it('leaves a workbook that is not fully loaded to its gate', () => {
    expect(asked(fileState({ preloadComplete: false }))).toBe(0)
  })

  it('leaves formulas the engine does not hold to their gate', () => {
    expect(asked(fileState({ formulaCells: ['1:1'] }))).toBe(0)
  })

  it('leaves a protected sheet, and one not yet known, to the protection', () => {
    expect(asked(fileState({ protection: { ...UNPROTECTED_SHEET, protected: true } }))).toBe(0)
    expect(asked(fileState({ protection: null }))).toBe(0)
  })

  it('issues the sort as before when it does not ask', () => {
    const h = setup(PEOPLE, fileState({ preloadComplete: false }))
    h.select('B1:B3')
    handleRibbonCommand(h.ctx, 'sort:asc')
    // no gate stands on the engine here, so the command goes through
    expect(column(h.values(), 1)).toEqual([70, 80, 90])
    expect(h.messages).toEqual([t('appSortedAsc')])
  })
})

describe('ribbon Custom Sort on part of a block of data', () => {
  const opened = (h: ReturnType<typeof setup>): (number | null)[] => {
    const keys: (number | null)[] = []
    prepareCustomSort(h.ctx, (keyColumn) => keys.push(keyColumn))
    return keys
  }

  it('asks before the dialog opens', () => {
    const h = setup(PEOPLE)
    h.select('B1:B3')
    expect(opened(h)).toEqual([])
    expect(h.questions).toHaveLength(1)
  })

  it('expand: opens the dialog on the grown selection, its first level on the selected column', async () => {
    const h = setup(PEOPLE)
    h.select('B1:B3')
    const keys = opened(h)
    h.questions[0]!(true)
    expect(h.selection()).toBe('A1:C3')
    expect(keys).toEqual([1])
    // what the dialog then sends sorts the rows together
    handleRibbonCommand(h.ctx, 'sort-custom:0:1d')
    await new Promise((resolve) => setTimeout(resolve, 0))
    expect(h.values()).toEqual([
      ['Ann', 90, 'Oslo'],
      ['Bob', 80, 'Bern'],
      ['Cara', 70, 'Rome'],
    ])
  })

  it('continue: opens the dialog on the selection as it is', () => {
    const h = setup(PEOPLE)
    h.select('B1:B3')
    const keys = opened(h)
    h.questions[0]!(false)
    expect(h.selection()).toBe('B1:B3')
    expect(keys).toEqual([null])
  })

  it('opens the dialog at once when there is nothing to ask', () => {
    const whole = setup(PEOPLE)
    whole.select('A1:C3')
    expect(opened(whole)).toEqual([null])
    expect(whole.questions).toHaveLength(0)

    // one row is refused by the sort itself, as before
    const oneRow = setup(PEOPLE)
    oneRow.select('B1')
    expect(opened(oneRow)).toEqual([null])
    expect(oneRow.questions).toHaveLength(0)

    const streamed = setup(PEOPLE, fileState({ preloadComplete: false }))
    streamed.select('B1:B3')
    expect(opened(streamed)).toEqual([null])
    expect(streamed.questions).toHaveLength(0)
  })
})
