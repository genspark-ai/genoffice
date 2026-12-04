import {
  CellValueType,
  DOCS_NORMAL_EDITOR_UNIT_ID_KEY,
  EDITOR_ACTIVATED,
  FOCUSING_FX_BAR_EDITOR,
  ICommandService,
  IContextService,
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  RANGE_TYPE,
  Univer,
  UniverInstanceType,
  type ICellData,
  type Workbook,
} from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { DocSelectionManagerService } from '@univerjs/docs'
import { CoverContentCommand, IEditorService } from '@univerjs/docs-ui'
import {
  IDefinedNamesService,
  LexerTreeBuilder,
  UniverFormulaEnginePlugin,
} from '@univerjs/engine-formula'
import { IRenderManagerService } from '@univerjs/engine-render'
import {
  INumfmtService,
  IRefSelectionsService,
  REF_SELECTIONS_ENABLED,
  SheetInterceptorService,
  SheetsSelectionsService,
  UniverSheetsPlugin,
} from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import { IEditorBridgeService } from '@univerjs/sheets-ui'
import { RefSelectionsRenderService } from '@univerjs/sheets-formula-ui'
import { BehaviorSubject, Subject } from 'rxjs'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import {
  analyzePlusMinusRefSelection,
  applyPlusMinusRefPick,
  installPlusMinusFormulaSupport,
  isPlainSignedNumberInput,
  normalizePlusMinusFormula,
} from '../src/renderer/formula-prefix'
import type { UniverRuntime } from '../src/renderer/univer-state'

describe('isPlainSignedNumberInput', () => {
  it.each([
    '+42',
    '-42',
    '+12.5',
    '-12.5',
    '+.5',
    '-.5',
    '+1.5e3',
    '-1.5e3',
    '+1.23e-4',
    '-10%',
    '+10%',
    '+$100',
    '-$100',
    '+1,234.56',
    '-1,234.56',
    '+ 42',
    '- 42',
  ])('treats %s as a plain number rather than a formula', (input) => {
    expect(isPlainSignedNumberInput(input)).toBe(true)
  })

  it.each([
    '+20*20',
    '-10+5',
    '+A1*2',
    '-SUM(A1:A3)',
    '+B1*C1',
    '-B1*C1',
    '+(1+2)',
    '-(1+2)',
    '+1/2',
    '-1/2',
    '+',
    '-',
    '42',
    '=1+1',
  ])('does not treat %s as a plain signed number', (input) => {
    expect(isPlainSignedNumberInput(input)).toBe(false)
  })
})

describe('normalizePlusMinusFormula', () => {
  const lexer = new LexerTreeBuilder()

  it.each([
    ['+20*20', '=+20*20'],
    ['-10+5', '=-10+5'],
    ['+A1*2', '=+A1*2'],
    ['-SUM(A1:A3)', '=-SUM(A1:A3)'],
    ['+sum(a1:a3)', '=+SUM(A1:A3)'],
    ['-sum(a1:a3)', '=-SUM(A1:A3)'],
    ['+SUM(A1:A3', '=+SUM(A1:A3)'],
    ['+B1*C1', '=+B1*C1'],
    ['-B1*C1', '=-B1*C1'],
    ['+(1+2)*3', '=+(1+2)*3'],
    ['-(1+2)*3', '=-(1+2)*3'],
    ['+1/2', '=+1/2'],
    ['-1/2', '=-1/2'],
    ["+'Sheet 2'!a1+1", "=+'Sheet 2'!A1+1"],
  ])('normalizes %s to %s', (input, expected) => {
    expect(normalizePlusMinusFormula(input, lexer)).toBe(expected)
  })

  it.each([
    '+42',
    '-42',
    '+12.5',
    '-12.5',
    '+1.5e3',
    '-10%',
    '+1,234.56',
    '-1,234.56',
    '+',
    '-',
    '---',
    '- item',
    '- buy milk',
    ' +20*20',
    '=20*20',
  ])('leaves %s un-normalized (null)', (input) => {
    expect(normalizePlusMinusFormula(input, lexer)).toBeNull()
  })

  it('normalizes defined names starting with + or - when present', () => {
    expect(
      normalizePlusMinusFormula('+TaxRate', lexer, {
        definedNameExists: (name) => name === 'TaxRate',
      }),
    ).toBe('=+TaxRate')
    expect(
      normalizePlusMinusFormula('-TaxRate', lexer, {
        definedNameExists: (name) => name === 'TaxRate',
      }),
    ).toBe('=-TaxRate')
  })

  it('converts decimal-comma expressions to canonical syntax', () => {
    const commaSep = { decimal: ',' as const, group: '.' }
    expect(normalizePlusMinusFormula('+1,5*2', lexer, { separators: commaSep })).toBe('=+1.5*2')
    expect(normalizePlusMinusFormula('-SUM(A1;A3)', lexer, { separators: commaSep })).toBe(
      '=-SUM(A1,A3)',
    )
  })
})

describe('analyzePlusMinusRefSelection & applyPlusMinusRefPick', () => {
  const lexer = new LexerTreeBuilder()

  it('arms adding mode right after leading + or - or formula operators', () => {
    expect(analyzePlusMinusRefSelection('+', 1, lexer)).toEqual({ mode: 'adding', insertAt: 1 })
    expect(analyzePlusMinusRefSelection('-', 1, lexer)).toEqual({ mode: 'adding', insertAt: 1 })
    expect(analyzePlusMinusRefSelection('+20*', 4, lexer)).toEqual({ mode: 'adding', insertAt: 4 })
    expect(analyzePlusMinusRefSelection('-SUM(', 5, lexer)).toEqual({ mode: 'adding', insertAt: 5 })
  })

  it('arms editing mode right after an existing reference in a + or - draft', () => {
    expect(analyzePlusMinusRefSelection('+B1', 3, lexer)).toEqual({
      mode: 'editing',
      refStart: 1,
      refEnd: 3,
    })
  })

  it('disarms for plain numbers, prose, mid-number carets, and inside quotes', () => {
    expect(analyzePlusMinusRefSelection('-4', 2, lexer)).toBeNull()
    expect(analyzePlusMinusRefSelection('-42', 3, lexer)).toBeNull()
    expect(analyzePlusMinusRefSelection('+12.5', 5, lexer)).toBeNull()
    expect(analyzePlusMinusRefSelection('- item', 6, lexer)).toBeNull()
    expect(analyzePlusMinusRefSelection('+"hello+', 8, lexer)).toBeNull()
    expect(analyzePlusMinusRefSelection('+20*20', 4, lexer)).toBeNull()
    expect(analyzePlusMinusRefSelection('=+', 2, lexer)).toBeNull()
  })

  it('splices picked references accurately during drag and on end', () => {
    expect(applyPlusMinusRefPick('+', { mode: 'adding', insertAt: 1 }, 'B1', false)).toEqual({
      text: '+B1',
      caretOffset: 3,
    })
    expect(applyPlusMinusRefPick('+', { mode: 'adding', insertAt: 1 }, 'B1', true)).toEqual({
      text: '=+B1',
      caretOffset: 4,
    })
    expect(applyPlusMinusRefPick('-', { mode: 'adding', insertAt: 1 }, 'B1', true)).toEqual({
      text: '=-B1',
      caretOffset: 4,
    })
    expect(
      applyPlusMinusRefPick('+B1', { mode: 'editing', refStart: 1, refEnd: 3 }, 'C2', true),
    ).toEqual({
      text: '=+C2',
      caretOffset: 4,
    })
  })
})

function createMockRuntimeHarness() {
  const contextValues = new Map<string, unknown>([[EDITOR_ACTIVATED, true]])
  const docBodies = new Map<string, string>([[DOCS_NORMAL_EDITOR_UNIT_ID_KEY, '\r\n']])
  const editorRanges = new Map<string, Array<{ startOffset: number; endOffset: number }>>()
  const textSelection$ = new Subject<{ unitId: string }>()
  const visible$ = new BehaviorSubject<{ visible: boolean }>({ visible: true })
  const selectionMoveStart$ = new Subject<Array<{ rangeWithCoord: Record<string, unknown> }>>()
  const selectionMoving$ = new Subject<Array<{ rangeWithCoord: Record<string, unknown> }>>()
  const selectionMoveEnd$ = new BehaviorSubject<Array<{ rangeWithCoord: Record<string, unknown> }>>(
    [],
  )
  const currentUnit$ = new BehaviorSubject<{ getUnitId(): string } | null>(null)

  let forceKeepVisible = false
  let changingEnabled = false
  let skipLastEnabled = false
  let focusedEditorId: string | null = DOCS_NORMAL_EDITOR_UNIT_ID_KEY
  let clearedRefSelections = 0

  const workbook = {
    getUnitId: () => 'wb-test',
    getActiveSheet: () => ({
      getSheetId: () => 's1',
      getName: () => 'Sheet1',
    }),
  }
  currentUnit$.next(workbook)

  const interceptorHandlers: Array<{
    priority: number
    handler: (
      value: ICellData | null,
      context: unknown,
      next: (v: ICellData | null) => unknown,
    ) => unknown
  }> = []

  const lexer = new LexerTreeBuilder()

  const refSelectionsRenderService = {
    selectionMoveStart$: selectionMoveStart$.asObservable(),
    selectionMoving$: selectionMoving$.asObservable(),
    selectionMoveEnd$: selectionMoveEnd$.asObservable(),
    setSkipLastEnabled(enabled: boolean) {
      skipLastEnabled = enabled
    },
    enableSelectionChanging() {
      changingEnabled = true
      return {
        dispose() {
          changingEnabled = false
        },
      }
    },
  }

  const services = new Map<unknown, unknown>([
    [
      SheetInterceptorService,
      {
        writeCellInterceptor: {
          intercept: (_key: unknown, item: { priority?: number; handler: never }) => {
            interceptorHandlers.push({ priority: item.priority ?? 0, handler: item.handler })
            return () => {}
          },
        },
      },
    ],
    [INumfmtService, { getValue: () => null }],
    [IDefinedNamesService, { getValueByName: () => null }],
    [LexerTreeBuilder, lexer],
    [
      ICommandService,
      {
        syncExecuteCommand: (
          id: string,
          params: {
            unitId: string
            body?: { dataStream: string }
            textRanges?: Array<{ startOffset: number; endOffset: number }>
          },
        ) => {
          if (id === CoverContentCommand.id && params.body) {
            docBodies.set(params.unitId, `${params.body.dataStream}\r\n`)
            if (params.textRanges) editorRanges.set(params.unitId, params.textRanges)
          }
          return true
        },
      },
    ],
    [
      IContextService,
      {
        getContextValue: (key: string) => contextValues.get(key) ?? false,
        setContextValue: (key: string, value: unknown) => {
          contextValues.set(key, value)
        },
      },
    ],
    [
      IEditorService,
      {
        getEditor: (unitId: string) => ({
          getSelectionRanges: () => editorRanges.get(unitId) ?? [],
          setSelectionRanges: (ranges: Array<{ startOffset: number; endOffset: number }>) => {
            editorRanges.set(unitId, ranges)
          },
        }),
        focus: (unitId: string) => {
          focusedEditorId = unitId
        },
      },
    ],
    [
      IEditorBridgeService,
      {
        visible$: visible$.asObservable(),
        isVisible: () => visible$.getValue(),
        getEditLocation: () => ({ unitId: 'wb-test', sheetId: 's1', row: 0, column: 3 }),
        enableForceKeepVisible: () => {
          forceKeepVisible = true
        },
        disableForceKeepVisible: () => {
          forceKeepVisible = false
        },
      },
    ],
    [
      DocSelectionManagerService,
      {
        textSelection$: textSelection$.asObservable(),
        getActiveTextRange: () => editorRanges.get(DOCS_NORMAL_EDITOR_UNIT_ID_KEY)?.[0] ?? null,
        replaceDocRanges: (
          ranges: Array<{ startOffset: number; endOffset: number }>,
          opt?: { unitId: string },
        ) => {
          editorRanges.set(opt?.unitId ?? DOCS_NORMAL_EDITOR_UNIT_ID_KEY, ranges)
        },
      },
    ],
    [
      IUniverInstanceService,
      {
        getCurrentUnitOfType: (type: unknown) =>
          type === UniverInstanceType.UNIVER_SHEET ? workbook : null,
        getCurrentTypeOfUnit$: () => currentUnit$.asObservable(),
        getUnit: (unitId: string, type: unknown) => {
          if (type !== UniverInstanceType.UNIVER_DOC) return undefined
          const dataStream = docBodies.get(unitId)
          if (dataStream === undefined) return undefined
          return { getBody: () => ({ dataStream }) }
        },
      },
    ],
    [
      IRenderManagerService,
      {
        getRenderById: () => ({
          with: (token: unknown) =>
            token === RefSelectionsRenderService ? refSelectionsRenderService : null,
        }),
      },
    ],
    [
      IRefSelectionsService,
      {
        clear: () => {
          clearedRefSelections += 1
        },
      },
    ],
    [
      SheetsSelectionsService,
      {
        getWorkbookSelections: () => ({
          getSelectionsOfWorksheet: () => [],
        }),
        setSelections: () => {},
      },
    ],
  ])

  const runtime = {
    univer: {
      __getInjector: () => ({
        get: (token: unknown) => services.get(token),
      }),
    },
  } as unknown as UniverRuntime

  const setEditorInput = (text: string, caret = text.length) => {
    docBodies.set(DOCS_NORMAL_EDITOR_UNIT_ID_KEY, `${text}\r\n`)
    editorRanges.set(DOCS_NORMAL_EDITOR_UNIT_ID_KEY, [{ startOffset: caret, endOffset: caret }])
    textSelection$.next({ unitId: DOCS_NORMAL_EDITOR_UNIT_ID_KEY })
  }

  return {
    runtime,
    setEditorInput,
    getEditorText: () =>
      (docBodies.get(DOCS_NORMAL_EDITOR_UNIT_ID_KEY) ?? '').replace(/\r?\n$/, ''),
    getCaret: () => editorRanges.get(DOCS_NORMAL_EDITOR_UNIT_ID_KEY)?.[0]?.startOffset ?? -1,
    getState: () => ({
      refSelectionsEnabled: Boolean(contextValues.get(REF_SELECTIONS_ENABLED)),
      forceKeepVisible,
      changingEnabled,
      skipLastEnabled,
      focusedEditorId,
      clearedRefSelections,
    }),
    setFxFocus: (fx: boolean) => {
      contextValues.set(FOCUSING_FX_BAR_EDITOR, fx)
    },
    emitDrag: (range: {
      startRow: number
      endRow: number
      startColumn: number
      endColumn: number
    }) => {
      const item = [{ rangeWithCoord: { ...range, rangeType: RANGE_TYPE.NORMAL } }]
      selectionMoveStart$.next(item)
      selectionMoving$.next(item)
      selectionMoveEnd$.next(item)
    },
  }
}

describe('click-to-reference controller for + and - formulas', () => {
  it('arms on leading + and -, inserts clicked cell reference, and normalizes to =...', () => {
    const harness = createMockRuntimeHarness()
    const installed = installPlusMinusFormulaSupport(harness.runtime)

    // Reproduction 2: D1 starts with '+' and clicks B1
    harness.setEditorInput('+', 1)
    expect(harness.getState().refSelectionsEnabled).toBe(true)
    expect(harness.getState().forceKeepVisible).toBe(true)
    expect(harness.getState().changingEnabled).toBe(true)

    harness.emitDrag({ startRow: 0, endRow: 0, startColumn: 1, endColumn: 1 })
    expect(harness.getEditorText()).toBe('=+B1')
    expect(harness.getCaret()).toBe(4)
    expect(harness.getState().refSelectionsEnabled).toBe(false)
    expect(harness.getState().forceKeepVisible).toBe(false)

    // Repeat starting with '-' and dragging B1:C2
    harness.setEditorInput('-', 1)
    expect(harness.getState().refSelectionsEnabled).toBe(true)
    harness.emitDrag({ startRow: 0, endRow: 1, startColumn: 1, endColumn: 2 })
    expect(harness.getEditorText()).toBe('=-B1:C2')
    expect(harness.getCaret()).toBe(7)

    // Typing a signed number ('-' then '4') disarms click-to-reference immediately
    harness.setEditorInput('-', 1)
    expect(harness.getState().refSelectionsEnabled).toBe(true)
    harness.setEditorInput('-4', 2)
    expect(harness.getState().refSelectionsEnabled).toBe(false)
    expect(harness.getState().forceKeepVisible).toBe(false)
    expect(harness.getState().changingEnabled).toBe(false)

    installed.dispose()
  })
})

describe('Univer cell edit commit & formula engine integration', () => {
  let univer: Univer
  let api: FUniver
  let interceptorService: SheetInterceptorService
  let installed: { dispose(): void }

  beforeAll(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb-int',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 30, columnCount: 10, cellData: {} } },
    })
    installed = installPlusMinusFormulaSupport({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    interceptorService = univer.__getInjector().get(SheetInterceptorService)
    api = FUniver.newAPI(univer)

    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    sheet.getRange('A1').setValue(10)
    sheet.getRange('A2').setValue(20)
    sheet.getRange('A3').setValue(30)
    sheet.getRange('B1').setValue(20)
    sheet.getRange('C1').setValue(20)
  }, 30_000)

  afterAll(() => {
    installed.dispose()
    univer.dispose()
  })

  function simulateCellCommit(
    address: string,
    rawInput: string,
    cellOverrides?: Partial<ICellData>,
  ) {
    const workbook = univer
      .__getInjector()
      .get(IUniverInstanceService)
      .getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)!
    const worksheet = workbook.getActiveSheet()
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    const range = sheet.getRange(address)
    const row = range.getRow()
    const col = range.getColumn()
    const draft: ICellData = {
      v: rawInput,
      f: null,
      si: null,
      p: null,
      ...cellOverrides,
    }
    const finalCell = interceptorService.onWriteCell(workbook, worksheet, row, col, draft)
    if (finalCell?.f) {
      sheet.getRange(address).setFormula(finalCell.f)
    } else if (finalCell) {
      sheet.getRange(address).setValue(finalCell)
    }
    return finalCell
  }

  it('evaluates + and - arithmetic and reference formulas and preserves plain numbers', async () => {
    simulateCellCommit('D1', '+20*20')
    simulateCellCommit('D2', '-10+5')
    simulateCellCommit('D3', '+A1*2')
    simulateCellCommit('D4', '-SUM(A1:A3)')
    simulateCellCommit('D5', '+B1*C1')
    simulateCellCommit('D6', '-B1*C1')
    const d7Commit = simulateCellCommit('D7', '-42')
    const d8Commit = simulateCellCommit('D8', '+12.5')
    simulateCellCommit('D9', '+20*20', { t: CellValueType.STRING })
    simulateCellCommit('D10', '+20*20', { t: CellValueType.FORCE_STRING })
    simulateCellCommit('D11', '- item')

    await new Promise((resolve) => setTimeout(resolve, 600))
    const sheet = api.getActiveWorkbook()!.getActiveSheet()

    expect(sheet.getRange('D1').getFormula()).toBe('=+20*20')
    expect(sheet.getRange('D1').getCellData()?.v).toBe(400)

    expect(sheet.getRange('D2').getFormula()).toBe('=-10+5')
    expect(sheet.getRange('D2').getCellData()?.v).toBe(-5)

    expect(sheet.getRange('D3').getFormula()).toBe('=+A1*2')
    expect(sheet.getRange('D3').getCellData()?.v).toBe(20)

    expect(sheet.getRange('D4').getFormula()).toBe('=-SUM(A1:A3)')
    expect(sheet.getRange('D4').getCellData()?.v).toBe(-60)

    expect(sheet.getRange('D5').getFormula()).toBe('=+B1*C1')
    expect(sheet.getRange('D5').getCellData()?.v).toBe(400)

    expect(sheet.getRange('D6').getFormula()).toBe('=-B1*C1')
    expect(sheet.getRange('D6').getCellData()?.v).toBe(-400)

    // Plain signed numbers remain non-formula values
    expect(d7Commit?.f).toBeNull()
    expect(sheet.getRange('D7').getFormula()).toBe('')
    expect(sheet.getRange('D7').getCellData()?.v).toBe(-42)

    expect(d8Commit?.f).toBeNull()
    expect(sheet.getRange('D8').getFormula()).toBe('')
    expect(sheet.getRange('D8').getCellData()?.v).toBe(12.5)

    // Text-formatted and apostrophe-forced cells keep literal text
    expect(sheet.getRange('D9').getFormula()).toBe('')
    expect(sheet.getRange('D9').getCellData()?.v).toBe('+20*20')

    expect(sheet.getRange('D10').getFormula()).toBe('')
    expect(sheet.getRange('D10').getCellData()?.v).toBe('+20*20')

    // Ordinary prose remains plain text
    expect(sheet.getRange('D11').getFormula()).toBe('')
    expect(sheet.getRange('D11').getCellData()?.v).toBe('- item')

    // Recalculates when referenced cells change
    sheet.getRange('B1').setValue(30)
    await new Promise((resolve) => setTimeout(resolve, 500))
    expect(sheet.getRange('D5').getCellData()?.v).toBe(600)
    expect(sheet.getRange('D6').getCellData()?.v).toBe(-600)
  })
})
