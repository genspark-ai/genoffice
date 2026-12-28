/**
 * Conditional formats and data validation, when rows or columns are inserted or
 * removed.
 *
 * Univer cuts a rule into pieces where its formula refers to cells that move.
 * After an insert, a piece starts at the new row but has the formula for the row
 * after it, so every row is judged by the row below. The source of a dropdown
 * list isn't moved at all, and on another sheet it becomes a reference to the
 * app's id of the workbook, which means nothing in the saved file.
 *
 * This takes over from it. rule-formula-moves.ts says what becomes of a formula and
 * where a rule has to be split.
 */
import {
  generateRandomId,
  ICommandService,
  IUniverInstanceService,
  Tools,
  type ICommandInfo,
  type IMutationInfo,
  type Injector,
  type IRange,
} from '@univerjs/core'
import {
  AddDataValidationMutation,
  DataValidatorRegistryService,
  getRuleSetting,
  RemoveDataValidationMutation,
  UpdateDataValidationMutation,
  UpdateRuleType,
} from '@univerjs/data-validation'
import {
  getSheetCommandTarget,
  getVisibleRanges,
  handleCommonDefaultRangeChangeWithEffectRefCommands,
  InsertColCommand,
  InsertRowCommand,
  RemoveColByRangeCommand,
  RemoveColCommand,
  RemoveRowByRangeCommand,
  RemoveRowCommand,
  SheetInterceptorService,
  type EffectRefRangeParams,
  type RefRangeService,
} from '@univerjs/sheets'
import {
  AddConditionalRuleMutation,
  CFRuleType,
  CFSubRuleType,
  CFValueType,
  ConditionalFormattingRuleModel,
  DeleteConditionalRuleMutation,
  DeleteConditionalRuleMutationUndoFactory,
  MoveConditionalRuleMutation,
  SetConditionalRuleMutation,
  type IConditionFormattingRule,
  type IValueConfig,
} from '@univerjs/sheets-conditional-formatting'
import { SheetDataValidationModel } from '@univerjs/sheets-data-validation'
import { FormulaRefRangeService } from '@univerjs/sheets-formula'

import { qualifierMatches, shiftFormulaText } from '@genoffice/xlsx-gateway/gateway/xlsx-structure'

import {
  lineChange,
  moveRule,
  moveWholeFormula,
  placeAfter,
  SIZE,
  type Axis,
  type Cell,
  type Span,
} from './rule-formula-moves'
import type { UniverRuntime } from './univer-state'

/** The formula that every cell of a format has for itself, if there is one. */
const cellFormula = ({ rule }: IConditionFormattingRule): string | null =>
  rule.type === CFRuleType.highlightCell && rule.subType === CFSubRuleType.formula
    ? rule.value
    : null

function withFormulas(
  format: IConditionFormattingRule,
  /** for each cell */
  formula: string | null,
  /** for the thresholds, which are the same for all cells */
  move: (formula: string) => string,
): IConditionFormattingRule['rule'] {
  const next = Tools.deepClone(format.rule)
  const threshold = (value: IValueConfig): void => {
    if (value.type === CFValueType.formula) value.value = move(String(value.value))
  }
  if (next.type === CFRuleType.dataBar) {
    threshold(next.config.min)
    threshold(next.config.max)
  } else if (next.type === CFRuleType.colorScale || next.type === CFRuleType.iconSet) {
    for (const { value } of next.config) threshold(value)
  } else if (next.subType === CFSubRuleType.formula && formula !== null) {
    next.value = formula
  }
  return next
}

/** A number, date or time. Rules from a file have their other formulas without a "=", too. */
const LITERAL = /^[-+.,:/\s\d]*(?:[ap]m)?$/i

/**
 * For a rule that saving moves in the file in just the same way. The app doesn't have
 * to write the rules of its sheet then, which would also lose the ones that it can't show.
 */
const MOVED_IN_FILE = { movedInFile: true }

/**
 * For a format whose limits are cells in the file. The app has their values instead, so it
 * can't tell where the cells go, and writes the format when its range moves.
 */
export const withLimitsInCells = (format: IConditionFormattingRule): IConditionFormattingRule =>
  Object.assign(format, { limitsInCells: true })

const ROW_COMMANDS: readonly string[] = [InsertRowCommand.id, RemoveRowCommand.id]
const COLUMN_COMMANDS: readonly string[] = [InsertColCommand.id, RemoveColCommand.id]
const changesRowsOrColumns = ({ id }: ICommandInfo): boolean =>
  ROW_COMMANDS.includes(id) || COLUMN_COMMANDS.includes(id)

const FIELDS = {
  row: ['startRow', 'endRow'],
  column: ['startColumn', 'endColumn'],
} as const

/** From where to where a range goes. Whole rows and columns can have NaN. */
function span(range: IRange, axis: Axis): [number, number] {
  const [start, end] = FIELDS[axis]
  return [range[start] || 0, Number.isNaN(range[end]) ? SIZE[axis] - 1 : range[end]]
}

/** Conditional formats count from the top left range, validation from the first one. */
const topLeft = (cells: readonly Cell[]): number =>
  cells.reduce((best, { row, column }, i) => {
    const { row: bestRow, column: bestColumn } = cells[best]!
    return row < bestRow || (row === bestRow && column < bestColumn) ? i : best
  }, 0)
const firstOne = (): number => 0

interface Target {
  readonly unitId?: string
  readonly subUnitId?: string
}
interface Mutations {
  readonly redos: IMutationInfo[]
  readonly undos: IMutationInfo[]
}

function ruleMutations(
  injector: Injector,
  command: ICommandInfo,
  /** the sheet that loses rows or columns */
  losing: Target,
): Mutations {
  const redos: IMutationInfo[] = []
  const undos: IMutationInfo[] = []
  const inserting = command.id === InsertRowCommand.id || command.id === InsertColCommand.id
  const params = { ...(!inserting && losing), ...(command.params as { range: IRange } & Target) }
  const target = getSheetCommandTarget(injector.get(IUniverInstanceService), params)
  if (!target) return { redos, undos }
  const { unitId, workbook, worksheet } = target
  const changed = worksheet.getSheetId()
  const changedName = worksheet.getName()
  const axis = ROW_COMMANDS.includes(command.id) ? 'row' : 'column'
  const [startField, endField] = FIELDS[axis]
  // Rows that a filter hides are not removed.
  const removed =
    command.id === RemoveRowCommand.id
      ? getVisibleRanges([params.range], injector, unitId, changed)
      : [params.range]
  const change = lineChange(
    axis,
    inserting,
    removed.map((range) => {
      const [start, end] = span(range, axis)
      return { start, end }
    }),
  )
  const namesChanged = (qualifier: string | undefined): boolean =>
    qualifier !== undefined && qualifierMatches(qualifier, changedName)

  /** What the save makes of a formula in the file, or null if it refuses it. */
  const inFile = (formula: string, moves: boolean): string | null => {
    try {
      return [...change.blocks].reverse().reduce((text, { start, end }) => {
        const count = end - start + 1
        const shift = {
          boundary: start,
          delta: inserting ? count : -count,
          deleted: inserting ? null : { start, end },
        }
        return shiftFormulaText(text, changedName, shift, axis, !moves)
      }, formula)
    } catch {
      return null
    }
  }

  /** The lines that a range has after the change. An insert at its edge can make it longer. */
  const linesAfter = (range: IRange): Span => {
    const [start, end] = span(range, axis)
    if (!inserting || Number.isNaN(range[startField]) || Number.isNaN(range[endField])) {
      return Number.isNaN(range[endField])
        ? { start, end }
        : { start: placeAfter(start, change, 'start'), end: placeAfter(end, change, 'end') }
    }
    const [moved] = handleCommonDefaultRangeChangeWithEffectRefCommands(range, {
      id: command.id,
      params,
    } as EffectRefRangeParams)
    return moved ? { start: moved[startField], end: moved[endField] } : { start, end: start - 1 }
  }
  const last = SIZE[axis] - 1
  const withLines = (range: IRange, { start, end }: Span): IRange =>
    Number.isNaN(range[endField])
      ? range
      : { ...range, [startField]: start, [endField]: Math.min(end, last) }
  /** Also if it looks the same as before: the file has to be told that the range ends there. */
  const isCutOff = (lines: readonly Span[]): boolean => lines.some(({ end }) => end > last)
  /** The lines that the ranges have in the file, once the save has moved them. */
  const linesInFile = (ranges: readonly IRange[], moves: boolean): Span[] =>
    ranges
      .map((range) => {
        const [start, end] = span(range, axis)
        if (!moves) return { start, end }
        return { start: placeAfter(start, change, 'start'), end: placeAfter(end, change, 'end') }
      })
      .filter(({ start, end }) => start <= end)

  /** A rule after the change, in one or more pieces. */
  const pieces = (
    ranges: IRange[],
    formulas: readonly string[],
    first: (cells: readonly Cell[]) => number,
    /** whether it is on the sheet that changes */
    moves: boolean,
  ) => {
    const lines = ranges.map((range) => {
      if (moves) return linesAfter(range)
      const [start, end] = span(range, axis)
      return { start, end }
    })
    const areas = ranges.map((range, i) => {
      const spans = (['row', 'column'] as const).map((at) => {
        const [start, end] = span(range, at)
        return [at, { start, end }] as const
      })
      return { from: Object.fromEntries(spans) as Record<Axis, Span>, to: lines[i]! }
    })
    const parts = moveRule(
      areas,
      formulas,
      change,
      (qualifier) => (qualifier === undefined ? moves : namesChanged(qualifier)),
      first,
    )
    const moved = parts.map(({ spans, formulas }) => ({
      ranges: spans.map((piece) => withLines(ranges[piece.range]!, piece)),
      formulas,
    }))
    // moveRule can leave out the first lines, and the save doesn't.
    const kept = parts[0]?.spans.map(({ start, end }) => ({ start, end }))
    const inPlace = Tools.diffValue(kept, linesInFile(ranges, moves))
    return { moved, inPlace, cutOff: isCutOff(lines) }
  }

  const formats = injector.get(ConditionalFormattingRuleModel)
  const validations = injector.get(SheetDataValidationModel)
  const validators = injector.get(DataValidatorRegistryService)
  for (const sheet of workbook.getSheets()) {
    const subUnitId = sheet.getSheetId()
    const moves = subUnitId === changed
    const changesSheet = (qualifier: string | undefined): boolean =>
      qualifier === undefined ? moves : namesChanged(qualifier)
    const moveWhole = (formula: string): string => moveWholeFormula(formula, change, changesSheet)

    for (const format of formats.getSubunitRules(unitId, subUnitId) ?? []) {
      const at = { unitId, subUnitId, cfId: format.cfId }
      const set = (value: IConditionFormattingRule, flag = {}): IMutationInfo => ({
        id: SetConditionalRuleMutation.id,
        params: { ...at, ...flag, rule: value },
      })
      const formula = cellFormula(format)
      const { moved, inPlace, cutOff } = pieces(
        format.ranges,
        formula === null ? [] : [formula],
        topLeft,
        moves,
      )
      const [piece, ...others] = moved.map(({ ranges, formulas }) => ({
        ...format,
        ranges,
        rule: withFormulas(format, formulas[0] ?? null, moveWhole),
      }))
      if (!piece) {
        redos.push({ id: DeleteConditionalRuleMutation.id, params: at })
        undos.push(...DeleteConditionalRuleMutationUndoFactory(injector, at))
        continue
      }
      const isUnchanged = others.length === 0 && !cutOff && Tools.diffValue(piece, format)
      // With several ranges, the save can move the formula all the same.
      if (isUnchanged && (formula === null || inFile(formula, moves) === formula)) continue
      const same =
        !('limitsInCells' in format) &&
        others.length === 0 &&
        !cutOff &&
        inPlace &&
        (formula === null
          ? Tools.diffValue(piece.rule, format.rule)
          : inFile(formula, moves) === cellFormula(piece))
      redos.push(set(piece, same ? MOVED_IN_FILE : {}))
      // The save knows nothing of an insert that was undone, but a deletion can be in the file already.
      undos.push(set(Tools.deepClone(format), same && inserting ? MOVED_IN_FILE : {}))
      for (const other of others) {
        const cfId = formats.createCfId(unitId, subUnitId)
        redos.push(
          {
            id: AddConditionalRuleMutation.id,
            params: { unitId, subUnitId, rule: { ...other, cfId } },
          },
          // It is added at the top, but has the priority of the first piece.
          {
            id: MoveConditionalRuleMutation.id,
            params: {
              unitId,
              subUnitId,
              start: { id: cfId, type: 'self' },
              end: { id: format.cfId, type: 'after' },
            },
          },
        )
        undos.push({
          id: DeleteConditionalRuleMutation.id,
          params: { unitId, subUnitId, cfId },
        })
      }
    }

    validations.getRules(unitId, subUnitId).forEach((rule, index) => {
      const at = { unitId, subUnitId, source: 'patched' }
      const perCell = validators.getValidatorItem(rule.type)?.offsetFormulaByRange === true
      const isFormula = (text: string | undefined): text is string =>
        text !== undefined && (text.startsWith('=') || (perCell && !LITERAL.test(text)))
      const { formula1, formula2 } = rule
      const texts = [formula1, formula2]
      const each = perCell ? texts.filter(isFormula) : []
      const { moved, cutOff } = pieces(rule.ranges, each, firstOne, moves)
      const [piece, ...others] = moved.map(({ ranges, formulas }) => {
        const written = [...formulas]
        const [next1, next2] = texts.map((text) =>
          !isFormula(text) ? text : (written.shift() ?? moveWhole(text)),
        )
        return { ranges, formula1: next1, formula2: next2 }
      })
      if (!piece) {
        // Univer still removes the types that have no formula for each cell, like lists.
        if (!perCell) return
        redos.push({ id: RemoveDataValidationMutation.id, params: { ...at, ruleId: rule.uid } })
        undos.push({
          id: AddDataValidationMutation.id,
          params: { ...at, rule: Tools.deepClone(rule), index },
        })
        return
      }
      const before = { ranges: rule.ranges, formula1, formula2 }
      const isUnchanged = others.length === 0 && !cutOff && Tools.diffValue(piece, before)
      if (isUnchanged && texts.every((text) => !isFormula(text) || inFile(text, moves) === text)) {
        return
      }
      const stays = others.length === 0 && Tools.diffValue(piece.ranges, rule.ranges)
      const movesInFile = (was: string | undefined, now: string | undefined): boolean =>
        !isFormula(was) || (!was.includes('!') && inFile(was, true) === now)
      const same =
        moves &&
        stays &&
        !cutOff &&
        movesInFile(formula1, piece.formula1) &&
        movesInFile(formula2, piece.formula2)
      const update = (payload: typeof before, flag = {}): IMutationInfo => ({
        id: UpdateDataValidationMutation.id,
        params: {
          ...at,
          ...flag,
          ruleId: rule.uid,
          // Ranges that are set again would take cells away from the other rules.
          payload: stays
            ? {
                type: UpdateRuleType.SETTING,
                payload: {
                  ...getRuleSetting(rule),
                  formula1: payload.formula1,
                  formula2: payload.formula2,
                },
              }
            : { type: UpdateRuleType.ALL, payload },
        },
      })
      redos.push(update(piece, same ? MOVED_IN_FILE : {}))
      undos.push(update(Tools.deepClone(before), same && inserting ? MOVED_IN_FILE : {}))
      others.forEach((other, i) => {
        const uid = generateRandomId()
        redos.push({
          id: AddDataValidationMutation.id,
          params: { ...at, rule: { ...rule, ...other, uid }, index: index + 1 + i },
        })
        undos.push({ id: RemoveDataValidationMutation.id, params: { ...at, ruleId: uid } })
      })
    })
  }
  return { redos, undos }
}

export function installRuleMoves(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  // Only the two kinds of rules use this service. For these commands it has nothing to do now.
  const service = injector.get(FormulaRefRangeService) as unknown as {
    _refRangeService: RefRangeService
  }
  type Callback = Parameters<RefRangeService['registerRefRange']>[1]
  // Univer calls a callback once, however many ranges it is registered for.
  const callbacks = new WeakMap<Callback, Callback>()
  const others = (callback: Callback): Callback => {
    const known = callbacks.get(callback)
    if (known) return known
    const wrapped: Callback = (command) =>
      changesRowsOrColumns(command) ? { redos: [], undos: [] } : callback(command)
    callbacks.set(callback, wrapped)
    return wrapped
  }
  const refRanges = service._refRangeService
  const registerRefRange: RefRangeService['registerRefRange'] = (range, callback, ...sheet) =>
    refRanges.registerRefRange(range, others(callback), ...sheet)
  service._refRangeService = Object.assign(Object.create(refRanges), { registerRefRange })

  // Univer removes rows and columns with these two. They know the sheet, but they
  // don't name it when they ask for mutations.
  const removals: readonly string[] = [RemoveRowByRangeCommand.id, RemoveColByRangeCommand.id]
  let losing: Target = {}
  const disposables = [
    injector.get(ICommandService).beforeCommandExecuted(({ id, params }) => {
      if (removals.includes(id)) losing = params as Target
    }),
    injector.get(SheetInterceptorService).interceptCommand({
      // after Univer's own, which still move the ranges of a dropdown list
      priority: -1,
      getMutations: (command) =>
        changesRowsOrColumns(command)
          ? ruleMutations(injector, command, losing)
          : { redos: [], undos: [] },
    }),
  ]
  return { dispose: () => disposables.forEach((disposable) => disposable.dispose()) }
}
