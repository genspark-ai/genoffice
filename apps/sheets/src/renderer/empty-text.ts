/**
 * An empty text isn't an empty cell, as in Excel.
 *
 * Formulas like =IF(A2="","",A2*B2) return an empty text for the rows that aren't
 * filled in yet. Univer takes this result for an empty cell if the formula that reads
 * it is calculated in the same go, but not if it is calculated later on its own. So
 * COUNTA(C2:C3) could be 1 in one cell and 2 in the next one. ISBLANK(C2) and C2=0 were
 * TRUE after most edits, and =IF(A2>0,C2,"") showed a 0.
 *
 * Both are still equal: C2=D2 is TRUE if D2 is empty, and so is EXACT(C2,D2).
 *
 * In COUNTIF, SUMIFS and the others with criteria, "<>" finds every cell that isn't
 * empty, also those with an empty text, and "=" only the empty ones. Without a value,
 * like ">="&F1 with an empty F1, the other operators find nothing. Univer counted all
 * empty cells there.
 *
 * TRUE<>"" was FALSE, so =IF(A2<>"","done","open") was "open" for a ticked checkbox.
 */
import {
  ArrayValueObject,
  BaseReferenceObject,
  BooleanValueObject,
  FUNCTION_NAMES_MATH,
  FUNCTION_NAMES_STATISTICAL,
  FUNCTION_NAMES_TEXT,
  functionEngineering,
  functionMath,
  functionStatistical,
  functionText,
  NullValueObject,
  StringValueObject,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

/// The first criterion of a function. The others are two arguments further each.
const FIRST_CRITERION = new Map<string, number>([
  [FUNCTION_NAMES_STATISTICAL.COUNTIF, 1],
  [FUNCTION_NAMES_STATISTICAL.COUNTIFS, 1],
  [FUNCTION_NAMES_MATH.SUMIF, 1],
  [FUNCTION_NAMES_STATISTICAL.AVERAGEIF, 1],
  [FUNCTION_NAMES_MATH.SUMIFS, 2],
  [FUNCTION_NAMES_STATISTICAL.AVERAGEIFS, 2],
  [FUNCTION_NAMES_STATISTICAL.MAXIFS, 2],
  [FUNCTION_NAMES_STATISTICAL.MINIFS, 2],
])

const OPERATORS: ReadonlySet<unknown> = new Set(['=', '<>', '>', '>=', '<', '<='])

/// These are right for an empty cell, but not for an empty text: UNICODE shows nothing
/// instead of #VALUE!, and HEX2DEC and the like are #NUM! instead of 0.
const TEXT_LIKE_EMPTY = /^(UNICODE|(BIN|HEX|OCT)2(BIN|DEC|HEX|OCT))$/

/// A criterion that is only an operator. It doesn't say that it is a string, so Univer
/// compares the cells with it as it is and doesn't split it into "<>" and "".
class BareCriterion extends StringValueObject {
  override isString(): boolean {
    return false
  }
}

type Change = (value: BaseValueObject) => BaseValueObject

const bareCriterion: Change = (value) =>
  value.isString() && OPERATORS.has(value.getValue())
    ? new BareCriterion(`${value.getValue()}`)
    : value
const emptyAsText: Change = (value) => (value.isNull() ? StringValueObject.create('') : value)
const textAsEmpty: Change = (value) =>
  value.isString() && value.getValue() === '' ? NullValueObject.create() : value

function changeEach(argument: BaseValueObject, change: Change): BaseValueObject {
  const values = argument.isReferenceObject()
    ? (argument as unknown as BaseReferenceObject).toArrayValueObject()
    : argument
  return values.isArray() ? (values as ArrayValueObject).mapValue(change) : change(values)
}

/// What to change in an argument of a function before it is calculated.
function changeOf(name: string, index: number): Change | undefined {
  const first = FIRST_CRITERION.get(name)
  if (first !== undefined) {
    return index >= first && (index - first) % 2 === 0 ? bareCriterion : undefined
  }
  if (name === FUNCTION_NAMES_TEXT.EXACT) return emptyAsText
  return TEXT_LIKE_EMPTY.test(name) ? textAsEmpty : undefined
}

export function installEmptyTextFix(): { dispose(): void } {
  const restore: (() => void)[] = []

  const reference = BaseReferenceObject.prototype
  const { getCellData } = reference
  reference.getCellData = function (row, column) {
    const cell = getCellData.call(this, row, column)
    if (cell?.v !== '' || cell.f || cell.si) return cell
    // A result comes without its formula, and then it looks like a cell that was cleared.
    const cleared = this.getCurrentActiveSheetData()?.cellData.getValue(row, column) === cell
    return cleared ? cell : { ...cell, f: '=""' }
  }
  restore.push(() => {
    reference.getCellData = getCellData
  })

  const text = StringValueObject.prototype
  const { compare: compareText } = text
  text.compare = function (value, operator, isCaseSensitive) {
    if (value.isNull()) return this.compareBy('', operator, isCaseSensitive)
    return compareText.call(this, value, operator, isCaseSensitive)
  }
  restore.push(() => {
    text.compare = compareText
  })

  const bool = BooleanValueObject.prototype
  const { compareBy } = bool
  bool.compareBy = function (value, operator) {
    if (operator === '<>' && typeof value !== 'boolean') return BooleanValueObject.create(true)
    return compareBy.call(this, value, operator)
  }
  restore.push(() => {
    bool.compareBy = compareBy
  })

  const array = ArrayValueObject.prototype
  const { compare: compareArray } = array
  array.compare = function (value, operator, isCaseSensitive) {
    if (!(value instanceof BareCriterion)) {
      return compareArray.call(this, value, operator, isCaseSensitive)
    }
    const criterion = value.getValue()
    return this.mapValue((cell) =>
      BooleanValueObject.create(criterion === (cell.isNull() ? '=' : '<>')),
    )
  }
  restore.push(() => {
    array.compare = compareArray
  })

  const builtins = [
    ...functionEngineering,
    ...functionMath,
    ...functionStatistical,
    ...functionText,
  ]
  for (const [builtin, builtinName] of builtins) {
    const name = builtinName as string
    if (!changeOf(name, FIRST_CRITERION.get(name) ?? 0)) continue
    const { prototype } = builtin as unknown as { prototype: BaseFunction }
    const { calculate } = prototype
    prototype.calculate = function (...args) {
      const changed = args.map((argument, index) => {
        const change = changeOf(name, index)
        return change ? changeEach(argument, change) : argument
      })
      return calculate.apply(this, changed)
    }
    restore.push(() => {
      prototype.calculate = calculate
    })
  }

  return {
    dispose() {
      for (const undo of restore) undo()
    },
  }
}
