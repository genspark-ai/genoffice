/**
 * VLOOKUP, HLOOKUP, LOOKUP and MATCH in a sorted list, as in Excel.
 *
 * If several values are equal, Excel takes the last one. Univer stops at the first
 * one that its binary search meets, which can be any of them, and its MATCH takes the
 * first one. So with a balance beside each booking, the balance at the end of a day,
 * =LOOKUP(DATE(2026,3,31),A:A,C:C), was one from the middle of the day.
 *
 * MATCH also compared by how far away a value is, which doesn't work for text. So
 * =MATCH("zzz",A:A), the last row with a text, was the first one.
 */
import {
  ErrorType,
  ErrorValueObject,
  NumberValueObject,
  type ArrayValueObject,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

type Result = ReturnType<BaseFunction['calculate']>
type Builtin = new (name: string) => BaseFunction

const texts = new Intl.Collator()

/// Below 0 if the cell comes before the value, and above 0 if it comes after it.
function compare(cell: BaseValueObject, value: BaseValueObject): number {
  if (!value.isString()) return Number(cell.getValue()) - Number(value.getValue())
  const lower = (text: BaseValueObject): string => String(text.getValue()).toLocaleLowerCase()
  return texts.compare(lower(cell), lower(value))
}

/// The cells of the same type as the value, text or not. The others don't count.
function comparable(
  value: BaseValueObject,
  list: ArrayValueObject,
): [cells: BaseValueObject[], positions: number[]] {
  const { stringArray, stringPosition, numberArray, numberPosition } = list.flattenPosition()
  return value.isString() ? [stringArray, stringPosition] : [numberArray, numberPosition]
}

/// The last value that isn't greater, in a list that goes up.
function lastNotGreater(value: BaseValueObject, list: ArrayValueObject): number | undefined {
  const [cells, positions] = comparable(value, list)
  let found: number | undefined
  let low = 0
  let high = cells.length - 1
  while (low <= high) {
    const middle = Math.floor((low + high) / 2)
    if (compare(cells[middle]!, value) > 0) {
      high = middle - 1
    } else {
      found = positions[middle]
      low = middle + 1
    }
  }
  return found
}

/// The first equal value in a list that goes down, or else the last greater one.
function lastNotSmaller(value: BaseValueObject, list: ArrayValueObject): number | undefined {
  const [cells, positions] = comparable(value, list)
  const end = cells.findIndex((cell) => compare(cell, value) <= 0)
  if (end >= 0 && compare(cells[end]!, value) === 0) return positions[end]
  return positions[(end < 0 ? cells.length : end) - 1]
}

/// For VLOOKUP, HLOOKUP and LOOKUP. They only call this without an exact match.
export const takesLastMatch = (Original: Builtin): Builtin =>
  class extends Original {
    override binarySearch(
      value: BaseValueObject,
      searchArray: ArrayValueObject,
      resultArray: ArrayValueObject,
    ): BaseValueObject {
      if (value.isError()) return value
      const position = lastNotGreater(value, searchArray)
      if (position === undefined) return ErrorValueObject.create(ErrorType.NA)
      const isRow = resultArray.getRowCount() === 1
      const result = isRow ? resultArray.get(0, position) : resultArray.get(position, 0)
      return !result || result.isNull() ? NumberValueObject.create(0) : result
    }
  }

/// For MATCH. The builtin keeps the exact match and everything that is an error.
export const matchesLastValue = (Match: Builtin): Builtin =>
  class extends Match {
    override calculate(...args: BaseValueObject[]): Result {
      const [value, list, type] = args
      const order = type?.isError() ? 0 : this.getMatchTypeValue(type)
      if (!order || !value || value.isError() || !list?.isArray()) return super.calculate(...args)
      const vector = list as ArrayValueObject
      if (vector.getRowCount() > 1 && vector.getColumnCount() > 1) return super.calculate(...args)
      const match = (wanted: BaseValueObject): BaseValueObject => {
        if (wanted.isError()) return wanted
        const position = (order > 0 ? lastNotGreater : lastNotSmaller)(wanted, vector)
        if (position === undefined) return ErrorValueObject.create(ErrorType.NA)
        return NumberValueObject.create(position + 1)
      }
      return value.isArray() ? value.mapValue(match) : match(value)
    }
  }
