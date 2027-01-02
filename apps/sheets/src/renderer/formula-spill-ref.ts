/**
 * `A1#` is the range that the formula in A1 spills into.
 *
 * Univer parses it, but its handler answers #VALUE! for each one. And a formula that is the
 * reference alone, `=A1#`, reaches the parser as one word, which it reads as A1, one cell.
 */
import {
  AstTreeBuilder,
  ErrorType,
  ErrorValueObject,
  LexerNode,
  SuffixNodeFactory,
  type FunctionVariantType,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

type Areas = Record<string, Record<string, Record<number, Record<number, object>>> | undefined>
type Sheets<T> = Record<string, Record<string, T | undefined> | undefined>
interface Cells {
  getValue(row: number, column: number): { f?: string | null; si?: string | null } | undefined
}

/** The parts of a reference object that the public types leave out. */
interface Anchor {
  isCell(): boolean
  getRangePosition(): { startRow: number; startColumn: number }
  getUnitId(): string
  getSheetId(): string
  getRuntimeData(): Sheets<Cells>
  getRuntimeArrayFormulaRange(): Areas
  getArrayFormulaRange(): Areas
  getUnitData(): Sheets<{ cellData: Cells }>
  _createRange(range: object): FunctionVariantType & { setRefOffset(x: number, y: number): void }
}

interface Factory {
  checkAndCreateNodeType(param: LexerNode | string): { _handlerPound: typeof spilled } | undefined
}

function spilled(value: FunctionVariantType): FunctionVariantType {
  if (value.isError()) return value
  if (!value.isReferenceObject()) return ErrorValueObject.create(ErrorType.VALUE)
  const anchor = value as unknown as Anchor
  const { startRow: row, startColumn: column } = anchor.getRangePosition()
  const unit = anchor.getUnitId()
  const sheet = anchor.getSheetId()
  if (anchor.isCell()) {
    // An anchor calculated in this run may have stopped spilling, so its stored area is stale.
    const fresh = anchor.getRuntimeData()[unit]?.[sheet]?.getValue(row, column)
    const areas = fresh ? anchor.getRuntimeArrayFormulaRange() : anchor.getArrayFormulaRange()
    const area = areas[unit]?.[sheet]?.[row]?.[column]
    if (area) {
      const found = anchor._createRange(area)
      // In a filled formula the anchor is already shifted; its area must not shift again.
      found.setRefOffset(0, 0)
      return found
    }
    // A result of one cell has no area.
    const cell = anchor.getUnitData()[unit]?.[sheet]?.cellData.getValue(row, column)
    if (cell?.f || cell?.si) return value
  }
  const missing = ErrorValueObject.create(ErrorType.REF)
  // The engine asks the result for the cells to wait on.
  missing.toUnitRange = () => value.toUnitRange()
  return missing
}

/** Gives a formula that is one reference, or its negative, the nodes of a longer formula. */
function splitLoneReference(root: LexerNode): void {
  const children = root.getChildren()
  const only = children.length === 1 ? children[0] : undefined
  const found = typeof only === 'string' ? /^\s*([-+]?)([^-+@].*)#\s*$/.exec(only) : null
  if (!found) return
  const suffix = new LexerNode()
  suffix.setToken('#')
  suffix.setParent(root)
  suffix.getChildren().push(found[2]!)
  children.splice(0, 1, ...(found[1] === '-' ? ['0', suffix, '-'] : [suffix]))
}

export function installSpillReferenceFix(runtime: UniverRuntime): { dispose(): void } {
  const factory = SuffixNodeFactory.prototype as unknown as Factory
  const builder = runtime.univer.__getInjector().get(AstTreeBuilder)
  const { checkAndCreateNodeType } = factory
  const { parse } = builder
  factory.checkAndCreateNodeType = function (param) {
    const node = checkAndCreateNodeType.call(this, param)
    if (node && typeof param !== 'string' && param.getToken().trim() === '#') {
      node._handlerPound = spilled
    }
    return node
  }
  builder.parse = (lexer) => {
    splitLoneReference(lexer)
    return parse.call(builder, lexer)
  }
  return {
    dispose() {
      factory.checkAndCreateNodeType = checkAndCreateNodeType
      builder.parse = parse
    },
  }
}
