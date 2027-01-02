/** Excel-parity merge action planning and cell-value discard checks. */

import { cellPicture } from './cell-picture'

export interface GridBounds {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

export type RibbonMergePlan =
  | { readonly kind: 'noop' }
  | { readonly kind: 'unmerge' }
  | {
      readonly kind: 'merge'
      readonly center: boolean
      readonly needsUnmergeFirst: boolean
    }
  | {
      readonly kind: 'merge-across'
      readonly needsUnmergeFirst: boolean
    }

export interface MergeableCellLike {
  readonly v?: unknown
  readonly f?: unknown
  readonly custom?: unknown
  readonly p?: { readonly body?: { readonly dataStream?: string } | null } | null
}

export function isSingleCellRange(bounds: GridBounds): boolean {
  return bounds.startRow === bounds.endRow && bounds.startColumn === bounds.endColumn
}

export function rangesEqual(a: GridBounds, b: GridBounds): boolean {
  return (
    a.startRow === b.startRow &&
    a.endRow === b.endRow &&
    a.startColumn === b.startColumn &&
    a.endColumn === b.endColumn
  )
}

export function rangesIntersect(a: GridBounds, b: GridBounds): boolean {
  return (
    a.startRow <= b.endRow &&
    b.startRow <= a.endRow &&
    a.startColumn <= b.endColumn &&
    b.startColumn <= a.endColumn
  )
}

export function planRibbonMergeAction(input: {
  readonly argument: string
  readonly selection: GridBounds
  readonly existingMerges: readonly GridBounds[]
}): RibbonMergePlan {
  const { argument, selection, existingMerges } = input
  const intersecting = existingMerges.filter((m) => rangesIntersect(m, selection))

  if (argument === 'unmerge') {
    return intersecting.length > 0 ? { kind: 'unmerge' } : { kind: 'noop' }
  }

  if (argument === 'across') {
    if (selection.endColumn <= selection.startColumn) return { kind: 'noop' }
    return {
      kind: 'merge-across',
      needsUnmergeFirst: intersecting.length > 0,
    }
  }

  if (isSingleCellRange(selection)) {
    return intersecting.length > 0 ? { kind: 'unmerge' } : { kind: 'noop' }
  }

  if (intersecting.length === 1 && rangesEqual(intersecting[0]!, selection)) {
    return argument === 'center' ? { kind: 'unmerge' } : { kind: 'noop' }
  }

  return {
    kind: 'merge',
    center: argument === 'center',
    needsUnmergeFirst: intersecting.length > 0,
  }
}

export function cellHasMergeableValue(cellData: MergeableCellLike | null | undefined): boolean {
  if (!cellData) return false
  if (cellPicture(cellData) !== undefined) return true
  if (typeof cellData.f === 'string' && cellData.f.length > 0) return true
  if (cellData.v !== null && cellData.v !== undefined && cellData.v !== '') return true
  const stream = cellData.p?.body?.dataStream
  return typeof stream === 'string' && stream.length > 2
}

export function mergeWouldDiscardValues(input: {
  readonly mode: 'merge' | 'merge-across'
  readonly selection: GridBounds
  readonly forEachCell: (cb: (row: number, col: number, cell: unknown) => boolean | void) => void
}): boolean {
  const { mode, selection, forEachCell } = input
  let totalCount = 0
  const rowCounts = new Map<number, number>()
  let discard = false

  forEachCell((row, col, cell) => {
    if (
      row < selection.startRow ||
      row > selection.endRow ||
      col < selection.startColumn ||
      col > selection.endColumn
    ) {
      return
    }
    if (!cellHasMergeableValue(cell as MergeableCellLike | null | undefined)) return
    if (mode === 'merge') {
      totalCount += 1
      if (totalCount >= 2) {
        discard = true
        return false
      }
      return
    }
    const next = (rowCounts.get(row) ?? 0) + 1
    rowCounts.set(row, next)
    if (next >= 2) {
      discard = true
      return false
    }
  })

  return discard
}

/// A streamed sheet holds only its loaded window: a selection reaching a cell
/// of the sheet outside it may cover values the grid has not read. `extent` is
/// the sheet's data extent in screen coordinates (lazySheetScreenExtent), the
/// same clamp a copy of a streamed selection uses.
export function selectionReachesUnloadedCells(
  selection: GridBounds,
  loaded: GridBounds | undefined,
  extent: { readonly rows: number; readonly columns: number },
): boolean {
  const endRow = Math.min(selection.endRow, extent.rows - 1)
  const endColumn = Math.min(selection.endColumn, extent.columns - 1)
  if (endRow < selection.startRow || endColumn < selection.startColumn) return false
  return !(
    loaded &&
    selection.startRow >= loaded.startRow &&
    endRow <= loaded.endRow &&
    selection.startColumn >= loaded.startColumn &&
    endColumn <= loaded.endColumn
  )
}
