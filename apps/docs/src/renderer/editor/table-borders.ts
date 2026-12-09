import { CellSelection, isInTable, selectedRect, type TableRect } from '@tiptap/pm/tables'
import type { Command } from '@tiptap/pm/state'

/** Word's Borders ▾ gallery entries in ribbon order */
export const TABLE_BORDER_MENU = [
  'bottom',
  'top',
  'left',
  'right',
  'none',
  'all',
  'outer',
  'inner',
  'insideH',
  'insideV',
  'tl2br',
  'tr2bl',
] as const

export type TableBorderMode = (typeof TABLE_BORDER_MENU)[number]

export interface BorderLine {
  style: string
  szEighths?: number
  color?: string
}

type Sides = Record<string, BorderLine>
const SIDES = ['top', 'bottom', 'left', 'right'] as const
type Side = (typeof SIDES)[number]

/** w:tl2br / w:tr2bl: a diagonal crosses the whole cell, so unlike an edge it
 *  is never a shared boundary and never needs the inner/outer test */
const DIAGONALS = ['tl2br', 'tr2bl'] as const
type Diagonal = (typeof DIAGONALS)[number]

const isDiagonal = (side: Side | Diagonal): side is Diagonal => side === 'tl2br' || side === 'tr2bl'

// "nil", not "none": Word lets a cell's "none" fall back to the table's own borders and draws them
const NONE: BorderLine = { style: 'nil' }

/** Word's "Apply to" rule: selected cells get the borders; a bare caret formats the whole table */
function targetRect(rect: TableRect, cellSelection: boolean): TableRect {
  if (cellSelection) return rect
  return { ...rect, top: 0, left: 0, bottom: rect.map.height, right: rect.map.width }
}

export function sideLine(
  mode: TableBorderMode,
  side: Side | Diagonal,
  edge: Record<Side, boolean>,
  line: BorderLine,
): BorderLine | undefined {
  if (isDiagonal(side)) {
    // No Border clears the diagonals too, but the compound modes (All/Outer/
    // Inner) are edges-only in Word and must not add one
    return mode === 'none' ? NONE : mode === side ? line : undefined
  }
  const horizontal = side === 'top' || side === 'bottom'
  switch (mode) {
    case 'all':
      return line
    case 'none':
      return NONE
    case 'outer':
      return edge[side] ? line : undefined
    case 'inner':
      return edge[side] ? undefined : line
    case 'insideH':
      return horizontal && !edge[side] ? line : undefined
    case 'insideV':
      return !horizontal && !edge[side] ? line : undefined
    default:
      return mode === side && edge[side] ? line : undefined
  }
}

/** Applies one Borders ▾ entry with the current pen (style / weight / color) to the
 *  selected cells, or to the whole table when nothing is selected. */
export function setSelectionBorders(mode: TableBorderMode, line: BorderLine): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const rect = targetRect(selectedRect(state), state.selection instanceof CellSelection)
    let tr = state.tr
    const seen = new Set<number>()
    for (let row = rect.top; row < rect.bottom; row++) {
      for (let col = rect.left; col < rect.right; col++) {
        const cellPos = rect.map.map[row * rect.map.width + col]
        if (seen.has(cellPos)) continue
        seen.add(cellPos)
        const pos = rect.tableStart + cellPos
        const node = state.doc.nodeAt(pos)
        if (!node) continue
        const cellRect = rect.map.findCell(cellPos)
        const edge = {
          top: cellRect.top <= rect.top,
          bottom: cellRect.bottom >= rect.bottom,
          left: cellRect.left <= rect.left,
          right: cellRect.right >= rect.right,
        }
        const next: Sides = { ...((node.attrs.borders as Sides | null) ?? {}) }
        let changed = false
        for (const side of [...SIDES, ...DIAGONALS] as const) {
          const value = sideLine(mode, side, edge, line)
          if (value) {
            next[side] = value
            changed = true
          }
        }
        if (changed) tr = tr.setNodeMarkup(pos, undefined, { ...node.attrs, borders: next })
      }
    }
    if (mode === 'none') {
      // table-level inside lines would otherwise survive No Border
      const tablePos = rect.tableStart - 1
      const tableNode = tr.doc.nodeAt(tablePos)
      const prev = tableNode?.attrs.borders as Sides | null | undefined
      if (tableNode?.type.name === 'docTable' && tableNode.attrs.bordersFromStyle === true) {
        // the style's lines are not the table's to edit: the cells next to the
        // selection give up the side they share with it instead
        const facing = (row: number, col: number, side: Side) => {
          if (row < 0 || col < 0 || row >= rect.map.height || col >= rect.map.width) return
          const cellPos = rect.map.map[row * rect.map.width + col]
          const at = rect.map.findCell(cellPos)
          const within =
            side === 'top' || side === 'bottom'
              ? at.left >= rect.left && at.right <= rect.right
              : at.top >= rect.top && at.bottom <= rect.bottom
          const node = tr.doc.nodeAt(rect.tableStart + cellPos)
          if (!within || !node) return
          tr = tr.setNodeMarkup(rect.tableStart + cellPos, undefined, {
            ...node.attrs,
            borders: { ...((node.attrs.borders as Sides | null) ?? {}), [side]: NONE },
          })
        }
        for (let col = rect.left; col < rect.right; col++) {
          facing(rect.top - 1, col, 'bottom')
          facing(rect.bottom, col, 'top')
        }
        for (let row = rect.top; row < rect.bottom; row++) {
          facing(row, rect.left - 1, 'right')
          facing(row, rect.right, 'left')
        }
      } else if (tableNode?.type.name === 'docTable' && prev && (prev.insideH || prev.insideV)) {
        const { insideH: _h, insideV: _v, ...rest } = prev
        tr = tr.setNodeMarkup(tablePos, undefined, {
          ...tableNode.attrs,
          borders: Object.keys(rest).length ? rest : null,
        })
      }
    }
    if (!tr.docChanged) return false
    dispatch?.(tr)
    return true
  }
}
