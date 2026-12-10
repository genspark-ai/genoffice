import { Extension } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, type Command, type Transaction } from '@tiptap/pm/state'
import { AttrStep } from '@tiptap/pm/transform'
import { TableMap, isInTable, selectedRect } from '@tiptap/pm/tables'
import {
  styledCell,
  type CellBorders,
  type TableLook,
  type TableStyleDisplay,
} from '@genoffice/docx-engine'
import { DEFAULT_TABLE_LOOK } from './table-properties'

/** a table style as read for display, by its id; the document's own, else Word's built-in one */
export type TableStyleLookup = (styleId: string) => TableStyleDisplay | undefined

const sameJson = (a: unknown, b: unknown) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null)

/**
 * A cell's whole look under a style, its table lines included (by position:
 * the outer ones on the table's edge, insideH / insideV between cells), for
 * the gallery's previews. The editor draws the table lines table-level.
 */
export function styledCellWithLines(
  display: TableStyleDisplay | undefined,
  look: TableLook,
  at: { row: number; rows: number; col: number; span: number; cols: number },
): { fill: string | null; borders: CellBorders | null } {
  const styled = styledCell(display, look, at)
  const table = display?.borders ?? {}
  const lines: CellBorders = {}
  const byPosition = {
    top: at.row === 0 ? table.top : table.insideH,
    bottom: at.row === at.rows - 1 ? table.bottom : table.insideH,
    left: at.col === 0 ? table.left : table.insideV,
    right: at.col + at.span === at.cols ? table.right : table.insideV,
  }
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const line = styled.borders?.[side] ?? byPosition[side]
    if (line) lines[side] = line
  }
  return { fill: styled.fill, borders: Object.keys(lines).length > 0 ? lines : null }
}

/**
 * The table style's look on every cell of a table, on the display-only style
 * layer (styleFill / styleBorders, and the style's bold and colour): the same
 * resolver the import uses (docx-engine table-style-cells), so a table looks
 * the same however it got its style. The cells' own fill and borders are left
 * as they are. Only cells whose layer changes are written.
 */
export function restyleTableCells(
  tr: Transaction,
  table: PmNode,
  tableStart: number,
  display: TableStyleDisplay | undefined,
): Transaction {
  const look = (table.attrs.tblLook as TableLook | null) ?? DEFAULT_TABLE_LOOK
  const map = TableMap.get(table)
  const seen = new Set<number>()
  for (const cellPos of map.map) {
    if (seen.has(cellPos)) continue
    seen.add(cellPos)
    const cell = table.nodeAt(cellPos)
    if (!cell) continue
    const area = map.findCell(cellPos)
    const styled = cell.attrs.gridGap
      ? null
      : styledCell(display, look, {
          row: area.top,
          rowSpan: area.bottom - area.top,
          rows: map.height,
          col: area.left,
          span: area.right - area.left,
          cols: map.width,
          bandSize: (table.attrs.tblRowBandSize as number | null) ?? undefined,
        })
    const next = {
      styleFill: styled?.fill ?? null,
      styleBorders: styled?.borders ?? null,
      bold: styled?.bold ?? false,
      color: styled?.color ?? null,
    }
    const now = {
      styleFill: cell.attrs.styleFill ?? null,
      styleBorders: cell.attrs.styleBorders ?? null,
      bold: cell.attrs.bold ?? false,
      color: cell.attrs.color ?? null,
    }
    if (sameJson(now, next)) continue
    tr = tr.setNodeMarkup(tableStart + cellPos, undefined, {
      ...cell.attrs,
      ...next,
    })
  }
  return tr
}

/**
 * Gives the selected table a style, as a click in Word's Table Styles gallery
 * does ("Apply and Clear Formatting"; checked with a real click in Word for
 * Mac, 3 Dec 2026: a yellow w:shd and a red w:tcBorders were gone after it).
 * The table's and its cells' own shading and lines are removed, and the style
 * alone gives the look: the table's lines come from the style and are not
 * saved as its own, and the cells' layer is worked out by the style layer.
 * A table without a w:tblLook gets Word's default one. null clears the style,
 * leaving a table without lines.
 */
export function applyTableStyle(
  styleId: string | null,
  display: TableStyleDisplay | undefined,
): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const { tableStart } = selectedRect(state)
    dispatch?.(styleTableAt(state.tr, tableStart - 1, styleId, display))
    return true
  }
}

/**
 * The same for the table at `pos` in `tr`'s document; the AI's setTableStyle
 * reaches tables by position. Only attributes change, so no position moves.
 */
export function styleTableAt(
  tr: Transaction,
  pos: number,
  styleId: string | null,
  display: TableStyleDisplay | undefined,
): Transaction {
  const table = tr.doc.nodeAt(pos)
  if (!table || table.type.name !== 'docTable') return tr
  const look = (table.attrs.tblLook as TableLook | null) ?? DEFAULT_TABLE_LOOK
  const lines = styleId ? display?.borders : undefined
  table.forEach((row, rowOffset) => {
    row.forEach((cell, cellOffset) => {
      // an empty set: the cell has no lines of its own any more, and its
      // w:tcBorders goes on save; a fill of null drops its w:shd
      tr = tr.setNodeMarkup(pos + 1 + rowOffset + 1 + cellOffset, undefined, {
        ...cell.attrs,
        fill: null,
        borders: {},
      })
    })
  })
  tr = tr.setNodeMarkup(pos, undefined, {
    ...(tr.doc.nodeAt(pos)?.attrs ?? table.attrs),
    tblStyleId: styleId,
    // the style's own lines draw the table; none of the table's own are saved
    borders: lines ?? {},
    bordersFromStyle: !!lines,
    tblLook: look,
    tblLookEdited: true,
  })
  const styled = tr.doc.nodeAt(pos)
  return styled ? restyleTableCells(tr, styled, pos + 1, styleId ? display : undefined) : tr
}

/** the tables the transactions changed something in, by position in `doc` */
function touchedTables(trs: readonly Transaction[], doc: PmNode): Map<number, PmNode> {
  const found = new Map<number, PmNode>()
  trs.forEach((tr, t) => {
    tr.steps.forEach((step, s) => {
      const now = (pos: number, assoc: number) => {
        let at = tr.mapping.slice(s + 1).map(pos, assoc)
        for (let i = t + 1; i < trs.length; i++) at = trs[i]!.mapping.map(at, assoc)
        return at
      }
      const visit = (from: number, to: number) =>
        doc.nodesBetween(now(from, -1), Math.min(doc.content.size, now(to, 1)), (node, pos) => {
          if (node.type.name === 'docTable') found.set(pos, node)
          return !node.isTextblock
        })
      // an AttrStep has an empty map
      if (step instanceof AttrStep) visit(step.pos, step.pos + 1)
      else step.getMap().forEach((_from, _to, from, to) => visit(from, to))
    })
  })
  return found
}

function tableBefore(trs: readonly Transaction[], oldDoc: PmNode, pos: number): PmNode | null {
  let at = pos
  for (let i = trs.length - 1; i >= 0; i--) at = trs[i]!.mapping.invert().map(at, -1)
  return at <= oldDoc.content.size ? oldDoc.nodeAt(at) : null
}

/**
 * The table has the rows, cells and attributes it had: only cell content
 * changed, which a style's look does not depend on. Unchanged nodes and
 * attributes are the same objects, so typing in a cell costs a pointer per cell.
 */
function sameShape(table: PmNode, before: PmNode | null): boolean {
  if (!before || before.type !== table.type || before.attrs !== table.attrs) return false
  if (before.childCount !== table.childCount) return false
  for (let r = 0; r < table.childCount; r++) {
    const row = table.child(r)
    const was = before.child(r)
    if (row === was) continue
    if (row.attrs !== was.attrs || row.childCount !== was.childCount) return false
    for (let c = 0; c < row.childCount; c++) {
      if (row.child(c).attrs !== was.child(c).attrs) return false
    }
  }
  return true
}

declare module '@tiptap/core' {
  interface Storage {
    tableStyleLayer: TableStyleLayerStorage
  }
}

export interface TableStyleLayerStorage {
  /** set by the app: the document's table styles and Word's built-in ones */
  lookup: TableStyleLookup | null
}

/**
 * Keeps each styled table's style layer in step with the table: after an edit
 * that changes a table (a row or column inserted or deleted, cells merged or
 * split, a Table Style Options toggle, a style set by any path), its cells'
 * style layer is worked out again, so new rows get the bands and lines and
 * the Total Row and Last Column follow the table's last row and column. Only
 * the user's edits count: a document being opened is drawn as the import laid
 * it out, so opening one never makes it dirty.
 */
export const TableStyleLayerExtension = Extension.create<object, TableStyleLayerStorage>({
  name: 'tableStyleLayer',
  addStorage() {
    return { lookup: null }
  },
  addProseMirrorPlugins() {
    const storage = this.storage
    return [
      new Plugin({
        appendTransaction(trs, oldState, newState) {
          const lookup = storage.lookup
          if (!lookup) return null
          if (!trs.some((tr) => tr.docChanged && tr.getMeta('addToHistory') !== false)) return null
          let tr = newState.tr
          for (const [pos, table] of touchedTables(trs, newState.doc)) {
            if (sameShape(table, tableBefore(trs, oldState.doc, pos))) continue
            // a table whose style went loses the style's layer too
            const styleId = table.attrs.tblStyleId as string | null
            tr = restyleTableCells(tr, table, pos + 1, styleId ? lookup(styleId) : undefined)
          }
          return tr.docChanged ? tr : null
        },
      }),
    ]
  },
})
