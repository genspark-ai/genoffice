/**
 * Text Direction and Align Text (Home, Table Layout): they act on the picked
 * cells of a selected table, else on the text shapes typed in or selected.
 */
import type { TextVert } from '../shared/ipc'
import type { ActionCtx } from './action-context'
import { afterActiveEdit, flushActiveEdit } from './active-edit'
import { anchorTarget, tableTargetOrAll } from './table-actions'
import { cellsInRange } from './table-range'
import { hasTextBody, selectionNodes } from './selection-targets'

export type TextAnchor = 'top' | 'middle' | 'bottom'

/** PowerPoint's Text Direction list, in its order */
export const TEXT_DIRECTIONS = ['horz', 'vert', 'vert270', 'wordArtVert'] as const

export const isTextVert = (v: unknown): v is TextVert =>
  v === 'eaVert' || TEXT_DIRECTIONS.includes(v as (typeof TEXT_DIRECTIONS)[number])

export const isTextAnchor = (v: unknown): v is TextAnchor =>
  v === 'top' || v === 'middle' || v === 'bottom'

interface BodyTarget {
  sourceId: string
  groupId?: string
  vert: TextVert
  anchor: TextAnchor
}

function cellTargets(ctx: ActionCtx) {
  const range = tableTargetOrAll(ctx)
  const node = range && ctx.slide?.nodes.find((n) => n.sourceId === range.sourceId)
  if (!range || node?.type !== 'table') return null
  return { sourceId: range.sourceId, cells: cellsInRange(node.cells, range) }
}

/** The shape typed in, else each selected shape and, for a selected group, every member with text */
function shapeTargets(ctx: ActionCtx): BodyTarget[] {
  const picked = selectionNodes(
    ctx.editing ? { ...ctx, selectedIds: [ctx.editing.sourceId] } : ctx,
    hasTextBody,
  )
  return picked.flatMap(({ sourceId, groupId, node }) => {
    if ((node.type !== 'text' && node.type !== 'shape') || !node.text) return []
    return [
      {
        sourceId,
        ...(groupId ? { groupId } : {}),
        vert: node.text.vert ?? 'horz',
        anchor: node.text.anchor,
      },
    ]
  })
}

const common = <T>(values: T[]): T | null =>
  values.length && values.every((v) => v === values[0]) ? values[0]! : null

/** What the two menus tick: the value every target agrees on; `has` is whether there is anything to act on */
export function readTextBody(ctx: ActionCtx): {
  has: boolean
  vert: TextVert | null
  anchor: TextAnchor | null
  /** cells only: the text block centred across the cell as well */
  centered: boolean | null
} {
  const table = cellTargets(ctx)
  if (table) {
    return {
      has: table.cells.length > 0,
      vert: common(table.cells.map((c) => c.text?.vert ?? 'horz')),
      anchor: common(table.cells.map((c) => c.text?.anchor ?? 'top')),
      centered: common(table.cells.map((c) => !!c.text?.anchorCtr)),
    }
  }
  const shapes = shapeTargets(ctx)
  return {
    has: shapes.length > 0,
    vert: common(shapes.map((s) => s.vert)),
    anchor: common(shapes.map((s) => s.anchor)),
    centered: null,
  }
}

/** Resolves once the picked cells have the direction; text shapes are changed after their edit commits */
export function applyTextDirection(getCtx: () => ActionCtx, vert: TextVert): Promise<void> {
  const ctx = getCtx()
  const table = cellTargets(ctx)
  if (table) {
    const cells = table.cells
      .filter((c) => (c.text?.vert ?? 'horz') !== vert)
      .map((c) => ({ row: c.row, col: c.col }))
    if (!cells.length) return Promise.resolve()
    return flushActiveEdit(ctx)
      .then(() =>
        window.slidesApi.setTableCellVert({
          slideIndex: ctx.current,
          sourceId: table.sourceId,
          cells,
          vert,
        }),
      )
      .then((r) => {
        if (r) getCtx().applySlide(ctx.current, r)
      })
  }
  const targets = shapeTargets(ctx)
    .filter((s) => s.vert !== vert)
    .map(({ sourceId, groupId }) => ({ sourceId, ...(groupId ? { groupId } : {}) }))
  if (!targets.length) return Promise.resolve()
  afterActiveEdit(getCtx, async () => {
    const r = await window.slidesApi.setTextBodyProps({
      slideIndex: ctx.current,
      sourceId: targets[0]!.sourceId,
      targets,
      props: { vert },
    })
    if (r) getCtx().applySlide(ctx.current, r)
  })()
  return Promise.resolve()
}

export function applyTextAnchor(getCtx: () => ActionCtx, anchor: TextAnchor): void {
  const ctx = getCtx()
  if (cellTargets(ctx)) {
    void flushActiveEdit(ctx).then(() => anchorTarget(ctx, anchor))
    return
  }
  const targets = shapeTargets(ctx).filter((s) => s.anchor !== anchor)
  if (!targets.length) return
  const sourceIds = targets.filter((s) => !s.groupId).map((s) => s.sourceId)
  const members = targets.flatMap((s) =>
    s.groupId ? [{ sourceId: s.sourceId, groupId: s.groupId }] : [],
  )
  afterActiveEdit(getCtx, async () => {
    const r = await window.slidesApi.setTextAnchor({
      slideIndex: ctx.current,
      sourceId: targets[0]!.sourceId,
      sourceIds,
      members,
      anchor,
    })
    if (r) getCtx().applySlide(ctx.current, r)
  })()
}
