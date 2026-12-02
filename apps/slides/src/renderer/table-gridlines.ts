import type { TableCellRender } from '@genoffice/pptx-render'

type Cell = Pick<TableCellRender, 'x' | 'y' | 'w' | 'h' | 'borders'>
type Side = 'l' | 'r' | 't' | 'b'

const OPPOSITE: Record<Side, Side> = { l: 'r', r: 'l', t: 'b', b: 't' }
const NEAR = 0.5

function edge(c: Cell, side: Side): [number, number, number, number] {
  if (side === 'l') return [c.x, c.y, c.x, c.y + c.h]
  if (side === 'r') return [c.x + c.w, c.y, c.x + c.w, c.y + c.h]
  if (side === 't') return [c.x, c.y, c.x + c.w, c.y]
  return [c.x, c.y + c.h, c.x + c.w, c.y + c.h]
}

/**
 * View Gridlines: the cell edges that have no border of their own and none from
 * the cell across them, as [x1, y1, x2, y2] in table px. An edge two cells share
 * comes out once.
 */
export function tableGridlineSegments(cells: readonly Cell[]): number[][] {
  const out = new Map<string, number[]>()
  for (const c of cells) {
    for (const side of ['l', 'r', 't', 'b'] as const) {
      if (c.borders?.[side]) continue
      const seg = edge(c, side)
      const vertical = side === 'l' || side === 'r'
      const covered = cells.some((o) => {
        if (o === c || !o.borders?.[OPPOSITE[side]]) return false
        const other = edge(o, OPPOSITE[side])
        return vertical
          ? Math.abs(other[0] - seg[0]) < NEAR &&
              other[1] < seg[3] - NEAR &&
              other[3] > seg[1] + NEAR
          : Math.abs(other[1] - seg[1]) < NEAR &&
              other[0] < seg[2] - NEAR &&
              other[2] > seg[0] + NEAR
      })
      if (!covered) out.set(seg.map((v) => Math.round(v * 2)).join(','), seg)
    }
  }
  return [...out.values()]
}
