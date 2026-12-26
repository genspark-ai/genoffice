/**
 * Tables that run on through several columns: which rows open each column and
 * where the painter's container puts them (ColumnTableShape).
 */
import type {
  BlockBox,
  ColumnTableFill,
  ColumnTablePart,
  ColumnTableShape,
} from './pagination-types'

/** a column of the flow, as columnLayoutSpecs lists them */
export interface TableColumn {
  start: number
  end: number
  widthPx: number | undefined
  /** left edge from the content edge */
  dx: number
  page: number
  region: number
  /** place in its region, first to fill first */
  index: number
  /** region top from the page's content top */
  topPx: number
  /** height reserved for repeated header rows at the column's top */
  headerPx: number
  rtl?: boolean
}

/** a page as the canvas stacks it */
export interface TablePage {
  start: number
  /** height the page takes in the engine's flow, repeated header rows included */
  usedPx: number
  /** height it takes on the paper */
  physPx: number
  /** repeated header rows above its first column */
  headerPx: number
  /** height of the in-table page gap that opens it; undefined: no such gap */
  gapPx: number | undefined
}

/** the container starts this much above the page's text, so a border on the
 *  first row's top edge is not cut off by its track */
const TRACK_LEAD = 2
/** room below the fullest track: rows a keystroke makes taller stay in it */
const TRACK_SLACK = 48

/** a cell of the measured table, by grid place */
export interface TableGridCell {
  row: number
  col: number
  rowSpan: number
  colSpan: number
  el: HTMLElement
}

export interface TableGridSize {
  widthPx: number
  colsPx: number[]
  cells: TableGridCell[]
}

/** the grid of a table laid out in the plain flow (px at zoom 1) */
export function measureTableGrid(table: HTMLElement, scale: number): TableGridSize | null {
  const rows = Array.from(
    table.querySelectorAll<HTMLTableRowElement>(':scope > tbody > tr'),
  ).filter(
    (tr) => !tr.classList.contains('page-gap') && !tr.classList.contains('page-repeat-header'),
  )
  const colsPx: number[] = []
  const cells: TableGridCell[] = []
  const wide: Array<{ col: number; span: number; px: number }> = []
  const carry: number[] = []
  let count = 0
  rows.forEach((tr, row) => {
    let col = 0
    for (const el of Array.from(tr.cells)) {
      while ((carry[col] ?? 0) > 0) col++
      const { colSpan } = el
      const rowSpan = Number(el.getAttribute('data-base-rowspan')) || el.rowSpan
      const px = el.getBoundingClientRect().width / scale
      cells.push({ row, col, rowSpan, colSpan, el })
      for (let k = 0; k < colSpan; k++) carry[col + k] = rowSpan
      if (colSpan === 1) colsPx[col] ??= px
      else wide.push({ col, span: colSpan, px })
      col += colSpan
      count = Math.max(count, col)
    }
    for (let c = 0; c < carry.length; c++) if (carry[c] > 0) carry[c]--
  })
  // columns only merged cells cover share what the known ones leave
  for (const { col, span, px } of wide) {
    const open: number[] = []
    let known = 0
    for (let c = col; c < col + span; c++) {
      if (colsPx[c] === undefined) open.push(c)
      else known += colsPx[c]
    }
    for (const c of open) colsPx[c] = Math.max((px - known) / open.length, 0)
  }
  const widthPx = table.getBoundingClientRect().width / scale
  if (count === 0 || widthPx <= 0) return null
  for (let c = 0; c < count; c++) colsPx[c] ??= 0
  return { widthPx, colsPx, cells }
}

/** the parts of merged cells below the breaks they cross, slot by slot: the
 *  cell itself ends at the first of them */
function mergedCellFills(cells: TableGridCell[], breaks: number[]): ColumnTableFill[] {
  const out: ColumnTableFill[] = []
  for (const c of cells) {
    if (c.rowSpan < 2) continue
    const end = c.row + c.rowSpan
    const first = breaks.find((r) => r > c.row && r < end)
    if (first === undefined) continue
    const cs = getComputedStyle(c.el)
    const border = (side: string) =>
      ['width', 'style', 'color'].map((p) => cs.getPropertyValue(`border-${side}-${p}`)).join(' ')
    for (let row = first; row < end; row++) {
      const cell = cells.filter((o) => o.row === row && o.col < c.col).length
      for (let k = 0; k < c.colSpan; k++) {
        out.push({
          row,
          cell,
          css:
            `background-color:${cs.backgroundColor}` +
            (k === 0 ? `;border-left:${border('left')}` : '') +
            (k === c.colSpan - 1 ? `;border-right:${border('right')}` : '') +
            (breaks.includes(row) ? `;border-top:${border('top')}` : '') +
            (row === end - 1 || breaks.includes(row + 1)
              ? `;border-bottom:${border('bottom')}`
              : ''),
        })
      }
    }
  }
  return out
}

/**
 * Tracks at one distance from each other that put one at every column: the
 * columns themselves when they are evenly spaced, narrower ones between columns
 * of different widths (the table is wider than its track there, which a
 * multicol box lets it be). `at`: the track of each column.
 */
export function trackGrid(offsets: number[]): { pitch: number; count: number; at: number[] } {
  if (offsets.length < 2) return { pitch: 0, count: 1, at: offsets.map(() => 0) }
  const step = offsets[1] - offsets[0]
  for (let n = 1; ; n++) {
    const pitch = step / n
    const at = offsets.map((x) => Math.round(x / pitch))
    if (pitch <= 1 || offsets.every((x, i) => Math.abs(x - at[i] * pitch) < 0.5))
      return { pitch, count: at[at.length - 1] + 1, at }
  }
}

/**
 * The painter's shape for table `b`, whose first row sits in column `k`; null
 * when its rows stay in that column or the container cannot show them (a page
 * turn inside a row).
 */
export function columnTableShape(
  b: BlockBox,
  cols: TableColumn[],
  k: number,
  pages: TablePage[],
  measure: () => TableGridSize | null,
): { shape: ColumnTableShape; dx: number; dy: number } | null {
  const rows = b.tableRows
  const first = cols[k]
  if (!rows?.length || first.widthPx === undefined) return null
  const top = b.top + (b.spaceBeforePx ?? 0)
  const rowTops: number[] = []
  let y = top
  for (const r of rows) {
    rowTops.push(y)
    y += r.height
  }
  const bottom = y
  // the rows each further column opens with
  const opened: Array<{ col: TableColumn; row: number; innerPx: number }> = []
  for (let j = k + 1; j < cols.length && cols[j].start < bottom - 0.5; j++) {
    const col = cols[j]
    if (col.widthPx === undefined || col.rtl !== first.rtl) return null
    const row = rowTops.findIndex((t) => t >= col.start - 1)
    // the column holds the end of a row split between columns and no other row
    if (row < 0 || rowTops[row] >= col.end - 0.5) {
      if (col.page !== cols[j - 1].page) return null
      continue
    }
    if (row === 0) return null
    const innerPx = Math.max(rowTops[row] - col.start, 0)
    if (innerPx > 1 && col.page !== cols[j - 1].page) return null
    opened.push({ col, row, innerPx: innerPx > 1 ? innerPx : 0 })
  }
  if (opened.length === 0) return null

  // the tracks: the columns the table uses, on a grid all of them start on
  const used = [first, ...opened.map((o) => o.col)]
  const leftOf = new Map(used.map((c) => [c.index, c.dx]))
  const indexes = [...leftOf.keys()].sort((p, q) => p - q)
  const from = leftOf.get(indexes[0]) as number
  const grid = trackGrid(indexes.map((i) => Math.abs((leftOf.get(i) as number) - from)))

  const pageTop = new Map<number, number>([[first.page, 0]])
  let gaps = 0
  for (let p = first.page + 1; p <= used[used.length - 1].page; p++) {
    const gapPx = pages[p].gapPx
    if (gapPx === undefined) return null
    const prev = pages[p - 1]
    pageTop.set(p, (pageTop.get(p - 1) as number) + prev.physPx + gapPx)
    gaps += gapPx - Math.max(prev.usedPx - prev.physPx, 0) + pages[p].headerPx
  }
  const size = measure()
  if (!size) return null

  // one height for every row of tracks: the page pitch, so each page's columns
  // start at their page's top; pages with a deeper top margin add the rest
  let pitchY = Infinity
  for (const [p, t] of pageTop) if (p > first.page) pitchY = Math.min(pitchY, t / (p - first.page))
  const partTop = (o: { col: TableColumn; innerPx: number }) =>
    TRACK_LEAD + (pageTop.get(o.col.page) as number) + o.col.topPx + o.innerPx
  const startPx = TRACK_LEAD + first.topPx + first.headerPx + (top - first.start)
  const trackHeightPx = Number.isFinite(pitchY)
    ? Math.floor(pitchY)
    : Math.ceil(
        Math.max(
          startPx + (rowTops[opened[0].row] - top),
          ...opened.map(
            (o, i) =>
              partTop(o) +
              o.col.headerPx +
              ((i + 1 < opened.length ? rowTops[opened[i + 1].row] : bottom) - rowTops[o.row]),
          ),
        ) + TRACK_SLACK,
      )
  const trackOf = (c: TableColumn) =>
    (c.page - first.page) * grid.count + grid.at[indexes.indexOf(c.index)]
  const parts: ColumnTablePart[] = []
  let at = trackOf(first)
  let page = first.page
  for (const o of opened) {
    const track = trackOf(o.col)
    const turned = o.col.page !== page
    // two columns opening with one row: the first of them stays empty
    const last = parts[parts.length - 1]
    const same = last !== undefined && last.row === o.row ? last : undefined
    if (same && (turned || same.turnPage !== undefined)) return null
    if (same) parts.pop()
    parts.push({
      row: o.row,
      breaks: track - at + (same ? same.breaks : 0),
      offsetPx: partTop(o) - (o.col.page - first.page) * trackHeightPx,
      headerPx: o.col.headerPx,
      ...(turned
        ? {
            turnPage: o.col.page,
            gapTopPx:
              TRACK_LEAD +
              (pageTop.get(o.col.page) as number) -
              (pages[o.col.page].gapPx as number),
          }
        : {}),
    })
    at = track
    page = o.col.page
  }
  const lastOpened = opened[opened.length - 1]
  const trackWidthPx = grid.pitch > 0 ? Math.min(size.widthPx, grid.pitch) : size.widthPx
  return {
    shape: {
      tracks: grid.count,
      trackWidthPx,
      trackGapPx: Math.max(grid.pitch - trackWidthPx, 0),
      ...(first.rtl ? { rtl: true } : {}),
      trackHeightPx,
      leadPx: trackOf(first) * trackHeightPx + startPx,
      flowPx: bottom - top + gaps,
      widthPx: size.widthPx,
      colsPx: size.colsPx,
      endPx: partTop(lastOpened) + lastOpened.col.headerPx + (bottom - rowTops[lastOpened.row]),
      parts,
      fills: mergedCellFills(
        size.cells,
        parts.map((p) => p.row),
      ),
    },
    dx: Math.min(...leftOf.values()),
    dy: pages[first.page].start - top - pages[first.page].headerPx - TRACK_LEAD,
  }
}
