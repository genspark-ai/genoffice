/**
 * What a table style gives each cell, kept apart from the cell's own formatting.
 *
 * Word saves a styled table as w:tblStyle and w:tblLook: the style's shading,
 * conditional lines and run formatting are worked out when the table is drawn,
 * never written into the cells. The import and the editor both draw them from
 * here, so a table looks the same however it got its style, and only the
 * cell's own w:shd / w:tcBorders are ever saved.
 */
import type {
  CellBorders,
  CellMargins,
  TableCell,
  TableCondFormat,
  TableLook,
  TableStyleDisplay,
} from './types'

/** where a cell sits in its table, on the grid */
export interface StyledCellAt {
  /** the cell's first row and how many rows it spans (a vertical merge) */
  readonly row: number
  readonly rowSpan?: number
  readonly rows: number
  /** the cell's first grid column and how many it spans */
  readonly col: number
  readonly span: number
  readonly cols: number
  /** rows per horizontal band: the table's w:tblStyleRowBandSize, else the style's */
  readonly bandSize?: number
}

/** a table style's look on one cell; null and false where the style gives nothing */
export interface StyledCell {
  readonly fill: string | null
  /** the conditional formats' lines for this cell; the style's table lines stay table-level */
  readonly borders: CellBorders | null
  readonly bold: boolean
  readonly color: string | null
  readonly cellMarTwips: CellMargins | null
}

const NONE: StyledCell = { fill: null, borders: null, bold: false, color: null, cellMarTwips: null }

/**
 * The style's look on one cell under the table's w:tblLook, with Word's
 * precedence: rows beat columns, the first row beats the last, and all of
 * them beat the bands and the whole table. A vertically merged cell is a
 * last-row cell when it reaches the last row.
 */
export function styledCell(
  display: TableStyleDisplay | undefined,
  look: TableLook,
  at: StyledCellAt,
): StyledCell {
  if (!display) return NONE
  const lastRowIndex = at.row + Math.max(1, at.rowSpan ?? 1) - 1
  const firstRow = look.firstRow && at.row === 0
  const lastRow = look.lastRow && lastRowIndex === at.rows - 1
  const bandSize = at.bandSize ?? display.rowBandSize ?? 1
  const bandRow = look.firstRow ? at.row - 1 : at.row
  const band1 = look.bandedRows && bandRow >= 0 && Math.floor(bandRow / bandSize) % 2 === 0
  const band2 = look.bandedRows && bandRow >= 0 && !band1
  const conds: Array<TableCondFormat | undefined> = [
    firstRow ? display.firstRow : undefined,
    lastRow ? display.lastRow : undefined,
    look.firstColumn && at.col === 0 ? display.firstCol : undefined,
    look.lastColumn && at.col + at.span === at.cols ? display.lastCol : undefined,
    band1 ? display.band1Horz : band2 ? display.band2Horz : undefined,
  ]
  const bandFill = band1 ? display.band1Fill : band2 ? display.band2Fill : undefined
  const fill = conds.find((c) => c?.fill)?.fill ?? bandFill ?? display.fill ?? null
  // per side, the first matching condition wins
  const borders = conds.reduceRight<CellBorders>(
    (acc, c) => (c?.borders ? { ...acc, ...c.borders } : acc),
    {},
  )
  const margins = conds.reduceRight<CellMargins>(
    (acc, c) => (c?.cellMarTwips ? { ...acc, ...c.cellMarTwips } : acc),
    {},
  )
  return {
    fill,
    borders: Object.keys(borders).length > 0 ? borders : null,
    bold: conds.some((c) => c?.bold) || display.wholeTable?.bold === true,
    color: conds.find((c) => c?.color)?.color ?? display.wholeTable?.color ?? null,
    cellMarTwips: Object.keys(margins).length > 0 ? margins : null,
  }
}

/** the shading a cell shows: its own, else its table style's */
export function effectiveCellFill(cell: Pick<TableCell, 'fill' | 'styleFill'>): string | undefined {
  return cell.fill ?? cell.styleFill
}

/** the lines a cell shows: its own on each side, else its table style's */
export function effectiveCellBorders(
  cell: Pick<TableCell, 'borders' | 'styleBorders'>,
): CellBorders | undefined {
  if (!cell.styleBorders) return cell.borders
  if (!cell.borders) return cell.styleBorders
  return { ...cell.styleBorders, ...cell.borders }
}
