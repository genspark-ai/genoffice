/**
 * "Convert to Floating Image": the picture in the active cell leaves the cell
 * and floats over it (Excel's "Place over Cells"), the reverse of
 * visual-arrange-actions' embed, as one undo step.
 */
import type { WorkbookVisualObject } from '../shared/desktop-api'
import { cellPicture, embeddedImageType, setCellPicture } from './cell-picture'
import { isSheetRemoved, journalSize, recordVisualAdd, removeVisualAdd } from './edit-journal'
import { t } from './i18n/locale'
import { asOneUndoStep, measureImage, pushVisualUndo } from './univer-sync'
import type { LazyWorkbookState } from './univer-state'
import type { VisualArrangeContext } from './visual-arrange-actions'
import { anchorForBox, cellOrigin, sheetMetrics, type SheetMetrics } from './visual-geometry'
import { workbookMediaDataUrl } from './workbook-media'
import { clearVisualSelection } from './WorkbookVisuals'

interface Box {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}

interface CellSpan {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

export function cellSpanBox(span: CellSpan, metrics: SheetMetrics): Box {
  let width = 0
  let height = 0
  for (let column = span.startColumn; column <= span.endColumn; column += 1) {
    width += metrics.columnWidth(column)
  }
  for (let row = span.startRow; row <= span.endRow; row += 1) height += metrics.rowHeight(row)
  return { ...cellOrigin(span.startRow, span.startColumn, metrics), width, height }
}

/// Where the cell shows its picture: fitted inside the cell at the picture's
/// own proportions, never enlarged, centered. The floating picture takes the
/// same box so nothing moves on screen.
export function pictureBoxInCell(
  cell: Box,
  natural: { readonly width: number; readonly height: number },
): Box {
  if (!(natural.width > 0) || !(natural.height > 0)) return cell
  const scale = Math.min(1, cell.width / natural.width, cell.height / natural.height)
  const width = Math.max(1, natural.width * scale)
  const height = Math.max(1, natural.height * scale)
  return {
    x: cell.x + (cell.width - width) / 2,
    y: cell.y + (cell.height - height) / 2,
    width,
    height,
  }
}

/// A cell's picture as a data URL; null when its bytes cannot be read.
export async function cellPictureDataUrl(
  state: LazyWorkbookState,
  picture: string,
): Promise<string | null> {
  if (picture.startsWith('data:')) return picture
  try {
    const media = await window.desktopApi.readWorkbookMedia({
      sessionId: state.file.sessionId,
      visualId: picture,
    })
    return await workbookMediaDataUrl(media)
  } catch {
    return null
  }
}

export async function floatCellPicture(ctx: VisualArrangeContext): Promise<void> {
  const runtime = ctx.univerRef.current
  const state = ctx.lazyWorkbookRef.current
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  const active = workbook?.getActiveCell()
  if (!runtime || !state || !worksheet || !active) return
  const sheetId = worksheet.getSheetId()
  const row = active.getRow()
  const column = active.getColumn()
  const journal = state.editJournal
  if (isSheetRemoved(journal, sheetId)) return
  const shown = (): string | undefined => cellPicture(worksheet.getSheet().getCellRaw(row, column))
  const picture = shown()
  if (picture === undefined) return
  const dataUrl = await cellPictureDataUrl(state, picture)
  // The save writes floating pictures as PNG, JPEG or GIF only; anything
  // else stays in its cell rather than vanish from the file.
  const mediaType = dataUrl === null ? null : embeddedImageType(dataUrl)
  if (dataUrl === null || mediaType === null) {
    ctx.setMessage(t('appCellPictureFloatFailed'))
    return
  }
  const natural = await measureImage(dataUrl)
  // The fetch and the decode yield: the workbook may have been swapped and
  // the picture cleared or replaced meanwhile.
  if (
    ctx.lazyWorkbookRef.current !== state ||
    isSheetRemoved(journal, sheetId) ||
    shown() !== picture
  ) {
    return
  }
  const metrics = sheetMetrics(worksheet)
  const span = worksheet.getCellMergeData(row, column)?.getRange() ?? {
    startRow: row,
    endRow: row,
    startColumn: column,
    endColumn: column,
  }
  const visual: WorkbookVisualObject = {
    id: `added-image-${Date.now().toString(36)}-${journal.visualAdds.length + 1}`,
    sheetId,
    kind: 'image',
    anchor: anchorForBox(pictureBoxInCell(cellSpanBox(span, metrics), natural), metrics),
    mediaType,
    mediaDataUrl: dataUrl,
    name: 'Picture',
  }
  const apply = (floating: boolean): void => {
    if (floating) {
      recordVisualAdd(journal, visual)
    } else {
      removeVisualAdd(journal, visual.id)
      clearVisualSelection(visual.id)
    }
    ctx.setPendingEdits(journalSize(journal))
    ctx.refreshLazyVisuals(state)
  }
  asOneUndoStep(runtime, () => {
    if (!setCellPicture(worksheet, row, column, undefined)) return
    apply(true)
    pushVisualUndo(runtime, { undo: () => apply(false), redo: () => apply(true) })
  })
}
