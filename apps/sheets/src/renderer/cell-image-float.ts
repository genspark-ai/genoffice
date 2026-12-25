/**
 * "Convert to Floating Image": the picture in the active cell leaves the cell
 * and floats over it (Excel's "Place over Cells"), the reverse of
 * visual-arrange-actions' embed. The cell loses its picture the way a clear
 * takes it, the bytes become a session picture, and the pair is one undo step.
 */
import type { WorkbookVisualObject } from '../shared/desktop-api'
import {
  cellImageAddAt,
  cellImageClearTargets,
  fileCellImageAt,
  isSheetRemoved,
  journalSize,
  recordVisualAdd,
  removeVisualAdd,
  setCellImagesCleared,
  type FileCellImage,
} from './edit-journal'
import { t } from './i18n/locale'
import { measureImage, pushVisualUndo } from './univer-sync'
import type { LazyWorkbookState } from './univer-state'
import { embeddedImageType, type VisualArrangeContext } from './visual-arrange-actions'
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

function fileCellImages(state: LazyWorkbookState, sheetId: string): readonly FileCellImage[] {
  return state.file.sheets.find((sheet) => sheet.id === sheetId)?.cellImages ?? []
}

export function cellHoldsPicture(
  state: LazyWorkbookState,
  sheetId: string,
  row: number,
  column: number,
): boolean {
  return (
    cellImageAddAt(state.editJournal, sheetId, row, column) !== undefined ||
    fileCellImageAt(state.editJournal, sheetId, fileCellImages(state, sheetId), row, column) !==
      undefined
  )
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

/// The picture the cell shows now: a session embed over the file's own.
function shownCellPicture(
  state: LazyWorkbookState,
  sheetId: string,
  row: number,
  column: number,
): { readonly dataUrl: string } | { readonly fileId: string } | null {
  const session = cellImageAddAt(state.editJournal, sheetId, row, column)
  if (session) return { dataUrl: session.dataUrl }
  const file = fileCellImageAt(
    state.editJournal,
    sheetId,
    fileCellImages(state, sheetId),
    row,
    column,
  )
  return file ? { fileId: file.id } : null
}

function samePicture(
  a: ReturnType<typeof shownCellPicture>,
  b: ReturnType<typeof shownCellPicture>,
): boolean {
  if (a === null || b === null) return false
  if ('dataUrl' in a) return 'dataUrl' in b && a.dataUrl === b.dataUrl
  return 'fileId' in b && a.fileId === b.fileId
}

async function cellPictureDataUrl(
  state: LazyWorkbookState,
  shown: NonNullable<ReturnType<typeof shownCellPicture>>,
): Promise<string | null> {
  if ('dataUrl' in shown) return shown.dataUrl
  try {
    const media = await window.desktopApi.readWorkbookMedia({
      sessionId: state.file.sessionId,
      visualId: shown.fileId,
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
  const shown = shownCellPicture(state, sheetId, row, column)
  if (!shown) return
  const dataUrl = await cellPictureDataUrl(state, shown)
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
    !samePicture(shown, shownCellPicture(state, sheetId, row, column))
  ) {
    return
  }
  const targets = cellImageClearTargets(
    journal,
    sheetId,
    fileCellImages(state, sheetId),
    (cellRow, cellColumn) => cellRow === row && cellColumn === column,
  )
  if (!targets) return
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
    setCellImagesCleared(journal, sheetId, targets, floating)
    if (floating) {
      recordVisualAdd(journal, visual)
    } else {
      removeVisualAdd(journal, visual.id)
      clearVisualSelection(visual.id)
    }
    ctx.setPendingEdits(journalSize(journal))
    ctx.refreshLazyVisuals(state)
    ctx.refreshCellImages(state)
  }
  apply(true)
  pushVisualUndo(runtime, { undo: () => apply(false), redo: () => apply(true) })
}
