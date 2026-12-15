/**
 * Double-click preview for pictures embedded in cells. Univer's own
 * double-click starts editing the host cell; when the pointer lands on a
 * cell whose content is a picture, the viewer opens instead and the edit
 * is swallowed.
 */
import { DeviceInputEventType } from '@univerjs/engine-render'

import { isGridKeyTarget } from './clear-selection-keyboard'
import type { PictureAnchor } from './picture-paste'
import type { UniverRuntime } from './univer-state'

const SET_CELL_EDIT_VISIBLE = 'sheet.operation.set-cell-edit-visible'

/// Univer raises its double-click from the second pointer-up, ahead of the
/// DOM dblclick that opens the viewer, and answers it by opening the editor.
export function isDoubleClickEditStart(id: string, params: unknown): boolean {
  if (id !== SET_CELL_EDIT_VISIBLE) return false
  const edit = (params ?? {}) as { visible?: unknown; eventType?: unknown }
  return edit.visible === true && edit.eventType === DeviceInputEventType.Dblclick
}

/// Keeps a double-click on a picture cell from opening the cell editor;
/// typing and F2 still edit the cell.
export function installCellImageEditGuard(
  runtime: UniverRuntime,
  hasPicture: (row: number, column: number) => boolean,
): { dispose(): void } {
  return runtime.univerAPI.addEvent(runtime.univerAPI.Event.BeforeCommandExecute, (event) => {
    if (!isDoubleClickEditStart(event.id, event.params)) return
    const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()?.getRange()
    if (active && hasPicture(active.startRow, active.startColumn)) event.cancel = true
  })
}

export interface CellImagePreviewHost {
  /// True while a cell editor is open; double-clicks must keep editing.
  isCellEditing(): boolean
  /// The grid cell under a viewport point, or null off the sheet canvas.
  cellAtPoint(clientX: number, clientY: number): PictureAnchor | null
  /// Opens the viewer when the cell holds a picture; false passes the
  /// double-click through to Univer.
  openPreview(row: number, column: number): boolean
}

export function installCellImagePreview(
  gridHost: HTMLElement,
  host: CellImagePreviewHost,
): () => void {
  const onDoubleClick = (event: MouseEvent): void => {
    if (event.defaultPrevented || event.button !== 0) return
    if (host.isCellEditing() || !isGridKeyTarget(event.target)) return
    const cell = host.cellAtPoint(event.clientX, event.clientY)
    if (!cell || !host.openPreview(cell.row, cell.column)) return
    // The viewer took the gesture; Univer must not start editing the cell.
    event.preventDefault()
    event.stopImmediatePropagation()
  }
  gridHost.addEventListener('dblclick', onDoubleClick, true)
  return () => gridHost.removeEventListener('dblclick', onDoubleClick, true)
}
