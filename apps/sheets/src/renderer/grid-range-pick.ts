import type { PickedRange } from './function-arguments'
import type { UniverRuntime } from './univer-state'

function isGridPress(target: Element, ignoreSelector: string | undefined): boolean {
  if (ignoreSelector && target.closest(ignoreSelector)) return false
  return target.closest('#univer-container') !== null
}

export function nextPickArmed(armed: boolean, gridPress: boolean, oncePerPress: boolean): boolean {
  if (gridPress) return true
  return oncePerPress ? false : armed
}

/// Reports ranges the user selects on the grid of one workbook. Other code
/// re-emits the selection (ending a cell edit, for one), so only a pointer
/// pressed on the grid after the observer started counts as a pick.
export function observeGridRangePick(
  runtime: UniverRuntime,
  unitId: string,
  onPick: (range: PickedRange, sheetName: string) => void,
  options: {
    /// Pointers inside elements matching this selector are not grid presses.
    readonly ignoreSelector?: string
    /// Each grid press yields at most one pick, and a press anywhere else
    /// cancels a pending one; without it every selection after the first
    /// grid press is reported.
    readonly oncePerPress?: boolean
  } = {},
): () => void {
  let armed = false
  const arm = (event: PointerEvent): void => {
    armed = nextPickArmed(
      armed,
      event.target instanceof Element && isGridPress(event.target, options.ignoreSelector),
      options.oncePerPress === true,
    )
  }
  document.addEventListener('pointerdown', arm, true)
  const disposable = runtime.univerAPI.addEvent(
    runtime.univerAPI.Event.SelectionMoveEnd,
    (params) => {
      const range = params.selections[0]
      if (!armed || !range || params.workbook.getId() !== unitId) return
      if (options.oncePerPress) armed = false
      onPick(range, params.worksheet.getSheetName())
    },
  )
  return () => {
    document.removeEventListener('pointerdown', arm, true)
    disposable.dispose()
  }
}
