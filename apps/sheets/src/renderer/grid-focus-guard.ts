import { DocSelectionRenderService } from '@univerjs/docs-ui'

const GRID = '#univer-container'
/// Where typing belongs to the field that has the focus, and a dialog over the whole window.
const HOLDS_FOCUS = 'input, textarea, select, .dialog-backdrop *'

/**
 * Keeps the grid from taking the focus out of a field or a dialog by itself.
 *
 * Univer focuses its cell editor with the first selection of a workbook, which is set when
 * the workbook is mounted. That can be a second after the file shows: with a dialog open by
 * then, the rest of what was typed there went into a cell. Only a press on the grid takes
 * the focus out of a field.
 */
export function installGridFocusGuard(): () => void {
  let gridPressed = false
  const inGrid = (target: EventTarget | null): boolean =>
    target instanceof Element && target.closest(GRID) !== null
  const onPress = (event: Event): void => {
    gridPressed = inGrid(event.target)
  }
  const onFocus = (event: Event): void => {
    if (!inGrid(event.target)) gridPressed = false
  }
  window.addEventListener('pointerdown', onPress, true)
  window.addEventListener('focusin', onFocus, true)

  const proto = DocSelectionRenderService.prototype
  const focus = proto.focus
  proto.focus = function guarded(this: DocSelectionRenderService): void {
    const active = document.activeElement
    if (!gridPressed && active?.matches(HOLDS_FOCUS) && !inGrid(active)) return
    focus.call(this)
  }
  return () => {
    proto.focus = focus
    window.removeEventListener('pointerdown', onPress, true)
    window.removeEventListener('focusin', onFocus, true)
  }
}
