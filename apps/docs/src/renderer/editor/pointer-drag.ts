/**
 * A drag that began with a press: follows the pointer until the button is let
 * go. Escape gives the drag up, as in Word, and a modifier pressed or let go
 * on the way shows at once, without waiting for the pointer to move.
 */
export interface PointerDrag {
  move: (e: MouseEvent) => void
  drop: (e: MouseEvent) => void
  /** Escape: everything goes back to how it was before the press */
  cancel: () => void
}

const MODIFIERS: readonly string[] = ['Alt', 'Control', 'Meta', 'Shift']

let running = 0
/** a drag is under way: its Escape is not for anything else */
export const pointerDragRunning = (): boolean => running > 0

/** `capture`: hears the pointer ahead of the elements it is over */
export function trackPointerDrag(drag: PointerDrag, capture = false): void {
  let last: MouseEvent | null = null
  const onMove = (e: MouseEvent) => {
    last = e
    document.body.classList.add('docs-pointer-drag')
    drag.move(e)
  }
  const onUp = (e: MouseEvent) => {
    end()
    drag.drop(e)
  }
  const onKey = (e: KeyboardEvent) => {
    if (e.key === 'Escape') {
      if (e.type !== 'keydown') return
      e.preventDefault()
      e.stopImmediatePropagation()
      end()
      drag.cancel()
      return
    }
    if (!last || e.repeat || !MODIFIERS.includes(e.key)) return
    const { clientX, clientY } = last
    const { altKey, ctrlKey, metaKey, shiftKey } = e
    onMove(new MouseEvent('mousemove', { clientX, clientY, altKey, ctrlKey, metaKey, shiftKey }))
  }
  const end = () => {
    running--
    document.body.classList.remove('docs-pointer-drag')
    window.removeEventListener('mousemove', onMove, capture)
    window.removeEventListener('mouseup', onUp, capture)
    window.removeEventListener('keydown', onKey, true)
    window.removeEventListener('keyup', onKey, true)
  }
  running++
  window.addEventListener('mousemove', onMove, capture)
  window.addEventListener('mouseup', onUp, capture)
  window.addEventListener('keydown', onKey, true)
  window.addEventListener('keyup', onKey, true)
}
