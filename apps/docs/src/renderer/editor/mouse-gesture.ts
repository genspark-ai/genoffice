interface MouseGesture {
  move(event: MouseEvent): void
  commit(event: MouseEvent): void
  cancel(): void
  capture?: boolean
}

const activeGestures = new WeakMap<Window, () => void>()

/** A gesture owns the pointer listeners until it commits or is canceled. */
export function trackMouseGesture(owner: Window, gesture: MouseGesture): () => void {
  activeGestures.get(owner)?.()
  const capture = gesture.capture ?? false
  const end = () => {
    owner.removeEventListener('mousemove', gesture.move, capture)
    owner.removeEventListener('mouseup', onUp, capture)
    owner.removeEventListener('keydown', onKey, true)
    owner.removeEventListener('blur', cancel)
    owner.removeEventListener('pointercancel', cancel)
    activeGestures.delete(owner)
  }
  const cancel = () => {
    if (activeGestures.get(owner) !== cancel) return
    end()
    gesture.cancel()
  }
  const onUp = (event: MouseEvent) => {
    if (event.button !== 0) return
    end()
    gesture.commit(event)
  }
  const onKey = (event: KeyboardEvent) => {
    if (event.key !== 'Escape') return
    event.preventDefault()
    event.stopImmediatePropagation()
    cancel()
  }
  activeGestures.set(owner, cancel)
  owner.addEventListener('mousemove', gesture.move, capture)
  owner.addEventListener('mouseup', onUp, capture)
  owner.addEventListener('keydown', onKey, true)
  owner.addEventListener('blur', cancel)
  owner.addEventListener('pointercancel', cancel)
  return cancel
}

/** Pointer events are in viewport pixels; model offsets are in the canvas. */
export function captureDragScroll(source: HTMLElement) {
  const scroller = source.closest<HTMLElement>('.editor-scroll')
  const left = scroller?.scrollLeft ?? 0
  const top = scroller?.scrollTop ?? 0
  return {
    scroller,
    scrollOffset: () => ({
      x: (scroller?.scrollLeft ?? 0) - left,
      y: (scroller?.scrollTop ?? 0) - top,
    }),
  }
}
