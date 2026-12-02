import { useEffect, useLayoutEffect, useRef } from 'react'
import type { KeyboardEvent as ReactKeyboardEvent } from 'react'

/**
 * Shared modal keyboard behavior: Esc closes (stopped so it never reaches
 * global listeners like "exit read mode"), Tab cycles inside the modal, and
 * the first form control gets focus on mount unless something inside is
 * already focused (autoFocus). Spread the returned ref/onKeyDown onto the
 * modal backdrop element.
 */
export function useModalKeys(onClose: () => void) {
  const ref = useRef<HTMLDivElement>(null)

  useEffect(() => {
    const el = ref.current
    if (!el || el.contains(document.activeElement)) return
    const first = el.querySelector<HTMLElement>('input, textarea, select, button')
    ;(first ?? el).focus()
  }, [])

  // Clicking a canvas/img inside the modal blurs to body, where the React handler never sees Esc.
  // A layout effect: Esc pressed as the dialog appears, before it has the focus, closes it too.
  useLayoutEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'Escape' || !focusOutsideModal(ref.current)) return
      e.preventDefault()
      onClose()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [onClose])

  const onKeyDown = (e: ReactKeyboardEvent) => {
    if (e.key === 'Escape') {
      e.preventDefault()
      e.stopPropagation()
      onClose()
      return
    }
    if (e.key === 'Tab') trapTab(ref.current, e)
  }

  return { ref, onKeyDown }
}

/**
 * A dialog that walks the headers and footers opens them as it goes, and an open one takes the
 * keyboard each time the page is laid out again: the keys stay with the dialog.
 */
export function useModalHoldsFocus(ref: { current: HTMLElement | null }): void {
  useEffect(() => {
    const back = (e: FocusEvent) => {
      const modal = ref.current
      const into = e.target instanceof Element ? e.target.closest('.page-hf-editor') : null
      if (!modal || !into) return
      // never Close or Cancel: Enter pressed while the next word is looked for would end the walk
      const answer = modal.querySelector<HTMLElement>('button.primary:not(:disabled)')
      if (!answer) modal.tabIndex = -1
      ;(answer ?? modal).focus()
    }
    document.addEventListener('focusin', back)
    return () => document.removeEventListener('focusin', back)
  }, [ref])
}

export function focusOutsideModal(container: HTMLElement | null): boolean {
  const active = document.activeElement
  return !active || active === document.body || !container?.contains(active)
}

const FOCUSABLE =
  'button, input, textarea, select, a[href], [contenteditable]:not([contenteditable="false"]), [tabindex]:not([tabindex="-1"])'

/** Cycle Tab/Shift+Tab inside a container (pure DOM helper, exported for tests). */
export function trapTab(
  container: HTMLElement | null,
  e: { key: string; shiftKey: boolean; preventDefault: () => void },
): void {
  if (!container || e.key !== 'Tab') return
  const items = [...container.querySelectorAll<HTMLElement>(FOCUSABLE)].filter(
    (el) => !el.hasAttribute('disabled') && el.tabIndex >= 0,
  )
  if (items.length === 0) {
    e.preventDefault()
    return
  }
  const first = items[0]!
  const last = items[items.length - 1]!
  const active = document.activeElement as HTMLElement | null
  if (e.shiftKey && (active === first || !container.contains(active))) {
    e.preventDefault()
    last.focus()
  } else if (!e.shiftKey && active === last) {
    e.preventDefault()
    first.focus()
  }
}
