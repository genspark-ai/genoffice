/**
 * Shared modal keyboard behavior for the renderer dialogs: Esc closes the top
 * layer (stopped so it never reaches global listeners), Tab cycles inside the
 * modal, and the first form control gets focus on mount unless something inside
 * is already focused. Both work wherever the focus is: a press on a blank spot,
 * or a control that goes away, must not leave the keys to the page behind.
 * Spread the returned ref/onKeyDown onto the modal backdrop element.
 */
import { useEffect, useRef } from 'react'
import type { KeyboardEvent as ReactKeyboardEvent } from 'react'
import { useEscapeLayer } from './popover-dismiss'

const FOCUSABLE = 'a[href], button, input, textarea, select, summary, [tabindex]'

/** Laid out and visible; jsdom has no checkVisibility, there the styles decide. */
function isShown(el: HTMLElement): boolean {
  if (el.checkVisibility) return el.checkVisibility({ visibilityProperty: true })
  if (getComputedStyle(el).visibility === 'hidden') return false
  for (let at: Element | null = el; at; at = at.parentElement)
    if (getComputedStyle(at).display === 'none') return false
  return true
}

/** Tab can land here. A file input stands behind a button of the dialog's own. */
function isTabStop(el: HTMLElement): boolean {
  // the summary of a details takes the focus, but not every engine says so in tabIndex
  const reachable =
    el.tabIndex >= 0 || el.matches('details > summary:first-of-type:not([tabindex])')
  return (
    reachable &&
    !el.matches(':disabled, input:is([type="file"], [type="hidden"])') &&
    !el.closest('[inert]') &&
    isShown(el)
  )
}

/** the open modals, the one opened last on top */
const openModals: HTMLElement[] = []

/** An app's own registry cannot see these: dialogs built from this library
 *  (RedactDialog and friends) register here, so an app whose key layer checks
 *  a registry (docs' isModalOpen) must ask both registries, or a shared dialog
 *  looks closed and the keys fall through to the page behind it. */
export function hasOpenSharedModal(): boolean {
  return openModals.some((el) => el.isConnected)
}

/** Tab with the focus on the page: the top modal takes it back, ahead of any dialog under it. */
function onLostTab(e: KeyboardEvent): void {
  const top = openModals.at(-1)
  const active = document.activeElement
  // an app's own dialog over this one keeps its focus
  if (e.key !== 'Tab' || !top || top.contains(active) || active?.closest('[aria-modal="true"]'))
    return
  e.stopImmediatePropagation()
  trapTab(top, e)
}

export function useModalKeys(onClose: () => void, options?: { restoreFocus?: boolean }) {
  const ref = useRef<HTMLDivElement>(null)
  const restoreFocus = options?.restoreFocus ?? false

  useEscapeLayer(true, onClose)

  useEffect(() => {
    const el = ref.current
    if (!el) return
    // a press on a blank spot focuses the backdrop instead of the page
    el.tabIndex = -1
    el.style.outline = 'none'
    if (openModals.length === 0) window.addEventListener('keydown', onLostTab, true)
    openModals.push(el)
    return () => {
      openModals.splice(openModals.indexOf(el), 1)
      if (openModals.length === 0) window.removeEventListener('keydown', onLostTab, true)
    }
  }, [])

  useEffect(() => {
    const el = ref.current
    if (!el) return
    const previous =
      restoreFocus && document.activeElement instanceof HTMLElement ? document.activeElement : null
    if (!el.contains(document.activeElement)) {
      // skip what cannot take the focus, the same way trapTab does: a modal whose
      // first control is disabled or hidden would otherwise never take it at all
      const first = [...el.querySelectorAll<HTMLElement>('input, textarea, select, button')].find(
        isTabStop,
      )
      ;(first ?? el).focus()
    }
    return () => {
      if (previous && previous.isConnected) previous.focus()
    }
  }, [restoreFocus])

  const onKeyDown = (e: ReactKeyboardEvent) => {
    if (e.key !== 'Tab') return
    // a dialog under this one would take the focus for lost
    e.stopPropagation()
    trapTab(ref.current, e)
  }

  return { ref, onKeyDown }
}

/** Cycle Tab/Shift+Tab inside a container (pure DOM helper, exported for tests). */
export function trapTab(
  container: HTMLElement | null,
  e: { key: string; shiftKey: boolean; preventDefault: () => void },
): void {
  if (!container || e.key !== 'Tab') return
  const items = [...container.querySelectorAll<HTMLElement>(FOCUSABLE)].filter(isTabStop)
  if (items.length === 0) {
    e.preventDefault()
    return
  }
  const first = items[0]!
  const last = items[items.length - 1]!
  const active = document.activeElement as HTMLElement | null
  // A backdrop that holds focus itself is inside the trap, so name it alongside
  // the first/last control: without it Shift+Tab from the backdrop is left to
  // the browser and walks out of the modal.
  if (e.shiftKey && (active === first || active === container || !container.contains(active))) {
    e.preventDefault()
    last.focus()
  } else if (
    !e.shiftKey &&
    (active === last || active === container || !container.contains(active))
  ) {
    e.preventDefault()
    first.focus()
  }
}
