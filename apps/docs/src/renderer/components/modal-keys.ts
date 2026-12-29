import { useEffect, useLayoutEffect, useRef } from 'react'
import type { KeyboardEvent as ReactKeyboardEvent } from 'react'

/** the backdrops on screen, the one opened last on top */
const openModals: Array<{ readonly current: HTMLElement | null }> = []
/** modals that take the keyboard without a dialog backdrop (PDF export overlay) */
const transientModals = new Set<object>()

/** O(open dialogs) modal presence for the per-keydown path (modal-open.isModalOpen) */
export function hasOpenModal(): boolean {
  if (transientModals.size > 0) return true
  return openModals.some((modal) => modal.current !== null)
}

/** mark the calling component as a modal while it is mounted (see ExportProgressDialog) */
export function useModalPresence(): void {
  const token = useRef({}).current
  useLayoutEffect(() => {
    transientModals.add(token)
    return () => void transientModals.delete(token)
  }, [token])
}

/** composing text: the key picks or drops a candidate and is not an answer to the dialog */
const composing = (e: ReactKeyboardEvent): boolean =>
  e.nativeEvent.isComposing === true || e.nativeEvent.keyCode === 229

/** Enter in a text field, meant for the dialog */
export const isSubmitEnter = (e: ReactKeyboardEvent): boolean => e.key === 'Enter' && !composing(e)

/**
 * Shared modal keyboard behavior: Esc closes (stopped so it never reaches
 * global listeners like "exit read mode"), Tab cycles inside the modal, and
 * the first form control that can take it gets focus on mount unless something
 * inside is already focused (autoFocus). Spread the returned ref/onKeyDown onto the
 * modal backdrop element.
 */
export function useModalKeys(onClose: () => void) {
  const ref = useRef<HTMLDivElement>(null)

  useEffect(() => {
    const el = ref.current
    if (!el || el.contains(document.activeElement)) return
    // a dialog that opens on a later tab starts on that tab, not on the first one
    const first =
      el.querySelector<HTMLElement>('.dlg-tabs [role="tab"][aria-selected="true"]') ??
      el.querySelector<HTMLElement>(
        ':is(input:not([type="file"], [type="hidden"]), textarea, select, button):not(:disabled)',
      )
    if (!first) el.tabIndex = -1
    ;(first ?? el).focus()
  }, [])

  useLayoutEffect(() => {
    openModals.push(ref)
    return () => void openModals.splice(openModals.indexOf(ref), 1)
  }, [])

  // Clicking a canvas/img inside the modal blurs to body, where the React handler never sees Esc.
  // A layout effect: Esc pressed as the dialog appears, before it has the focus, closes it too.
  useLayoutEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'Escape' || !focusOutsideModal(ref.current) || !isTop(ref)) return
      e.preventDefault()
      onClose()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [onClose])

  // Tab from there comes back into the dialog; ahead of the editor, which would indent with it
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'Tab' || !isTop(ref) || !focusLost()) return
      e.stopImmediatePropagation()
      trapTab(ref.current, e)
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])

  const onKeyDown = (e: ReactKeyboardEvent) => {
    if (e.key === 'Escape') {
      if (composing(e)) return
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

/** no dialog above this one; a backdrop not on screen yet does not count */
function isTop(ref: { readonly current: HTMLElement | null }): boolean {
  const top = openModals.filter((modal) => modal.current).at(-1)
  return !top || top === ref
}

/** the focus is on the page or in the document, not in a dialog or a list of one */
function focusLost(): boolean {
  const active = document.activeElement
  if (!active || active === document.body) return true
  return !!active.closest('.ProseMirror') && !active.closest('.modal-backdrop, [aria-modal="true"]')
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
  const outside = !container.contains(active)
  // a dialog that holds the focus itself stands ahead of its first control
  if (e.shiftKey && (outside || active!.contains(first))) {
    e.preventDefault()
    last.focus()
  } else if (!e.shiftKey && (outside || active === last)) {
    e.preventDefault()
    first.focus()
  }
}
