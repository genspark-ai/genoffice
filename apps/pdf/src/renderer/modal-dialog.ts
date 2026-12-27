import { useEffect, useRef, useState } from 'react'
import type { RefObject } from 'react'
import { trapTab, useEscapeLayer } from '@genoffice/ui'

const FIELDS =
  'input:not(:disabled, [type="file"]), textarea:not(:disabled), select:not(:disabled), .gs-dd-btn:not(:disabled)'

/** The first wrong field in reading order: the one whose error is shown */
export function focusWrongField(root: HTMLElement | null): void {
  root?.querySelector<HTMLElement>('[aria-invalid="true"]:not(:disabled)')?.focus()
}

/** Enter in a field presses the default button, or goes to the field that holds it back; a button, a text area and an open list keep the key */
function pressDefault(root: HTMLElement, event: KeyboardEvent): void {
  if (event.key !== 'Enter' || event.isComposing || event.defaultPrevented) return
  const target = event.target as HTMLElement
  if (target.tagName !== 'INPUT' || target.closest('.gs-dd')) return
  // the opener takes the focus back on close: the same key must not press it
  event.preventDefault()
  const button = root.querySelector<HTMLButtonElement>('.modal-actions :is(.btn-primary, .primary)')
  if (button?.disabled) focusWrongField(root)
  else button?.click()
}

/** the open dialogs, the one opened last on top */
const openDialogs: HTMLElement[] = []
/** z-index of .modal-backdrop in @genoffice/ui/dialog-base.css */
const BACKDROP_Z = 100

/** Whether no other dialog lies over this one */
export const isTopDialog = (root: HTMLElement | null): boolean =>
  root !== null && openDialogs.at(-1) === root

/** Tab belongs to the top dialog alone, also when the focus got lost to the page or a dialog below */
function onTab(event: KeyboardEvent): void {
  const top = openDialogs.at(-1)
  if (event.key !== 'Tab' || !top) return
  if (!top.contains(document.activeElement)) top.focus()
  trapTab(top, event)
}

/** Puts the dialog over those already open, wherever it stands in the document */
function pushDialog(root: HTMLElement): () => void {
  const below = openDialogs.at(-1)?.parentElement
  if (below && root.parentElement)
    root.parentElement.style.zIndex = String((Number(below.style.zIndex) || BACKDROP_Z) + 1)
  if (openDialogs.length === 0) window.addEventListener('keydown', onTab, true)
  openDialogs.push(root)
  return () => {
    openDialogs.splice(openDialogs.indexOf(root), 1)
    if (openDialogs.length === 0) window.removeEventListener('keydown', onTab, true)
  }
}

/**
 * Keyboard contract of every dialog: Escape cancels the innermost layer only, Enter presses the
 * default button, Tab stays inside the top dialog, the first field takes the focus on open and the opener gets it
 * back on close. Put the ref on the dialog card.
 */
export function useModalDialog(
  onCancel: () => void,
  { escape = true }: { escape?: boolean } = {},
): RefObject<HTMLDivElement | null> {
  const dialogRef = useRef<HTMLDivElement>(null)
  // Read during render: an autoFocus child already owns focus once effects run
  const [opener] = useState(() => document.activeElement as HTMLElement | null)

  // the layer stays while the key is refused, so nothing below answers it
  useEscapeLayer(true, () => {
    if (escape) onCancel()
  })

  useEffect(() => {
    const root = dialogRef.current
    if (!root) return
    // a press on the card's blank area keeps the focus inside it
    root.tabIndex = -1
    const onKey = (event: KeyboardEvent): void => {
      if (isTopDialog(root)) pressDefault(root, event)
    }
    root.addEventListener('keydown', onKey)
    const pop = pushDialog(root)
    return () => {
      root.removeEventListener('keydown', onKey)
      pop()
    }
  }, [])

  useEffect(() => {
    const root = dialogRef.current
    if (root && !root.contains(document.activeElement)) {
      // Tab strips and thumbnails precede the text field in some dialogs; land in the field so typing works
      ;(
        root.querySelector<HTMLElement>(FIELDS) ??
        root.querySelector<HTMLElement>('button:not(:disabled)')
      )?.focus()
    }
    return () => {
      if (opener && opener !== document.body && opener.isConnected) opener.focus()
    }
  }, [opener])

  return dialogRef
}
