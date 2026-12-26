import { useEffect, useRef, useState } from 'react'
import type { KeyboardEvent as ReactKeyboardEvent, RefObject } from 'react'

import { pushEscapeLayer } from '@genoffice/ui'

const FOCUSABLE =
  ':is(button, input, textarea, select):not([disabled], [tabindex="-1"]), a[href], [tabindex]:not([tabindex="-1"])'
/// the content of a dialog, past its tabs
const FIELD = '.dlg-body :is(button, input, textarea, select):not([disabled], [tabindex="-1"])'

/// the open dialogs, the top one last: only that one answers Tab and Escape
const openCards: object[] = []

export interface ModalDialogProps {
  readonly ref: RefObject<HTMLDivElement | null>
  readonly 'aria-modal': true
  readonly onKeyDown: (event: ReactKeyboardEvent<HTMLDivElement>) => void
  readonly onKeyDownCapture: (event: ReactKeyboardEvent) => void
}

/// The Enter that takes an IME candidate and the Escape that drops it are not the dialog's.
export function keepImeKeys(event: ReactKeyboardEvent): void {
  if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) event.stopPropagation()
}

/// For a field whose Enter confirms. The key goes no further: the opener has the focus by then.
export const onEnter =
  (confirm: () => void) =>
  (event: ReactKeyboardEvent): void => {
    if (event.key !== 'Enter') return
    event.preventDefault()
    confirm()
  }

/// Excel-style modal contract for the Sheets dialogs: Escape closes, Tab
/// cycles inside the card, the first control takes focus on open and the
/// opener gets it back on close. Spread the result onto the role="dialog" node.
export function useModalDialog(onClose: () => void): ModalDialogProps {
  const ref = useRef<HTMLDivElement>(null)
  const closeRef = useRef(onClose)
  closeRef.current = onClose
  // Read during render: an autoFocus child already owns focus once effects run
  const [opener] = useState(() => document.activeElement as HTMLElement | null)

  useEffect(() => {
    const card = ref.current
    // An autoFocus child may already own focus; leave it there
    if (card && !card.contains(document.activeElement)) {
      ;(
        card.querySelector<HTMLElement>(FIELD) ??
        card.querySelector<HTMLElement>(FOCUSABLE) ??
        card
      ).focus()
    }
    return () => {
      if (opener && opener !== document.body && opener.isConnected) opener.focus()
    }
  }, [opener])

  // Clicking non-focusable card content drops focus to body, where the React handler never sees Escape/Tab.
  useEffect(() => {
    openCards.push(ref)
    const masked = ref.current?.closest('.dialog-backdrop') != null
    // Taken before Univer's hidden find dialog, which would close Find under this one
    const popEscape = masked ? pushEscapeLayer(() => closeRef.current()) : undefined
    const onKey = (event: KeyboardEvent): void => {
      if (openCards.at(-1) !== ref) return
      if (ref.current?.contains(document.activeElement)) return
      // A floating window leaves the keys to another one, such as Find. The key's target
      // counts: Find may have closed by now and handed the focus to the grid.
      const from = event.target instanceof Element ? event.target.closest('[role="dialog"]') : null
      if (from && !masked) return
      if (event.key === 'Escape') {
        event.preventDefault()
        closeRef.current()
      } else if (event.key === 'Tab') {
        trapTab(ref.current, event)
      }
    }
    window.addEventListener('keydown', onKey)
    return () => {
      window.removeEventListener('keydown', onKey)
      openCards.splice(openCards.indexOf(ref), 1)
      popEscape?.()
    }
  }, [])

  const onKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>): void => {
    if (event.key === 'Escape') {
      event.preventDefault()
      event.stopPropagation()
      closeRef.current()
    } else if (event.key === 'Tab') {
      event.stopPropagation()
      trapTab(ref.current, event)
    }
  }

  return { ref, 'aria-modal': true, onKeyDown, onKeyDownCapture: keepImeKeys }
}

export function trapTab(
  card: HTMLElement | null,
  event: { readonly shiftKey: boolean; preventDefault: () => void },
): void {
  if (!card) return
  const items = [...card.querySelectorAll<HTMLElement>(FOCUSABLE)]
  if (items.length === 0) {
    event.preventDefault()
    return
  }
  const first = items[0]!
  const last = items[items.length - 1]!
  const active = document.activeElement
  if (event.shiftKey && (active === first || !card.contains(active))) {
    event.preventDefault()
    last.focus()
  } else if (!event.shiftKey && (active === last || !card.contains(active))) {
    event.preventDefault()
    first.focus()
  }
}
