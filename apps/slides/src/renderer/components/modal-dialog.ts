import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react'
import type { RefObject } from 'react'
import { useEscOverlay } from '../esc-overlay'

export interface ModalDialogProps {
  ref: RefObject<HTMLDivElement | null>
  role: 'dialog'
  'aria-modal': true
  'aria-labelledby': string
}

/** the open dialogs, the one opened last on top */
const cards: Array<RefObject<HTMLDivElement | null>> = []

const isRadio = (el: Element): el is HTMLInputElement =>
  el instanceof HTMLInputElement && el.type === 'radio'

/** Tab stops once in a group of radios, at its choice: any of its radios stands for that stop */
const sameStop = (a: Element | null, b: Element): boolean =>
  a === b || (!!a && isRadio(a) && isRadio(b) && a.name !== '' && a.name === b.name)

/** The next Tab stop when Tab would leave `card` or the focus is not in it, else null */
export function wrapTab(card: HTMLElement, back: boolean): HTMLElement | null {
  const stops = [
    ...card.querySelectorAll<HTMLElement>('a[href], button, input, textarea, select, [tabindex]'),
  ].filter(
    (el) =>
      el.tabIndex >= 0 &&
      !el.matches(':disabled') &&
      el.checkVisibility?.({ visibilityProperty: true }) !== false,
  )
  const active = document.activeElement
  const end = back ? stops[0] : stops.at(-1)
  if (!end || (card.contains(active) && active !== card && !sameStop(active, end))) return null
  const next = back ? stops.at(-1)! : stops[0]!
  return stops.find((el) => isRadio(el) && el.checked && sameStop(el, next)) ?? next
}

// Ahead of every other handler: only the dialog on top moves the focus, wherever that is, and
// neither a dialog under it nor the slide's own Tab (the next object) sees the key.
function onTab(e: KeyboardEvent): void {
  const card = cards.at(-1)?.current
  if (!card || e.key !== 'Tab' || e.ctrlKey || e.metaKey || e.altKey) return
  const next = wrapTab(card, e.shiftKey)
  if (!next) return
  e.preventDefault()
  e.stopImmediatePropagation()
  next.focus()
}

/**
 * Dialog contract shared by the .modal cards (same behaviour as PrintDialog):
 * Escape closes through the overlay registry, Tab stays inside, the first field
 * takes focus on open, the opener gets it back on close, and the card is announced by its
 * heading. Spread `dialogProps` onto the card and give the <h2> `titleId`.
 */
export function useModalDialog(onClose: () => void): {
  titleId: string
  dialogProps: ModalDialogProps
} {
  useEscOverlay(true, onClose)
  const ref = useRef<HTMLDivElement>(null)
  const titleId = useId()
  // Read during render: an autoFocus child already owns focus once effects run
  const [opener] = useState(() => document.activeElement as HTMLElement | null)

  useLayoutEffect(() => {
    if (cards.length === 0) window.addEventListener('keydown', onTab, true)
    // backdrops share one layer, where the order in the page decides: the one opened last goes on top
    const backdrop = ref.current?.closest<HTMLElement>('.modal-backdrop')
    if (backdrop && cards.length > 0)
      backdrop.style.zIndex = String(Number(getComputedStyle(backdrop).zIndex) + cards.length)
    cards.push(ref)
    return () => {
      cards.splice(cards.indexOf(ref), 1)
      if (cards.length === 0) window.removeEventListener('keydown', onTab, true)
    }
  }, [])

  useEffect(() => {
    const card = ref.current
    if (card && !card.contains(document.activeElement)) {
      const fields = ':is(input, textarea, select, button):not(:disabled)'
      const first =
        card.querySelector<HTMLInputElement>(`.dlg-body ${fields}`) ??
        card.querySelector<HTMLInputElement>(fields)
      // a radio group is entered at its choice
      const choice =
        first?.type === 'radio'
          ? [...card.querySelectorAll<HTMLInputElement>('input[type="radio"]:checked')].find(
              (radio) => radio.name === first.name,
            )
          : null
      ;(choice ?? first)?.focus()
    }
    return () => {
      if (opener && opener !== document.body && opener.isConnected) opener.focus()
    }
  }, [opener])

  return {
    titleId,
    dialogProps: { ref, role: 'dialog', 'aria-modal': true, 'aria-labelledby': titleId },
  }
}
