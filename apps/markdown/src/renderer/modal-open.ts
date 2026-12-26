/** Whether a modal dialog is open: the page behind it, Find included, takes no commands then. */
export const isModalOpen = (): boolean => document.querySelector('[aria-modal="true"]') !== null

const inDialogField = (target: EventTarget | null): boolean =>
  target instanceof Element &&
  target.matches('input:not([type="range"]), textarea') &&
  target.closest('[aria-modal="true"]') !== null

/** With a dialog open only Save reaches the page; Find is let through and declines by itself. */
export function modalHoldsShortcut(event: KeyboardEvent): boolean {
  if (!isModalOpen() || /^[sfh]$/i.test(event.key)) return false
  // unhandled, the key would go on to the menu's Undo
  if (/^[zy]$/i.test(event.key) && !inDialogField(event.target)) event.preventDefault()
  return true
}

/** For `beforeinput`: the menu's Undo and Redo go to the text edited last, wherever the focus is. */
export function keepInputInModal(event: Event): void {
  if (!isModalOpen() || inDialogField(event.target)) return
  event.preventDefault()
  event.stopImmediatePropagation()
}
