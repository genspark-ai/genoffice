/** A modal dialog is open over the window. Find and Replace is a dialog too, but not a modal one. */
export const isModalOpen = (): boolean => document.querySelector('[aria-modal="true"]') !== null

/** Opens Find and Replace, from the shortcut, the menu or the ribbon: never under a modal dialog */
export function openFindPanel(setFindOpen: (open: boolean) => void): void {
  if (!isModalOpen()) setFindOpen(true)
}
