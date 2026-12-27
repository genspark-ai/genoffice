import type { MenuCommand } from '../shared/ipc'

/** A modal dialog is open over the document. Find and the task panes are not modal. */
export const isModalOpen = (): boolean =>
  document.querySelector('.modal-backdrop, [aria-modal="true"]') !== null

/** what the menu bar may still do under a dialog: saving leaves the document as it is */
const UNDER_A_DIALOG: readonly MenuCommand[] = ['save', 'save-as']

/**
 * The menu bar's way to the commands. Its items and accelerators pass the page by, so a dialog
 * cannot stop them itself; `refused` puts back the tick the menu has already flipped.
 */
export function menuCommandRunner(
  run: (command: MenuCommand, payload?: string) => void,
  refused: () => void,
): (command: MenuCommand, payload?: string) => void {
  return (command, payload) => {
    if (isModalOpen() && !UNDER_A_DIALOG.includes(command)) refused()
    else run(command, payload)
  }
}
