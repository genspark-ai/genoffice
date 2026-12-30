import type { MenuCommand } from '../shared/ipc'
import { hasOpenModal } from './components/modal-keys'
import { hasOpenSharedModal } from '@genoffice/ui'

/** A modal dialog is open over the document. Find and the task panes are not modal. */
export const isModalOpen = (): boolean => {
  // Dialogs register themselves through useModalKeys (all 72 dialogs with a
  // .modal-backdrop use it), the library's own dialogs (RedactDialog) through
  // @genoffice/ui's registry, and the PDF export overlay registers too: the
  // registry check is O(open dialogs), where a DOM query walked the whole
  // (large) document on every keydown (~1.5-5 ms per key on a 156-page report).
  if (hasOpenModal() || hasOpenSharedModal()) return true
  // Vitest fixtures build dialogs from raw innerHTML without mounting the
  // hook; the built app always has the registry
  if (import.meta.env.MODE === 'test')
    return document.querySelector('.modal-backdrop, [aria-modal="true"]') !== null
  return false
}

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
