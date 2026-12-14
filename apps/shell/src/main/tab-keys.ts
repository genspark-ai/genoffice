/**
 * Keys that move between the shell's tabs and close one, per platform.
 *
 * - macOS: ⇧⌘] / ⇧⌘[ for the next / previous tab, as in Safari and Chrome.
 *   ⌃Tab stays with the documents: in a Docs table it types a tab character.
 * - Windows and Linux: Ctrl+Tab / Ctrl+Shift+Tab, Office's keys for the
 *   next / previous document window (Docs keeps them free for this), and
 *   Ctrl+F4, Office's key to close one. Ctrl+W closes through each app's menu.
 *
 * Handled in the main process before the page or the menu sees the key, so
 * no editor's own binding of the same chord can run as well.
 */

export type TabKeyAction = 'next' | 'previous' | 'close'

/** the parts of Electron's `Input` the decision reads */
export interface TabKeyInput {
  readonly type: string
  readonly key: string
  readonly code: string
  readonly control: boolean
  readonly meta: boolean
  readonly shift: boolean
  readonly alt: boolean
}

export function tabKeyAction(input: TabKeyInput, isMac: boolean): TabKeyAction | null {
  if (input.type !== 'keyDown' || input.alt) return null
  if (isMac) {
    if (!input.meta || input.control || !input.shift) return null
    if (input.code === 'BracketRight') return 'next'
    if (input.code === 'BracketLeft') return 'previous'
    return null
  }
  if (!input.control || input.meta) return null
  if (input.code === 'Tab') return input.shift ? 'previous' : 'next'
  if (input.code === 'F4' && !input.shift) return 'close'
  return null
}
