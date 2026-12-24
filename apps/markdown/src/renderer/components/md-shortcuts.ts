/**
 * The keys the Markdown ribbon names in its hover tips: only keys the editor
 * already answers to (the block editor's own keymaps, editor/blockId.ts and
 * App.tsx). One table, so a tip never names a key the editor does not take.
 */
import { IS_MAC_PLATFORM } from '@genoffice/ui'

interface Keys {
  mac: string
  win: string
}

export const MD_KEYS = {
  saveAs: { mac: '⇧⌘S', win: 'Ctrl+Shift+S' },
  undo: { mac: '⌘Z', win: 'Ctrl+Z' },
  // ⇧⌘Z, not ⌘Y: the plain-text editor (CodeMirror) redoes on ⇧⌘Z only on
  // macOS, and the block editor takes both
  redo: { mac: '⇧⌘Z', win: 'Ctrl+Y' },
  bold: { mac: '⌘B', win: 'Ctrl+B' },
  italic: { mac: '⌘I', win: 'Ctrl+I' },
  // the block editor's ⇧⌘S belongs to Save As in every app: no key to name
  strike: null,
  bulletList: { mac: '⇧⌘8', win: 'Ctrl+Shift+8' },
  orderedList: { mac: '⇧⌘7', win: 'Ctrl+Shift+7' },
  taskList: { mac: '⇧⌘9', win: 'Ctrl+Shift+9' },
  link: { mac: '⌘K', win: 'Ctrl+K' },
  sourceView: { mac: '⌘E', win: 'Ctrl+E' },
  blockLink: { mac: '⇧⌘L', win: 'Ctrl+Shift+L' },
  highlight: null,
  inlineCode: null,
} satisfies Record<string, Keys | null>

/** "Bold (⌘B)": the tip Word shows; a command without a key keeps its bare name */
export function shortcutTip(label: string, keys: Keys | null): string {
  if (!keys) return label
  return `${label} (${IS_MAC_PLATFORM ? keys.mac : keys.win})`
}
