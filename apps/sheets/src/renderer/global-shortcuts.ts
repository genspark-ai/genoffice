/**
 * Window-level Excel key chords that map onto ribbon commands (Univer-native
 * ones live in excel-shortcuts.ts). Pure so the table can be unit-tested;
 * ExcelShell's keydown handler resolves and dispatches.
 *
 * Gates: `grid` fires whenever a text field does not own focus (dialog
 * openers work on a selected cell); `sheet` additionally requires no in-cell
 * edit because the command writes to the range; `idle` only checks editing;
 * `formulaBar` also accepts Univer's formula bar, which `grid` skips.
 * Nothing fires while a modal is open: the grid keeps focus behind the
 * overlay, so the grid-target guard alone cannot see the dialog.
 */
import { isGridKeyTarget } from './clear-selection-keyboard'
import { formatShortcutCommand } from './excel-format-shortcuts'

/// the app's own dialogs, the ones shared with the other editors (Redact, pictures), and the
/// engine's boxes; the engine's hidden Find dialog has no mask, a box that fades out is closed
export const MODAL_MASK_SELECTOR =
  '.dialog-backdrop, .modal-backdrop, .univer-fixed.univer-inset-0[data-state="open"]'

export function isModalOpen(root: Pick<Document, 'querySelector'> | null = document): boolean {
  if (!root) return false
  return root.querySelector(MODAL_MASK_SELECTOR) !== null
}

/// The windows that float over the grid without a mask, Find and Replace itself aside
const FLOATING_WINDOW_SELECTOR = '.function-args-dialog, .spelling-dlg'

/**
 * Find and Replace keys pressed while a dialog is open. Univer binds them by itself, whatever is
 * open and wherever the focus is, and on a Mac an unhandled Control+H deletes a character in a
 * text field: the caller swallows them.
 */
export function isFindKeyUnderDialog(
  event: Pick<GlobalShortcutKeyEvent, 'code' | 'metaKey' | 'ctrlKey' | 'altKey' | 'shiftKey'>,
  isMac: boolean,
  root: Pick<Document, 'querySelector'> = document,
): boolean {
  if (event.altKey || !(event.ctrlKey || event.metaKey)) return false
  const find = event.code === 'KeyF' && !event.shiftKey
  const replace =
    event.code === 'KeyH' &&
    (event.shiftKey ? isMac && event.metaKey : event.ctrlKey && !event.metaKey)
  if (!find && !replace) return false
  return isModalOpen(root) || root.querySelector(FLOATING_WINDOW_SELECTOR) !== null
}

/**
 * Undo and Redo keys that would reach the engine behind a dialog: the caller swallows them.
 * By keyCode, as the engine reads them. A text field keeps its own undo.
 */
export function isHistoryKeyUnderDialog(
  event: Pick<KeyboardEvent, 'keyCode' | 'metaKey' | 'ctrlKey' | 'altKey' | 'target'>,
  root: Pick<Document, 'querySelector'> = document,
): boolean {
  if (event.altKey || !(event.ctrlKey || event.metaKey)) return false
  if (event.keyCode !== 89 && event.keyCode !== 90) return false
  return isGridKeyTarget(event.target) && isModalOpen(root)
}

/// What Undo and Redo of the application menu act on; null while a dialog is open.
export function menuHistoryTarget(root: Document = document): 'text' | 'workbook' | null {
  const active = root.activeElement
  if (active instanceof HTMLTextAreaElement || active instanceof HTMLInputElement) return 'text'
  return isModalOpen(root) ? null : 'workbook'
}

/**
 * What Select All of the application menu acts on: the text of the field that has the focus,
 * the text of the cell being edited, or the cells; null while a dialog covers the grid.
 */
export function menuSelectAllTarget(
  cellEditing: boolean,
  root: Document = document,
): 'text' | 'editor' | 'grid' | null {
  const active = root.activeElement as HTMLElement | null
  if (active instanceof HTMLTextAreaElement || active instanceof HTMLInputElement) return 'text'
  const inGrid = active?.dataset?.uComp === 'editor'
  if (!inGrid && active?.closest('[contenteditable="true"]')) return 'text'
  if (isModalOpen(root)) return null
  return inGrid && cellEditing ? 'editor' : 'grid'
}

/**
 * Backspace and Delete that belong to an open window, not to the cells behind it. A press on a
 * window's card leaves the focus on the page; one on the grid puts it into the grid again.
 */
export function isClearKeyUnderDialog(
  target: EventTarget | null,
  root: Document = document,
): boolean {
  if (isModalOpen(root)) return true
  return target === root.body && root.querySelector(FLOATING_WINDOW_SELECTOR) !== null
}

export type GlobalShortcutAction =
  | { readonly kind: 'dialog'; readonly dialog: 'formatCells' | 'goTo' }
  | { readonly kind: 'command'; readonly command: string }

export interface GlobalShortcutKeyEvent {
  readonly code: string
  readonly metaKey: boolean
  readonly ctrlKey: boolean
  readonly altKey: boolean
  readonly shiftKey: boolean
  readonly defaultPrevented: boolean
}

export interface GlobalShortcutGuards {
  readonly isMac: boolean
  readonly modalOpen: boolean
  readonly cellEditing: boolean
  readonly gridTarget: boolean
  readonly formulaBarTarget: boolean
}

type Gate = 'grid' | 'sheet' | 'idle' | 'formulaBar'

interface Chord {
  /** Ctrl or Cmd (either is accepted, like the rest of the app) */
  readonly mod?: boolean
  readonly shift?: boolean
  readonly alt?: boolean
  /** Excel-for-Mac binding: Cmd on mac only */
  readonly cmdMac?: boolean
  /** Excel-for-Mac binding: Cmd+Ctrl together, mac only */
  readonly cmdCtrlMac?: boolean
  /** real Ctrl on every platform (Cmd+Backspace is the mac clear key) */
  readonly ctrlOnly?: boolean
}

interface Binding {
  readonly code: string
  readonly chord: Chord
  readonly gate: Gate
  readonly action: GlobalShortcutAction
}

const command = (command: string): GlobalShortcutAction => ({ kind: 'command', command })
const FORMAT_CELLS: GlobalShortcutAction = { kind: 'dialog', dialog: 'formatCells' }
const GO_TO: GlobalShortcutAction = { kind: 'dialog', dialog: 'goTo' }
const PASTE_SPECIAL = command('paste-special-open')

const BINDINGS: readonly Binding[] = [
  { code: 'Digit1', chord: { mod: true }, gate: 'grid', action: FORMAT_CELLS },
  { code: 'KeyG', chord: { mod: true }, gate: 'grid', action: GO_TO },
  { code: 'F5', chord: {}, gate: 'grid', action: GO_TO },
  // Excel's F7: the Spelling dialog (Review ▸ Proofing here)
  { code: 'F7', chord: {}, gate: 'grid', action: command('spell-check') },
  {
    code: 'Backquote',
    chord: { mod: true },
    gate: 'grid',
    action: command('toggle-show-formulas'),
  },
  { code: 'KeyK', chord: { mod: true }, gate: 'grid', action: command('link-open') },
  { code: 'F2', chord: { shift: true }, gate: 'grid', action: command('note-open') },
  // Excel: Ctrl+Shift+F2 (Windows) / Cmd+Shift+M (Mac) start a threaded comment.
  { code: 'F2', chord: { mod: true, shift: true }, gate: 'grid', action: command('comment-new') },
  { code: 'KeyM', chord: { mod: true, shift: true }, gate: 'grid', action: command('comment-new') },
  { code: 'F3', chord: { shift: true }, gate: 'grid', action: command('insert-function-open') },
  { code: 'F3', chord: { mod: true }, gate: 'grid', action: command('name-manager-open') },
  {
    code: 'KeyU',
    chord: { mod: true, shift: true },
    gate: 'formulaBar',
    action: command('formula-bar-toggle'),
  },
  { code: 'Digit5', chord: { mod: true }, gate: 'sheet', action: command('strike') },
  { code: 'Equal', chord: { alt: true }, gate: 'sheet', action: command('autofn:SUM') },
  { code: 'Semicolon', chord: { mod: true }, gate: 'sheet', action: command('insert-now:date') },
  {
    code: 'Semicolon',
    chord: { mod: true, shift: true },
    gate: 'sheet',
    action: command('insert-now:time'),
  },
  { code: 'F11', chord: { shift: true }, gate: 'sheet', action: command('insert-sheet') },
  { code: 'KeyE', chord: { mod: true }, gate: 'sheet', action: command('flash-fill') },
  {
    code: 'KeyV',
    chord: { mod: true, shift: true },
    gate: 'sheet',
    action: command('paste-special:value'),
  },
  { code: 'KeyV', chord: { mod: true, alt: true }, gate: 'sheet', action: PASTE_SPECIAL },
  { code: 'KeyV', chord: { cmdCtrlMac: true }, gate: 'sheet', action: PASTE_SPECIAL },
  { code: 'BracketLeft', chord: { mod: true }, gate: 'sheet', action: command('trace-precedents') },
  {
    code: 'BracketRight',
    chord: { mod: true },
    gate: 'sheet',
    action: command('trace-dependents'),
  },
  {
    code: 'ArrowRight',
    chord: { alt: true, shift: true },
    gate: 'sheet',
    action: command('outline-group:auto'),
  },
  {
    code: 'ArrowLeft',
    chord: { alt: true, shift: true },
    gate: 'sheet',
    action: command('outline-ungroup:auto'),
  },
  {
    code: 'Period',
    chord: { mod: true, shift: true },
    gate: 'sheet',
    action: command('font-size-step:1'),
  },
  {
    code: 'Comma',
    chord: { mod: true, shift: true },
    gate: 'sheet',
    action: command('font-size-step:-1'),
  },
  {
    code: 'KeyF',
    chord: { cmdMac: true, shift: true },
    gate: 'sheet',
    action: command('filter-toggle'),
  },
  // Excel for Mac's second Replace key beside ⌃H (Univer's): ⇧⌘H
  {
    code: 'KeyH',
    chord: { cmdMac: true, shift: true },
    gate: 'sheet',
    action: command('replace'),
  },
  // AutoSum beyond the mac-only ⇧⌘T: Ctrl+Shift+T on Windows/Linux, where
  // Univer's own QuickSum already owns Alt+=. The filter's Ctrl/⌘+Shift+L is
  // Univer's own SmartToggleFilterShortcut, so no row here for it.
  {
    code: 'KeyT',
    chord: { mod: true, shift: true },
    gate: 'sheet',
    action: command('autofn:SUM'),
  },
  { code: 'KeyT', chord: { mod: true }, gate: 'sheet', action: command('table-create-open') },
  { code: 'F9', chord: {}, gate: 'idle', action: command('calculate-now') },
  { code: 'F9', chord: { shift: true }, gate: 'idle', action: command('calculate-sheet') },
  { code: 'PageDown', chord: {}, gate: 'grid', action: command('page-row:1') },
  { code: 'PageUp', chord: {}, gate: 'grid', action: command('page-row:-1') },
  { code: 'PageDown', chord: { alt: true }, gate: 'grid', action: command('page-col:1') },
  { code: 'PageUp', chord: { alt: true }, gate: 'grid', action: command('page-col:-1') },
  // Excel's Ctrl+Y: Redo when the redo stack has entries, repeat-last-action
  // otherwise (its F4 twin); Ctrl+Shift+Z stays a plain Redo alias.
  { code: 'KeyY', chord: { mod: true }, gate: 'sheet', action: command('redo-or-repeat') },
  { code: 'KeyZ', chord: { mod: true, shift: true }, gate: 'sheet', action: command('redo') },
  { code: 'Quote', chord: { mod: true }, gate: 'sheet', action: command('copy-above:formula') },
  {
    code: 'Quote',
    chord: { mod: true, shift: true },
    gate: 'sheet',
    action: command('copy-above:value'),
  },
  { code: 'ArrowDown', chord: { alt: true }, gate: 'sheet', action: command('dv-dropdown-open') },
  {
    code: 'Backspace',
    chord: { ctrlOnly: true },
    gate: 'sheet',
    action: command('scroll-to-active'),
  },
]

function chordMatches(event: GlobalShortcutKeyEvent, chord: Chord, isMac: boolean): boolean {
  if (event.shiftKey !== Boolean(chord.shift) || event.altKey !== Boolean(chord.alt)) return false
  if (chord.cmdMac) return isMac && event.metaKey && !event.ctrlKey
  if (chord.cmdCtrlMac) return isMac && event.metaKey && event.ctrlKey
  if (chord.ctrlOnly) return event.ctrlKey && !event.metaKey
  return (event.metaKey || event.ctrlKey) === Boolean(chord.mod)
}

function gateOpen(gate: Gate, guards: GlobalShortcutGuards): boolean {
  switch (gate) {
    case 'grid':
      return guards.gridTarget
    case 'sheet':
      return !guards.cellEditing && guards.gridTarget
    case 'idle':
      return !guards.cellEditing
    case 'formulaBar':
      return guards.gridTarget || guards.formulaBarTarget
  }
}

/**
 * Action for a keydown, or null. A key Univer's dispatcher already
 * consumed arrives with defaultPrevented (its own Alt+= QuickSum on
 * win/linux, for one) and must not fire a second time here.
 */
export function resolveGlobalShortcut(
  event: GlobalShortcutKeyEvent,
  guards: GlobalShortcutGuards,
): GlobalShortcutAction | null {
  if (guards.modalOpen || event.defaultPrevented) return null
  for (const binding of BINDINGS) {
    if (binding.code !== event.code || !chordMatches(event, binding.chord, guards.isMac)) continue
    return gateOpen(binding.gate, guards) ? binding.action : null
  }
  // number-format / border chords (Ctrl+Shift+digit, Ctrl+Shift+&/_, mac ⌘⌥
  // borders) write to the range: same gate as the table's `sheet` rows
  const formatCommand = formatShortcutCommand(event, guards.isMac)
  if (formatCommand && gateOpen('sheet', guards)) return { kind: 'command', command: formatCommand }
  return null
}
