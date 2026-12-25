import { plainCommand, type DeskShortcut, type QuickCommand } from './strings-voice-quick'
import type { VoiceTurn } from './voice-agent'

/** A workbook's "page" may be its next sheet, so there only the screen scrolls without the model. */
const WORKBOOK_MOVES = new Set(['up', 'down'])

export function quickCommand(said: string, kind: string): QuickCommand | null {
  const found = plainCommand(said, kind)
  if (kind !== 'sheets' || found?.tool !== 'move_view') return found
  return 'to' in found.args && WORKBOOK_MOVES.has(found.args.to) ? found : null
}

/** a step of the view that said once more is the same step: not a place gone to */
const STEPS = new Set(['next', 'previous', 'down', 'up', 'in', 'out'])
const AGAIN_MS = 15_000

export interface QuickDone {
  command: QuickCommand
  /** the tab it was done in */
  tab: string
  at: number
}

export const repeats = (command: QuickCommand): boolean =>
  (command.tool === 'move_view' || command.tool === 'zoom_view') &&
  'to' in command.args &&
  STEPS.has(command.args.to)

/** What "again" asks for: the step just taken in this tab; null leaves it to the model. */
export function again(last: QuickDone | null, tab: string, now: number): QuickCommand | null {
  return last && last.tab === tab && now - last.at <= AGAIN_MS ? last.command : null
}

const EDITS = new Set([
  'apply_ops',
  'insert_content',
  'replace_blocks',
  'apply_sheet_ops',
  'apply_slide_ops',
])
const VIEWS = new Set(['move_view', 'zoom_view', 'show_home'])

/** The steps of a command that did more than move the view. */
export const changesIn = (did: string[] = []): string[] =>
  did.filter((call) => !VIEWS.has(call.split(' ')[0]!))

/**
 * Whether "undo" is one step back in the document. After a command that took
 * several steps, or did something other than edit, the model works out what to take back.
 */
export function undoIsOneStep(history: VoiceTurn[]): boolean {
  for (const turn of [...history].reverse()) {
    if (turn.panel) return false
    const did = changesIn(turn.did)
    if (did.length === 0) continue
    const tool = did[0]!.split(' ')[0]!
    // a shortcut pressed in another application is not a step of the document
    return did.length === 1 && ((turn.quick === true && tool !== 'press_keys') || EDITS.has(tool))
  }
  return true
}

/** "Redo" right after an undo; at any other time it may well mean "do that again". */
export const redoFollowsUndo = (history: VoiceTurn[]): boolean => {
  const last = history.at(-1)
  return last?.quick === true && /^(?:undo|redo) /.test(last.did?.[0] ?? '')
}

interface MenuEntry {
  id?: string
  role?: string
  accelerator?: unknown
}

const CHORD: Record<'undo' | 'redo', RegExp> = {
  undo: /^(?:cmdorctrl|commandorcontrol)\+z$/i,
  redo: /^(?:shift\+(?:cmdorctrl|commandorcontrol)|(?:cmdorctrl|commandorcontrol)\+shift)\+z$/i,
}

/**
 * The menu item that undoes or redoes, known by its command, since the label names the step and
 * the shortcut can be changed. A role is carried out by the system, not by a click: never one of those.
 * Documents have no item that only redoes: theirs turns into "repeat" once something is typed.
 */
export function isHistoryItem(item: MenuEntry, command: 'undo' | 'redo'): boolean {
  if (item.role) return false
  if (item.id?.includes(':')) return item.id.split(':')[1] === command
  return typeof item.accelerator === 'string' && CHORD[command].test(item.accelerator)
}

const DESK_KEYS: Record<DeskShortcut, string> = {
  save: 's',
  copy: 'c',
  paste: 'v',
  selectAll: 'a',
  newTab: 't',
  reload: 'r',
}

export const deskKeys = (shortcut: DeskShortcut, mac: boolean): string =>
  `${mac ? 'cmd' : 'ctrl'}+${DESK_KEYS[shortcut]}`

/** In any other application these keys open something else: the fonts of TextEdit, a replace bar. */
export const browserOnly = (shortcut: DeskShortcut): boolean =>
  shortcut === 'newTab' || shortcut === 'reload'
