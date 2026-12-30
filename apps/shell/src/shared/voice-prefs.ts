/**
 * The user's own choices for voice control: the shortcut, the pace, and what to keep in mind.
 *
 * Electron-free: what is read from disk or sent over IPC is passed in.
 */

import { VOICE_SUMMON_SHORTCUT, type VoicePrefs } from './voice-shell-api'

export const NOTES_MAX = 2000
const NOTE_LINE_MAX = 300

const MODIFIERS = ['CommandOrControl', 'Command', 'Control', 'Super', 'Alt', 'Shift']
const KEY = /^([A-Z0-9]|F([1-9]|1\d|2[0-4])|Space|Tab|Up|Down|Left|Right|Home|End|PageUp|PageDown)$/

/** An accelerator that cannot be typed by accident: a function key, or a key with Cmd, Ctrl or Alt held. */
export function validShortcut(accelerator: string): boolean {
  const parts = accelerator.split('+')
  const key = parts.pop() ?? ''
  if (!KEY.test(key) || new Set(parts).size !== parts.length) return false
  if (!parts.every((part) => MODIFIERS.includes(part))) return false
  return /^F\d/.test(key) || parts.some((part) => part !== 'Shift')
}

export function sanitizeVoicePrefs(raw: unknown): VoicePrefs {
  const value = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>
  const shortcut = typeof value.shortcut === 'string' ? value.shortcut : ''
  return {
    shortcut: validShortcut(shortcut) ? shortcut : VOICE_SUMMON_SHORTCUT,
    pace: value.pace === 'slow' ? 'slow' : 'normal',
    notes: (typeof value.notes === 'string' ? value.notes : '')
      .replace(/\r\n?/g, '\n')
      .slice(0, NOTES_MAX)
      .trim(),
    ownVoice: value.ownVoice !== false,
  }
}

const line = (text: string): string => text.replace(/\s+/g, ' ').trim()

/**
 * The notes with one line added, or with `drop` taken out (and `note` put in its place, if given).
 * Throws what the model is told when that cannot be done.
 */
export function editNotes(notes: string, note: string, drop = ''): string {
  const lines = notes.split('\n').filter((entry) => entry.trim())
  const added = line(note)
  if (added.length > NOTE_LINE_MAX)
    throw new Error(`Too long to keep: put it in at most ${NOTE_LINE_MAX} characters.`)
  const dropped = line(drop)
  if (!added && !dropped) throw new Error('note is required: the line to keep in mind.')
  if (dropped) {
    const at = lines.findIndex((entry) => line(entry) === dropped)
    if (at < 0) throw new Error('drop has to be one line of the notes, copied exactly.')
    lines.splice(at, 1, ...(added ? [added] : []))
  } else if (!lines.some((entry) => line(entry) === added)) {
    lines.push(added)
  }
  const next = lines.join('\n')
  if (next.length > NOTES_MAX)
    throw new Error(
      'The notes are full, so this was not kept: say that they can be shortened under Settings.',
    )
  return next
}

const MAC_SIGNS: Record<string, string> = {
  CommandOrControl: '\u2318',
  Command: '\u2318',
  Control: '\u2303',
  Alt: '\u2325',
  Shift: '\u21e7',
}

/** The accelerator as the platform writes shortcuts. */
export function shortcutLabel(accelerator: string, mac: boolean): string {
  const parts = accelerator.split('+')
  if (mac) return parts.map((part) => MAC_SIGNS[part] ?? part).join('')
  return parts
    .map((part) => (part === 'CommandOrControl' || part === 'Control' ? 'Ctrl' : part))
    .map((part) => (part === 'Super' ? 'Win' : part))
    .join('+')
}

/** The accelerator a key press spells, or null while it is not one yet (a modifier alone, a bare letter). */
export function shortcutFromKey(
  event: {
    code: string
    metaKey: boolean
    ctrlKey: boolean
    altKey: boolean
    shiftKey: boolean
  },
  mac: boolean,
): string | null {
  const code = event.code
  const key = /^Key[A-Z]$/.test(code)
    ? code.slice(3)
    : /^Digit\d$/.test(code)
      ? code.slice(5)
      : /^Arrow/.test(code)
        ? code.slice(5)
        : code
  const parts = [
    ...(event.metaKey ? [mac ? 'Command' : 'Super'] : []),
    ...(event.ctrlKey ? ['Control'] : []),
    ...(event.altKey ? ['Alt'] : []),
    ...(event.shiftKey ? ['Shift'] : []),
    key,
  ]
  const accelerator = parts.join('+')
  return validShortcut(accelerator) ? accelerator : null
}
