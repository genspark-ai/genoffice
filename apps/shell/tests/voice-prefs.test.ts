import { describe, expect, it } from 'vitest'
import { buildSystemPrompt } from '../src/main/voice/voice-prompt'
import {
  NOTES_MAX,
  editNotes,
  sanitizeVoicePrefs,
  shortcutFromKey,
  shortcutLabel,
  validShortcut,
} from '../src/shared/voice-prefs'
import { VOICE_SUMMON_SHORTCUT } from '../src/shared/voice-shell-api'

const key = (
  code: string,
  held: Partial<Record<'meta' | 'ctrl' | 'alt' | 'shift', boolean>> = {},
) => ({
  code,
  metaKey: held.meta === true,
  ctrlKey: held.ctrl === true,
  altKey: held.alt === true,
  shiftKey: held.shift === true,
})

describe('voice preferences', () => {
  it('falls back to the defaults for anything it cannot read', () => {
    expect(sanitizeVoicePrefs(null)).toEqual({
      shortcut: VOICE_SUMMON_SHORTCUT,
      pace: 'normal',
      notes: '',
      ownVoice: true,
    })
    expect(sanitizeVoicePrefs({ shortcut: 'A', pace: 'fast', notes: 7 })).toEqual({
      shortcut: VOICE_SUMMON_SHORTCUT,
      pace: 'normal',
      notes: '',
      ownVoice: true,
    })
    expect(sanitizeVoicePrefs({ shortcut: 'Alt+Space', pace: 'slow', notes: ' a\r\nb ' })).toEqual({
      shortcut: 'Alt+Space',
      pace: 'slow',
      notes: 'a\nb',
      ownVoice: true,
    })
    expect(sanitizeVoicePrefs({ notes: 'x'.repeat(NOTES_MAX + 50) }).notes).toHaveLength(NOTES_MAX)
  })

  it('takes a shortcut only when it cannot be typed by accident', () => {
    expect(validShortcut('CommandOrControl+Shift+Space')).toBe(true)
    expect(validShortcut('F8')).toBe(true)
    expect(validShortcut('Alt+V')).toBe(true)
    expect(validShortcut('V')).toBe(false)
    expect(validShortcut('Shift+V')).toBe(false)
    expect(validShortcut('Escape')).toBe(false)
    expect(validShortcut('Control+Escape')).toBe(false)
    expect(validShortcut('Control+Control+V')).toBe(false)
    expect(validShortcut('Hyper+V')).toBe(false)
  })

  it('spells the shortcut a key press makes', () => {
    expect(shortcutFromKey(key('KeyV', { meta: true, shift: true }), true)).toBe('Command+Shift+V')
    expect(shortcutFromKey(key('KeyV', { meta: true }), false)).toBe('Super+V')
    expect(shortcutFromKey(key('Digit2', { ctrl: true, alt: true }), false)).toBe('Control+Alt+2')
    expect(shortcutFromKey(key('ArrowUp', { alt: true }), true)).toBe('Alt+Up')
    expect(shortcutFromKey(key('F9'), true)).toBe('F9')
    expect(shortcutFromKey(key('MetaLeft', { meta: true }), true)).toBeNull()
    expect(shortcutFromKey(key('KeyV'), true)).toBeNull()
  })

  it('writes the shortcut the way the platform does', () => {
    expect(shortcutLabel('CommandOrControl+Shift+Space', true)).toBe('\u2318\u21e7Space')
    expect(shortcutLabel('CommandOrControl+Shift+Space', false)).toBe('Ctrl+Shift+Space')
    expect(shortcutLabel('Control+Alt+V', true)).toBe('\u2303\u2325V')
    expect(shortcutLabel('Super+V', false)).toBe('Win+V')
  })

  it('adds, replaces and drops a line of the notes', () => {
    expect(editNotes('', ' Call me   Lin ')).toBe('Call me Lin')
    expect(editNotes('Call me Lin', 'Answer in English')).toBe('Call me Lin\nAnswer in English')
    expect(editNotes('Call me Lin', 'Call me Lin')).toBe('Call me Lin')
    expect(editNotes('Call me Lin\nAnswer in English', 'Call me Mei', 'Call me Lin')).toBe(
      'Call me Mei\nAnswer in English',
    )
    expect(editNotes('Call me Lin\nAnswer in English', '', 'Answer in English')).toBe('Call me Lin')
    expect(() => editNotes('Call me Lin', '', 'Call me Mei')).toThrow(/copied exactly/)
    expect(() => editNotes('', '')).toThrow(/note is required/)
    expect(() => editNotes('x'.repeat(NOTES_MAX - 5), 'one more line')).toThrow(/full/)
    expect(() => editNotes('', 'x'.repeat(301))).toThrow(/Too long/)
  })

  it('puts the notes into the system prompt only when there are any', () => {
    expect(buildSystemPrompt(null, '')).not.toContain('keep in mind')
    const prompt = buildSystemPrompt(null, '', 'Call me Lin')
    expect(prompt).toContain('keep in mind')
    expect(prompt).toContain('Call me Lin')
    expect(prompt).toContain('never stand in for the yes')
  })
})
