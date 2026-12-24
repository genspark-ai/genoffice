import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { appendVoiceLog, loggedCall, speechLogEntry } from '../src/main/voice/voice-log'

const entry = { kind: 'panel', request: 'make a table', outcome: 'Done.' } as const

describe('appendVoiceLog', () => {
  it('adds one dated line per entry', () => {
    const path = join(mkdtempSync(join(tmpdir(), 'voice-log-')), 'voice-log.jsonl')
    appendVoiceLog(path, entry, new Date('2026-01-02T03:04:05Z'))
    appendVoiceLog(path, { ...entry, outcome: 'Failed.' }, new Date('2026-01-02T03:04:06Z'))
    const lines = readFileSync(path, 'utf8').trim().split('\n')
    expect(lines.map((line) => JSON.parse(line))).toEqual([
      { ts: '2026-01-02T03:04:05.000Z', ...entry },
      { ts: '2026-01-02T03:04:06.000Z', ...entry, outcome: 'Failed.' },
    ])
  })

  it('starts a new file once the log is over its size and keeps the old one', () => {
    const path = join(mkdtempSync(join(tmpdir(), 'voice-log-')), 'voice-log.jsonl')
    writeFileSync(path, 'x'.repeat((1 << 20) + 1))
    appendVoiceLog(path, entry)
    expect(readFileSync(path, 'utf8').trim().split('\n')).toHaveLength(1)
    expect(readFileSync(`${path}.1`, 'utf8')).toHaveLength((1 << 20) + 1)
  })

  it('does not throw when the log cannot be written', () => {
    expect(() =>
      appendVoiceLog(join(tmpdir(), 'no-such-folder', 'x', 'log.jsonl'), entry),
    ).not.toThrow()
  })
})

describe('speechLogEntry', () => {
  it('keeps how a reply played, rounded', () => {
    expect(
      speechLogEntry({
        chars: 40,
        detector: 'model',
        format: 'mp3',
        firstAudioMs: 812.6,
        audioMs: 5200.2,
        gaps: 2,
        gapMs: 310.4,
        pauses: [{ atMs: 1200.7, by: 'speaking', score: 0.8123, level: 0.012345, forMs: 640.2 }],
        ended: 'played',
      }),
    ).toEqual({
      kind: 'speech',
      chars: 40,
      detector: 'model',
      format: 'mp3',
      firstAudioMs: 813,
      audioMs: 5200,
      gaps: 2,
      gapMs: 310,
      pauses: [{ atMs: 1201, by: 'speaking', score: 0.81, level: 0.0123, forMs: 640 }],
      ended: 'played',
    })
  })

  it('takes nothing on trust from the window', () => {
    expect(speechLogEntry(null)).toBeNull()
    expect(
      speechLogEntry({
        chars: 'many',
        gaps: -3,
        pauses: [null, { by: 'else' }, ...Array.from({ length: 40 }, () => ({ atMs: 1 }))],
        ended: 'gone',
        extra: 'x',
      }),
    ).toMatchObject({
      chars: 0,
      detector: 'level',
      gaps: 0,
      ended: 'no-audio',
      pauses: expect.objectContaining({ length: 19 }),
    })
  })
})

describe('loggedCall', () => {
  it('keeps the length of typed text, not the text', () => {
    expect(loggedCall('type_in_control', { id: 4, text: 'hunter2', enter: true })).toBe(
      'type_in_control {"id":4,"text":"[7 chars]","enter":true}',
    )
    expect(loggedCall('click_point', { x: 1, y: 2, what: 'Password', text: '4111 1111' })).toBe(
      'click_point {"x":1,"y":2,"what":"Password","text":"[9 chars]"}',
    )
    expect(loggedCall('type_text', { text: '\u{1F600}a' })).toBe('type_text {"text":"[2 chars]"}')
  })

  it('keeps a key that types a character out, since a password can be spelled key by key', () => {
    expect(loggedCall('press_keys', { keys: 'h' })).toBe('press_keys {"keys":"[key]"}')
    expect(loggedCall('press_keys', { keys: 'shift+7' })).toBe('press_keys {"keys":"[key]"}')
  })

  it('leaves a step that types nothing as it is', () => {
    expect(loggedCall('press_keys', { keys: 'cmd+s' })).toBe('press_keys {"keys":"cmd+s"}')
    expect(loggedCall('press_keys', { keys: 'return' })).toBe('press_keys {"keys":"return"}')
    expect(loggedCall('click_point', { x: 1, y: 2, what: 'Next' })).toBe(
      'click_point {"x":1,"y":2,"what":"Next"}',
    )
  })
})
