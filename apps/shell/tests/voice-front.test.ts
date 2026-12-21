import { describe, expect, it } from 'vitest'
import { windowNamed } from '../src/main/voice/voice-desktop'
import { appOnTop, computerLine } from '../src/main/voice/voice-guard'

const OWN = 1
const voice = (window: { title?: string }): boolean => window.title === 'voice'

describe('the application in front of GenOffice', () => {
  it('is the one whose window is first in the order', () => {
    const windows = [
      { app: 'Google Chrome', pid: 7 },
      { app: 'GenOffice', pid: OWN },
    ]
    expect(appOnTop(windows, OWN, voice)).toBe('Google Chrome')
  })

  it('is none while a window of GenOffice is on top', () => {
    const windows = [
      { app: 'GenOffice', pid: OWN },
      { app: 'Google Chrome', pid: 7 },
    ]
    expect(appOnTop(windows, OWN, voice)).toBeNull()
  })

  it('looks past the voice window, which floats above whatever is in front', () => {
    const windows = [
      { app: 'GenOffice', pid: OWN, title: 'voice' },
      { app: 'Google Chrome', pid: 7 },
      { app: 'GenOffice', pid: OWN },
    ]
    expect(appOnTop(windows, OWN, voice)).toBe('Google Chrome')
  })

  it('does not send a command to a terminal', () => {
    const windows = [
      { app: 'Terminal', pid: 9 },
      { app: 'GenOffice', pid: OWN },
    ]
    expect(appOnTop(windows, OWN, voice)).toBeNull()
  })

  it('knows a terminal by its bundle name on a translated system', () => {
    const windows = [
      { app: 'U\u00e7birim', plain: 'Terminal', pid: 9 },
      { app: 'GenOffice', pid: OWN },
    ]
    expect(appOnTop(windows, OWN, voice)).toBeNull()
  })

  it('is none when no window can be listed', () => {
    expect(appOnTop([], OWN, voice)).toBeNull()
  })
})

describe('a window named by the model', () => {
  const windows = [
    { app: 'msedge', title: 'Camera settings - Microsoft Edge' },
    { app: 'WindowsCamera', title: '\u76f8\u673a' },
    { app: 'notepad', title: 'Untitled - Notepad' },
  ]

  it('is found by its process before any title', () => {
    expect(windowNamed(windows, 'camera')?.app).toBe('WindowsCamera')
  })

  it('is found by the title a translated system gives it', () => {
    expect(windowNamed(windows, '\u76f8\u673a')?.app).toBe('WindowsCamera')
  })

  it('is found by the name its title ends with, not by one the title merely mentions', () => {
    expect(windowNamed(windows, 'Microsoft Edge')?.app).toBe('msedge')
    expect(windowNamed(windows, 'settings')).toBeUndefined()
    expect(windowNamed([{ app: 'x', title: 'Notes \u2014 Bear' }], 'bear')?.app).toBe('x')
  })
})

describe('what the model is told about the computer', () => {
  it('names the system and its display language', () => {
    expect(computerLine('win32', 'zh-CN')).toContain('runs Windows; its display language is zh-CN.')
  })

  it('leaves the language out when the system gives none', () => {
    expect(computerLine('darwin', '')).toContain('runs macOS.')
  })
})
