import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { Ribbon } from '../src/renderer/components/Ribbon'

// The assistant is unrelated to quick-access file actions.
vi.mock('../src/renderer/ai/AiPanel', () => ({ GensparkMark: () => null }))

beforeEach(() => vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true))
const cleanups: Array<() => void> = []
afterEach(() => {
  cleanups.splice(0).forEach((cleanup) => cleanup())
  vi.unstubAllGlobals()
})

function renderRibbon(disabled = false) {
  const onSave = vi.fn()
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  const props = {
    disabled,
    dirty: false,
    onSave,
    onFind: vi.fn(),
    autoSave: false,
    onToggleAutoSave: vi.fn(),
    aiOpen: false,
    onToggleAi: vi.fn(),
    onAiPreset: vi.fn(),
    canUndo: false,
    canRedo: false,
    onUndo: vi.fn(),
    onRedo: vi.fn(),
    view: 'preview' as const,
    onView: vi.fn(),
    canInsert: true,
    onInsert: vi.fn(),
    canvasMode: 'edit' as const,
    onPresent: vi.fn(),
  }
  act(() => root.render(createElement(Ribbon, props)))
  cleanups.push(() => {
    act(() => root.unmount())
    container.remove()
  })
  return { container, onSave }
}

const source = (path: string) => readFileSync(join(process.cwd(), path), 'utf8')

describe('quick-access row', () => {
  it('leads with AutoSave, then save, undo, redo, versions and find', () => {
    const { container } = renderRibbon()
    const row = container.querySelector('.ribbon-tabs')!
    const kinds = [...row.children].map((el) => el.classList[0])
    expect(kinds).toEqual([
      'autosave-toggle',
      'qa-btn',
      'qa-btn',
      'qa-btn',
      'qa-btn',
      'qa-btn',
      'ribbon-tabs-spacer',
    ])
    // the versions entry sits in the row, between redo and find
    const qa = [...row.children].filter((el) => el.classList.contains('qa-btn'))
    expect(qa.map((el) => el.classList.contains('qa-versions'))).toEqual([
      false,
      false,
      false,
      true,
      false,
    ])
    const toggle = row.querySelector('.autosave-toggle')!
    expect([...toggle.children].map((el) => el.className)).toEqual([
      'autosave-text',
      'autosave-knob',
      '',
    ])
  })
})

describe('File menu commands that left the row', () => {
  it('keeps Save As and Name with AI in the File menu, wired to this editor', () => {
    const shell = source('../shell/src/main/index.ts')
    const menu = shell.slice(shell.indexOf('function buildHtmlMenu('))
    expect(menu).toMatch(
      /menuSaveAs[\s\S]*?'saveAs'\)[\s\S]*?labels\.nameWithAi[\s\S]*?sendHtmlNameWithAiRequest\(/,
    )
    expect(source('src/preload/index.ts')).toContain('onNameWithAiRequest:')
    expect(source('src/renderer/App.tsx')).toMatch(
      /onNameWithAiRequest\([\s\S]*?void nameWithAi\(\)/,
    )
  })
})
