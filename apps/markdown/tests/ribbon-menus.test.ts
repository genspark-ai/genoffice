import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement, type ComponentProps } from 'react'
import { createRoot } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { buildExtensions } from '../src/renderer/editor/extensions'
import { Ribbon } from '../src/renderer/components/Ribbon'
import { MARKDOWN_THEME_IDS } from '../src/shared/markdown-theme'

vi.mock('../src/renderer/ai/AiPanel', () => ({ GensparkMark: () => null }))

beforeEach(() => vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true))
const cleanups: Array<() => void> = []
afterEach(() => {
  cleanups.splice(0).forEach((cleanup) => cleanup())
  vi.unstubAllGlobals()
})

function renderRibbon(over: Partial<ComponentProps<typeof Ribbon>> = {}) {
  const editor = new Editor({
    extensions: buildExtensions({
      slashController: { onOpen() {}, onUpdate() {}, onKeyDown: () => false, onClose() {} },
      slashItems: () => [],
    }),
    content: '<h2>body</h2>',
  })
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  const props = {
    editor,
    disabled: false,
    mdTheme: 'default',
    onMarkdownTheme: vi.fn(),
    mdPageSize: 'auto',
    onMarkdownPageSize: vi.fn(),
    onToggleAi: vi.fn(),
    onAiPreset: vi.fn(),
    ...over,
  } as unknown as ComponentProps<typeof Ribbon>
  act(() => root.render(createElement(Ribbon, props)))
  cleanups.push(() => {
    act(() => root.unmount())
    container.remove()
    editor.destroy()
  })
  const open = (selector: string, index = 0) => {
    act(() => container.querySelectorAll<HTMLButtonElement>(selector)[index]!.click())
    return container
  }
  return { container, open }
}

const checked = (rows: Element[]) =>
  rows.map((row) => row.getAttribute('aria-checked') === 'true' && row.matches('.active'))

describe('Document theme menu', () => {
  it('previews every built-in theme and marks the current one', () => {
    const { open } = renderRibbon({ mdTheme: 'nord' })
    const menu = open('.md-theme-wrap > .rb-big').querySelector('.md-theme-menu')!
    const rows = [...menu.querySelectorAll('.md-theme-item')]
    expect(menu.matches('.layout-menu.rb-icon-menu')).toBe(true)
    expect(
      rows.map((row) => row.querySelector('.md-theme-preview')?.getAttribute('data-preview')),
    ).toEqual([...MARKDOWN_THEME_IDS])
    expect(checked(rows)).toEqual(MARKDOWN_THEME_IDS.map((id) => id === 'nord'))
  })

  it('gives a user theme and the folder action a glyph, and keeps their names', () => {
    const { open } = renderRibbon({
      mdTheme: 'user:brief.css',
      userThemes: [{ id: 'user:brief.css', name: 'Legal brief' }],
      onOpenThemesFolder: vi.fn(),
    })
    const menu = open('.md-theme-wrap > .rb-big').querySelector('.md-theme-menu')!
    const row = [...menu.querySelectorAll('.md-theme-item')].at(-1)!
    expect(row.textContent).toBe('Legal brief')
    expect(row.querySelector('.wd-icon')).not.toBeNull()
    expect(checked([row])).toEqual([true])
    expect(menu.querySelector('.md-theme-action > .wd-icon')).not.toBeNull()
  })

  it('takes each preview from the variable block that paints the page', () => {
    const css = readFileSync(join(process.cwd(), 'src/renderer/markdown-themes.css'), 'utf8')
    for (const id of MARKDOWN_THEME_IDS.filter((theme) => theme !== 'default')) {
      expect(css).toContain(
        `html[data-markdown-theme='${id}'] .doc-page,\n.md-theme-preview[data-preview='${id}'] {`,
      )
    }
  })
})

describe('Paper size menu', () => {
  it('gives every size a glyph and marks the current one', () => {
    const { open } = renderRibbon({ mdPageSize: 'a4-landscape' })
    const menu = open('.md-theme-wrap > .rb-big', 1).querySelector('.md-theme-menu')!
    const rows = [...menu.querySelectorAll('.md-theme-item')]
    expect(checked(rows)).toEqual([false, false, true, false, false])
    const art = rows.map((row) => row.querySelector('.wd-icon')!.innerHTML)
    expect(art[1]).toBe(art[3])
    expect(art[2]).toBe(art[4])
    expect(new Set(art).size).toBe(3)
  })
})

describe('Genspark AI and block style menus', () => {
  it('draws the AI actions as glyph rows', () => {
    const { open } = renderRibbon()
    const rows = [...open('.rb-big-split-caret').querySelectorAll('.md-ai-menu > button')]
    expect(rows).toHaveLength(4)
    expect(rows.every((row) => row.querySelector('svg') && row.querySelector('b'))).toBe(true)
  })

  it('marks the block style at the caret', () => {
    const { open } = renderRibbon()
    const container = open('.rb-style .gs-dd-btn')
    const selected = [...container.querySelectorAll('.rb-style .gs-dd-item.selected')]
    expect(selected.map((row) => row.getAttribute('data-value'))).toEqual(['h2'])
  })
})
