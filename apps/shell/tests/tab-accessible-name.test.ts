/**
 * @vitest-environment jsdom
 */
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import type { Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { tabListGroups } from '../src/main/tab-list-menu'
import { TabBar } from '../src/renderer/src/TabBar'
import type { TabSummary } from '../src/shared/tabs-api'

/**
 * What a screen reader gets from a tab (src/renderer/src/TabBar.tsx): the whole
 * name, once, however little of it the strip has room to draw.
 */

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const LONG = 'Q4 2026 product plan and roadmap review minutes (final).docx'
const UNTITLED = 'Untitled document 12'

const home: TabSummary = {
  id: 'home',
  kind: 'home',
  title: 'GenOffice',
  closable: false,
  active: false,
}
const doc = (id: string, title: string, more: Partial<TabSummary> = {}): TabSummary => ({
  id,
  kind: 'docs',
  title,
  closable: true,
  active: false,
  filePath: `/p/${title}`,
  ...more,
})
/** an ordinary, a pinned and a never-saved tab, with short ones to crowd them */
const someTabs = (count: number): TabSummary[] => [
  home,
  doc('plain', LONG),
  doc('pinned', `Pinned ${LONG}`, { pinned: true }),
  doc('untitled', UNTITLED, { filePath: undefined }),
  doc('current', `Current ${LONG}`, { active: true }),
  ...Array.from({ length: count - 4 }, (_, i) => doc(`more${i}`, `Note number ${i}.docx`)),
]

let host: HTMLDivElement
let root: Root
let style: HTMLStyleElement
let stripWidth = 0
let tabs: TabSummary[] = []
let changed: (tabs: TabSummary[]) => void = () => {}
let startRename: (id: string) => void = () => {}
const api = {
  list: () => Promise.resolve(tabs),
  onChanged: (handler: (tabs: TabSummary[]) => void) => {
    changed = handler
    return () => {}
  },
  activate: vi.fn(() => Promise.resolve()),
  close: vi.fn(() => Promise.resolve()),
  showMenu: vi.fn((_x: number, _y: number, _ids?: readonly string[]) => Promise.resolve()),
  notifyChromePressed: () => {},
  onChromePressed: () => () => {},
  onDockPreview: () => () => {},
  onStartRename: (handler: (id: string) => void) => {
    startRename = handler
    return () => {}
  },
  showHoverCard: () => {},
  hideHoverCard: () => {},
}

beforeEach(() => {
  vi.clearAllMocks()
  // the strip is measured, and its names are, where jsdom lays nothing out
  vi.spyOn(HTMLElement.prototype, 'clientWidth', 'get').mockImplementation(() => stripWidth)
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(null)
  vi.stubGlobal(
    'ResizeObserver',
    class {
      observe() {}
      disconnect() {}
    },
  )
  Object.assign(window, { aiOfficeTabs: api })
  // the real stylesheet: it decides which parts of a tab are not rendered at all
  style = document.createElement('style')
  style.textContent = readFileSync(resolve(__dirname, '../src/renderer/src/tabbar.css'), 'utf8')
  document.head.append(style)
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  style.remove()
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
})

async function show(width: number, next: TabSummary[]): Promise<void> {
  stripWidth = width
  tabs = next
  await act(async () => root.render(createElement(TabBar)))
}

const item = (id: string): HTMLElement => host.querySelector(`.tab-item[data-tab-id="${id}"]`)!
const drawnName = (id: string): string => item(id).querySelector('.tab-title')!.textContent!

/** the texts of an element that reach the accessibility tree, in reading order */
function readTexts(element: Element): string[] {
  if (element.getAttribute('aria-hidden') === 'true') return []
  const { display, visibility } = getComputedStyle(element)
  if (display === 'none' || visibility === 'hidden') return []
  if (element.tagName === 'BUTTON') return []
  return [...element.childNodes].flatMap((node) =>
    node instanceof Element ? readTexts(node) : node.textContent ? [node.textContent] : [],
  )
}

describe('the name a screen reader gets from a tab', () => {
  it('is the whole name, once, while the strip draws it whole', async () => {
    await show(2400, [home, doc('t1', 'budget.docx', { active: true }), doc('t2', 'notes.docx')])
    expect(drawnName('t1')).toBe('budget.docx')
    expect(readTexts(item('home'))).toEqual(['GenOffice'])
    expect(readTexts(item('t1'))).toEqual(['budget.docx'])
    expect(readTexts(item('t2'))).toEqual(['notes.docx'])
  })

  it.each([
    ['an ordinary tab', 'plain', LONG],
    ['a pinned tab', 'pinned', `Pinned ${LONG}`],
    ['a document never saved', 'untitled', UNTITLED],
    ['the current tab', 'current', `Current ${LONG}`],
  ])('is the whole name, once, where the name of %s is cut', async (_what, id, title) => {
    await show(800, someTabs(8))
    expect(drawnName(id)).not.toBe(title)
    expect(drawnName(id)).not.toBe('')
    expect(readTexts(item(id))).toEqual([title])
  })

  it('is the whole name, once, on a tab down to its icon', async () => {
    await show(560, someTabs(12))
    for (const [id, title] of [
      ['home', 'GenOffice'],
      ['plain', LONG],
      ['pinned', `Pinned ${LONG}`],
      ['untitled', UNTITLED],
    ] as const) {
      expect(item(id).classList.contains('tab-icon-only')).toBe(true)
      expect(readTexts(item(id))).toEqual([title])
    }
  })

  it('is whole in the list for the tabs the strip has collapsed', async () => {
    const all = [...someTabs(12), doc('last', `Last ${LONG}`)]
    await show(360, all)
    expect(item('last')).toBeNull()
    act(() => host.querySelector<HTMLButtonElement>('.tab-overflow-btn')!.click())
    const collapsed = tabListGroups(all, api.showMenu.mock.calls[0]![2]!).collapsed
    expect(collapsed.find((entry) => entry.id === 'last')!.label).toBe(`Last ${LONG}`)
  })

  it('follows a rename of the file', async () => {
    await show(800, someTabs(8))
    act(() =>
      changed(tabs.map((tab) => (tab.id === 'plain' ? { ...tab, title: `New ${LONG}` } : tab))),
    )
    expect(readTexts(item('plain'))).toEqual([`New ${LONG}`])
  })

  it('stands aside for the rename box, which has the name itself', async () => {
    await show(800, someTabs(8))
    act(() => startRename('current'))
    expect(item('current').querySelector('input')!.value).toBe(`Current ${LONG}`)
    expect(readTexts(item('current'))).toEqual([])
  })
})
