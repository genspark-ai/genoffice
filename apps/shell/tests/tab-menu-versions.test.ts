import { describe, expect, it } from 'vitest'
import { tabMenuTemplate } from '../src/main/tab-menu'
import type { TabMenuActions, TabMenuInput } from '../src/main/tab-menu'
import type { TabSummary } from '../shared/tabs-api'

/**
 * The tab context menu carries the versions entry for every file-backed tab
 * (the explicit tab-strip button carries it too); untitled tabs get it
 * disabled — there is no document path to version.
 */

const actions: TabMenuActions = {
  save: () => undefined,
  saveAs: () => undefined,
  print: () => undefined,
  versions: () => undefined,
  openInNewWindow: () => undefined,
  splitBeside: () => undefined,
  rename: () => undefined,
  duplicate: () => undefined,
  copyText: () => undefined,
  reveal: () => undefined,
  openDefault: () => undefined,
  move: () => undefined,
  closeTabs: () => undefined,
  reopenClosed: () => undefined,
  pin: () => undefined,
}

function input(tab: Partial<TabSummary>): TabMenuInput {
  const full: TabSummary = {
    id: 't1',
    kind: 'docs',
    title: 'report',
    closable: true,
    active: true,
    ...tab,
  }
  return {
    tab: full,
    tabs: [full],
    canDetach: true,
    fileExists: !!full.filePath,
    canReopen: false,
    tm: (key) => `TM:${key}`,
    actions,
  }
}

describe('tab menu versions entry', () => {
  it('offers the versions item, enabled, for a file-backed tab', () => {
    const item = tabMenuTemplate(input({ filePath: 'C:\\x\\report.docx' })).find(
      (entry) => entry.id === 'versions',
    )
    expect(item).toBeDefined()
    expect(item?.label).toBe('TM:menuTabVersions')
    expect(item?.enabled).toBe(true)
  })

  it('disables the versions item for an untitled tab', () => {
    const item = tabMenuTemplate(input({ filePath: undefined, fileExists: false })).find(
      (entry) => entry.id === 'versions',
    )
    expect(item).toBeDefined()
    expect(item?.enabled).toBe(false)
  })
})
