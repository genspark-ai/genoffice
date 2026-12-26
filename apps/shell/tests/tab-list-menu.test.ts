import { describe, expect, it } from 'vitest'

import { parseCollapsedIds, tabListGroups } from '../src/main/tab-list-menu'
import type { TabSummary } from '../src/shared/tabs-api'

/**
 * The "all tabs" list (src/main/tab-list-menu.ts): the tabs the strip has
 * collapsed come first as a group of their own, both groups keep the strip's
 * order, and same-named files carry their folder.
 */

const home: TabSummary = {
  id: 'home',
  kind: 'home',
  title: 'GenOffice',
  closable: false,
  active: false,
}
const doc = (id: string, filePath: string, active = false): TabSummary => ({
  id,
  kind: 'docs',
  title: filePath.split('/').pop()!,
  closable: true,
  active,
  filePath,
})
const tabs = [
  home,
  doc('t1', '/p/A/weekly.docx'),
  doc('t2', '/p/budget.xlsx', true),
  doc('t3', '/p/contract.pdf'),
  doc('t4', '/p/B/weekly.docx'),
  doc('t5', '/p/minutes.docx'),
]
const ids = (entries: { id: string }[]) => entries.map((entry) => entry.id)

describe('tabListGroups', () => {
  it('is one group in strip order while every tab is on the strip', () => {
    const groups = tabListGroups(tabs, [])
    expect(groups.collapsed).toEqual([])
    expect(ids(groups.shown)).toEqual(['home', 't1', 't2', 't3', 't4', 't5'])
  })

  it('puts the collapsed tabs in a group of their own, each group in strip order', () => {
    // the order the strip names them in does not matter
    const groups = tabListGroups(tabs, ['t5', 't3'])
    expect(ids(groups.collapsed)).toEqual(['t3', 't5'])
    expect(ids(groups.shown)).toEqual(['home', 't1', 't2', 't4'])
  })

  it('lists every tab exactly once', () => {
    const groups = tabListGroups(tabs, ['t4', 't5', 'gone', 't4'])
    expect([...ids(groups.collapsed), ...ids(groups.shown)].sort()).toEqual(ids(tabs).sort())
  })

  it('marks the current tab, in whichever group it is', () => {
    const groups = tabListGroups(tabs, ['t4'])
    expect(groups.shown.filter((entry) => entry.checked).map((entry) => entry.id)).toEqual(['t2'])
    expect(groups.collapsed.every((entry) => !entry.checked)).toBe(true)
  })

  it('gives every name whole, and same-named files their folder', () => {
    const groups = tabListGroups(tabs, ['t4'])
    expect(groups.shown.find((entry) => entry.id === 't1')!.label).toBe('weekly.docx — A')
    expect(groups.collapsed[0]!.label).toBe('weekly.docx — B')
    expect(groups.shown.find((entry) => entry.id === 't3')!.label).toBe('contract.pdf')
    const long =
      'Q4 2026 product plan and roadmap review minutes (final), with the list of attachments and every resolution.docx'
    expect(tabListGroups([home, doc('t9', `/p/${long}`)], []).shown[1]!.label).toBe(long)
  })

  it('never collapses Home, whatever the strip says', () => {
    expect(ids(tabListGroups(tabs, ['home', 't1']).collapsed)).toEqual(['t1'])
  })
})

describe('parseCollapsedIds', () => {
  it('takes the ids the strip sent', () => {
    expect(parseCollapsedIds(['t3', 't5'])).toEqual(['t3', 't5'])
  })

  it('reads anything else as no tab collapsed', () => {
    expect(parseCollapsedIds(undefined)).toEqual([])
    expect(parseCollapsedIds('t3')).toEqual([])
    expect(parseCollapsedIds({ length: 1, 0: 't3' })).toEqual([])
    expect(parseCollapsedIds([1, null, '', 't3', {}])).toEqual(['t3'])
    expect(parseCollapsedIds(Array(5000).fill('t1'))).toEqual([])
  })
})
