import { describe, expect, it, vi } from 'vitest'

import {
  insertIntoLatestTab,
  mostRecentlyActive,
  type InsertHost,
} from '../src/main/whiteboard-insert'

function host(overrides: Partial<InsertHost<string>> = {}): InsertHost<string> {
  return {
    latestTab: vi.fn(() => undefined),
    openBlankTab: vi.fn(async () => 7),
    abandonBlankTab: vi.fn(),
    insert: vi.fn(async () => {}),
    reveal: vi.fn(),
    ...overrides,
  }
}

describe('mostRecentlyActive', () => {
  it('picks the tab that was active last', () => {
    const tabs = [
      { id: 'a', lastActiveAt: 10 },
      { id: 'b', lastActiveAt: 30 },
      { id: 'c', lastActiveAt: 20 },
    ]
    expect(mostRecentlyActive(tabs)?.id).toBe('b')
    expect(mostRecentlyActive([])).toBeUndefined()
  })
})

describe('insertIntoLatestTab', () => {
  it('inserts into the open tab and shows it, opening nothing', async () => {
    const h = host({ latestTab: vi.fn(() => 3) })
    await insertIntoLatestTab(h, 'docs', 'png')
    expect(h.openBlankTab).not.toHaveBeenCalled()
    expect(h.insert).toHaveBeenCalledWith('docs', 3, 'png')
    expect(h.reveal).toHaveBeenCalledWith('docs', 3)
  })

  it('opens a blank tab when none of the kind is open', async () => {
    const h = host()
    await insertIntoLatestTab(h, 'slides', 'png')
    expect(h.openBlankTab).toHaveBeenCalledWith('slides')
    expect(h.insert).toHaveBeenCalledWith('slides', 7, 'png')
    expect(h.reveal).toHaveBeenCalledWith('slides', 7)
    expect(h.abandonBlankTab).not.toHaveBeenCalled()
  })

  it('closes the tab it opened when the insert fails', async () => {
    const h = host({ insert: vi.fn(async () => Promise.reject(new Error('closed'))) })
    await expect(insertIntoLatestTab(h, 'docs', 'png')).rejects.toThrow('closed')
    expect(h.abandonBlankTab).toHaveBeenCalledWith('docs', 7)
    expect(h.reveal).not.toHaveBeenCalled()
  })

  it('leaves a tab the user had open alone when the insert fails', async () => {
    const h = host({
      latestTab: vi.fn(() => 3),
      insert: vi.fn(async () => Promise.reject(new Error('read-only'))),
    })
    await expect(insertIntoLatestTab(h, 'docs', 'png')).rejects.toThrow('read-only')
    expect(h.abandonBlankTab).not.toHaveBeenCalled()
    expect(h.reveal).not.toHaveBeenCalled()
  })

  it('reports a blank tab that never became ready without touching anything else', async () => {
    const h = host({ openBlankTab: vi.fn(async () => Promise.reject(new Error('not ready'))) })
    await expect(insertIntoLatestTab(h, 'slides', 'png')).rejects.toThrow('not ready')
    expect(h.insert).not.toHaveBeenCalled()
    expect(h.abandonBlankTab).not.toHaveBeenCalled()
  })
})
