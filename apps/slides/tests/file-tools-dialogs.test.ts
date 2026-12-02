import { describe, expect, it } from 'vitest'
import {
  customChanges,
  customRows,
  customValue,
  fileMoveError,
  summaryChanges,
  summaryValues,
} from '../src/renderer/components/FileToolsDialogs'

const PROPS = {
  core: { title: 'Plan', creator: 'Kim' },
  app: { company: 'Acme' },
  custom: [
    { name: 'Due', value: '2026-12-01T00:00:00Z', kind: 'date' as const },
    { name: 'Count', value: '3', kind: 'number' as const },
    { name: 'Blob', value: '', kind: null },
  ],
  contents: { fonts: [], themes: [], titles: [] },
  file: null,
}

describe('Properties dialog', () => {
  it('sends only the summary fields that changed, and null for an emptied one', () => {
    const before = summaryValues(PROPS)
    expect(before['core.title']).toBe('Plan')
    expect(before['app.manager']).toBe('')
    expect(summaryChanges(before, before)).toEqual({})
    const after = { ...before, 'core.title': ' Plan B ', 'core.creator': '', 'app.manager': 'Lee' }
    expect(summaryChanges(before, after)).toEqual({
      core: { title: 'Plan B', creator: null },
      app: { manager: 'Lee' },
    })
    expect(before['app.hyperlinkBase']).toBe('')
    expect(
      summaryChanges(before, { ...before, 'app.hyperlinkBase': 'https://example.com/' }),
    ).toEqual({ app: { hyperlinkBase: 'https://example.com/' } })
  })

  it('shows a date as its day and reads typed values by type', () => {
    expect(customRows(PROPS)[0]).toEqual({ name: 'Due', kind: 'date', value: '2026-12-01' })
    expect(customValue('number', ' 4.5 ')).toBe(4.5)
    expect(customValue('number', 'four')).toBeNull()
    expect(customValue('date', '2026-12-01')).toBe('2026-12-01')
    expect(customValue('date', '12/01/2026')).toBeNull()
    expect(customValue('bool', 'true')).toBe(true)
    expect(customValue('bool', 'false')).toBe(false)
    expect(customValue('text', '  ')).toBeNull()
  })

  it('sets new and changed custom rows with their type and removes deleted ones', () => {
    const before = customRows(PROPS)
    expect(customChanges(before, before)).toEqual({})
    const after = [
      before[0]!,
      { name: 'Count', kind: 'number' as const, value: '4' },
      { name: 'Done', kind: 'bool' as const, value: 'true' },
    ]
    expect(customChanges(before, after)).toEqual({
      custom: { Blob: null, Count: 4, Done: true },
      customKinds: { Count: 'number', Done: 'bool' },
    })
  })
})

describe('Rename and Move', () => {
  it('names the reason a rename or move was refused', () => {
    expect(fileMoveError({ ok: true, path: '/a.pptx' })).toBeNull()
    expect(fileMoveError({ ok: false, error: 'exists' })).toBe('appFileRenameExists')
    expect(fileMoveError({ ok: false, error: 'badName' })).toBe('appFileRenameBadName')
    expect(fileMoveError({ ok: false, error: 'missing' })).toBe('appFileMoveFailed')
  })
})
