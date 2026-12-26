import { describe, expect, it } from 'vitest'

import { tabFolderLabels, tabNameWithFolder } from '../src/shared/tab-names'

/**
 * Telling same-named tabs apart (src/shared/tab-names.ts): the folder is added
 * only where two open tabs share a name, and only as much of it as differs.
 */

const tab = (
  id: string,
  filePath?: string,
  title = filePath?.split(/[\\/]/).pop() ?? 'Untitled',
) => ({
  id,
  title,
  filePath,
})

describe('tabFolderLabels', () => {
  it('says nothing while every name is the only one of its kind', () => {
    const labels = tabFolderLabels([
      tab('a', '/Users/me/ProjectA/report.docx'),
      tab('b', '/Users/me/ProjectA/budget.xlsx'),
      tab('home', undefined, 'GenOffice'),
    ])
    expect(labels.size).toBe(0)
  })

  it('gives same-named files the folder each one is in', () => {
    const labels = tabFolderLabels([
      tab('a', '/Users/me/ProjectA/report.docx'),
      tab('b', '/Users/me/ProjectB/report.docx'),
      tab('c', '/Users/me/ProjectB/budget.xlsx'),
    ])
    expect(labels.get('a')).toBe('ProjectA')
    expect(labels.get('b')).toBe('ProjectB')
    expect(labels.has('c')).toBe(false)
  })

  it('goes up one more folder when the folders have the same name too', () => {
    const labels = tabFolderLabels([
      tab('a', '/Users/me/ClientA/drafts/contract.pdf'),
      tab('b', '/Users/me/ClientB/drafts/contract.pdf'),
    ])
    expect(labels.get('a')).toBe('ClientA/drafts')
    expect(labels.get('b')).toBe('ClientB/drafts')
  })

  it('goes up as far as the longer path when one folder is inside a namesake', () => {
    const labels = tabFolderLabels([tab('a', '/work/notes.md'), tab('b', '/archive/work/notes.md')])
    expect(labels.get('a')).not.toBe(labels.get('b'))
    expect(labels.get('b')).toBe('archive/work')
  })

  it('reads Windows paths', () => {
    const labels = tabFolderLabels([
      tab('a', 'C:\\Users\\me\\A\\report.docx'),
      tab('b', 'D:\\Shared\\B\\report.docx'),
    ])
    expect(labels.get('a')).toBe('A')
    expect(labels.get('b')).toBe('B')
  })

  it('labels the saved one of two namesakes when the other has no file yet', () => {
    const labels = tabFolderLabels([
      tab('a', undefined, 'Untitled.docx'),
      tab('b', '/Users/me/Documents/Untitled.docx'),
    ])
    expect(labels.has('a')).toBe(false)
    expect(labels.get('b')).toBe('Documents')
  })

  it('names the root for a file that is in no folder', () => {
    const labels = tabFolderLabels([tab('a', '/notes.md'), tab('b', '/work/notes.md')])
    expect(labels.get('a')).toBe('/')
    expect(labels.get('b')).toBe('work')
  })

  it('tells three apart', () => {
    const labels = tabFolderLabels([
      tab('a', '/p/January/weekly.docx'),
      tab('b', '/p/February/weekly.docx'),
      tab('c', '/p/March/weekly.docx'),
    ])
    expect([...labels.values()]).toEqual(['January', 'February', 'March'])
  })
})

describe('tabNameWithFolder', () => {
  it('adds the folder after the name, and nothing to a name of its own', () => {
    expect(tabNameWithFolder('report.docx', 'ProjectA')).toBe('report.docx — ProjectA')
    expect(tabNameWithFolder('report.docx', undefined)).toBe('report.docx')
  })
})
