import { mkdtemp, readFile, readdir, rm, writeFile, chmod } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import {
  Grants,
  addRecent,
  appForPath,
  documentArgs,
  filtersFor,
  readDocument,
  writeDocument,
} from '../src/main/files'

describe('appForPath', () => {
  it('routes each editor’s file types to it, case-insensitively', () => {
    expect(appForPath('/a/Report.DOCX')).toBe('docs')
    expect(appForPath('/a/scan.pdf')).toBe('docs')
    expect(appForPath('C:\\a\\Budget.xlsx')).toBe('sheets')
    expect(appForPath('/a/data.csv')).toBe('sheets')
    expect(appForPath('/a/Deck.ppt')).toBe('slides')
    expect(appForPath('/a/notes.txt')).toBeNull()
    expect(appForPath('/a/noext')).toBeNull()
  })

  it('takes only document files from a command line', () => {
    expect(documentArgs(['--flag', '/a/x.docx', 'readme', '/b/y.pptx'])).toEqual([
      '/a/x.docx',
      '/b/y.pptx',
    ])
  })
})

describe('Grants', () => {
  it('lets a window write only the paths it was given', () => {
    const grants = new Grants()
    grants.grant(1, '/a/x.docx')
    expect(grants.allows(1, '/a/x.docx')).toBe(true)
    expect(grants.allows(2, '/a/x.docx')).toBe(false)
    expect(grants.allows(1, '/a/other.docx')).toBe(false)
    grants.forget(1)
    expect(grants.allows(1, '/a/x.docx')).toBe(false)
  })
})

describe('reading and writing documents', () => {
  let dir = ''
  afterEach(async () => {
    if (dir) await rm(dir, { recursive: true, force: true })
  })

  it('replaces a file whole and leaves no temporary file', async () => {
    dir = await mkdtemp(join(tmpdir(), 'desktop-files-'))
    const path = join(dir, 'Doc.docx')
    await writeFile(path, 'old')
    await writeDocument(path, new TextEncoder().encode('new bytes'))
    expect(await readFile(path, 'utf8')).toBe('new bytes')
    expect(await readdir(dir)).toEqual(['Doc.docx'])
  })

  it('reads a document with its name, and marks a write-protected one read-only', async () => {
    dir = await mkdtemp(join(tmpdir(), 'desktop-files-'))
    const path = join(dir, 'Deck.pptx')
    await writeFile(path, new Uint8Array([1, 2, 3]))
    const doc = await readDocument(path)
    expect(doc).toEqual({ id: path, name: 'Deck.pptx', bytes: new Uint8Array([1, 2, 3]) })
    if (process.getuid?.() !== 0) {
      await chmod(path, 0o444)
      expect((await readDocument(path)).readOnly).toBe(true)
    }
  })

  it('a failed write leaves the original untouched', async () => {
    dir = await mkdtemp(join(tmpdir(), 'desktop-files-'))
    const missing = join(dir, 'no-such-folder', 'Doc.docx')
    await expect(writeDocument(missing, new Uint8Array([1]))).rejects.toThrow()
    expect(await readdir(dir)).toEqual([])
  })
})

describe('small helpers', () => {
  it('keeps recent files newest first, unique and bounded', () => {
    let list: string[] = []
    for (let i = 0; i < 15; i++) list = addRecent(list, `/f${i}.docx`)
    list = addRecent(list, '/f10.docx')
    expect(list[0]).toBe('/f10.docx')
    expect(list).toHaveLength(12)
    expect(new Set(list).size).toBe(12)
  })

  it('filters a save dialog by the file’s extension', () => {
    expect(filtersFor('Report.docx')).toEqual([{ name: 'DOCX', extensions: ['docx'] }])
    expect(filtersFor('noext')).toEqual([])
  })
})

describe('file types', () => {
  it('names a MIME type for every extension an editor opens', async () => {
    const { MIME_TYPES, OPEN_EXTENSIONS } = await import('../src/main/file-types')
    for (const ext of Object.values(OPEN_EXTENSIONS).flat())
      expect(MIME_TYPES[ext], ext).toBeTruthy()
  })
})
