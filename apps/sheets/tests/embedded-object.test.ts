import { mkdtemp, readdir, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

import { EMBEDDED_COPIES_DIR, openEmbeddedCopy } from '../src/main/embedded-object'

const labels = {
  ask: 'Open {name}?',
  warn: 'warn',
  open: 'Open',
  cancel: 'Cancel',
  blocked: 'blocked',
}
const data = new TextEncoder().encode('held')

let tempRoot = ''
beforeEach(async () => {
  tempRoot = await mkdtemp(join(tmpdir(), 'embedded-object-test-'))
})
afterEach(() => rm(tempRoot, { recursive: true, force: true }))

function host(answer: number, suite: boolean, system = '') {
  const said: { type: string; message: string; detail: string }[] = []
  const inSuite: string[] = []
  const bySystem: string[] = []
  return {
    said,
    inSuite,
    bySystem,
    host: {
      tempRoot,
      say: async (options: { type: string; message: string; detail: string }) => {
        said.push({ type: options.type, message: options.message, detail: options.detail })
        return answer
      },
      openInSuite: (path: string) => {
        inSuite.push(path)
        return suite
      },
      openWithSystem: async (path: string) => {
        bySystem.push(path)
        return system
      },
    },
  }
}

const copies = () => readdir(join(tempRoot, EMBEDDED_COPIES_DIR)).catch(() => [] as string[])

describe('openEmbeddedCopy', () => {
  it('opens an Office file in the suite as a copy, without asking', async () => {
    const h = host(1, true)
    const file = { fileName: 'Document.docx', data, packaged: false }
    expect(await openEmbeddedCopy(file, labels, h.host)).toBe('opened')
    expect(h.said).toEqual([])
    expect(h.bySystem).toEqual([])
    const [path] = h.inSuite
    expect(dirname(dirname(path!))).toBe(join(tempRoot, EMBEDDED_COPIES_DIR))
    expect(await readFile(path!, 'utf8')).toBe('held')
  })

  it('gives each copy a folder of its own', async () => {
    const h = host(0, true)
    const file = { fileName: 'Document.docx', data, packaged: false }
    await openEmbeddedCopy(file, labels, h.host)
    await openEmbeddedCopy(file, labels, h.host)
    expect(new Set(h.inSuite.map((path) => dirname(path))).size).toBe(2)
  })

  it('asks before a packaged file leaves the workbook, and writes nothing on a no', async () => {
    const no = host(1, false)
    const file = { fileName: 'notes.zip', data, packaged: true }
    expect(await openEmbeddedCopy(file, labels, no.host)).toBe('asked')
    expect(no.said).toEqual([{ type: 'question', message: 'Open notes.zip?', detail: 'warn' }])
    expect(await copies()).toEqual([])

    const yes = host(0, false)
    expect(await openEmbeddedCopy(file, labels, yes.host)).toBe('opened')
    expect(yes.bySystem).toHaveLength(1)
    expect(basename(yes.bySystem[0]!)).toBe('notes.zip')
  })

  it('asks before another application opens an Office file, and leaves no copy on a no', async () => {
    const file = { fileName: 'Document.docm', data, packaged: false }
    const no = host(1, false)
    expect(await openEmbeddedCopy(file, labels, no.host)).toBe('asked')
    expect(no.said).toEqual([{ type: 'question', message: 'Open Document.docm?', detail: 'warn' }])
    expect(no.bySystem).toEqual([])
    expect(await copies()).toEqual([])

    const yes = host(0, false)
    expect(await openEmbeddedCopy(file, labels, yes.host)).toBe('opened')
    expect(yes.said).toHaveLength(1)
    expect(basename(yes.bySystem[0]!)).toBe('Document.docm')
  })

  it('asks about a packaged file once, whichever application opens it', async () => {
    const h = host(0, false)
    await openEmbeddedCopy({ fileName: 'notes.zip', data, packaged: true }, labels, h.host)
    expect(h.said).toHaveLength(1)
  })

  it('never writes or opens a program, packaged or not', async () => {
    for (const fileName of ['run.command', 'Setup.EXE', 'a.sh', 'm.scpt', 'go.url', 'x.jar']) {
      const h = host(0, true)
      const result = await openEmbeddedCopy({ fileName, data, packaged: true }, labels, h.host)
      expect(result, fileName).toBe('asked')
      expect(h.said).toEqual([{ type: 'warning', message: 'blocked', detail: fileName }])
      expect(h.inSuite.concat(h.bySystem)).toEqual([])
    }
    expect(await copies()).toEqual([])
  })

  it('says so when the system has no app for the file', async () => {
    const h = host(0, false, 'no application')
    const file = { fileName: 'data.xyz', data, packaged: true }
    expect(await openEmbeddedCopy(file, labels, h.host)).toBe('failed')
  })
})
