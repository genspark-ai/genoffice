import { chmodSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { writeOutput } from '../src/fs'
import { tempDir } from './helpers'

vi.mock('node:fs', async (importOriginal) => {
  const actual = await importOriginal<typeof import('node:fs')>()
  return {
    ...actual,
    chmodSync: vi.fn(actual.chmodSync),
    writeFileSync: vi.fn(actual.writeFileSync),
  }
})

const actual = await vi.importActual<typeof import('node:fs')>('node:fs')
const errno = (code: string) => Object.assign(new Error(`${code}: injected`), { code })
const dirs: string[] = []

afterEach(() => {
  vi.mocked(chmodSync).mockReset().mockImplementation(actual.chmodSync)
  vi.mocked(writeFileSync).mockReset().mockImplementation(actual.writeFileSync)
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true })
})

describe('writeOutput on a mount without permission support', () => {
  it.each(['ENOTSUP', 'EPERM', 'EACCES'])(
    'still writes the output when the staging file cannot take the target mode (%s)',
    (code) => {
      const dir = tempDir()
      dirs.push(dir)
      const target = join(dir, 'document.docx')
      actual.writeFileSync(target, 'old')
      actual.chmodSync(target, 0o600)
      vi.mocked(chmodSync).mockImplementationOnce(() => {
        throw errno(code)
      })
      writeOutput(target, 'new')
      expect(readFileSync(target, 'utf8')).toBe('new')
      expect(readdirSync(dir)).toEqual(['document.docx'])
      // the staging file was created with the target's mode, so a refused chmod widens nothing
      if (process.platform !== 'win32')
        expect(actual.statSync(target).mode & 0o777 & ~0o600).toBe(0)
    },
  )
})

// Windows has no folder mode to refuse a new file with, and root is refused nothing.
describe.skipIf(process.platform === 'win32' || process.getuid?.() === 0)(
  'writeOutput in a folder that takes no new file',
  () => {
    it('writes into a file that still takes a write', () => {
      const dir = tempDir()
      dirs.push(dir)
      const target = join(dir, 'document.docx')
      actual.writeFileSync(target, 'old')
      actual.chmodSync(dir, 0o555)
      try {
        writeOutput(target, 'new')
      } finally {
        actual.chmodSync(dir, 0o755)
      }
      expect(readFileSync(target, 'utf8')).toBe('new')
      expect(readdirSync(dir)).toEqual(['document.docx'])
    })

    it('puts back what the file held when the write fails part-way', () => {
      const dir = tempDir()
      dirs.push(dir)
      const target = join(dir, 'document.docx')
      actual.writeFileSync(target, 'old')
      actual.chmodSync(dir, 0o555)
      let failed = false
      vi.mocked(writeFileSync).mockImplementation((...args) => {
        if (args[0] === target && !failed) {
          failed = true
          actual.writeFileSync(target, 'ne')
          throw errno('ENOSPC')
        }
        return actual.writeFileSync(...(args as Parameters<typeof actual.writeFileSync>))
      })
      try {
        expect(() => writeOutput(target, 'new')).toThrow('ENOSPC: injected')
      } finally {
        actual.chmodSync(dir, 0o755)
      }
      expect(readFileSync(target, 'utf8')).toBe('old')
    })

    it('says where the finished file is when the old one cannot be put back', () => {
      const dir = tempDir()
      dirs.push(dir)
      const target = join(dir, 'document.docx')
      actual.writeFileSync(target, 'old')
      actual.chmodSync(dir, 0o555)
      vi.mocked(writeFileSync).mockImplementation((...args) => {
        if (args[0] === target) throw errno('EIO')
        return actual.writeFileSync(...(args as Parameters<typeof actual.writeFileSync>))
      })
      let message = ''
      try {
        writeOutput(target, 'new')
      } catch (err) {
        message = (err as Error).message
      } finally {
        actual.chmodSync(dir, 0o755)
      }
      const kept = /kept at (.+)\)$/.exec(message)?.[1] ?? ''
      expect(readFileSync(kept, 'utf8')).toBe('new')
      rmSync(join(kept, '..'), { recursive: true, force: true })
    })

    it('keeps the newest finished file when the one on disk is already half-written', () => {
      const dir = tempDir()
      dirs.push(dir)
      const target = join(dir, 'document.docx')
      actual.writeFileSync(target, 'old')
      actual.chmodSync(dir, 0o555)
      let refuse = true
      vi.mocked(writeFileSync).mockImplementation((...args) => {
        if (args[0] === target && refuse) {
          actual.writeFileSync(target, 'ne')
          throw errno('EIO')
        }
        return actual.writeFileSync(...(args as Parameters<typeof actual.writeFileSync>))
      })
      const keptBy = (bytes: string): string => {
        try {
          writeOutput(target, bytes)
        } catch (err) {
          return /kept at (.+)\)$/.exec((err as Error).message)?.[1] ?? ''
        }
        return ''
      }
      try {
        const first = keptBy('new 1')
        const second = keptBy('new 2')
        expect(readFileSync(second, 'utf8')).toBe('new 2')
        expect(actual.existsSync(first)).toBe(false)
        refuse = false
        writeOutput(target, 'new 3')
        expect(actual.existsSync(second)).toBe(false)
      } finally {
        actual.chmodSync(dir, 0o755)
      }
      expect(readFileSync(target, 'utf8')).toBe('new 3')
    })
  },
)
