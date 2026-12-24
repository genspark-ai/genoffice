import { chmod, mkdir, mkdtemp, rm, utimes, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { describeNewFiles, newFiles } from '../src/main/voice/voice-new-files'

let root = ''
beforeEach(async () => {
  root = await mkdtemp(join(tmpdir(), 'voice-new-files-'))
})
afterEach(() => rm(root, { recursive: true, force: true }))

const pause = (ms = 60): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms))

// no clock is turned back: where a file's time of birth cannot be set, a back-dated file is still newly born
describe('newFiles', () => {
  it('lists what appeared since then, newest first, wherever in the folder it is', async () => {
    const since = Date.now() - 1000
    const library = join(root, 'Some Library', 'Pictures')
    await mkdir(library, { recursive: true })
    await writeFile(join(root, 'export.pdf'), 'x')
    await pause()
    await writeFile(join(library, 'photo.jpg'), 'x')
    const found = await newFiles([root], since)
    expect(found.files.map((entry) => entry.name)).toEqual(['photo.jpg', 'export.pdf'])
    expect(found.files[0]!.folder.endsWith('/Some Library/Pictures')).toBe(true)
  })

  it('leaves out hidden files and files that were there before', async () => {
    const deep = join(root, 'a', 'b', 'c')
    await mkdir(deep, { recursive: true })
    await writeFile(join(deep, 'kept.png'), 'x')
    await writeFile(join(root, 'kept.png'), 'x')
    await pause()
    const since = Date.now()
    await pause()
    await writeFile(join(root, '.hidden.png'), 'x')
    expect((await newFiles([root], since)).files).toEqual([])
  })

  it('lists a file saved over itself, which leaves its folder as it was', async () => {
    const path = join(root, 'report.pdf')
    await writeFile(path, 'old')
    await pause()
    const since = Date.now()
    await pause()
    await writeFile(path, 'new')
    expect((await newFiles([root], since)).files.map((e) => e.name)).toEqual(['report.pdf'])
  })

  it('waits for the file another application is still making', async () => {
    const folder = root
    await writeFile(join(folder, 'earlier.jpg'), 'x')
    await pause()
    const acted = Date.now()
    setTimeout(() => void writeFile(join(folder, 'taken.jpg'), 'taken'), 400)
    const found = await newFiles([folder], acted - 60_000, acted, 4000)
    expect(found.files[0]!.name).toBe('taken.jpg')
  })

  it('gives what there is when the awaited file never comes', async () => {
    await writeFile(join(root, 'earlier.jpg'), 'x')
    await pause()
    const found = await newFiles([root], Date.now() - 60_000, Date.now(), 400)
    expect(found.files.map((entry) => entry.name)).toEqual(['earlier.jpg'])
  })

  it('stops waiting when the command is stopped', async () => {
    const stop = new AbortController()
    setTimeout(() => stop.abort(), 100)
    await expect(newFiles([root], Date.now(), Date.now(), 5000, stop.signal)).rejects.toThrow()
  })

  it.skipIf(process.platform === 'win32' || process.getuid?.() === 0)(
    'says which folder may not be read',
    async () => {
      await chmod(root, 0o000)
      try {
        const found = await newFiles([root], Date.now() - 60_000)
        expect(found.denied).toHaveLength(1)
        expect(describeNewFiles(found)).toContain('not allowed to read')
      } finally {
        await chmod(root, 0o700)
      }
    },
  )

  it.skipIf(process.platform === 'win32' || process.getuid?.() === 0)(
    'names a closed folder inside an open one only when something just changed in it',
    async () => {
      const since = Date.now() - 60_000
      const library = join(root, 'Some Library')
      const old = join(root, 'Old Library')
      await mkdir(library)
      await mkdir(old)
      await writeFile(join(library, 'photo.jpg'), 'x')
      await utimes(old, new Date(since - 60_000), new Date(since - 60_000))
      await chmod(library, 0o000)
      await chmod(old, 0o000)
      try {
        const found = await newFiles([root], since)
        expect(found.files).toEqual([])
        expect(found.denied).toHaveLength(1)
        expect(found.denied[0]!.endsWith('/Some Library')).toBe(true)
        expect(describeNewFiles(found)).toContain('Photos')
        expect(found.unread).toHaveLength(1)
        expect(found.unread![0]!.endsWith('/Old Library')).toBe(true)
        expect(describeNewFiles(found)).toContain('Old Library')
        await writeFile(join(root, 'export.pdf'), 'x')
        expect(describeNewFiles(await newFiles([root], since))).not.toContain('Old Library')
      } finally {
        await chmod(library, 0o700)
        await chmod(old, 0o700)
      }
    },
  )
})

describe('describeNewFiles', () => {
  const listed = {
    files: [{ path: '/p/a.jpg', name: 'a.jpg', folder: 'Pictures', sizeBytes: 2048, at: 1000 }],
    denied: [],
  }

  it('marks what appeared after the action in the other application', () => {
    expect(describeNewFiles(listed, 6000, 500)).toContain('(after what you just did)')
  })

  it('says so when nothing appeared after it, instead of passing older files for its result', () => {
    const text = describeNewFiles(listed, 6000, 3000)
    expect(text).toContain('Nothing appeared after what you just did')
    expect(text).toContain('[1] "a.jpg"')
  })

  it('numbers the files with where they are, their size and their age', () => {
    const text = describeNewFiles(
      {
        files: [
          { path: '/p/a.jpg', name: 'a.jpg', folder: 'Pictures/Lib', sizeBytes: 204800, at: 1000 },
        ],
        denied: [],
      },
      6000,
    )
    expect(text).toBe('[1] "a.jpg" in Pictures/Lib, 200 KB, 5 s ago')
  })
})
