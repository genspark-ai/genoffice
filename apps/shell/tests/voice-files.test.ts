import { mkdtemp, mkdir, readdir, readFile, utimes, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { dataUrl, describeFile, isImage, savePasted } from '../src/main/voice/voice-files'

const folder = (): Promise<string> => mkdtemp(join(tmpdir(), 'voice-files-'))

describe('files that go with a voice command', () => {
  it('takes a file the assistant panels read', async () => {
    const path = join(await folder(), 'Shot.PNG')
    await writeFile(path, 'png')
    const described = await describeFile(path)
    expect(described).toEqual({ file: { path, name: 'Shot.PNG', ext: 'png', sizeBytes: 3 } })
    expect('file' in described && isImage(described.file)).toBe(true)
  })

  it('turns down a kind the panels cannot read, a folder and a missing file', async () => {
    const dir = await folder()
    await writeFile(join(dir, 'movie.mp4'), 'x')
    await mkdir(join(dir, 'folder.pdf'))
    for (const name of ['movie.mp4', 'folder.pdf', 'gone.docx']) {
      expect(await describeFile(join(dir, name))).toEqual({ rejected: { name, reason: 'type' } })
    }
  })

  it('holds an image to the size the panels show a model', async () => {
    const dir = await folder()
    const bytes = new Uint8Array(5 * 1024 * 1024 + 1)
    await writeFile(join(dir, 'big.png'), bytes)
    await writeFile(join(dir, 'big.pdf'), bytes)
    expect(await describeFile(join(dir, 'big.png'))).toEqual({
      rejected: { name: 'big.png', reason: 'size' },
    })
    expect(await describeFile(join(dir, 'big.pdf'))).toHaveProperty('file')
  })

  it('writes a pasted bitmap to a file of its own each time', async () => {
    const dir = join(await folder(), 'pasted')
    const at = new Date('2026-12-19T08:09:10Z')
    const first = await savePasted(dir, new Uint8Array([1, 2]), 'image/png', at)
    const second = await savePasted(dir, new Uint8Array([3]), 'image/jpeg', at)
    expect(first).toMatch(/clipboard-20261219-080910-\d+\.png$/)
    expect(second).toMatch(/clipboard-20261219-080910-\d+\.jpg$/)
    expect([...(await readFile(first!))]).toEqual([1, 2])
    const described = await describeFile(first!)
    expect('file' in described && (await dataUrl(described.file))).toBe(
      'data:image/png;base64,AQI=',
    )
  })

  it('clears pasted bitmaps a week old the first time it writes to a folder', async () => {
    const dir = await folder()
    const old = join(dir, 'clipboard-old.png')
    const recent = join(dir, 'clipboard-recent.png')
    await writeFile(old, 'x')
    await writeFile(recent, 'x')
    const eightDays = new Date(Date.now() - 8 * 24 * 60 * 60 * 1000)
    await utimes(old, eightDays, eightDays)
    await savePasted(dir, new Uint8Array([1]), 'image/png')
    expect((await readdir(dir)).filter((name) => !/-\d+\.png$/.test(name))).toEqual([
      'clipboard-recent.png',
    ])
  })

  it('saves nothing for what is not an image or is empty', async () => {
    const dir = await folder()
    expect(await savePasted(dir, new Uint8Array([1]), 'text/plain')).toBeNull()
    expect(await savePasted(dir, new Uint8Array(), 'image/png')).toBeNull()
  })
})
