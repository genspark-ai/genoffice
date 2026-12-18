// @vitest-environment node
import { existsSync, mkdirSync, readFileSync, renameSync, unlinkSync } from 'node:fs'
import { link, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, expect, it, vi } from 'vitest'
import { ImageRollbackError, publishImagePages } from '../src/main/publish-image-pages'

vi.mock('node:fs/promises', async (original) => {
  const fs = await original<typeof import('node:fs/promises')>()
  return { ...fs, link: vi.fn(fs.link) }
})

const names = ['a-01.png', 'a-02.png']
const clean: string[] = []
afterEach(async () => {
  vi.mocked(link).mockReset()
  vi.restoreAllMocks()
  for (const dir of clean.splice(0)) await rm(dir, { recursive: true, force: true })
})

it('publishes images on filesystems that reject hard links', async () => {
  const { dir, stage, signal } = await fixture()
  vi.mocked(link).mockRejectedValue(
    Object.assign(new Error('links unavailable'), { code: 'EPERM' }),
  )
  await publishImagePages(dir, stage, names, signal)
  expect(link).toHaveBeenCalledTimes(2)
  for (const name of names) expect(await readFile(join(dir, name), 'utf8')).toBe('new')
})

it('does not replace an external file created after backup, including on the exclusive-copy fallback', async () => {
  const { dir, stage, signal } = await fixture()
  vi.mocked(link).mockImplementationOnce(async (_src, dest) => {
    await writeFile(dest, 'external', { flag: 'wx' })
    throw Object.assign(new Error('links unavailable'), { code: 'EPERM' })
  })
  await expect(publishImagePages(dir, stage, names, signal)).rejects.toBeInstanceOf(
    ImageRollbackError,
  )
  expect(await readFile(join(dir, names[0]), 'utf8')).toBe('external')
  expect(await readFile(join(stage, `${names[0]}.previous`), 'utf8')).toBe('old')
})
async function fixture() {
  const dir = await mkdtemp(join(tmpdir(), 'docs-publish-images-'))
  clean.push(dir)
  const stage = await mkdtemp(join(dir, '.fora-images-'))
  for (const name of names) {
    await writeFile(join(dir, name), 'old')
    await writeFile(join(stage, name), 'new')
  }
  const signal = new AbortController().signal
  return { dir, stage, signal }
}

it('preflights all output files before overwriting an existing image', async () => {
  const { dir, stage, signal } = await fixture()
  await rm(join(dir, names[1]))
  await mkdir(join(dir, names[1]))
  await expect(publishImagePages(dir, stage, names, signal)).rejects.toThrow('regular image file')
  expect(await readFile(join(dir, names[0]), 'utf8')).toBe('old')
})

it('restores every old image when publishing a later staged page fails', async () => {
  const { dir, stage, signal } = await fixture()
  vi.spyOn(signal, 'throwIfAborted').mockImplementation(() => {
    if (readFileSync(join(dir, names[0]), 'utf8') === 'new') unlinkSync(join(stage, names[1]))
  })
  await expect(publishImagePages(dir, stage, names, signal)).rejects.toThrow('ENOENT')
  for (const name of names) expect(await readFile(join(dir, name), 'utf8')).toBe('old')
})

it('preserves an unrestored backup and external files if rollback is blocked', async () => {
  const { dir, stage, signal } = await fixture()
  vi.spyOn(signal, 'throwIfAborted').mockImplementation(() => {
    const first = join(dir, names[0])
    if (readFileSync(first, 'utf8') === 'new') {
      renameSync(first, join(dir, 'external'))
      mkdirSync(first)
      throw new Error('canceled')
    }
  })
  await expect(publishImagePages(dir, stage, names, signal)).rejects.toBeInstanceOf(
    ImageRollbackError,
  )
  expect(await readFile(join(stage, `${names[0]}.previous`), 'utf8')).toBe('old')
  expect(await readFile(join(dir, 'external'), 'utf8')).toBe('new')
})

it('serializes overlapping commits so a failed export cannot revert a later successful one', async () => {
  const { dir, stage, signal } = await fixture()
  const other = await mkdtemp(join(dir, '.fora-images-'))
  for (const name of names) await writeFile(join(other, name), 'second')
  let next: Promise<void> | undefined
  vi.spyOn(signal, 'throwIfAborted').mockImplementation(() => {
    if (!next && existsSync(join(stage, `${names[0]}.previous`))) {
      next = publishImagePages(dir, other, names, new AbortController().signal)
      throw new Error('interrupted')
    }
  })
  await expect(publishImagePages(dir, stage, names, signal)).rejects.toThrow('interrupted')
  await next
  for (const name of names) expect(await readFile(join(dir, name), 'utf8')).toBe('second')
})
