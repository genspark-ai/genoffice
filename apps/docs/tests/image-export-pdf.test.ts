// @vitest-environment node
import { mkdtemp, rm, stat, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it, vi } from 'vitest'
import * as atomic from '../src/main/atomic-write'
import {
  cleanUpTempPdfs,
  pdfOutputWriter,
  readExportPdfChunk,
  removeTempPdf,
} from '../src/main/image-export-pdf'
import { takeImageExportPdf } from '../src/renderer/image-export-pdf'

const target = { dir: '/output', pdfPath: '/private/images.pdf', chunkedPdf: true } as const

vi.mock('node:fs/promises', async (importOriginal) => {
  const fs = await importOriginal<typeof import('node:fs/promises')>()
  return { ...fs, rm: vi.fn(fs.rm) }
})

it('retries a busy temp and retains a failed delete for the next cleanup', async () => {
  const scratch = await mkdtemp(join(tmpdir(), 'docs-image-pdf-release-'))
  const path = join(scratch, 'held.pdf')
  try {
    await writeFile(path, 'temp')
    vi.mocked(rm).mockRejectedValueOnce(Object.assign(new Error('busy'), { code: 'EBUSY' }))
    vi.mocked(rm).mockRejectedValueOnce(Object.assign(new Error('read only'), { code: 'EROFS' }))
    await expect(removeTempPdf(path)).rejects.toThrow('read only')
    expect((await stat(path)).isFile()).toBe(true)
    cleanUpTempPdfs()
    await vi.waitFor(async () => expect(stat(path)).rejects.toHaveProperty('code', 'ENOENT'))
  } finally {
    await rm(scratch, { recursive: true, force: true })
  }
})

it('removes a late write after the tab releases its temp and never reveals the orphaned PDF', async () => {
  const scratch = await mkdtemp(join(tmpdir(), 'docs-image-pdf-late-'))
  const path = join(scratch, 'late.pdf')
  const grants = new Set([path])
  const reveal = vi.fn()
  const write = pdfOutputWriter(path, grants, reveal)
  let resume!: () => void
  const blocked = new Promise<void>((resolve) => {
    resume = resolve
  })
  const disk = vi.spyOn(atomic, 'atomicWriteFile').mockImplementationOnce(async (path, data) => {
    await blocked
    await writeFile(path, data)
  })
  try {
    const pending = write(Buffer.from('printed'))
    expect(disk).toHaveBeenCalledOnce()
    grants.clear()
    resume()
    await expect(pending).rejects.toThrow('released')
    await expect(stat(path)).rejects.toHaveProperty('code', 'ENOENT')
    await expect(write(Buffer.from('retried'))).rejects.toThrow('released')
    expect(disk).toHaveBeenCalledOnce()
    expect(reveal).not.toHaveBeenCalled()
  } finally {
    disk.mockRestore()
    await rm(scratch, { recursive: true, force: true })
  }
})

it('assembles a real multi-chunk temp PDF from its owner and releases it without a base64 read', async () => {
  const scratch = await mkdtemp(join(tmpdir(), 'docs-image-pdf-chunks-'))
  const pdfPath = join(scratch, 'images.pdf')
  try {
    const source = Buffer.alloc(8 * 1024 * 1024 + 13, 173)
    source.fill(21, 8 * 1024 * 1024)
    await writeFile(pdfPath, source)
    const temps = new Set([pdfPath])
    await expect(readExportPdfChunk(new Set(), pdfPath, 0)).rejects.toThrow(
      'not an image-export temp',
    )
    for (const offset of [-1, 1.5, Infinity, source.length])
      await expect(readExportPdfChunk(temps, pdfPath, offset)).rejects.toThrow('offset')
    const read = vi.fn((path: string, offset: number) => readExportPdfChunk(temps, path, offset))
    const take = vi.fn(async () => ({ ok: true }))
    const data = await takeImageExportPdf(
      { readExportPdfChunk: read, takeExportPdf: take },
      { ...target, pdfPath },
      async () => true,
    )
    expect(read.mock.calls.map(([, offset]) => offset)).toEqual([0, 8 * 1024 * 1024])
    expect(data && Buffer.from(data.buffer, data.byteOffset, data.byteLength).equals(source)).toBe(
      true,
    )
    expect(take.mock.calls).toEqual([[pdfPath, true]])
  } finally {
    await rm(scratch, { recursive: true, force: true })
  }
})

it.each(['canceled', 'write failure', 'read failure', 'changed size', 'unexpected EOF'])(
  'releases the owned PDF after %s',
  async (outcome) => {
    const take = vi.fn(async () => ({ ok: true }))
    const read = vi.fn(async (_path: string, offset: number) => {
      if (outcome === 'read failure') throw new Error('read failure')
      return {
        fileSize: offset && outcome === 'changed size' ? 3 : 2,
        data: new Uint8Array(offset ? 0 : 1),
      }
    })
    const result = takeImageExportPdf(
      { takeExportPdf: take, readExportPdfChunk: read },
      target,
      async () => {
        if (outcome === 'write failure') throw new Error('write failure')
        return outcome !== 'canceled'
      },
    )
    if (outcome === 'canceled') await expect(result).resolves.toBeNull()
    else await expect(result).rejects.toThrow()
    if (outcome === 'canceled' || outcome === 'write failure') expect(read).not.toHaveBeenCalled()
    expect(take.mock.calls).toEqual([[target.pdfPath, true]])
  },
)

it('reports both failures when an export fails and its temporary PDF cannot be released', async () => {
  const take = vi.fn(async () => ({ ok: false, error: 'cleanup failure' }))
  const result = takeImageExportPdf({ takeExportPdf: take }, target, async () => {
    throw new Error('write failure')
  })
  await expect(result).rejects.toMatchObject({
    errors: [new Error('write failure'), new Error('cleanup failure')],
  })
  expect(take.mock.calls).toEqual([[target.pdfPath, true]])
})

it('consumes base64 once from a legacy host and preserves binary bytes across decoding boundaries', async () => {
  const data = Buffer.alloc(128 * 1024 + 1)
  for (let i = 0; i < data.length; i++) data[i] = i % 253
  const take = vi.fn(async () => ({ ok: true, base64: data.toString('base64') }))
  const result = await takeImageExportPdf(
    { takeExportPdf: take },
    { dir: target.dir, pdfPath: target.pdfPath },
    async () => true,
  )
  expect(result && Buffer.from(result).equals(data)).toBe(true)
  expect(take.mock.calls).toEqual([[target.pdfPath]])
})
