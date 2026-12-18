import { buildBlankDocx } from '@genoffice/docx-engine'
import { afterEach, expect, it, vi } from 'vitest'
import { prepareQueuedDocxOpen } from '../src/renderer/queued-docx-open'

afterEach(() => vi.unstubAllGlobals())

it('uses the one-shot file bytes for the queued tab and completes the existing parse', async () => {
  const bytes = await buildBlankDocx()
  const fetch = vi.fn(async () => ({
    ok: true,
    arrayBuffer: async () => bytes.buffer,
  }))
  vi.stubGlobal('fetch', fetch)
  const result = {
    path: '/queued.docx',
    name: 'queued.docx',
    dataUrl: 'genoffice-docx-media://bytes/queued',
    hash: 'queued-document',
  }
  const queued = await prepareQueuedDocxOpen({
    consumeQueuedTabOpenDocx: async () => ({ result }),
  })
  expect(queued?.result).toBe(result)
  expect(fetch).toHaveBeenCalledExactlyOnceWith(result.dataUrl)
  const complete = await queued?.begin
  const doc = await complete?.()
  expect(doc?.blocks.length).toBeGreaterThan(0)
  expect(doc?.internal.originalBytes.byteLength).toBe(bytes.byteLength)
  expect(fetch).toHaveBeenCalledTimes(1)
})

it('passes password requests and empty files through the regular open lifecycle', async () => {
  const fetch = vi.fn(async () => ({ ok: true, arrayBuffer: async () => new ArrayBuffer(0) }))
  vi.stubGlobal('fetch', fetch)
  const password = { path: '/locked.docx', name: 'locked.docx', needsPassword: true as const }
  await expect(
    prepareQueuedDocxOpen({ consumeQueuedTabOpenDocx: async () => ({ result: password }) }),
  ).resolves.toEqual({ result: password })
  expect(fetch).not.toHaveBeenCalled()

  const result = { path: '/empty.docx', name: 'empty.docx', dataUrl: 'bytes:empty', hash: '' }
  const queued = await prepareQueuedDocxOpen({
    consumeQueuedTabOpenDocx: async () => ({ result }),
  })
  expect(queued?.result).toBe(result)
  await expect(queued?.begin).resolves.toBeUndefined()
  expect(fetch).toHaveBeenCalledExactlyOnceWith(result.dataUrl)
})
