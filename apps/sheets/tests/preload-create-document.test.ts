import { beforeEach, describe, expect, it, vi } from 'vitest'

import type { DesktopApi } from '../src/shared/desktop-api'
import { IPC_CHANNELS } from '../src/shared/ipc-channels'

/**
 * The preload guard on create_document must accept every type the main-process
 * schema and the AI tool advertise, or the request dies in the bridge with
 * "Invalid create-document request." before it ever reaches the creator.
 */

const { exposed, invoke } = vi.hoisted(() => ({
  exposed: new Map<string, unknown>(),
  invoke: vi.fn(),
}))

vi.mock('electron', () => ({
  contextBridge: {
    exposeInMainWorld: (key: string, value: unknown) => exposed.set(key, value),
  },
  ipcRenderer: { invoke, send: vi.fn(), on: vi.fn(), removeListener: vi.fn() },
  webFrame: {},
  webUtils: {},
}))
vi.mock('@genoffice/electron-utils/drop-open', () => ({ installDropOpenBridge: () => {} }))

import '../src/preload/index'

const api = () => exposed.get('desktopApi') as DesktopApi

describe('desktopApi.createDocument', () => {
  beforeEach(() => {
    invoke.mockReset()
  })

  it('forwards a standalone HTML page to the main process', async () => {
    invoke.mockResolvedValue({ ok: true, path: '/tmp/Page.html' })
    const request = {
      type: 'html' as const,
      title: 'Page',
      content: '<html><body><h1>Test</h1></body></html>',
    }

    await expect(api().createDocument(request)).resolves.toEqual({
      ok: true,
      path: '/tmp/Page.html',
    })
    expect(invoke).toHaveBeenCalledWith(IPC_CHANNELS.createDocument, request)
  })

  it('still rejects unknown types and oversized HTML before the main process', async () => {
    for (const bad of [
      { type: 'pptx', title: 'Deck', content: 'x' },
      { type: 'html', title: 'Page', content: 'x'.repeat(2_000_001) },
      { type: 'html', title: '', content: '<p>x</p>' },
    ]) {
      await expect(api().createDocument(bad as never)).rejects.toThrow(
        'Invalid create-document request.',
      )
    }
    expect(invoke).not.toHaveBeenCalled()
  })
})
