import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { DesktopBridge } from '../src/desktop'

function fakeBridge(overrides: Partial<DesktopBridge> = {}): DesktopBridge {
  return {
    version: 1,
    initialDocument: vi.fn(async () => null),
    pickDocument: vi.fn(async () => null),
    saveDocument: vi.fn(async (r) => ({
      ok: true as const,
      id: r.id ?? '/new.docx',
      name: r.name,
    })),
    exportFile: vi.fn(async (r) => ({ ok: true as const, id: `/out/${r.name}`, name: r.name })),
    userName: vi.fn(async () => 'ada'),
    ...overrides,
  }
}

beforeEach(() => vi.resetModules())
afterEach(() => {
  delete window.genofficeDesktop
  localStorage.clear()
})

describe('the desktop host', () => {
  it('is installed when the desktop app’s bridge is present, ahead of any page config', async () => {
    window.genofficeDesktop = fakeBridge()
    window.GENOFFICE_HOST = { kind: 'foundry' } as never
    const { installPageHost } = await import('../src/boot')
    const { getHost } = await import('../src/index')
    expect(installPageHost()).toBe('desktop')
    expect(getHost().kind).toBe('desktop')
    delete window.GENOFFICE_HOST
  })

  it('ignores a bridge of another version', async () => {
    window.genofficeDesktop = { ...fakeBridge(), version: 2 } as unknown as DesktopBridge
    const { installPageHost } = await import('../src/boot')
    expect(installPageHost()).toBe('local')
  })

  it('passes documents through the bridge unchanged', async () => {
    const doc = { id: '/a/Report.docx', name: 'Report.docx', bytes: new Uint8Array([1, 2]) }
    const bridge = fakeBridge({ initialDocument: vi.fn(async () => doc) })
    const { createDesktopHost } = await import('../src/desktop')
    const host = createDesktopHost(bridge)
    expect(await host.initialDocument('docs')).toBe(doc)
    expect(bridge.initialDocument).toHaveBeenCalledWith('docs')

    const request = {
      id: '/a/Report.docx',
      name: 'Report.docx',
      bytes: new Uint8Array([3]),
      mime: 'application/octet-stream',
      mode: 'save' as const,
    }
    expect(await host.saveDocument(request)).toEqual({
      ok: true,
      id: '/a/Report.docx',
      name: 'Report.docx',
    })
    expect(bridge.saveDocument).toHaveBeenCalledWith(request)
  })

  it('hands exports over as bytes, since a Blob cannot cross the bridge', async () => {
    const bridge = fakeBridge()
    const { createDesktopHost } = await import('../src/desktop')
    const host = createDesktopHost(bridge)
    await host.exportFile({
      name: 'a.pdf',
      bytes: new Blob([new Uint8Array([7, 8])]),
      mime: 'application/pdf',
    })
    const sent = vi.mocked(bridge.exportFile).mock.calls[0]![0]
    expect(sent.bytes).toBeInstanceOf(Uint8Array)
    expect([...sent.bytes]).toEqual([7, 8])
  })

  it('names the author: the editor’s setting first, then the account', async () => {
    const { createDesktopHost } = await import('../src/desktop')
    const host = createDesktopHost(fakeBridge())
    expect(await host.userName()).toBe('ada')
    host.prefs.set('authorName', 'Grace')
    expect(await host.userName()).toBe('Grace')
  })
})
