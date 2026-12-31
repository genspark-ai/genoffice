import { afterEach, describe, expect, it, vi } from 'vitest'
import { openPrinterPreferences, printerPreferencesArgs } from '../src/main/print-preferences'

afterEach(() => {
  vi.restoreAllMocks()
})

describe('Windows printing preferences (genoffice#3434)', () => {
  it('builds printui.dll arguments for the default or a named printer', () => {
    expect(printerPreferencesArgs()).toEqual(['printui.dll,PrintUIEntry', '/e'])
    expect(printerPreferencesArgs('  HP LaserJet  ')).toEqual([
      'printui.dll,PrintUIEntry',
      '/e',
      '/n',
      'HP LaserJet',
    ])
  })

  it('refuses printer names that could be read as switches or control input', () => {
    expect(printerPreferencesArgs('/e')).toBeNull()
    expect(printerPreferencesArgs('-n')).toBeNull()
    expect(printerPreferencesArgs('HP\r\n/e')).toBeNull()
    expect(printerPreferencesArgs('x'.repeat(257))).toBeNull()
  })

  it('spawns rundll32 detached on Windows only', async () => {
    const emit = vi.fn()
    const unref = vi.fn()
    const child = { once: emit, unref }
    const spawnFn = vi.fn(() => child) as never
    vi.spyOn(process, 'platform', 'get').mockReturnValue('win32')
    const promises = [
      openPrinterPreferences('HP LaserJet', spawnFn),
      openPrinterPreferences(undefined, spawnFn),
    ]
    expect(spawnFn).toHaveBeenCalledTimes(2)
    expect(spawnFn).toHaveBeenNthCalledWith(
      1,
      'rundll32.exe',
      ['printui.dll,PrintUIEntry', '/e', '/n', 'HP LaserJet'],
      { detached: true, stdio: 'ignore' },
    )
    for (const [event, handler] of emit.mock.calls) {
      if (event === 'spawn') (handler as () => void)()
    }
    expect(await Promise.all(promises)).toEqual([{ ok: true }, { ok: true }])
    expect(unref).toHaveBeenCalledTimes(2)
  })

  it('refuses to launch outside Windows or on a bad printer name', async () => {
    vi.spyOn(process, 'platform', 'get').mockReturnValue('darwin')
    expect((await openPrinterPreferences('HP')).ok).toBe(false)
    vi.spyOn(process, 'platform', 'get').mockReturnValue('win32')
    expect((await openPrinterPreferences('/e')).ok).toBe(false)
  })
})
