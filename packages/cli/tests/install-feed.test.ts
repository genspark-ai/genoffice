import { describe, expect, it } from 'vitest'
import {
  assetBasename,
  compareVersions,
  installerUrl,
  parseUpdateFeed,
  pickInstaller,
  resolveInstallPlan,
  DEFAULT_FEED_BASE,
  feedBaseUrl,
} from '../src/update-feed'

const MAC_YML = `version: 0.14.626
files:
  - url: OneDesk-0.14.626-mac.zip
    sha512: 5AtiOQoKHC8yUQlap5QJY10u5cRrNMNELyg272igR8TwrJ0yO8En0NFD7LSTpJCeIjnN5ZidllXNwT/oCuafjg==
    size: 217340339
  - url: OneDesk-0.14.626-arm64-mac.zip
    sha512: bFoUAnsdVF3vPuq9kE0bH7/wKZoyKz3+9TD3QH0DAyeDg0LfI8n4oNZ49xfEbfsojYnDyydC2H7ugJsNSn1dkg==
    size: 213166869
  - url: OneDesk-0.14.626.dmg
    sha512: ymOADXc/qiURjsdwpFAndjbFlGj4cesUA7hp2OBQDwMJFCz8BII2j4h9zh3FzCJsT/omy4C7Mc0moRmvhQGcIw==
    size: 215611399
  - url: OneDesk-0.14.626-arm64.dmg
    sha512: 00NeGDqwYiGXsi6gTpVkxEu/AvI9KFoqNXTgG9lJMCenX7yfB0tsHXR3Av+az/bGSMbJ2pVgD+t9EgOVFDlCUg==
    size: 211492879
path: OneDesk-0.14.626-mac.zip
sha512: 5AtiOQoKHC8yUQlap5QJY10u5cRrNMNELyg272igR8TwrJ0yO8En0NFD7LSTpJCeIjnN5ZidllXNwT/oCuafjg==
releaseDate: '2026-12-14T05:33:50.154Z'
`

const WIN_YML = `version: 0.14.626
files:
  - url: OneDesk Setup 0.14.626.exe
    sha512: LAFS0ZBl7qOZJEGCpWhpag+aiHLkdbJ4ouKUvD72yN6XD+YfnjwoFEugee70ZbT2NDeK4ynji34Vo+kvr98nKQ==
    size: 172699217
path: OneDesk Setup 0.14.626.exe
releaseDate: '2026-12-14T05:27:50.611Z'
`

describe('parseUpdateFeed', () => {
  it('reads the electron-builder channel shape', () => {
    const channel = parseUpdateFeed(MAC_YML)
    expect(channel?.version).toBe('0.14.626')
    expect(channel?.assets.map((a) => assetBasename(a.url))).toEqual([
      'OneDesk-0.14.626-mac.zip',
      'OneDesk-0.14.626-arm64-mac.zip',
      'OneDesk-0.14.626.dmg',
      'OneDesk-0.14.626-arm64.dmg',
    ])
    expect(channel?.assets[0]?.sha512?.startsWith('5AtiOQ')).toBe(true)
    expect(channel?.assets[0]?.size).toBe(217340339)
    // the top-level path:/sha512: after the list must not join the assets
    expect(channel?.assets).toHaveLength(4)
  })

  it('handles a Windows file name with spaces', () => {
    const channel = parseUpdateFeed(WIN_YML)
    expect(channel?.assets.map((a) => assetBasename(a.url))).toEqual(['OneDesk Setup 0.14.626.exe'])
  })

  it('returns null for an empty or foreign feed file', () => {
    expect(parseUpdateFeed('')).toBeNull()
    expect(parseUpdateFeed('releaseDate: now')).toBeNull()
  })
})

describe('pickInstaller', () => {
  const channel = parseUpdateFeed(MAC_YML)!

  it('picks the arch-matched dmg on macOS', () => {
    expect(pickInstaller(channel, 'darwin', 'arm64')?.url).toContain('-arm64.dmg')
    expect(pickInstaller(channel, 'darwin', 'x64')?.url).toMatch(/OneDesk-0\.14\.626\.dmg$/)
  })

  it('falls back to the other arch when the matched one is not served', () => {
    const x64Only = parseUpdateFeed(
      'version: 1.0.0\nfiles:\n  - url: OneDesk-1.0.0.dmg\n    sha512: x\n',
    )!
    expect(pickInstaller(x64Only, 'darwin', 'arm64')?.url).toBe('OneDesk-1.0.0.dmg')
  })

  it('picks the NSIS exe on Windows and the deb on Linux', () => {
    expect(pickInstaller(parseUpdateFeed(WIN_YML)!, 'win32', 'x64')?.url).toContain('OneDesk Setup')
    const linux = parseUpdateFeed(
      'version: 1.0.0\nfiles:\n  - url: OneDesk-1.0.0.AppImage\n    sha512: a\n  - url: onedesk_1.0.0_amd64.deb\n    sha512: b\n',
    )!
    expect(pickInstaller(linux, 'linux', 'x64')?.url).toBe('onedesk_1.0.0_amd64.deb')
    expect(pickInstaller(linux, 'linux', 'x64', { APPIMAGE: '/x' })?.url).toContain('AppImage')
  })
})

describe('installerUrl and feedBaseUrl', () => {
  it('keeps the feed path static — AtomGit does not take a query string', () => {
    expect(feedBaseUrl({})).toBe(DEFAULT_FEED_BASE)
    expect(feedBaseUrl({ ONEDESK_FEED_URL: 'https://mirror.example/feed/' })).toBe(
      'https://mirror.example/feed',
    )
    const url = installerUrl(DEFAULT_FEED_BASE, { url: 'OneDesk Setup 0.14.626.exe' })
    expect(url).toBe(
      'https://atomgit.com/futuremeng/OneDesk/releases/download/latest/OneDesk%20Setup%200.14.626.exe',
    )
    expect(url).not.toContain('?')
  })

  it('passes an absolute served URL through', () => {
    expect(installerUrl('https://x/', { url: 'https://cdn.example/OneDesk.dmg' })).toBe(
      'https://cdn.example/OneDesk.dmg',
    )
  })
})

describe('compareVersions', () => {
  it('orders numeric dot segments', () => {
    expect(compareVersions('0.14.3', '0.14.626')).toBeLessThan(0)
    expect(compareVersions('0.14.626', '0.14.626')).toBe(0)
    expect(compareVersions('0.14.627', '0.14.626')).toBeGreaterThan(0)
    expect(compareVersions('0.14.9', '0.14.10')).toBeLessThan(0)
    expect(compareVersions('1.2', '1.2.0')).toBe(0)
  })
})

describe('resolveInstallPlan', () => {
  const fetchFeed = () => Promise.resolve(MAC_YML)

  it('reports already_current when the installed bundle matches the feed', async () => {
    const plan = await resolveInstallPlan({
      platform: 'darwin',
      arch: 'arm64',
      env: {},
      fetchFeed,
      installed: { version: '0.14.626', path: '/Applications/OneDesk.app' },
    })
    expect(plan.action).toBe('already_current')
    expect(plan.current_version).toBe('0.14.626')
    expect(plan.latest_version).toBe('0.14.626')
    expect(plan.install_url).toContain('arm64.dmg')
    expect(plan.feed_url).toBe(`${DEFAULT_FEED_BASE}/latest-mac.yml`)
  })

  it('reports upgrade for an older install and install for none', async () => {
    const older = await resolveInstallPlan({
      platform: 'darwin',
      arch: 'x64',
      env: {},
      fetchFeed,
      installed: { version: '0.14.3', path: '/Applications/OneDesk.app' },
    })
    expect(older.action).toBe('upgrade')
    const fresh = await resolveInstallPlan({
      platform: 'darwin',
      arch: 'x64',
      env: {},
      fetchFeed,
      installed: { version: null, path: null },
    })
    expect(fresh.action).toBe('install')
    expect(fresh.install_url).toMatch(/OneDesk-0\.14\.626\.dmg$/)
  })

  it('throws when the feed carries nothing usable', async () => {
    await expect(
      resolveInstallPlan({
        platform: 'darwin',
        arch: 'arm64',
        env: {},
        fetchFeed: () => Promise.resolve('version: 1.0.0\nfiles: []\n'),
        installed: { version: null, path: null },
      }),
    ).rejects.toThrow(/no installer|no version/)
  })
})
