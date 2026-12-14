import { existsSync, readFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { join } from 'node:path'
import { spawnSync } from 'node:child_process'

/**
 * The rolling update feed, read without Electron: the same channel files
 * electron-updater consumes (latest-mac.yml / latest.yml / latest-linux.yml on
 * the AtomGit `latest` release) resolve to the newest version and its
 * installer, so `onedesk install` and `scripts/../packaging/install.sh` can
 * fetch the app on a machine that has none. The channel YAML is electron-
 * builder's fixed shape — a `version:` line and a `files:` list of
 * `{url, sha512, size}` entries — parsed here without a YAML dependency.
 *
 * AtomGit serves these from a static path that does not accept a query
 * string, so nothing appends `?noCache` or similar to a feed URL.
 */

export interface FeedAsset {
  /** as served: may be a bare file name or an absolute URL */
  url: string
  sha512?: string
  size?: number
}

export interface FeedChannel {
  version: string
  assets: FeedAsset[]
}

export const DEFAULT_FEED_BASE = 'https://atomgit.com/futuremeng/OneDesk/releases/download/latest'

/** The feed base a machine reads: `$ONEDESK_FEED_URL` overrides the AtomGit default (mirror self-hosts). */
export function feedBaseUrl(env: NodeJS.ProcessEnv): string {
  return (env.ONEDESK_FEED_URL || DEFAULT_FEED_BASE).replace(/\/+$/, '')
}

/** The channel file name per platform, as electron-builder names it. */
export function channelFileName(platform: NodeJS.Platform): string {
  if (platform === 'darwin') return 'latest-mac.yml'
  if (platform === 'win32') return 'latest.yml'
  return 'latest-linux.yml'
}

/** Parse one channel file; null when it carries no `version:` (empty or foreign). */
export function parseUpdateFeed(yml: string): FeedChannel | null {
  const lines = yml.split(/\r?\n/)
  let version: string | null = null
  const assets: FeedAsset[] = []
  let inFiles = false
  let current: FeedAsset | null = null
  for (const line of lines) {
    const topVersion = /^version:\s*(\S+)\s*$/.exec(line)
    if (topVersion && version === null) {
      version = topVersion[1]!
      continue
    }
    if (/^files:\s*$/.test(line)) {
      inFiles = true
      continue
    }
    if (inFiles) {
      const entry = /^\s*-\s*url:\s*(.+?)\s*$/.exec(line)
      if (entry) {
        current = { url: entry[1]! }
        assets.push(current)
        continue
      }
      if (current) {
        const sha = /^\s+sha512:\s*(\S+)\s*$/.exec(line)
        if (sha) {
          current.sha512 = sha[1]
          continue
        }
        const size = /^\s+size:\s*(\d+)\s*$/.exec(line)
        if (size) {
          current.size = Number(size[1])
          continue
        }
      }
      // a top-level key ends the files list
      if (/^\S/.test(line)) {
        inFiles = false
        current = null
      }
    }
  }
  if (!version || assets.length === 0) return null
  return { version, assets }
}

/** The basename a served url refers to, whether it is a plain name or an absolute URL. */
export function assetBasename(url: string): string {
  try {
    const pathname = new URL(url, 'https://feed.invalid/').pathname
    return decodeURIComponent(pathname.slice(pathname.lastIndexOf('/') + 1))
  } catch {
    return url
  }
}

/**
 * The installer this machine installs from, mirroring the app's own updater
 * pick: macOS the dmg matching process.arch, Windows the NSIS exe, Linux the
 * package the running install upgrades to (deb for a deb install, else
 * AppImage; a fresh machine gets the deb — it registers the binary — falling
 * back to the AppImage when no deb is served).
 */
export function pickInstaller(
  channel: FeedChannel,
  platform: NodeJS.Platform,
  arch: string,
  env: NodeJS.ProcessEnv = {},
): FeedAsset | null {
  const names = channel.assets.map((a) => assetBasename(a.url))
  const pick = (match: (name: string) => boolean): FeedAsset | null => {
    const i = names.findIndex(match)
    return i === -1 ? null : channel.assets[i]!
  }
  let chosen: FeedAsset | null
  if (platform === 'darwin') {
    const arm = pick((n) => n.endsWith('-arm64.dmg')) ?? pick((n) => n.endsWith('-universal.dmg'))
    const x64 = pick((n) => n.endsWith('.dmg') && !/-(arm64|universal)\.dmg$/.test(n))
    chosen = arch === 'arm64' ? (arm ?? x64) : (x64 ?? arm)
  } else if (platform === 'win32') {
    const arm = pick((n) => n.endsWith('-arm64.exe'))
    const x64 = pick((n) => n.endsWith('.exe') && !n.endsWith('-arm64.exe'))
    chosen = arch === 'arm64' ? (arm ?? x64) : (x64 ?? arm)
  } else {
    const extension = env.APPIMAGE ? '.AppImage' : '.deb'
    chosen = pick((n) => n.endsWith(extension)) ?? pick((n) => n.endsWith('.AppImage')) ?? null
  }
  return chosen
}

/** The absolute download URL for a served asset, rebuilt against the feed base (no query string). */
export function installerUrl(base: string, asset: FeedAsset): string {
  const name = assetBasename(asset.url)
  if (/^https?:\/\//.test(asset.url)) return asset.url
  return `${base}/${encodeURIComponent(name)}`
}

/** Numeric dot-segment version compare: <0 a<b, 0 equal, >0 a>b. Suffixes compare as text. */
export function compareVersions(a: string, b: string): number {
  const pa = a.split('.')
  const pb = b.split('.')
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const na = parseInt(pa[i] ?? '0', 10)
    const nb = parseInt(pb[i] ?? '0', 10)
    if (Number.isNaN(na) || Number.isNaN(nb)) {
      const cmp = (pa[i] ?? '').localeCompare(pb[i] ?? '')
      if (cmp !== 0) return cmp
      continue
    }
    if (na !== nb) return na - nb
  }
  return 0
}

export interface InstalledApp {
  /** null when the app is not installed or its version cannot be read */
  version: string | null
  /** the bundle / install directory the version was read from, when known */
  path: string | null
}

/**
 * What is installed on this machine, per platform: macOS the CFBundleShort-
 * VersionString of the app bundle (both usual locations), Linux the dpkg
 * version of the onedesk package, Windows the exe's ProductVersion. Best
 * effort everywhere — a machine that cannot answer reports null and the
 * install path treats it as "fresh".
 */
export function installedApp(
  platform: NodeJS.Platform = process.platform,
  env: NodeJS.ProcessEnv = process.env,
  deps: {
    exists?: (path: string) => boolean
    readPlistVersion?: (bundle: string) => string | null
    run?: (command: string, args: string[]) => { status: number; stdout: string }
  } = {},
): InstalledApp {
  const exists = deps.exists ?? existsSync
  if (platform === 'darwin') {
    const home = env.HOME || homedir()
    for (const bundle of ['/Applications/OneDesk.app', join(home, 'Applications', 'OneDesk.app')]) {
      if (!exists(join(bundle, 'Contents', 'Info.plist'))) continue
      const version = (deps.readPlistVersion ?? readPlistVersion)(bundle)
      return { version, path: bundle }
    }
    return { version: null, path: null }
  }
  if (platform === 'linux') {
    const run = deps.run ?? runCommand
    const r = run('dpkg-query', ['-W', '-f', '${Version}', 'onedesk'])
    if (r.status === 0 && r.stdout.trim())
      return { version: r.stdout.trim(), path: '/usr/bin/onedesk' }
    const appImage = join(env.HOME || homedir(), '.local', 'bin', 'OneDesk.AppImage')
    if (exists('/opt/OneDesk/onedesk') || exists(appImage)) return { version: null, path: null }
    return { version: null, path: null }
  }
  const run = deps.run ?? runCommand
  const localAppData = env.LOCALAPPDATA
  const programFiles = env.ProgramFiles
  for (const dir of [
    localAppData ? join(localAppData, 'Programs', 'OneDesk') : '',
    programFiles ? join(programFiles, 'OneDesk') : '',
  ].filter(Boolean)) {
    const exe = join(dir, 'OneDesk.exe')
    if (!exists(exe)) continue
    const r = run('powershell.exe', [
      '-NoProfile',
      '-NonInteractive',
      '-Command',
      `(Get-Item '${exe.replace(/'/g, "''")}').VersionInfo.ProductVersion`,
    ])
    const version = r.status === 0 ? r.stdout.trim() : ''
    return { version: version || null, path: dir }
  }
  return { version: null, path: null }
}

function readPlistVersion(bundle: string): string | null {
  try {
    const plist = readFileSync(join(bundle, 'Contents', 'Info.plist'), 'utf-8')
    const m = /<key>CFBundleShortVersionString<\/key>\s*<string>([^<]+)<\/string>/.exec(plist)
    return m ? m[1]! : null
  } catch {
    return null
  }
}

function runCommand(command: string, args: string[]): { status: number; stdout: string } {
  const r = spawnSync(command, args, { encoding: 'utf-8', windowsHide: true, timeout: 15_000 })
  return { status: r.status ?? 1, stdout: r.stdout ?? '' }
}

export type InstallAction = 'install' | 'upgrade' | 'already_current'

export interface InstallPlan {
  action: InstallAction
  latest_version: string
  current_version: string | null
  /** the channel file the plan came from */
  feed_url: string
  /** the absolute installer URL for this machine's architecture */
  install_url: string
  installer_name: string
  sha512?: string
  /** the app bundle / install location the version was read from */
  installed_path: string | null
}

export interface PlanOptions {
  platform?: NodeJS.Platform
  arch?: string
  env?: NodeJS.ProcessEnv
  /** test seam: the channel file bytes */
  fetchFeed?: (url: string) => Promise<string>
  /** test seam: what is installed here */
  installed?: InstalledApp
}

/** Resolve feed + installed state into what `onedesk install` will do, without touching the disk. */
export async function resolveInstallPlan(opts: PlanOptions = {}): Promise<InstallPlan> {
  const platform = opts.platform ?? process.platform
  const arch = opts.arch ?? process.arch
  const env = opts.env ?? process.env
  const base = feedBaseUrl(env)
  const channelName = channelFileName(platform)
  const feedUrl = `${base}/${channelName}`
  const fetchFeed = opts.fetchFeed ?? fetchFeedText
  const yml = await fetchFeed(feedUrl)
  const channel = parseUpdateFeed(yml)
  if (!channel) {
    throw new Error(`the update feed at ${feedUrl} carries no version`)
  }
  const asset = pickInstaller(channel, platform, arch, env)
  if (!asset) {
    throw new Error(`the update feed for ${channelName} lists no installer for this machine`)
  }
  const current = opts.installed ?? installedApp(platform, env)
  const action: InstallAction =
    current.version === null
      ? 'install'
      : compareVersions(current.version, channel.version) === 0
        ? 'already_current'
        : compareVersions(current.version, channel.version) < 0
          ? 'upgrade'
          : 'upgrade' // a newer-than-feed local build still "installs" the feed's; same path, no skip
  return {
    action,
    latest_version: channel.version,
    current_version: current.version,
    feed_url: feedUrl,
    install_url: installerUrl(base, asset),
    installer_name: assetBasename(asset.url),
    ...(asset.sha512 ? { sha512: asset.sha512 } : {}),
    installed_path: current.path,
  }
}

/** GET one feed file as text; feeds are static and small, a slow mirror is a failed install. */
export function fetchFeedText(url: string, timeoutMs = 20_000): Promise<string> {
  return fetch(url, { signal: AbortSignal.timeout(timeoutMs) }).then((res) => {
    if (!res.ok) throw new Error(`GET ${url} answered HTTP ${res.status}`)
    return res.text()
  })
}
