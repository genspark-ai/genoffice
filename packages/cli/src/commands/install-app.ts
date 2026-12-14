import { spawnSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import {
  chmodSync,
  copyFileSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { homedir, tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { createWriteStream } from 'node:fs'
import { Readable } from 'node:stream'
import { pipeline } from 'node:stream/promises'
import type { ReadableStream as WebReadableStream } from 'node:stream/web'
import { flagBool } from '../args'
import { installedApp, resolveInstallPlan, type InstallPlan } from '../update-feed'
import { installCliLink } from '../install'
import type { CommandContext, CommandDef } from '../registry'
import { CliError, EXIT } from '../result'

/**
 * Self-install: fetch the newest installer from the rolling feed and put the
 * app on this machine. Works with no app present — that is the whole point —
 * and never needs the GUI: macOS mounts the dmg and copies the bundle into
 * /Applications, Linux installs the deb (or places the AppImage), Windows runs
 * the NSIS installer silently. `--check` stops after the plan: the same
 * resolution an agent runs first to decide whether to install at all.
 */
export const appInstallCommand: CommandDef = {
  name: 'install',
  summary:
    'Install or upgrade the OneDesk app itself from the rolling update feed (works with no app installed yet).',
  usage: 'install [--check]',
  options: [
    {
      name: 'check',
      description: 'resolve the feed and report what install would do; download and write nothing',
    },
  ],
  async run(args, ctx) {
    const check = flagBool(args, 'check')
    const plan = await resolveInstallPlan({ env: ctx.env })
    const planDetail = {
      action: plan.action,
      latest_version: plan.latest_version,
      current_version: plan.current_version,
      install_url: plan.install_url,
      installer: plan.installer_name,
      feed_url: plan.feed_url,
      ...(plan.sha512 ? { sha512: plan.sha512 } : {}),
    }
    if (check) {
      return {
        summary:
          plan.action === 'already_current'
            ? `OneDesk ${plan.latest_version} is already installed at ${plan.installed_path ?? 'this machine'}`
            : plan.action === 'upgrade'
              ? `OneDesk would upgrade ${plan.current_version} → ${plan.latest_version} from ${plan.install_url}`
              : `OneDesk would install ${plan.latest_version} from ${plan.install_url}`,
        detail: { ...planDetail, mode: 'check' },
      }
    }
    if (plan.action === 'already_current') {
      return {
        summary: `already current: OneDesk ${plan.latest_version} at ${plan.installed_path ?? '/Applications/OneDesk.app'}`,
        detail: { ...planDetail, mode: 'install', installed: plan.installed_path },
      }
    }
    const download = await downloadInstaller(plan, ctx)
    try {
      const installedTo = installInstaller(download.file, ctx)
      const after = installedApp(process.platform, ctx.env)
      const link = linkFreshCli(installedTo)
      return {
        summary:
          plan.action === 'upgrade'
            ? `OneDesk upgraded to ${plan.latest_version} (${installedTo})`
            : `OneDesk ${plan.latest_version} installed at ${installedTo}`,
        detail: {
          ...planDetail,
          mode: 'install',
          installed: installedTo,
          installed_version: after.version ?? plan.latest_version,
          ...(link ? { cli_link: link } : {}),
        },
      }
    } finally {
      download.cleanup()
    }
  },
}

interface DownloadedInstaller {
  file: string
  cleanup: () => void
}

async function downloadInstaller(
  plan: InstallPlan,
  ctx: CommandContext,
): Promise<DownloadedInstaller> {
  const dir = mkdtempSync(join(tmpdir(), 'onedesk-install-'))
  const file = join(dir, plan.installer_name)
  ctx.log(`downloading ${plan.installer_name} …`)
  const res = await fetch(plan.install_url, { signal: AbortSignal.timeout(10 * 60 * 1000) })
  if (!res.ok || !res.body) {
    rmSync(dir, { recursive: true, force: true })
    throw new CliError(EXIT.app, `the feed answered HTTP ${res.status} for ${plan.install_url}`, {
      ...plan,
      install_url: plan.install_url,
    })
  }
  await pipeline(
    Readable.fromWeb(res.body as WebReadableStream<Uint8Array>),
    createWriteStream(file),
  )
  if (plan.sha512) {
    const actual = createHash('sha512').update(readFileSync(file)).digest('base64')
    if (actual !== plan.sha512) {
      rmSync(dir, { recursive: true, force: true })
      throw new CliError(EXIT.app, `the downloaded installer does not match the feed's sha512`, {
        install_url: plan.install_url,
        expected: plan.sha512,
      })
    }
  }
  const bytes = statSync(file).size
  ctx.log(`downloaded ${(bytes / 1024 / 1024).toFixed(1)} MB`)
  return { file, cleanup: () => rmSync(dir, { recursive: true, force: true }) }
}

function installInstaller(file: string, ctx: CommandContext): string {
  const platform = process.platform
  if (platform === 'darwin') return installMacDmg(file, ctx)
  if (platform === 'win32') return installWindowsExe(file, ctx)
  return installLinuxPackage(file, ctx)
}

/** Mount the dmg, copy the bundle where the user expects it, unmount, done. */
function installMacDmg(file: string, ctx: CommandContext): string {
  const attach = spawnSync('hdiutil', ['attach', file, '-nobrowse', '-plist'], {
    encoding: 'utf-8',
    timeout: 5 * 60 * 1000,
  })
  if (attach.status !== 0) {
    throw new CliError(EXIT.app, `hdiutil could not mount the dmg`, { dmg: file })
  }
  const mount = /<string>(\/Volumes\/[^<]+)<\/string>/.exec(attach.stdout ?? '')?.[1]
  if (!mount) {
    throw new CliError(EXIT.app, `the dmg mounted but carries no volume`, { dmg: file })
  }
  try {
    const bundle = join(mount, 'OneDesk.app')
    if (!existsSync(bundle)) {
      throw new CliError(EXIT.app, `the dmg carries no OneDesk.app`, { mount, dmg: file })
    }
    let target = '/Applications'
    if (!writable(target)) {
      target = join(homedir(), 'Applications')
      mkdirSync(target, { recursive: true })
    }
    const dest = join(target, 'OneDesk.app')
    // ditto preserves bundle metadata and overwrites the destination in place
    const copy = spawnSync('ditto', [bundle, dest], { timeout: 10 * 60 * 1000 })
    if (copy.status !== 0) {
      throw new CliError(EXIT.app, `copying OneDesk.app to ${target} failed`, { target })
    }
    ctx.log(`OneDesk.app is in ${target}`)
    return dest
  } finally {
    spawnSync('hdiutil', ['detach', mount, '-quiet'], { timeout: 60_000 })
  }
}

function installWindowsExe(file: string, ctx: CommandContext): string {
  // NSIS silent install: user scope by default, no prompts
  const r = spawnSync(file, ['/S'], { windowsHide: true, timeout: 10 * 60 * 1000 })
  if (r.status !== 0) {
    throw new CliError(EXIT.app, `the installer exited ${r.status}`, { installer: file })
  }
  const dir = join(process.env.LOCALAPPDATA ?? '', 'Programs', 'OneDesk')
  ctx.log(`OneDesk installed under ${dir}`)
  return dir
}

function installLinuxPackage(file: string, ctx: CommandContext): string {
  if (file.endsWith('.deb')) {
    const r = spawnSync('dpkg', ['-i', file], { timeout: 5 * 60 * 1000 })
    if (r.status !== 0) {
      // missing dependencies: let apt resolve them from the local file
      const fix = spawnSync(
        'sh',
        ['-c', `apt-get install -y ./$(printf '%s' "${file}" | sed 's:.*/::')`],
        {
          timeout: 5 * 60 * 1000,
        },
      )
      if (fix.status !== 0) {
        throw new CliError(EXIT.app, `dpkg and apt-get both failed; run: sudo dpkg -i ${file}`, {
          deb: file,
        })
      }
    }
    return '/usr/bin/onedesk'
  }
  // AppImage: a writable system bin first, the user's own bin as fallback
  const name = 'OneDesk.AppImage'
  chmodSync(file, 0o755)
  for (const dir of [
    writable('/usr/local/bin') ? '/usr/local/bin' : '',
    join(homedir(), '.local', 'bin'),
  ]) {
    if (!dir) continue
    if (!existsSync(dir)) mkdirSync(dir, { recursive: true })
    const dest = join(dir, name)
    try {
      copyFileSync(file, dest)
      chmodSync(dest, 0o755)
      ctx.log(`AppImage placed at ${dest}; the first launch links onedesk into /usr/local/bin`)
      return dest
    } catch {}
  }
  throw new CliError(EXIT.app, `no writable directory for the AppImage`, { appimage: file })
}

/** A directory that exists and takes a write: a probe dotfile, create + unlink. */
function writable(dir: string): boolean {
  if (!existsSync(dir)) return false
  try {
    const probe = join(dir, `.onedesk-write-${process.pid}`)
    writeFileSync(probe, '')
    rmSync(probe, { force: true })
    return true
  } catch {
    return false
  }
}

/**
 * Best effort: expose the launcher the freshly installed app ships, the same
 * symlink `install-cli` (and install.sh) set up. A failure here is a note, not
 * an install failure — the app retries on every launch.
 */
function linkFreshCli(installedTo: string): { status: string; location?: string } | null {
  const candidates = [
    join(installedTo, 'Contents', 'Resources', 'cli', 'onedesk'),
    join(installedTo, 'resources', 'cli', 'onedesk'),
    join(dirname(installedTo), 'resources', 'cli', 'onedesk'),
  ]
  const launcher = candidates.find((p) => existsSync(p))
  if (!launcher) return null
  try {
    const r = installCliLink({ launcher })
    return { status: r.status, ...(r.location ? { location: r.location } : {}) }
  } catch {
    return null
  }
}
