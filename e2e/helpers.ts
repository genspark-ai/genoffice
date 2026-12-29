/**
 * Shared launcher for Electron E2E tests.
 *
 * Each test boots the built shell (`apps/shell/out`) against a scratch
 * userData dir (via GENOFFICE_USER_DATA) so runs never touch real settings
 * and never collide with a running install's single-instance lock.
 * Build first: `npm run build:all`.
 */
import {
  _electron as electron,
  expect,
  type ElectronApplication,
  type Locator,
  type Page,
} from '@playwright/test'
import { execFileSync } from 'node:child_process'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { existsSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import { createServer } from 'node:net'

export const SHELL_DIR = resolve(__dirname, '../apps/shell')
export const ARTIFACTS_DIR = resolve(__dirname, 'artifacts')

const SHELL_MAIN = join(SHELL_DIR, 'out/main/index.js')

interface LaunchOptions {
  /** reuse a previous scratch dir to simulate a second launch */
  userDataDir?: string
  /** UI language override (GENOFFICE_LANG); defaults to English for stable assertions */
  lang?: string
  /** pre-seed app-settings.json with onboardingSeen=true to start at the home screen */
  onboardingSeen?: boolean
  /** extra app-settings.json keys (e.g. defaultSaveDir) written before launch */
  settings?: Record<string, unknown>
  /** subdir of e2e/artifacts to store this launch's video in */
  videoDir: string
  /** absolute document path passed as argv, opened in an editor tab on launch */
  openFile?: string
  /** extra environment variables for the launched app */
  env?: Record<string, string>
  /** Chromium switches, ahead of the app path (a forced device scale factor for one) */
  switches?: string[]
}

export interface LaunchedApp {
  app: ElectronApplication
  page: Page
  userDataDir: string
}

export async function launchShell(options: LaunchOptions): Promise<LaunchedApp> {
  if (!existsSync(SHELL_MAIN)) {
    throw new Error(`Missing build output at ${SHELL_MAIN} — run \`npm run build:all\` first`)
  }
  const userDataDir = options.userDataDir ?? (await mkdtemp(join(tmpdir(), 'genoffice-e2e-')))
  if (options.onboardingSeen || options.settings) {
    await writeFile(
      join(userDataDir, 'app-settings.json'),
      JSON.stringify({
        ...(options.onboardingSeen ? { onboardingSeen: true } : {}),
        ...options.settings,
      }),
    )
  }
  const require = createRequire(join(SHELL_DIR, 'package.json'))
  const executablePath = require('electron') as unknown as string
  // ELECTRON_RUN_AS_NODE (set by VS Code/CI hosts) would boot Electron as
  // plain Node with no windows — strip it so the app always starts as an app
  const { ELECTRON_RUN_AS_NODE: _electronRunAsNode, ...hostEnv } = process.env
  // Linux CI runners restrict unprivileged user namespaces (no usable SUID
  // sandbox) and run under xvfb without GPU — without these the window opens
  // but the renderer never loads. The suite drives trusted local builds only.
  // Switches go before the app path so Chromium is guaranteed to consume them
  // and they never leak into the argv the app parses for documents to open.
  const args: string[] = []
  if (process.platform === 'linux') args.push('--no-sandbox', '--disable-gpu')
  // Anything the app encrypts with safeStorage (the Markdown image host key)
  // must stay out of the real macOS keychain during a test run: a test build
  // would share the installed app's "Safe Storage" item and make macOS prompt.
  if (process.platform === 'darwin') args.push('--use-mock-keychain')
  if (options.switches) args.push(...options.switches)
  args.push(SHELL_DIR)
  if (options.openFile) args.push(options.openFile)
  const app = await electron.launch({
    executablePath,
    args,
    env: {
      ...hostEnv,
      GENOFFICE_USER_DATA: userDataDir,
      GENOFFICE_NO_SPARE_VIEW: '1',
      // e2e drives open-path channels with fixture paths that were never
      // picked or listed: production read/open checks key off this flag
      GENOFFICE_E2E: '1',
      GENOFFICE_LANG: options.lang ?? 'en',
      ...(options.env ?? {}),
      ...(process.platform === 'linux' ? { ELECTRON_DISABLE_SANDBOX: '1' } : {}),
    },
    // Playwright's Electron screencast wedges the page CDP session on Linux,
    // and since Playwright 1.62 on macOS too (page.url() stays empty, no
    // lifecycle events, evaluate hangs, so every spec times out at launch) —
    // record only where it works
    recordVideo:
      process.platform === 'linux' || process.platform === 'darwin'
        ? undefined
        : {
            dir: join(ARTIFACTS_DIR, options.videoDir),
            size: { width: 1280, height: 800 },
          },
  })
  holdEvaluations(app)
  const page = await app.firstWindow()
  await waitForDocumentReady(app, page)
  return { app, page, userDataDir }
}

interface Held {
  source: string
  arg: unknown
}

/**
 * The main process's inspector keeps the promise an evaluation resolves to
 * only weakly. A callback that returns a plain value gets one nobody else
 * holds, so a collection before the main process next runs its microtasks
 * (the call can land inside JavaScript that is still running) fails it with
 * "Resulting promise was garbage collected". Every `app.evaluate` therefore
 * returns a promise the main process holds until it has been read, settled
 * from a task of its own so that nothing runs between settling and reading.
 */
export function holdEvaluations(app: ElectronApplication): void {
  const evaluate = app.evaluate.bind(app) as (fn: unknown, arg?: unknown) => Promise<unknown>
  const held = (electron: unknown, { source, arg }: Held): Promise<unknown> => {
    const scope = globalThis as { __e2eHeldResults?: Set<Promise<unknown>> }
    const pending = (scope.__e2eHeldResults ??= new Set())
    const value: unknown = globalThis.eval(`(${source})`)(electron, arg)
    const result = new Promise<unknown>((resolve, reject) => {
      const later = (settle: (v: unknown) => void) => (v: unknown) => setImmediate(() => settle(v))
      Promise.resolve(value).then(later(resolve), later(reject))
    })
    pending.add(result)
    const release = (): unknown => setTimeout(() => pending.delete(result), 0)
    result.then(release, release)
    return result
  }
  app.evaluate = ((fn: unknown, arg?: unknown) =>
    typeof fn === 'function'
      ? evaluate(held, { source: String(fn), arg })
      : evaluate(fn, arg)) as typeof app.evaluate
}

/**
 * Playwright can attach to the Electron window mid-navigation and miss the
 * load lifecycle events entirely (Linux timing) — waitForLoadState then hangs
 * on a page that is actually loaded. Polling through evaluate uses the live
 * CDP session instead of the missed events.
 */
async function waitForDocumentReady(
  app: ElectronApplication,
  page: Page,
  timeoutMs = 30_000,
): Promise<void> {
  const deadline = Date.now() + timeoutMs
  while (Date.now() < deadline) {
    // the pre-navigation about:blank document also reports readyState complete
    const ready = await page
      .evaluate(() =>
        document.readyState !== 'loading' && window.location.href !== 'about:blank'
          ? document.readyState
          : null,
      )
      .catch(() => null)
    if (ready) return
    await new Promise((r) => setTimeout(r, 100))
  }
  // process list tells renderer-spawn failures apart from slow loads
  const diag = await app
    .evaluate(({ app: electronApp, BrowserWindow }) => ({
      processes: electronApp.getAppMetrics().map((m) => m.type),
      contents: BrowserWindow.getAllWindows().map((w) => w.webContents.getURL()),
    }))
    .catch((e) => String(e))
  throw new Error(`Shell window never loaded (url: ${page.url()}, diag: ${JSON.stringify(diag)})`)
}

/** The processes of a group as `ps` lists them, one per line; empty when it cannot tell. */
function processGroupListing(group: number): string {
  try {
    return execFileSync('ps', ['-eo', 'pid,ppid,pgid,stat,etime,args'], { encoding: 'utf8' })
      .split('\n')
      .filter((line) => line.trim().split(/\s+/)[2] === String(group))
      .map((line) => line.slice(0, 400))
      .join('\n')
  } catch {
    return ''
  }
}

/**
 * Close the app and return the recorded video path for the given page.
 *
 * Open editor tabs trigger a native Save/Don't Save/Cancel dialog on close,
 * which would block app.close() forever — stub the dialog to answer
 * "Don't Save" (button index 1) so shutdown stays unattended. If close still
 * hangs, force-kill the process after 20s and wait for close to finish.
 */
export async function closeAndSaveVideo(
  launched: LaunchedApp,
  name: string,
): Promise<string | undefined> {
  const video = launched.page.video()
  await launched.app
    .evaluate(({ dialog }) => {
      dialog.showMessageBox = (async () => ({
        response: 1,
        checkboxChecked: false,
      })) as typeof dialog.showMessageBox
    })
    .catch(() => {})
  const child = launched.app.process()
  const killTimer = setTimeout(() => {
    // SIGTERM can enter Electron's graceful quit path and leave it alive.
    // child.killed only means a signal was sent, not that the process exited.
    if (child.exitCode === null && child.signalCode === null) child.kill('SIGKILL')
  }, 20_000)
  // Playwright counts the app as closed only once every process holding its stdio pipes is gone.
  // On Linux, after a PDF export sent in parts, Electron quits with code 0 while another process
  // of its group keeps the pipes open, and Playwright then waits until worker teardown times out.
  // Once Electron has exited, the group gets five seconds and is then killed, as Playwright's own
  // kill does, so the app counts as closed. The SIGKILL fallback above covers a live process only.
  const exited = new Promise<void>((resolve) => {
    if (child.exitCode !== null || child.signalCode !== null) resolve()
    else child.once('exit', () => resolve())
  })
  const pause = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms))
  const closed = launched.app.close().then(() => true)
  try {
    const settled = await Promise.race([closed, exited.then(() => pause(5_000)).then(() => false)])
    if (!settled) {
      if (process.platform !== 'win32' && child.pid) {
        // name what outlived the app, so the log says which process to look at
        console.warn(`[e2e] ${name}: left in the app's process group after it exited:`)
        console.warn(processGroupListing(child.pid))
        try {
          process.kill(-child.pid, 'SIGKILL')
        } catch {
          // the group is already gone
        }
      }
      await Promise.race([closed, pause(5_000)])
    }
  } finally {
    clearTimeout(killTimer)
  }
  if (!video) return undefined
  const target = join(ARTIFACTS_DIR, 'videos', `${name}.webm`)
  try {
    await video.saveAs(target)
    return target
  } catch {
    return undefined
  }
}

export function screenshotPath(name: string): string {
  return join(ARTIFACTS_DIR, 'screenshots', `${name}.png`)
}

/**
 * Wait for a page whose URL contains `urlPart` (e.g. an editor WebContentsView).
 * Checks windows that already exist before listening, so it never races the
 * view being created between launch and the first waitForEvent call.
 */
export async function waitForPageWithUrl(
  app: ElectronApplication,
  urlPart: string,
  timeoutMs = 30_000,
): Promise<Page> {
  const deadline = Date.now() + timeoutMs
  for (;;) {
    for (const candidate of app.windows()) {
      if (candidate.url().includes(urlPart)) return candidate
      // page.url() stays empty when attach raced navigation; ask the document
      const href = await candidate.evaluate(() => window.location.href).catch(() => '')
      if (href.includes(urlPart)) return candidate
    }
    const remaining = deadline - Date.now()
    if (remaining <= 0) throw new Error(`No window with URL containing "${urlPart}"`)
    await app.waitForEvent('window', { timeout: Math.min(remaining, 1_000) }).catch(() => {})
  }
}

// Below the ephemeral range: an outbound connection could otherwise take the probed port before the app listens.
export async function freeMcpPort(): Promise<number> {
  for (let attempt = 0; attempt < 50; attempt++) {
    const port = 20000 + Math.floor(Math.random() * 12000)
    const free = await new Promise<boolean>((resolve) => {
      const server = createServer()
      server.once('error', () => resolve(false))
      server.listen(port, '127.0.0.1', () => server.close(() => resolve(true)))
    })
    if (free) return port
  }
  throw new Error('no free port found below the ephemeral range')
}

/**
 * Bring a ribbon control on screen. A narrow window folds its group into one button, a
 * frame or two after the tab opens, so where the control sits is asked until it holds.
 */
export async function revealInGroup(control: Locator, folded: Locator): Promise<void> {
  await expect(async () => {
    if (!(await control.isVisible()) && (await folded.getAttribute('aria-expanded')) !== 'true')
      await folded.click({ timeout: 1_000 })
    await control.page().waitForTimeout(100)
    expect(await control.isVisible()).toBe(true)
  }).toPass({ timeout: 15_000 })
}

/** The same for any control of the band: its own group is the one to open. Returns the control. */
export async function reveal(control: Locator): Promise<Locator> {
  const target = control.first()
  await revealInGroup(
    target,
    target.locator(
      'xpath=ancestor::*[@data-ribbon-group][1]/button[contains(@class,"rb-group-fold")]',
    ),
  )
  return target
}
