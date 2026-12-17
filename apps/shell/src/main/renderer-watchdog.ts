import { app, dialog, webContents } from 'electron'
import type { BrowserWindow, ProcessMetric, WebContents } from 'electron'
import { writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { processFootprintMB } from './process-footprint'

/**
 * Renderer resource watchdog. A document renderer that keeps a core busy or
 * grows past a couple of gigabytes for minutes on end (a long open paginating
 * chunk by chunk in a background tab, a runaway layout loop) used to go
 * unnoticed until the machine swapped: nothing in the main process looked at
 * renderer CPU or memory, and the `unresponsive` event never fires for a
 * renderer that still answers input. This samples `app.getAppMetrics()`,
 * records diagnostics (metrics plus a short CPU profile of the hot renderer)
 * under userData when a renderer stays hot, and offers to close the document.
 *
 * Chromium puts every same-origin document in one renderer process, so a
 * sheets process usually hosts several tabs and `getAppMetrics()` reports
 * their sum. That sum is the only figure there is: a renderer has one main
 * thread and one heap, and when either is exhausted every document on it
 * freezes whichever tab caused it. The limits are therefore judged on the
 * process as a whole. What the prompt must not do is charge that total to
 * whichever document comes first: when a renderer hosts more than one
 * document, the prompt says how many share it, quotes the process total, and
 * offers to close each of them instead of naming one.
 */
export interface WatchdogDocumentInfo {
  kind: string
  title: string
  filePath?: string
}

export type WatchdogStringKey =
  | 'watchdogTitle'
  | 'watchdogBody'
  | 'watchdogSharedTitle'
  | 'watchdogSharedBody'
  | 'watchdogWait'
  | 'watchdogClose'
  | 'watchdogCloseNamed'
  | 'watchdogIgnore'

export interface RendererWatchdogOptions {
  /** the document a renderer shows; null for chrome (Home) renderers, which are logged but never prompted */
  describe: (wc: WebContents) => WatchdogDocumentInfo | null
  parentWindow: (wc: WebContents) => BrowserWindow | null
  /** close through the regular close path (save prompt included) */
  closeDocument: (wc: WebContents) => Promise<void> | void
  t: (key: WatchdogStringKey, params?: Record<string, string | number>) => string
  sampleMs?: number
  /** memory limit for the renderer process, which every document on it shares */
  memoryLimitMB?: number
  /** one-core percent for the renderer process, which every document on it shares */
  cpuLimitPercent?: number
  /** consecutive hot samples before the renderer is reported */
  hotSamplesBeforeReport?: number
  /** minimum gap between two reports of the same renderer */
  reportCooldownMs?: number
  /** duration of the CPU profile captured with a report (0 disables) */
  profileMs?: number
}

const DEFAULTS = {
  sampleMs: 30_000,
  memoryLimitMB: 1536,
  cpuLimitPercent: 90,
  hotSamplesBeforeReport: 10,
  reportCooldownMs: 15 * 60_000,
  profileMs: 5_000,
}

/**
 * A big-but-stable document re-prompted on every cooldown forever (field
 * report: a large CSV sitting at ~1.9 GB redrew the dialog every quarter
 * hour). After the first prompt, a memory-triggered report repeats only when
 * the renderer has grown this much past the memory at the previous prompt;
 * a CPU-triggered report (an actively burning core) still repeats on every
 * cooldown.
 */
const MEMORY_REPROMPT_GROWTH = 1.25

interface RendererState {
  hot: number
  reportedAt: number
  prompting: boolean
  /** user chose "don't remind again" for this renderer */
  ignored: boolean
  /** memory at the previous prompt; gates memory-only re-prompts */
  promptedMemoryMB?: number
  /** cumulative CPU seconds at the previous sample (absent on the first) */
  cpuSeconds?: number
  sampledAt?: number
}

/** one document hosted by a renderer: what the prompt lists and can close */
interface HostedDocument {
  wc: WebContents
  info: WatchdogDocumentInfo
}

const MAX_LISTED_DOCUMENTS = 6

const sleep = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms))

/** short CDP CPU profile of a live renderer; false when another debugger holds it */
async function captureCpuProfile(wc: WebContents, outPath: string, ms: number): Promise<boolean> {
  if (wc.isDestroyed() || wc.debugger.isAttached()) return false
  wc.debugger.attach('1.3')
  try {
    await wc.debugger.sendCommand('Profiler.enable')
    await wc.debugger.sendCommand('Profiler.setSamplingInterval', { interval: 1000 })
    await wc.debugger.sendCommand('Profiler.start')
    await sleep(ms)
    const { profile } = (await wc.debugger.sendCommand('Profiler.stop')) as { profile: unknown }
    await writeFile(outPath, JSON.stringify(profile))
    return true
  } finally {
    try {
      if (!wc.isDestroyed()) wc.debugger.detach()
    } catch {
      /* already gone */
    }
  }
}

export function startRendererWatchdog(options: RendererWatchdogOptions): () => void {
  const opts = { ...DEFAULTS, ...options }
  const states = new Map<number, RendererState>()

  /** every live webContents hosted by this renderer process */
  const webContentsOn = (pid: number): WebContents[] =>
    webContents.getAllWebContents().filter((wc) => !wc.isDestroyed() && wc.getOSProcessId() === pid)

  const report = async (
    wc: WebContents,
    metric: ProcessMetric,
    all: ProcessMetric[],
    memoryMB: number,
    cpu: number,
    documents: HostedDocument[],
  ): Promise<void> => {
    const info = opts.describe(wc)
    const stamp = Date.now()
    const base = join(app.getPath('userData'), `renderer-watchdog-${stamp}`)
    try {
      await writeFile(
        `${base}.json`,
        JSON.stringify(
          {
            at: new Date(stamp).toISOString(),
            webContentsId: wc.id,
            pid: metric.pid,
            document: info,
            // every document sharing the renderer, since the figures below are theirs together
            documents: documents.map((d) => ({ webContentsId: d.wc.id, ...d.info })),
            documentCount: documents.length,
            url: wc.getURL(),
            // process-wide figures, as reported by app.getAppMetrics()
            memoryMB: Math.round(memoryMB),
            cpuPercent: Math.round(cpu),
            metric,
            appMetrics: all,
          },
          null,
          2,
        ),
      )
      if (opts.profileMs > 0) await captureCpuProfile(wc, `${base}.cpuprofile`, opts.profileMs)
    } catch {
      /* diagnostics are best effort and must never make the situation worse */
    }
    // chrome renderers (Home) have no document to close: logging is all that applies
    if (documents.length === 0 || wc.isDestroyed()) return
    const state = states.get(metric.pid)
    if (!state || state.prompting) return
    state.prompting = true
    try {
      const shared = documents.length > 1
      const target = documents[0]!.wc
      // a button each for the first few: a dialog with a dozen buttons is no choice at all
      const listed = documents.slice(0, MAX_LISTED_DOCUMENTS)
      const parent = opts.parentWindow(target)
      // one button per document when several share the renderer: the figures
      // are the renderer's, so the user picks what to close rather than being
      // told that one (possibly idle) document is the culprit
      const buttons = shared
        ? [
            opts.t('watchdogWait'),
            ...listed.map((d) => opts.t('watchdogCloseNamed', { title: d.info.title })),
            opts.t('watchdogIgnore'),
          ]
        : [opts.t('watchdogWait'), opts.t('watchdogClose'), opts.t('watchdogIgnore')]
      const dialogOptions = {
        type: 'warning' as const,
        message: shared ? opts.t('watchdogSharedTitle') : opts.t('watchdogTitle'),
        detail: shared
          ? opts.t('watchdogSharedBody', {
              count: documents.length,
              memory: Math.round(memoryMB),
              cpu: Math.round(cpu),
            })
          : opts.t('watchdogBody', {
              title: documents[0]!.info.title,
              memory: Math.round(memoryMB),
              cpu: Math.round(cpu),
            }),
        buttons,
        defaultId: 0,
        cancelId: 0,
      }
      const { response } =
        parent && !parent.isDestroyed()
          ? await dialog.showMessageBox(parent, dialogOptions)
          : await dialog.showMessageBox(dialogOptions)
      // first button waits; the last one silences the renderer; anything in
      // between names a document to close (the only one, or the one picked)
      if (response === 0) return
      if (response === buttons.length - 1) {
        state.ignored = true
        return
      }
      const chosen = shared ? listed[response - 1]?.wc : target
      if (chosen && !chosen.isDestroyed()) await opts.closeDocument(chosen)
    } catch {
      /* a failed prompt only means the renderer keeps running */
    } finally {
      state.prompting = false
    }
  }

  // the resident size can only overstate what a renderer holds, so the
  // costlier exact figure is asked for only once it is over the limit
  const memoryOf = async (metric: ProcessMetric): Promise<number> => {
    // workingSetSize is reported in kilobytes
    const resident = metric.memory.workingSetSize / 1024
    if (resident <= opts.memoryLimitMB) return resident
    return (await processFootprintMB(metric.pid).catch(() => undefined)) ?? resident
  }

  let sampling = false
  const sample = async (): Promise<void> => {
    if (sampling) return
    sampling = true
    try {
      await sampleOnce()
    } finally {
      sampling = false
    }
  }

  const sampleOnce = async (): Promise<void> => {
    let metrics: ProcessMetric[]
    try {
      metrics = app.getAppMetrics()
    } catch {
      return
    }
    // the moment the counters were read: asking for a footprint below takes a while
    const now = Date.now()
    const seen = new Set<number>()
    for (const metric of metrics) {
      if (metric.type !== 'Tab') continue
      const hosted = webContentsOn(metric.pid)
      const wc = hosted[0]
      if (!wc) continue
      seen.add(metric.pid)
      const memoryMB = await memoryOf(metric)
      if (wc.isDestroyed()) continue
      const state = states.get(metric.pid) ?? {
        hot: 0,
        reportedAt: 0,
        prompting: false,
        ignored: false,
      }
      states.set(metric.pid, state)
      // percentCPUUsage is normalized differently per platform (a full core
      // read 10% on a 10-core Mac): derive one-core percent from the
      // cumulative CPU seconds between two samples instead. The figure
      // belongs to the renderer process as a whole: one pinned main thread
      // freezes every document on it, whichever of them caused it.
      const cpuSeconds = metric.cpu.cumulativeCPUUsage
      let cpu = 0
      if (cpuSeconds !== undefined) {
        if (
          state.cpuSeconds !== undefined &&
          state.sampledAt !== undefined &&
          now > state.sampledAt
        )
          cpu = ((cpuSeconds - state.cpuSeconds) / ((now - state.sampledAt) / 1000)) * 100
        state.cpuSeconds = cpuSeconds
        state.sampledAt = now
      }
      if (state.ignored) continue
      const hot = memoryMB > opts.memoryLimitMB || cpu > opts.cpuLimitPercent
      state.hot = hot ? state.hot + 1 : 0
      const escalated =
        state.promptedMemoryMB === undefined ||
        cpu > opts.cpuLimitPercent ||
        memoryMB >= state.promptedMemoryMB * MEMORY_REPROMPT_GROWTH
      if (
        state.hot >= opts.hotSamplesBeforeReport &&
        !state.prompting &&
        escalated &&
        Date.now() - state.reportedAt >= opts.reportCooldownMs
      ) {
        state.reportedAt = Date.now()
        state.promptedMemoryMB = memoryMB
        state.hot = 0
        void report(
          wc,
          metric,
          metrics,
          memoryMB,
          cpu,
          hosted
            .filter((d) => !d.isDestroyed())
            .map((d) => ({ wc: d, info: opts.describe(d) }))
            .filter((d): d is HostedDocument => d.info !== null),
        )
      }
    }
    for (const pid of states.keys()) if (!seen.has(pid)) states.delete(pid)
  }

  const timer = setInterval(() => void sample(), opts.sampleMs)
  // a pending sample must never keep the app alive at quit
  timer.unref?.()
  return () => clearInterval(timer)
}
