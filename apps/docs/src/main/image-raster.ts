import { BrowserWindow, type WebContents } from 'electron'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { basename, join } from 'node:path'
import { PDF_PRINT_GROUP_PAGES, type ImageExportBatch } from '../shared/ipc'
import { ImageRollbackError, publishImagePages } from './publish-image-pages'

type Batch = Exclude<ImageExportBatch, { finish: true }>
type Target = {
  owner: number
  dir: string
  cancel: AbortController
  stage?: string
  keepBackups?: boolean
  first: number
  total?: number
  baseName?: string
  busy?: Promise<unknown>
}
const targets = new Map<string, Target>()
const pendingCleanup = new Set<string>()

async function removeStage(path: string) {
  try {
    await rm(path, { recursive: true, force: true, maxRetries: 4, retryDelay: 100 })
    pendingCleanup.delete(path)
  } catch (error) {
    pendingCleanup.add(path)
    console.warn('[docs] Image export staging cleanup pending:', path, error)
  }
}

export function retryImageRasterCleanup() {
  for (const path of pendingCleanup) void removeStage(path)
}

export function grantImageRaster(owner: number, path: string, dir: string) {
  targets.set(path, { owner, dir, cancel: new AbortController(), first: 1 })
}

export async function releaseImageRaster(path: string) {
  const job = targets.get(path)
  if (!job) return
  targets.delete(path)
  job.cancel.abort()
  await job.busy?.catch(() => {}) // the original invocation reports its failure
  if (job.stage && !job.keepBackups) await removeStage(job.stage)
}

function filename(job: Target, page: number) {
  return `${job.baseName}-${String(page).padStart(job.total! >= 100 ? 3 : 2, '0')}.png`
}

async function rasterize(
  owner: WebContents,
  data: Buffer,
  batch: Batch,
  job: Target,
  entry: string,
  preload: string,
) {
  const signal = job.cancel.signal
  signal.throwIfAborted()
  const win = new BrowserWindow({
    show: false,
    focusable: false,
    skipTaskbar: true,
    webPreferences: {
      preload,
      sandbox: true,
      contextIsolation: true,
      nodeIntegration: false,
      backgroundThrottling: false,
    },
  })
  const wc = win.webContents
  const close = () => {
    if (!win.isDestroyed()) win.destroy()
  }
  let input = true
  let written = 0
  let writing: Promise<void> | undefined
  const stopped = new Promise<never>((_, reject) => {
    const ended = () => reject(new Error('Image rasterizer closed'))
    win.once('closed', ended)
    wc.once('render-process-gone', ended)
  })
  void stopped.catch(() => {})
  try {
    signal.addEventListener('abort', close, { once: true })
    wc.setWindowOpenHandler(() => ({ action: 'deny' }))
    wc.on('will-frame-navigate', (event) => event.preventDefault())
    wc.on('will-redirect', (event) => event.preventDefault())
    wc.ipc.handle('docs:raster-input', (event) => {
      if (event.senderFrame !== wc.mainFrame || wc.getURL() !== entry || !input)
        throw new Error('Invalid image raster input request')
      input = false
      return { data, pages: batch.pages }
    })
    wc.ipc.handle('docs:raster-page', async (event, page: unknown, png: unknown) => {
      signal.throwIfAborted()
      if (
        event.senderFrame !== wc.mainFrame ||
        wc.getURL() !== entry ||
        input ||
        writing ||
        page !== written + 1 ||
        written >= batch.pages ||
        !(png instanceof Uint8Array)
      )
        throw new Error('Invalid rasterized page')
      writing = writeFile(join(job.stage!, filename(job, batch.first + written)), png, {
        flag: 'wx',
      })
      try {
        await writing
        written++
      } finally {
        writing = undefined
      }
    })
    await Promise.race([win.loadURL(entry), stopped])
    if (wc.getURL() !== entry || wc.getOSProcessId() === owner.getOSProcessId())
      throw new Error('An isolated image renderer is unavailable')
    await Promise.race([wc.executeJavaScript('window.rasterizeBatch()'), stopped])
    if (written !== batch.pages) throw new Error('Incomplete image batch')
  } finally {
    signal.removeEventListener('abort', close)
    close()
    await writing
  }
}

export async function exportImageBatch(
  owner: WebContents,
  batch: ImageExportBatch,
  print: (batch: Batch) => Promise<Buffer>,
  entry: string,
  preload: string,
) {
  const job = targets.get(batch?.pdfPath)
  if (!job || job.owner !== owner.id || job.busy)
    return { ok: false, error: 'Unrecognized or busy image export' }
  const run = async () => {
    if ('finish' in batch) {
      if (batch.finish !== true || !job.stage || !job.total || job.first !== job.total + 1)
        throw new Error('Incomplete image export')
      await publishImagePages(
        job.dir,
        job.stage,
        Array.from({ length: job.total }, (_, i) => filename(job, i + 1)),
        job.cancel.signal,
      )
      return { ok: true }
    }
    if (
      typeof batch.baseName !== 'string' ||
      batch.baseName !== basename(batch.baseName) ||
      /[\\/]/.test(batch.baseName) ||
      batch.baseName.includes('\0') ||
      (process.platform === 'win32' && batch.baseName.includes(':')) ||
      !Number.isSafeInteger(batch.total) ||
      !Number.isSafeInteger(batch.pages) ||
      batch.pages < 1 ||
      batch.pages > PDF_PRINT_GROUP_PAGES ||
      batch.first !== job.first ||
      batch.first + batch.pages - 1 > batch.total ||
      (job.total !== undefined && (job.total !== batch.total || job.baseName !== batch.baseName))
    )
      throw new Error('Invalid image export batch')
    let data: Buffer
    const signal = job.cancel.signal
    let stop!: () => void
    const canceled = new Promise<never>((_, reject) => {
      stop = () => reject(signal.reason)
      signal.addEventListener('abort', stop, { once: true })
    })
    try {
      data = await Promise.race([print(batch), canceled])
    } catch (error) {
      signal.throwIfAborted()
      return { ok: false, error: String(error), retryCapture: true }
    } finally {
      signal.removeEventListener('abort', stop)
    }
    job.cancel.signal.throwIfAborted()
    job.stage ??= await mkdtemp(join(job.dir, '.fora-images-'))
    job.total = batch.total
    job.baseName = batch.baseName
    await rasterize(owner, data, batch, job, entry, preload)
    job.first += batch.pages
    return { ok: true }
  }
  try {
    const work = run()
    job.busy = work
    return await work
  } catch (error) {
    if (error instanceof ImageRollbackError) job.keepBackups = true
    return { ok: false, error: String(error) }
  } finally {
    job.busy = undefined
  }
}
