import { execFile } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { open } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { setTimeout as delay } from 'node:timers/promises'
import { promisify } from 'node:util'
import { BrowserWindow, type WebContents } from 'electron'
import { printOutcome } from '@genoffice/electron-utils/print-job'
import { mergePrintParts } from './merge-print-parts'
import { cleanUpTempPdfs, removeTempPdf } from './image-export-pdf'
import { printJobOptions, validPrintPaper } from './print-args'

const run = promisify(execFile)

// PageMediaSize is in 96 DPI device-independent units. Read the per-user
// ticket of the selected queue without changing printer or driver settings.
const readTicket = `
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding($false)
Add-Type -AssemblyName System.Printing
Add-Type -AssemblyName ReachFramework
$server = New-Object System.Printing.LocalPrintServer
try {
  $name = $env:FORA_DOCS_PRINT_QUEUE
  if (!$name) { $queue = $server.DefaultPrintQueue }
  elseif ($name.StartsWith('\\\\')) {
    $unc = $name.Substring(2).Split([char]92, 2)
    $remote = New-Object System.Printing.PrintServer ('\\\\' + $unc[0])
    $queue = $remote.GetPrintQueue($unc[1])
  } else { $queue = $server.GetPrintQueue($name) }
  $ticket = $queue.UserPrintTicket
  if (!$ticket.PageMediaSize.Width -or !$ticket.PageMediaSize.Height) { $ticket = $queue.DefaultPrintTicket }
  $w = $ticket.PageMediaSize.Width
  $h = $ticket.PageMediaSize.Height
  if ($ticket.PageOrientation -in 'Landscape','ReverseLandscape') { $w,$h = $h,$w }
  @{ widthTwips = [Math]::Round($w * 15); heightTwips = [Math]::Round($h * 15); deviceName = $queue.FullName } | ConvertTo-Json -Compress
} finally {
  if ($queue) { $queue.Dispose() }
  if ($remote) { $remote.Dispose() }
  $server.Dispose()
}`

export async function windowsPrinterPaper(job: unknown) {
  const options = printJobOptions(job)
  if (!options.silent || !process.env.SystemRoot) return null
  try {
    const ps = join(
      process.env.SystemRoot,
      'System32',
      'WindowsPowerShell',
      'v1.0',
      'powershell.exe',
    )
    const { stdout } = await run(
      ps,
      [
        '-NoLogo',
        '-NoProfile',
        '-NonInteractive',
        '-EncodedCommand',
        Buffer.from(readTicket, 'utf16le').toString('base64'),
      ],
      {
        windowsHide: true,
        env: { ...process.env, FORA_DOCS_PRINT_QUEUE: options.deviceName ?? '' },
        timeout: 15000,
      },
    )
    const result = JSON.parse(stdout)
    const paper = validPrintPaper(result)
    return paper && typeof result.deviceName === 'string' && result.deviceName
      ? { ...paper, deviceName: result.deviceName }
      : null
  } catch {
    // Unknown paper: let Chromium and the driver negotiate the original job.
    return null
  }
}

const viewerOrigin = 'chrome-extension://mhjfbmdgcfjbbpaeojofohoefgiehjai'

/** Chromium's PDF scripting API replies to initialize with documentLoaded,
 * including for a PDF that finished before the listener was installed. */
async function waitForPdf(contents: WebContents, signal: AbortSignal) {
  while (!signal.aborted) {
    const frame = contents.mainFrame.framesInSubtree.find(
      (f) => f.url === viewerOrigin + '/index.html',
    )
    if (frame) {
      const state = await frame.executeJavaScript(`new Promise(resolve => {
        const receive = event => {
          if (event.origin !== location.origin || event.source !== window || event.data?.type !== 'documentLoaded') return
          window.removeEventListener('message', receive)
          clearInterval(timer)
          resolve(event.data.load_state)
        }
        const initialize = () => window.postMessage({type:'initialize'}, location.origin)
        window.addEventListener('message', receive)
        const timer = setInterval(initialize, 250)
        initialize()
      })`)
      if (state !== 'success') throw new Error('Could not load the print document')
      return
    }
    await delay(50, undefined, { signal })
  }
  signal.throwIfAborted()
}

export async function printWindowsPdfParts(
  owner: WebContents,
  parts: string[],
  job: unknown,
  rawPaper: unknown,
) {
  const options = printJobOptions(job)
  const paper = validPrintPaper(rawPaper)
  if (!options.silent || !paper) return { ok: false, error: 'Missing printer or paper' }
  const chosen = (rawPaper as { deviceName?: unknown }).deviceName
  const deviceName = options.deviceName ?? (typeof chosen === 'string' ? chosen : undefined)
  cleanUpTempPdfs()
  const file = join(tmpdir(), `fora-docs-print-${randomUUID()}.pdf`)
  let ownsFile = false
  let win: BrowserWindow | undefined
  const stopped = new AbortController()
  const stop = () => stopped.abort(new Error('Print window closed'))
  owner.once('destroyed', stop)
  owner.once('render-process-gone', stop)
  try {
    const title = owner.getTitle()
    const output = await open(file, 'wx', 0o600)
    ownsFile = true
    try {
      await output.writeFile(await mergePrintParts(parts, undefined, title))
      // This array belongs to the structured clone received through IPC. The
      // spooler can stay open long after its original encoded groups are read.
      parts.length = 0
    } finally {
      await output.close()
    }
    if (owner.isDestroyed()) return { ok: false }
    stopped.signal.throwIfAborted()
    win = new BrowserWindow({
      show: false,
      skipTaskbar: true,
      parent: BrowserWindow.fromWebContents(owner) ?? undefined,
      webPreferences: {
        sandbox: true,
        contextIsolation: true,
        plugins: true,
        backgroundThrottling: false,
        partition: 'docs-print-' + randomUUID(),
      },
    })
    const contents = win.webContents
    contents.setWindowOpenHandler(() => ({ action: 'deny' }))
    contents.session.setPermissionRequestHandler((_wc, _permission, callback) => callback(false))
    contents.session.webRequest.onBeforeRequest(
      { urls: ['http://*/*', 'https://*/*'] },
      (_details, callback) => callback({ cancel: true }),
    )
    contents.once('render-process-gone', stop)
    win.once('closed', stop)
    // Use the PDF viewer of this window only. Waiting for the outer file:
    // navigation alone can submit a blank job while the plugin is loading.
    const ready = AbortSignal.any([stopped.signal, AbortSignal.timeout(300_000)])
    const aborted = (signal: AbortSignal) =>
      new Promise<never>((_resolve, reject) => {
        if (signal.aborted) reject(signal.reason)
        else signal.addEventListener('abort', () => reject(signal.reason), { once: true })
      })
    await Promise.race([win.loadFile(file).then(() => waitForPdf(contents, ready)), aborted(ready)])
    return await Promise.race([
      new Promise<ReturnType<typeof printOutcome>>((resolve) => {
        const micron = (twips: number) => Math.round((twips * 25400) / 1440)
        contents.print(
          {
            ...options,
            deviceName,
            printBackground: true,
            margins: { marginType: 'none' },
            pageSize: {
              width: micron(Math.min(paper.widthTwips, paper.heightTwips)),
              height: micron(Math.max(paper.widthTwips, paper.heightTwips)),
            },
            landscape: paper.widthTwips > paper.heightTwips,
            scaleFactor: 100,
          },
          (success, reason) => resolve(printOutcome(success, reason, true)),
        )
      }),
      aborted(stopped.signal),
    ])
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) }
  } finally {
    owner.removeListener('destroyed', stop)
    owner.removeListener('render-process-gone', stop)
    if (win && !win.isDestroyed()) win.destroy()
    // A queued printer job cannot be submitted again just because its viewer
    // still has the file open. removeTempPdf registers locked files for retry.
    if (ownsFile)
      await removeTempPdf(file).catch((error) =>
        console.warn('[docs] Pending print PDF cleanup:', file, error),
      )
  }
}
