import { spawn } from 'node:child_process'

/** Arguments for Windows' printer properties/preferences dialog (printui.dll).
 *  The printer name comes from the user's printer choice, so reject anything
 *  that could be read as another switch or a control character. */
export function printerPreferencesArgs(deviceName?: string): string[] | null {
  const name = (deviceName ?? '').trim()
  if (name) {
    if (name.length > 256 || /[\r\n\0]/.test(name) || /^[-/]/.test(name)) return null
  }
  return ['printui.dll,PrintUIEntry', '/e', ...(name ? ['/n', name] : [])]
}

/** Show the OS printing preferences for one printer (or the default one).
 *  No shell is involved; the dialog is detached so the app is not blocked. */
export function openPrinterPreferences(
  deviceName?: string,
  spawnFn: typeof spawn = spawn,
): Promise<{ ok: boolean; error?: string }> {
  if (process.platform !== 'win32')
    return Promise.resolve({ ok: false, error: 'Printing preferences are Windows-only' })
  const args = printerPreferencesArgs(deviceName)
  if (!args) return Promise.resolve({ ok: false, error: 'Invalid printer name' })
  return new Promise((resolve) => {
    const child = spawnFn('rundll32.exe', args, { detached: true, stdio: 'ignore' })
    let settled = false
    const settle = (result: { ok: boolean; error?: string }) => {
      if (!settled) {
        settled = true
        resolve(result)
      }
    }
    child.once('error', (err) => settle({ ok: false, error: err.message }))
    child.once('spawn', () => {
      child.unref?.()
      settle({ ok: true })
    })
  })
}
