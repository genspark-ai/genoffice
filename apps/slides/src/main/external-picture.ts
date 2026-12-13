import { ipcMain, webContents } from 'electron'

export interface ExternalPicture {
  base64: string
  width: number
  height: number
}

const REPLY_TIMEOUT_MS = 20_000

interface Pending {
  wcId: number
  settle: (error?: Error) => void
}

const pending = new Map<string, Pending>()
let seq = 0
let installed = false

function install(): void {
  if (installed) return
  installed = true
  ipcMain.on('slides:external-picture-result', (event, requestId: unknown, ok: unknown) => {
    const entry = typeof requestId === 'string' ? pending.get(requestId) : undefined
    if (!entry || entry.wcId !== event.sender.id) return
    entry.settle(ok === true ? undefined : new Error('the picture could not be inserted'))
  })
}

/** Hands a picture to a Slides tab, which places it on the slide it is showing. */
export function insertPictureInTab(wcId: number, picture: ExternalPicture): Promise<void> {
  install()
  const wc = webContents.fromId(wcId)
  if (!wc || wc.isDestroyed()) {
    return Promise.reject(new Error('the presentation is no longer open'))
  }
  const requestId = `picture-${++seq}`
  return new Promise((resolve, reject) => {
    const closed = () => settle(new Error('the presentation was closed'))
    const timer = setTimeout(
      () => settle(new Error('the presentation did not answer in time')),
      REPLY_TIMEOUT_MS,
    )
    const settle = (error?: Error) => {
      if (!pending.delete(requestId)) return
      clearTimeout(timer)
      if (!wc.isDestroyed()) wc.removeListener('destroyed', closed)
      if (error) reject(error)
      else resolve()
    }
    pending.set(requestId, { wcId, settle })
    wc.once('destroyed', closed)
    wc.send('slides:external-picture', { requestId, ...picture })
  })
}
