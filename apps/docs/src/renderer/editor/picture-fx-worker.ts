import { renderPictureFx, type PictureFxRequest, type PictureFxResult } from './picture-fx-render'

export type PictureFxWorkerRequest = PictureFxRequest & { id: number }

export type PictureFxWorkerResponse =
  ({ id: number; ok: true } & PictureFxResult) | { id: number; ok: false; error: string }

self.onmessage = (e: MessageEvent<PictureFxWorkerRequest>) => {
  const { id } = e.data
  try {
    const r = renderPictureFx(e.data)
    e.data.bitmap.close()
    const msg: PictureFxWorkerResponse = { id, ok: true, ...r }
    ;(self as unknown as Worker).postMessage(msg, [r.pixels.buffer])
  } catch (err) {
    const msg: PictureFxWorkerResponse = { id, ok: false, error: String(err) }
    ;(self as unknown as Worker).postMessage(msg)
  }
}
