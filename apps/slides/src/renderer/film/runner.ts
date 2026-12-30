/**
 * Runs a film script where it can do nothing but draw: a worker of its own, built from the
 * kit, the boot text and the script. The page's CSP reaches into the worker (no eval, no
 * remote script or request), the boot text removes the network, storage and messaging
 * globals, and a script that never answers is terminated here.
 */
import type { FilmPlan } from '@genoffice/pipelines/slides/film-prompts'
import bootSource from './film-boot.js?raw'
import kitSource from './film-kit.js?raw'

export interface FilmFrameSize {
  width: number
  height: number
}

/** A line of text a frame drew, in film pixels. */
export interface FilmTextBox {
  text: string
  x: number
  y: number
  w: number
  h: number
  /** Text a mask draws is on a layer of its own, over the rest */
  layer?: number
  /** The scene that drew it, from 1 */
  scene?: number
}

interface Pending {
  resolve: (data: Record<string, unknown>) => void
  reject: (e: Error) => void
  timer: ReturnType<typeof setTimeout>
}

const START_MS = 5000
const FRAME_MS = 5000
const SOUND_MS = 60_000

export class FilmRunner {
  seconds = 0
  size: FilmFrameSize = { width: 0, height: 0 }
  private worker!: Worker
  private url = ''
  private next = 1
  private readonly pending = new Map<number, Pending>()
  private dead: Error | null = null
  private starts: number[] = []

  /** When the scene showing at `t` began. */
  sceneStart(t: number): number {
    return this.starts.filter((s) => s <= t).pop() ?? 0
  }

  /** `scale` sizes the frames: 1 gives them at `size`. Pictures are handed over, not copied. */
  static async open(
    film: { script: string; plan: FilmPlan; size: FilmFrameSize },
    pictures: Record<string, ImageBitmap>,
    scale = 1,
  ): Promise<FilmRunner> {
    const { script, plan, size } = film
    const r = new FilmRunner()
    r.size = size
    r.starts = plan.scenes.map((s) => s.start)
    const source = [
      kitSource,
      bootSource,
      `__serve((function () { "use strict";\n${script}\n;return film })())`,
    ].join('\n')
    r.url = URL.createObjectURL(new Blob([source], { type: 'text/javascript' }))
    r.worker = new Worker(r.url)
    try {
      await new Promise<void>((resolve, reject) => {
        const timer = setTimeout(() => reject(new Error('the script did not start')), START_MS)
        r.worker.onerror = (e) => {
          clearTimeout(timer)
          const err = new Error(e.message || 'the script could not be read')
          r.fail(err)
          reject(err)
        }
        r.worker.onmessage = (e: MessageEvent<Record<string, unknown>>) => {
          if (e.data.ready) {
            clearTimeout(timer)
            resolve()
          } else r.settle(e.data)
        }
      })
      const info = await r.ask(
        { type: 'open', width: size.width, height: size.height, scale, plan, pictures },
        START_MS,
        Object.values(pictures),
      )
      r.seconds = info.seconds as number
      return r
    } catch (e) {
      r.close()
      // not handed over, or handed to a worker that is gone
      for (const p of Object.values(pictures)) p.close()
      throw e
    }
  }

  private settle(data: Record<string, unknown>): void {
    const p = this.pending.get(data.id as number)
    if (!p) return
    this.pending.delete(data.id as number)
    clearTimeout(p.timer)
    if (data.error) p.reject(new Error(String(data.error)))
    else p.resolve(data)
  }

  private fail(err: Error): void {
    this.dead = err
    for (const p of this.pending.values()) {
      clearTimeout(p.timer)
      p.reject(err)
    }
    this.pending.clear()
  }

  private ask(
    msg: Record<string, unknown>,
    ms: number,
    transfer: Transferable[] = [],
  ): Promise<Record<string, unknown>> {
    if (this.dead) return Promise.reject(this.dead)
    return new Promise((resolve, reject) => {
      const id = this.next++
      const timer = setTimeout(() => {
        // a frame that never comes back is a loop that never ends: nothing after it can run
        const err = new Error('the script took too long')
        this.worker.terminate()
        this.fail(err)
        reject(err)
      }, ms)
      this.pending.set(id, { resolve, reject, timer })
      this.worker.postMessage({ ...msg, id }, transfer)
    })
  }

  /** The frame at `t` seconds; the caller closes the bitmap. */
  async frame(t: number): Promise<ImageBitmap> {
    return (await this.ask({ type: 'frame', t }, FRAME_MS)).bitmap as ImageBitmap
  }

  /** The text boxes the frame at `t` draws. */
  async textAt(t: number): Promise<FilmTextBox[]> {
    const r = await this.ask({ type: 'frame', t, audit: true }, FRAME_MS)
    ;(r.bitmap as ImageBitmap).close()
    return r.audit as FilmTextBox[]
  }

  /** The soundtrack as the script placed it, before mastering: stereo at 48 kHz. */
  async sound(): Promise<{ left: Float32Array<ArrayBuffer>; right: Float32Array<ArrayBuffer> }> {
    const r = await this.ask({ type: 'sound' }, SOUND_MS)
    return {
      left: r.L as Float32Array<ArrayBuffer>,
      right: r.R as Float32Array<ArrayBuffer>,
    }
  }

  close(): void {
    this.worker?.terminate()
    if (this.url) URL.revokeObjectURL(this.url)
    this.fail(new Error('closed'))
  }
}
