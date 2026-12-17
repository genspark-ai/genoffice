import { IRenderManagerService } from '@univerjs/engine-render'
import { CanvasFloatDomService } from '@univerjs/ui'
import type { UniverRuntime } from './univer-state'

interface FloatBox {
  startX: number
  startY: number
  endX: number
  endY: number
  rotate?: number
}

interface FloatLayer {
  id: string
  domId?: string
  unitId: string
  position$: { subscribe(next: (box: FloatBox) => void): { unsubscribe(): void } }
}

interface FloatService {
  domLayers: [string, FloatLayer][]
  addFloatDom(layer: FloatLayer): void
  removeFloatDom(id: string): void
  removeAll(): void
}

interface RenderLike {
  engine?: {
    width: number
    height: number
    clientRect$?: { subscribe(next: () => void): { unsubscribe(): void } }
  }
  scene?: {
    getMainViewport?(): {
      getScrollBar?(): {
        enableHorizontal: boolean
        enableVertical: boolean
        barSize: number
      } | null
    } | null
  }
}

/// Univer sizes the float wrapper 2px short of the box it reports.
const WRAPPER_INSET = 2
const LOOKUP_FRAMES = 20

/// Far enough that the open sides of the clip never cut anything.
const OPEN = -100_000

/// A clip-path that ends a float at the scrollbar lanes; empty when its box
/// stays clear of them. Only the lane sides are closed: what a float lets
/// hang out to the left or above (a validation prompt) still shows.
export function scrollbarClip(box: FloatBox, limit: { right: number; bottom: number }): string {
  if (box.rotate) return ''
  const right = Math.ceil(box.endX - WRAPPER_INSET - limit.right)
  const bottom = Math.ceil(box.endY - WRAPPER_INSET - limit.bottom)
  if (right <= 0 && bottom <= 0) return ''
  return `inset(${OPEN}px ${right}px ${bottom}px ${OPEN}px)`
}

/// Univer keeps floating objects (pictures, charts, shapes) off the row and
/// column headers but lets them run to the canvas edge, over the scrollbars
/// the canvas draws there. The bars then cannot be seen or grabbed under a
/// picture. Excel keeps its scrollbars above the sheet's objects.
export function installFloatDomScrollbarClip(runtime: UniverRuntime): () => void {
  let service: FloatService
  let renders: { getRenderById(id: string): RenderLike | null | undefined }
  try {
    const injector = runtime.univer.__getInjector()
    service = injector.get(CanvasFloatDomService) as unknown as FloatService
    renders = injector.get(IRenderManagerService) as unknown as typeof renders
  } catch {
    return () => {}
  }

  const limitOf = (unitId: string): { right: number; bottom: number } | null => {
    const render = renders.getRenderById(unitId)
    const engine = render?.engine
    const bar = render?.scene?.getMainViewport?.()?.getScrollBar?.()
    if (!engine || !bar) return null
    return {
      right: engine.width - (bar.enableVertical ? bar.barSize : 0),
      bottom: engine.height - (bar.enableHorizontal ? bar.barSize : 0),
    }
  }

  interface Watch {
    unitId: string
    refresh(): void
    stop(): void
  }
  const watched = new Map<string, Watch>()

  // The lanes move with the canvas edge while a float stays where it is, so
  // a resized canvas gets every clip of its sheet worked out again.
  const resizes = new Map<string, { unsubscribe(): void }>()
  let resizeFrame = 0
  const resized = new Set<string>()
  const followResize = (unitId: string): void => {
    if (resizes.has(unitId)) return
    const subscription = renders.getRenderById(unitId)?.engine?.clientRect$?.subscribe(() => {
      resized.add(unitId)
      if (resizeFrame) return
      resizeFrame = requestAnimationFrame(() => {
        resizeFrame = 0
        for (const watch of watched.values()) if (resized.has(watch.unitId)) watch.refresh()
        resized.clear()
      })
    })
    if (subscription) resizes.set(unitId, subscription)
  }

  const watch = (layer: FloatLayer): void => {
    watched.get(layer.id)?.stop()
    followResize(layer.unitId)
    let last: FloatBox | null = null
    let wrapper: HTMLElement | null = null
    let applied = ''
    let frame = 0
    const apply = (box: FloatBox, triesLeft: number): void => {
      if (!wrapper?.isConnected) {
        wrapper = document.getElementById(layer.domId ?? layer.id)?.parentElement ?? null
        applied = ''
      }
      if (!wrapper) {
        // the wrapper mounts a render after the layer's first position
        if (triesLeft > 0) {
          frame = requestAnimationFrame(() => {
            frame = 0
            apply(box, triesLeft - 1)
          })
        }
        return
      }
      const limit = limitOf(layer.unitId)
      const clip = limit ? scrollbarClip(box, limit) : ''
      if (clip === applied) return
      wrapper.style.clipPath = clip
      applied = clip
    }
    const subscription = layer.position$.subscribe((box) => {
      if (frame) cancelAnimationFrame(frame)
      frame = 0
      last = box
      apply(box, LOOKUP_FRAMES)
    })
    watched.set(layer.id, {
      unitId: layer.unitId,
      refresh: () => {
        if (last && !frame) apply(last, 0)
      },
      stop: () => {
        if (frame) cancelAnimationFrame(frame)
        subscription.unsubscribe()
        if (wrapper) wrapper.style.clipPath = ''
      },
    })
  }
  const unwatch = (id: string): void => {
    watched.get(id)?.stop()
    watched.delete(id)
  }

  const { addFloatDom, removeFloatDom, removeAll } = service
  service.addFloatDom = function (layer) {
    addFloatDom.call(this, layer)
    watch(layer)
  }
  service.removeFloatDom = function (id) {
    unwatch(id)
    removeFloatDom.call(this, id)
  }
  service.removeAll = function () {
    for (const id of [...watched.keys()]) unwatch(id)
    removeAll.call(this)
  }
  for (const [, layer] of service.domLayers) watch(layer)

  return () => {
    for (const id of [...watched.keys()]) unwatch(id)
    for (const subscription of resizes.values()) subscription.unsubscribe()
    resizes.clear()
    if (resizeFrame) cancelAnimationFrame(resizeFrame)
    service.addFloatDom = addFloatDom
    service.removeFloatDom = removeFloatDom
    service.removeAll = removeAll
  }
}
