import { OPS } from 'pdfjs-dist/legacy/build/pdf.mjs'
import type { PDFPageProxy, PageViewport, RenderTask } from 'pdfjs-dist'

export interface RenderOperatorList {
  fnArray: ArrayLike<number>
  argsArray: ArrayLike<unknown>
}

export interface NightImageOverlayPlan {
  /** 1 = execute operation in the image-only pass, 0 = skip operation. */
  keep: Uint8Array
  /** True when any visible non-image paint operation executes after the first raster image. */
  hasOverlayAfterImage: boolean
}

const TEXT_INVISIBLE_MODE = 3
const TEXT_PAINT_AND_CLIP_MODE = 4
const TEXT_CLIP_ONLY_MODE = 7

const RASTER_IMAGE_OPS = new Set<number>([
  OPS.paintImageXObject,
  OPS.paintInlineImageXObject,
  OPS.paintInlineImageXObjectGroup,
  OPS.paintImageXObjectRepeat,
])

const TEXT_PAINT_OPS = new Set<number>([
  OPS.showText,
  OPS.showSpacedText,
  OPS.nextLineShowText,
  OPS.nextLineSetSpacingShowText,
])

const NON_IMAGE_PAINT_OPS = new Set<number>([
  OPS.stroke,
  OPS.closeStroke,
  OPS.fill,
  OPS.eoFill,
  OPS.fillStroke,
  OPS.eoFillStroke,
  OPS.closeFillStroke,
  OPS.closeEOFillStroke,
  OPS.shadingFill,
  OPS.paintImageMaskXObject,
  OPS.paintImageMaskXObjectGroup,
  OPS.paintImageMaskXObjectRepeat,
  OPS.paintSolidColorImageMask,
  OPS.rawFillPath,
])

function isArrayLike(value: unknown): value is ArrayLike<unknown> {
  return (
    value !== null &&
    typeof value === 'object' &&
    typeof (value as { length?: unknown }).length === 'number'
  )
}

/**
 * Read the exact optimized operator list that a completed pdf.js RenderTask executed.
 * Fails soft to null for mocked tasks or unsupported internal shapes.
 */
/**
 * What is kept of a finished draw: how many operators it ran and its night
 * overlay plan. The operator list itself must not outlive this call; a
 * caller that held it would keep all of it after the page lets go of it.
 */
export function summarizeDraw(task: unknown): {
  operators: number
  plan: NightImageOverlayPlan | null
} {
  const drawn = readRenderOperatorList(task)
  return {
    operators: drawn?.fnArray.length ?? 0,
    plan: drawn ? planNightImageOverlay(drawn) : null,
  }
}

export function readRenderOperatorList(task: unknown): RenderOperatorList | null {
  if (!task || typeof task !== 'object') return null
  const internal = (task as { _internalRenderTask?: unknown })._internalRenderTask
  if (!internal || typeof internal !== 'object') return null
  const opList = (internal as { operatorList?: unknown }).operatorList
  if (!opList || typeof opList !== 'object') return null
  const { fnArray, argsArray } = opList as { fnArray?: unknown; argsArray?: unknown }
  if (!isArrayLike(fnArray) || !isArrayLike(argsArray)) return null
  if (fnArray.length === 0 || fnArray.length !== argsArray.length) return null
  return opList as RenderOperatorList
}

/**
 * Build an operationsFilter keep-mask that paints only embedded raster images
 * (while preserving transforms, clip paths, Form XObjects, transparency groups,
 * optional content visibility, and soft-mask definitions).
 *
 * Returns null when the page has no visible embedded raster images, allowing
 * night mode to skip the second render pass altogether.
 */
export function planNightImageOverlay(opList: RenderOperatorList): NightImageOverlayPlan | null {
  const { fnArray, argsArray } = opList
  const len = fnArray.length
  const keep = new Uint8Array(len)

  let hasRasterImages = false
  let hasOverlayAfterImage = false
  let smaskDepth = 0
  let textRenderingMode = 0
  // A clip that also paints cannot run without its paint, so it is left out of this pass
  let clipLost = false
  const clipLostStack: boolean[] = []
  const smaskStack: boolean[] = []
  const textModeStack: number[] = []
  const pendingClipIndices: number[] = []

  for (let i = 0; i < len; i++) {
    const fn = fnArray[i]!
    const args = argsArray[i]
    const inSmask = smaskDepth > 0

    if (fn === OPS.beginGroup) {
      const group = Array.isArray(args) ? (args[0] as { smask?: unknown } | undefined) : undefined
      const isSmask = Boolean(group?.smask)
      smaskStack.push(isSmask)
      if (isSmask) smaskDepth++
      textModeStack.push(textRenderingMode)
      clipLostStack.push(clipLost)
      keep[i] = 1
      continue
    }

    if (fn === OPS.endGroup) {
      if (smaskStack.pop()) smaskDepth = Math.max(0, smaskDepth - 1)
      textRenderingMode = textModeStack.pop() ?? 0
      clipLost = clipLostStack.pop() ?? false
      pendingClipIndices.length = 0
      keep[i] = 1
      continue
    }

    if (fn === OPS.save || fn === OPS.paintFormXObjectBegin) {
      textModeStack.push(textRenderingMode)
      clipLostStack.push(clipLost)
      keep[i] = 1
      continue
    }

    if (fn === OPS.restore || fn === OPS.paintFormXObjectEnd) {
      textRenderingMode = textModeStack.pop() ?? 0
      clipLost = clipLostStack.pop() ?? false
      pendingClipIndices.length = 0
      keep[i] = 1
      continue
    }

    if (fn === OPS.beginAnnotation) {
      textModeStack.length = 0
      textRenderingMode = 0
      clipLostStack.length = 0
      clipLost = false
      pendingClipIndices.length = 0
      keep[i] = 1
      continue
    }

    if (fn === OPS.setTextRenderingMode) {
      const mode = Array.isArray(args) ? args[0] : undefined
      if (typeof mode === 'number') textRenderingMode = mode
      keep[i] = 1
      continue
    }

    if (inSmask) {
      keep[i] = 1
      continue
    }

    if (RASTER_IMAGE_OPS.has(fn)) {
      if (clipLost) {
        // Unclipped it would spill past its region: it stays on the page pass instead
        keep[i] = 0
        if (hasRasterImages) hasOverlayAfterImage = true
      } else {
        hasRasterImages = true
        keep[i] = 1
      }
      continue
    }

    if (fn === OPS.clip || fn === OPS.eoClip) {
      keep[i] = 1
      pendingClipIndices.push(i)
      continue
    }

    if (fn === OPS.endPath) {
      keep[i] = 1
      pendingClipIndices.length = 0
      continue
    }

    if (fn === OPS.constructPath) {
      const paintOp = Array.isArray(args) ? (args[0] as number | undefined) : undefined
      if (paintOp === OPS.endPath) {
        keep[i] = 1
        pendingClipIndices.length = 0
      } else {
        keep[i] = 0
        if (pendingClipIndices.length > 0) clipLost = true
        // Drop paired clip ops from combined fill+clip paths so pendingClip cannot leak
        for (const clipIdx of pendingClipIndices) keep[clipIdx] = 0
        pendingClipIndices.length = 0
        if (hasRasterImages) hasOverlayAfterImage = true
      }
      continue
    }

    if (TEXT_PAINT_OPS.has(fn)) {
      if (textRenderingMode === TEXT_CLIP_ONLY_MODE) {
        keep[i] = 1
      } else {
        keep[i] = 0
        if (textRenderingMode >= TEXT_PAINT_AND_CLIP_MODE) clipLost = true
        if (hasRasterImages && textRenderingMode !== TEXT_INVISIBLE_MODE) {
          hasOverlayAfterImage = true
        }
      }
      continue
    }

    if (NON_IMAGE_PAINT_OPS.has(fn)) {
      keep[i] = 0
      if (hasRasterImages) hasOverlayAfterImage = true
      continue
    }

    keep[i] = 1
  }

  if (!hasRasterImages) return null
  return { keep, hasOverlayAfterImage }
}

/**
 * Copy RGB channels from the un-inverted full page onto fully opaque pixels of the
 * image-only overlay so text or vector overlays painted on top of an opaque photo
 * stay visible and keep their authored contrast, while transparent pixels (alpha 0)
 * reveal the dark-adapted page and semi-transparent pixels (0 < alpha < 255) keep
 * their clean un-matted RGBA without white-paper halos.
 */
export function mergeOpaqueImageOverlay(
  basePixels: Uint8ClampedArray,
  imagePixels: Uint8ClampedArray,
): void {
  const len = Math.min(basePixels.length, imagePixels.length)
  for (let i = 0; i < len; i += 4) {
    if (imagePixels[i + 3] === 255) {
      imagePixels[i] = basePixels[i]!
      imagePixels[i + 1] = basePixels[i + 1]!
      imagePixels[i + 2] = basePixels[i + 2]!
    }
  }
}

export function compositeOpaqueOverlaidPixels(
  baseCanvas: HTMLCanvasElement,
  imageCanvas: HTMLCanvasElement,
): void {
  const { width, height } = imageCanvas
  if (width === 0 || height === 0 || baseCanvas.width !== width || baseCanvas.height !== height) {
    return
  }
  try {
    const baseCtx = baseCanvas.getContext('2d', { willReadFrequently: true })
    const imageCtx = imageCanvas.getContext('2d', { willReadFrequently: true })
    if (!baseCtx || !imageCtx) return
    const baseData = baseCtx.getImageData(0, 0, width, height)
    const imageData = imageCtx.getImageData(0, 0, width, height)
    mergeOpaqueImageOverlay(baseData.data, imageData.data)
    imageCtx.putImageData(imageData, 0, 0)
  } catch {
    // Fail soft when canvas pixel readback is unavailable
  }
}

export interface NightImageRenderHandle {
  task: RenderTask
  promise: Promise<void>
}

export function startNightImageOverlayRender({
  page,
  baseCanvas,
  imageCanvas,
  viewport,
  dpr,
  annotationMode,
  plan,
  wrapContext,
}: {
  page: PDFPageProxy
  baseCanvas: HTMLCanvasElement
  imageCanvas: HTMLCanvasElement
  viewport: PageViewport
  dpr: number
  annotationMode?: number
  plan: NightImageOverlayPlan
  wrapContext?: (ctx: CanvasRenderingContext2D) => () => void
}): NightImageRenderHandle | null {
  if (baseCanvas.width === 0 || baseCanvas.height === 0) return null
  imageCanvas.width = baseCanvas.width
  imageCanvas.height = baseCanvas.height
  const imageContext = imageCanvas.getContext('2d', { alpha: true, willReadFrequently: true })
  if (!imageContext) return null
  imageContext.clearRect(0, 0, imageCanvas.width, imageCanvas.height)
  const restoreWrap = wrapContext?.(imageContext)
  const task = page.render({
    canvas: null,
    canvasContext: imageContext,
    viewport,
    ...(annotationMode !== undefined ? { annotationMode } : {}),
    transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : undefined,
    background: 'rgba(0, 0, 0, 0)',
    operationsFilter: (idx) => plan.keep[idx] === 1,
  })
  const promise = task.promise
    .then(() => {
      if (plan.hasOverlayAfterImage) {
        compositeOpaqueOverlaidPixels(baseCanvas, imageCanvas)
      }
    })
    .finally(() => {
      restoreWrap?.()
    })
  return { task, promise }
}
