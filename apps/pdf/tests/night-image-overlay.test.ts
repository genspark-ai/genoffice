import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { PDFDocument, rgb, StandardFonts } from 'pdf-lib'
import { AnnotationMode, getDocument, OPS } from 'pdfjs-dist/legacy/build/pdf.mjs'
import type { PDFDocumentProxy, RenderParameters } from 'pdfjs-dist'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'
import {
  mergeOpaqueImageOverlay,
  planNightImageOverlay,
  readRenderOperatorList,
} from '../src/renderer/night-image-overlay'
import { PdfPage } from '../src/renderer/PdfPage'
import { PdfThumb } from '../src/renderer/PdfThumb'

/** Minimal valid 1x1 red opaque PNG (255, 0, 0, 255) for real PDF embedding. */
const RED_1X1_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC'

interface FakeRenderTask {
  promise: Promise<void>
  cancel: ReturnType<typeof vi.fn>
  resolve: () => void
  reject: (reason?: Error) => void
  _internalRenderTask?: { operatorList: { fnArray: number[]; argsArray: unknown[] } }
}

function makeRenderTask(operatorList?: {
  fnArray: number[]
  argsArray: unknown[]
}): FakeRenderTask {
  let resolve!: () => void
  let reject!: (reason?: Error) => void
  const promise = new Promise<void>((res, rej) => {
    resolve = res
    reject = rej
  })
  const task: FakeRenderTask = {
    promise,
    resolve,
    reject,
    cancel: vi.fn(() => reject(new Error('render cancelled'))),
  }
  if (operatorList) {
    task._internalRenderTask = { operatorList }
  }
  return task
}

function makeFake2dContext(canvas: HTMLCanvasElement): CanvasRenderingContext2D {
  return {
    canvas,
    imageSmoothingEnabled: true,
    clearRect: vi.fn(),
    drawImage: vi.fn(),
    getTransform: vi.fn(() => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 })),
    getImageData: vi.fn(
      (_x: number, _y: number, w: number, h: number) =>
        ({ data: new Uint8ClampedArray(w * h * 4), width: w, height: h }) as ImageData,
    ),
    putImageData: vi.fn(),
  } as unknown as CanvasRenderingContext2D
}

describe('readRenderOperatorList', () => {
  it('extracts operator lists from a pdf.js RenderTask shape and fails soft otherwise', () => {
    const opList = { fnArray: [OPS.save, OPS.restore], argsArray: [null, null] }
    expect(readRenderOperatorList({ _internalRenderTask: { operatorList: opList } })).toBe(opList)
    expect(readRenderOperatorList(null)).toBeNull()
    expect(readRenderOperatorList({})).toBeNull()
    expect(
      readRenderOperatorList({
        _internalRenderTask: { operatorList: { fnArray: [], argsArray: [] } },
      }),
    ).toBeNull()
    expect(
      readRenderOperatorList({
        _internalRenderTask: { operatorList: { fnArray: [OPS.save], argsArray: [] } },
      }),
    ).toBeNull()
  })
})

describe('planNightImageOverlay', () => {
  it('returns null when a page has only text, vectors, shadings, and 1-bit image masks', () => {
    const plan = planNightImageOverlay({
      fnArray: [
        OPS.save,
        OPS.constructPath,
        OPS.beginText,
        OPS.showText,
        OPS.endText,
        OPS.shadingFill,
        OPS.paintImageMaskXObject,
        OPS.paintImageMaskXObjectGroup,
        OPS.paintImageMaskXObjectRepeat,
        OPS.paintSolidColorImageMask,
        OPS.restore,
      ],
      argsArray: [
        null,
        [OPS.fill, [null], null],
        null,
        [[]],
        null,
        ['sh0'],
        [{}],
        [[]],
        [{}, 1, 0, 0, 1, []],
        null,
        null,
      ],
    })
    expect(plan).toBeNull()
  })

  it('keeps raster image ops and state ops while skipping text, vectors, and 1-bit masks', () => {
    const plan = planNightImageOverlay({
      fnArray: [
        OPS.save,
        OPS.constructPath,
        OPS.showText,
        OPS.paintImageMaskXObject,
        OPS.transform,
        OPS.paintImageXObject,
        OPS.paintInlineImageXObject,
        OPS.paintInlineImageXObjectGroup,
        OPS.paintImageXObjectRepeat,
        OPS.restore,
      ],
      argsArray: [
        null,
        [OPS.fill, [null], null],
        [[]],
        [{}],
        [1, 0, 0, 1, 0, 0],
        ['img0', 100, 100],
        [{ width: 10, height: 10 }],
        [{ width: 10, height: 10 }, []],
        ['img0', 1, 1, []],
        null,
      ],
    })
    expect(plan).not.toBeNull()
    expect(Array.from(plan!.keep)).toEqual([1, 0, 0, 0, 1, 1, 1, 1, 1, 1])
    expect(plan!.hasOverlayAfterImage).toBe(false)
  })

  it('keeps clip-only W n paths and drops fill-and-clip W f paths without leaking clip state', () => {
    const plan = planNightImageOverlay({
      fnArray: [
        OPS.save,
        OPS.clip,
        OPS.constructPath, // W n: pure clip -> keep both
        OPS.paintImageXObject,
        OPS.restore,
        OPS.eoClip,
        OPS.constructPath, // W* f: fill + clip -> drop both
      ],
      argsArray: [
        null,
        null,
        [OPS.endPath, [null], null],
        ['img0', 100, 100],
        null,
        null,
        [OPS.fill, [null], null],
      ],
    })
    expect(plan).not.toBeNull()
    expect(Array.from(plan!.keep)).toEqual([1, 1, 1, 1, 1, 0, 0])
    expect(plan!.hasOverlayAfterImage).toBe(true)
  })

  it('leaves an image on the page pass while a clip that also paints is in effect', () => {
    const fillAndClip = planNightImageOverlay({
      fnArray: [
        OPS.paintImageXObject,
        OPS.save,
        OPS.clip,
        OPS.constructPath, // W f
        OPS.save,
        OPS.paintImageXObject, // clipped by W f -> not in the overlay
        OPS.restore,
        OPS.restore,
        OPS.paintImageXObject, // clip gone with the restore -> in the overlay
      ],
      argsArray: [
        ['before', 10, 10],
        null,
        null,
        [OPS.fill, [null], null],
        null,
        ['clipped', 10, 10],
        null,
        null,
        ['after', 10, 10],
      ],
    })
    expect(Array.from(fillAndClip!.keep)).toEqual([1, 1, 0, 0, 1, 0, 1, 1, 1])
    expect(fillAndClip!.hasOverlayAfterImage).toBe(true)

    const paintedPathWithoutClip = planNightImageOverlay({
      fnArray: [OPS.constructPath, OPS.paintImageXObject],
      argsArray: [
        [OPS.fill, [null], null],
        ['photo', 10, 10],
      ],
    })
    expect(Array.from(paintedPathWithoutClip!.keep)).toEqual([0, 1])

    const textFillAndClip = planNightImageOverlay({
      fnArray: [
        OPS.save,
        OPS.setTextRenderingMode,
        OPS.showText, // Tr=4 fill + clip -> skipped, its clip is lost
        OPS.paintImageXObject,
        OPS.restore,
      ],
      argsArray: [null, [4], [[]], ['clipped', 10, 10], null],
    })
    expect(textFillAndClip).toBeNull()
  })

  it('preserves every operation inside an SMask group and ignores SMask-only images', () => {
    const smaskOnly = planNightImageOverlay({
      fnArray: [
        OPS.beginGroup,
        OPS.constructPath,
        OPS.paintImageXObject,
        OPS.endGroup,
        OPS.showText,
      ],
      argsArray: [
        [{ smask: { subtype: 'Luminosity' } }],
        [OPS.fill, [null], null],
        ['maskImg', 10, 10],
        [{ smask: { subtype: 'Luminosity' } }],
        [[]],
      ],
    })
    expect(smaskOnly).toBeNull()

    const smaskWithRealImage = planNightImageOverlay({
      fnArray: [
        OPS.beginGroup,
        OPS.constructPath,
        OPS.endGroup,
        OPS.setGState,
        OPS.paintImageXObject,
        OPS.showText,
      ],
      argsArray: [
        [{ smask: { subtype: 'Alpha' } }],
        [OPS.fill, [null], null],
        [{ smask: { subtype: 'Alpha' } }],
        [[['SMask', true]]],
        ['photo', 100, 100],
        [[]],
      ],
    })
    expect(smaskWithRealImage).not.toBeNull()
    expect(Array.from(smaskWithRealImage!.keep)).toEqual([1, 1, 1, 1, 1, 0])
    expect(smaskWithRealImage!.hasOverlayAfterImage).toBe(true)
  })

  it('handles clipping text (Tr=7) and invisible OCR text (Tr=3) across save/restore', () => {
    const plan = planNightImageOverlay({
      fnArray: [
        OPS.save,
        OPS.setTextRenderingMode,
        OPS.showText, // Tr=7 clip text -> keep
        OPS.paintImageXObject,
        OPS.setTextRenderingMode,
        OPS.showText, // Tr=3 invisible OCR text -> skip, does not trigger overlay merge
        OPS.restore, // restores Tr=0
        OPS.showText, // visible text after image -> skip, sets hasOverlayAfterImage
      ],
      argsArray: [null, [7], [[]], ['photo', 50, 50], [3], [[]], null, [[]]],
    })
    expect(plan).not.toBeNull()
    expect(Array.from(plan!.keep)).toEqual([1, 1, 1, 1, 1, 0, 1, 0])
    expect(plan!.hasOverlayAfterImage).toBe(true)

    const ocrOnlyAfterImage = planNightImageOverlay({
      fnArray: [
        OPS.paintImageXObject,
        OPS.setTextRenderingMode,
        OPS.showText, // Tr=3 invisible OCR text only
      ],
      argsArray: [['scan', 50, 50], [3], [[]]],
    })
    expect(ocrOnlyAfterImage).not.toBeNull()
    expect(Array.from(ocrOnlyAfterImage!.keep)).toEqual([1, 1, 0])
    expect(ocrOnlyAfterImage!.hasOverlayAfterImage).toBe(false)
  })
})

describe('mergeOpaqueImageOverlay', () => {
  it('keeps transparent background pixels clear, preserves exact saturated image RGB, keeps overlaid text on opaque images, and avoids white halos on semi-transparent edges', () => {
    // 4 pixels:
    // 0: white paper outside image -> image alpha 0 (must stay transparent)
    // 1: opaque pure red photo pixel with no overlay -> base == image == (255, 0, 0, 255)
    // 2: opaque dark photo pixel with white text drawn on top -> base has white text (250, 250, 250)
    // 3: semi-transparent red logo edge over white paper -> base is pink (255, 128, 128), image is (255, 0, 0, 128)
    const base = new Uint8ClampedArray([
      255, 255, 255, 255, 255, 0, 0, 255, 250, 250, 250, 255, 255, 128, 128, 255,
    ])
    const image = new Uint8ClampedArray([
      0, 0, 0, 0, 255, 0, 0, 255, 10, 20, 30, 255, 255, 0, 0, 128,
    ])

    mergeOpaqueImageOverlay(base, image)

    expect(Array.from(image)).toEqual([
      0, 0, 0, 0, 255, 0, 0, 255, 250, 250, 250, 255, 255, 0, 0, 128,
    ])
  })
})

describe('real pdf-lib + pdfjs-dist operator list integration', () => {
  it('detects embedded PNG images, skips surrounding text, and flags post-image overlaid text', async () => {
    const buildPdf = async (opts: { includeImage: boolean; textAfterImage: boolean }) => {
      const pdf = await PDFDocument.create()
      const page = pdf.addPage([200, 200])
      const font = await pdf.embedFont(StandardFonts.Helvetica)
      page.drawText('Header text', { x: 10, y: 180, size: 12, font, color: rgb(0, 0, 0) })
      if (opts.includeImage) {
        const png = await pdf.embedPng(RED_1X1_PNG_BASE64)
        page.drawImage(png, { x: 20, y: 50, width: 80, height: 80 })
      }
      if (opts.textAfterImage) {
        page.drawText('Caption over photo', { x: 25, y: 80, size: 10, font, color: rgb(1, 1, 1) })
      }
      return pdf.save()
    }

    const inspectOps = async (bytes: Uint8Array) => {
      const doc = await getDocument({
        data: bytes.slice(),
        useWorkerFetch: false,
        isEvalSupported: false,
      }).promise
      try {
        const page = await doc.getPage(1)
        const opList = await page.getOperatorList({ annotationMode: AnnotationMode.ENABLE_FORMS })
        return { opList, plan: planNightImageOverlay(opList) }
      } finally {
        await doc.loadingTask.destroy()
      }
    }

    const textOnly = await inspectOps(
      await buildPdf({ includeImage: false, textAfterImage: false }),
    )
    expect(textOnly.plan).toBeNull()

    const withImageOnly = await inspectOps(
      await buildPdf({ includeImage: true, textAfterImage: false }),
    )
    expect(withImageOnly.plan).not.toBeNull()
    expect(withImageOnly.plan!.hasOverlayAfterImage).toBe(false)
    const keptImageOps = withImageOnly.opList.fnArray.filter(
      (fn, i) =>
        withImageOnly.plan!.keep[i] === 1 &&
        (fn === OPS.paintImageXObject || fn === OPS.paintInlineImageXObject),
    )
    expect(keptImageOps.length).toBeGreaterThan(0)
    const keptTextOps = withImageOnly.opList.fnArray.filter(
      (fn, i) => withImageOnly.plan!.keep[i] === 1 && fn === OPS.showText,
    )
    expect(keptTextOps.length).toBe(0)

    const withOverlayText = await inspectOps(
      await buildPdf({ includeImage: true, textAfterImage: true }),
    )
    expect(withOverlayText.plan).not.toBeNull()
    expect(withOverlayText.plan!.hasOverlayAfterImage).toBe(true)
  })
})

describe('PdfPage and PdfThumb night-mode image preservation', () => {
  let root: Root | null = null
  let container: HTMLDivElement | null = null
  const origGetContext = HTMLCanvasElement.prototype.getContext

  beforeAll(() => {
    ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
    Object.defineProperty(window, 'devicePixelRatio', { configurable: true, value: 1 })
  })

  afterEach(async () => {
    if (root) await act(async () => root?.unmount())
    container?.remove()
    root = null
    container = null
    HTMLCanvasElement.prototype.getContext = origGetContext
  })

  function installFakeCanvasContext() {
    HTMLCanvasElement.prototype.getContext = vi.fn(function (this: HTMLCanvasElement) {
      return makeFake2dContext(this)
    }) as unknown as typeof HTMLCanvasElement.prototype.getContext
  }

  function makeMockDoc(opList: { fnArray: number[]; argsArray: unknown[] }) {
    const tasks: FakeRenderTask[] = []
    const renderCalls: RenderParameters[] = []
    const page = {
      rotate: 0,
      cleanup: vi.fn(),
      getViewport: vi.fn(({ scale, rotation }: { scale: number; rotation: number }) => ({
        width: 200 * scale,
        height: 100 * scale,
        rotation,
        scale,
        transform: [scale, 0, 0, -scale, 0, 100 * scale],
        rawDims: { pageWidth: 200, pageHeight: 100, pageX: 0, pageY: 0 },
      })),
      render: vi.fn((params: RenderParameters) => {
        renderCalls.push(params)
        const task = makeRenderTask(opList)
        tasks.push(task)
        return task
      }),
      streamTextContent: vi.fn(
        () =>
          new ReadableStream({
            start(c) {
              c.close()
            },
          }),
      ),
    }
    const doc = {
      getPage: vi.fn(async () => page),
    } as unknown as PDFDocumentProxy
    return { doc, page, tasks, renderCalls }
  }

  it('mounts an un-inverted .pdf-night-images canvas after the base canvas in night mode and toggles without re-rendering the base canvas', async () => {
    installFakeCanvasContext()
    const opList = {
      fnArray: [OPS.save, OPS.showText, OPS.paintImageXObject, OPS.restore],
      argsArray: [null, [[]], ['img0', 40, 40], null],
    }
    const { doc, page, tasks, renderCalls } = makeMockDoc(opList)
    const onRenderState = vi.fn()

    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)

    // Render initially in light mode: single base canvas only
    await act(async () => {
      root!.render(
        createElement(PdfPage, {
          doc,
          pageNo: 1,
          scale: 1,
          rotationDelta: 0,
          visible: true,
          nightMode: false,
          onRenderState,
        }),
      )
      await Promise.resolve()
    })
    expect(page.render).toHaveBeenCalledTimes(1)
    await act(async () => {
      tasks[0]!.resolve()
      await Promise.resolve()
      await Promise.resolve()
    })

    const initialCanvases = container.querySelectorAll('canvas')
    expect(initialCanvases.length).toBe(1)
    const baseCanvas = initialCanvases[0]!
    expect(baseCanvas.classList.contains('pdf-night-images')).toBe(false)

    // Toggle nightMode ON: adds .pdf-night-images overlay without re-rendering baseCanvas
    await act(async () => {
      root!.render(
        createElement(PdfPage, {
          doc,
          pageNo: 1,
          scale: 1,
          rotationDelta: 0,
          visible: true,
          nightMode: true,
          onRenderState,
        }),
      )
      await Promise.resolve()
    })
    expect(page.render).toHaveBeenCalledTimes(2)
    expect(renderCalls[1]!.canvas).toBeNull()
    expect(renderCalls[1]!.background).toBe('rgba(0, 0, 0, 0)')
    expect(renderCalls[1]!.operationsFilter).toBeTypeOf('function')
    expect(renderCalls[1]!.operationsFilter!(1)).toBe(false)
    expect(renderCalls[1]!.operationsFilter!(2)).toBe(true)

    await act(async () => {
      tasks[1]!.resolve()
      await Promise.resolve()
      await Promise.resolve()
    })

    const nightCanvases = container.querySelectorAll('canvas')
    expect(nightCanvases.length).toBe(2)
    expect(nightCanvases[0]).toBe(baseCanvas)
    expect(nightCanvases[1]!.classList.contains('pdf-night-images')).toBe(true)
    const children = Array.from(container.querySelector('.pdf-page-content')!.children)
    expect(children[0]).toBe(baseCanvas)
    expect(children[1]).toBe(nightCanvases[1])
    expect(children[2]!.classList.contains('textLayer')).toBe(true)

    // Toggle nightMode OFF: removes overlay canvas cleanly with zero extra renders
    await act(async () => {
      root!.render(
        createElement(PdfPage, {
          doc,
          pageNo: 1,
          scale: 1,
          rotationDelta: 0,
          visible: true,
          nightMode: false,
          onRenderState,
        }),
      )
      await Promise.resolve()
    })
    expect(page.render).toHaveBeenCalledTimes(2)
    expect(container.querySelectorAll('canvas').length).toBe(1)
    expect(container.querySelector('canvas')).toBe(baseCanvas)
  })

  it('skips the overlay pass in night mode when a page has no embedded raster images', async () => {
    installFakeCanvasContext()
    const textOnlyOps = {
      fnArray: [OPS.save, OPS.showText, OPS.restore],
      argsArray: [null, [[]], null],
    }
    const { doc, page, tasks } = makeMockDoc(textOnlyOps)
    const onRenderState = vi.fn()

    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)

    await act(async () => {
      root!.render(
        createElement(PdfPage, {
          doc,
          pageNo: 1,
          scale: 1,
          rotationDelta: 0,
          visible: true,
          nightMode: true,
          onRenderState,
        }),
      )
      await Promise.resolve()
    })
    await act(async () => {
      tasks[0]!.resolve()
      await Promise.resolve()
      await Promise.resolve()
    })

    expect(page.render).toHaveBeenCalledTimes(1)
    expect(container.querySelectorAll('canvas').length).toBe(1)
    expect(container.querySelector('.pdf-night-images')).toBeNull()
  })

  it('renders both base and night-image canvases before swapping into DOM when opened directly in night mode', async () => {
    installFakeCanvasContext()
    const opList = {
      fnArray: [OPS.save, OPS.showText, OPS.paintImageXObject, OPS.showText, OPS.restore],
      argsArray: [null, [[]], ['img0', 40, 40], [[]], null],
    }
    const { doc, page, tasks } = makeMockDoc(opList)
    const onRenderState = vi.fn()

    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)

    await act(async () => {
      root!.render(
        createElement(PdfPage, {
          doc,
          pageNo: 1,
          scale: 1,
          rotationDelta: 0,
          visible: true,
          nightMode: true,
          onRenderState,
        }),
      )
      await Promise.resolve()
    })
    expect(page.render).toHaveBeenCalledTimes(1)

    // After base render settles, image overlay render begins before holder DOM swaps
    await act(async () => {
      tasks[0]!.resolve()
      await Promise.resolve()
      await Promise.resolve()
    })
    expect(page.render).toHaveBeenCalledTimes(2)
    expect(container.querySelectorAll('canvas').length).toBe(0)

    // After overlay render settles, both canvases swap into DOM together
    await act(async () => {
      tasks[1]!.resolve()
      await Promise.resolve()
      await Promise.resolve()
    })
    const canvases = container.querySelectorAll('canvas')
    expect(canvases.length).toBe(2)
    expect(canvases[0]!.classList.contains('pdf-night-images')).toBe(false)
    expect(canvases[1]!.classList.contains('pdf-night-images')).toBe(true)
    expect(onRenderState).toHaveBeenLastCalledWith(doc, 1, false)
  })

  it('renders and cleans up a .pdf-night-images overlay canvas on PdfThumb in night mode', async () => {
    installFakeCanvasContext()
    const opList = {
      fnArray: [OPS.save, OPS.showText, OPS.paintImageXObject, OPS.restore],
      argsArray: [null, [[]], ['img0', 40, 40], null],
    }
    const { doc, page, tasks, renderCalls } = makeMockDoc(opList)

    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)

    await act(async () => {
      root!.render(
        createElement(PdfThumb, {
          doc,
          pageNo: 1,
          rotationDelta: 0,
          visible: true,
          rasterW: 120,
          nightMode: true,
        }),
      )
      await Promise.resolve()
    })
    expect(page.render).toHaveBeenCalledTimes(1)

    await act(async () => {
      tasks[0]!.resolve()
      await Promise.resolve()
      await Promise.resolve()
    })

    expect(page.render).toHaveBeenCalledTimes(2)
    expect(renderCalls[1]!.canvas).toBeNull()
    expect(renderCalls[1]!.background).toBe('rgba(0, 0, 0, 0)')
    expect(renderCalls[1]!.operationsFilter!(1)).toBe(false)
    expect(renderCalls[1]!.operationsFilter!(2)).toBe(true)

    await act(async () => {
      tasks[1]!.resolve()
      await Promise.resolve()
      await Promise.resolve()
    })

    const overlay = container.querySelector<HTMLCanvasElement>('canvas.pdf-night-images')
    expect(overlay).not.toBeNull()
    expect(overlay!.width).toBe(120)
    expect(overlay!.height).toBe(60)

    // Scroll offscreen: releases both canvases
    await act(async () => {
      root!.render(
        createElement(PdfThumb, {
          doc,
          pageNo: 1,
          rotationDelta: 0,
          visible: false,
          rasterW: 120,
          nightMode: true,
        }),
      )
      await Promise.resolve()
    })
    const canvases = container.querySelectorAll('canvas')
    expect(canvases[0]!.width).toBe(0)
    expect(overlay!.width).toBe(0)
  })
})
