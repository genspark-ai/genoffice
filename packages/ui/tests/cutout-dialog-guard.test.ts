/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { CutoutDialog, type ImageDialogLabels } from '../src/image-dialogs'

const WIDTH = 200
const HEIGHT = 200

interface Box {
  x: number
  y: number
  w: number
  h: number
  grey: number
}

/** a grey 200x200 picture on a background of 120, as the canvas would hand its pixels over */
function pixelsOf(boxes: Box[]): { data: Uint8ClampedArray; width: number; height: number } {
  const data = new Uint8ClampedArray(WIDTH * HEIGHT * 4)
  for (let i = 0; i < WIDTH * HEIGHT; i++) data.set([120, 120, 120, 255], i * 4)
  for (const box of boxes)
    for (let y = box.y; y < box.y + box.h; y++)
      for (let x = box.x; x < box.x + box.w; x++)
        data.set([box.grey, box.grey, box.grey, 255], (y * WIDTH + x) * 4)
  return { data, width: WIDTH, height: HEIGHT }
}

// a picture too large for the preview: the dialog works on a copy of 520 pixels a side
const LARGE = 600
const PREVIEW = 520

/** a grey square of `size` pixels a side on a background of 120 */
function squareOf(
  size: number,
  boxes: Box[],
): { data: Uint8ClampedArray; width: number; height: number } {
  const data = new Uint8ClampedArray(size * size * 4)
  for (let i = 0; i < size * size; i++) data.set([120, 120, 120, 255], i * 4)
  for (const box of boxes)
    for (let y = box.y; y < box.y + box.h; y++)
      for (let x = box.x; x < box.x + box.w; x++)
        data.set([box.grey, box.grey, box.grey, 255], (y * size + x) * 4)
  return { data, width: size, height: size }
}

// 50 grey levels off the background: gone at the starting tolerance of 30, kept at 19 and under
const PALE: Box = { x: 40, y: 40, w: 60, h: 60, grey: 170 }
// 130 levels off: kept up to 50
const DARK: Box = { x: 140, y: 140, w: 12, h: 13, grey: 250 }

let root: Root
let host: HTMLElement
let onApply: ReturnType<typeof vi.fn<(png: string) => void>>

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  // the preview is drawn as soon as the slider moves
  vi.stubGlobal('requestAnimationFrame', (run: FrameRequestCallback) => {
    run(0)
    return 0
  })
  vi.stubGlobal('cancelAnimationFrame', () => {})
  vi.stubGlobal('ImageData', class {})
  vi.spyOn(HTMLCanvasElement.prototype, 'toDataURL').mockReturnValue('data:image/png;base64,AA')
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
  onApply = vi.fn<(png: string) => void>()
})
afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.useRealTimers()
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
})

/**
 * Remove Background open on a picture of these boxes, its preview drawn. With `large`, the
 * picture is LARGE a side and holds those boxes, and `boxes` are what its scaled-down preview shows.
 */
async function open(boxes: Box[], large?: Box[]): Promise<void> {
  const pixels = large ? squareOf(PREVIEW, boxes) : pixelsOf(boxes)
  const picture = large ? squareOf(LARGE, large) : pixels
  let onload: (() => void) | null = null
  vi.stubGlobal(
    'Image',
    class {
      naturalWidth = picture.width
      naturalHeight = picture.height
      set onload(run: () => void) {
        onload = run
      }
      set src(_: string) {}
    },
  )
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
    drawImage() {},
    getImageData: (_x: number, _y: number, width: number) =>
      width === picture.width ? picture : pixels,
    putImageData() {},
  } as never)
  await act(async () =>
    root.render(
      createElement(CutoutDialog, {
        labels: LABELS,
        image: 'data:,x',
        onApply,
        onCancel: () => {},
      }),
    ),
  )
  await act(async () => onload!())
}

const slider = () => host.querySelector<HTMLInputElement>('input[type="range"]')!
const applyButton = () => host.querySelector<HTMLButtonElement>('.gs-imgdlg-btn.primary')!
const stage = () => host.querySelector('.gs-imgdlg-stage')!
const sentence = () => host.querySelector('.gs-imgdlg-error-slot > p')

function setTolerance(value: number): void {
  const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
  act(() => {
    set.call(slider(), String(value))
    slider().dispatchEvent(new Event('input', { bubbles: true }))
  })
}

/** Apply works after a short wait, which the test runs through; the slider is left as stubbed */
const applyTimer = () => vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] })

const LABELS: ImageDialogLabels = {
  cancel: 'Cancel',
  apply: 'Apply',
  applying: 'Processing',
  loading: 'Loading',
  loadFailed: 'Failed to load image',
  processFailed: 'Image processing failed',
  cutoutTitle: 'Remove Background',
  tolerance: 'Tolerance',
  cutoutHint: 'Hint.',
  cutoutRemoved: (pct) => ` ${pct}% removed`,
  cutoutAlmostAll: 'Almost all of it would go',
  cropTitle: 'Crop',
  cropHint: 'Crop hint',
}

describe('the shared Remove Background about to take the whole picture', () => {
  it('says so under the preview and refuses Apply, until the tolerance is lowered', async () => {
    await open([PALE])
    expect(slider().value).toBe('30')
    expect(sentence()?.textContent === LABELS.cutoutAlmostAll).toBe(true)
    expect(sentence()!.className).toBe('gs-imgdlg-error')
    expect(sentence()!.getAttribute('role')).toBe('alert')
    expect(stage().classList.contains('failed')).toBe(true)
    expect(stage().getAttribute('aria-describedby')).toBe(sentence()!.id)
    expect(applyButton().disabled).toBe(true)

    setTolerance(19)
    expect(sentence()).toBeNull()
    expect(stage().classList.contains('failed')).toBe(false)
    expect(stage().hasAttribute('aria-describedby')).toBe(false)
    expect(applyButton().disabled).toBe(false)

    setTolerance(20)
    expect(sentence()?.className).toBe('gs-imgdlg-error')
    expect(applyButton().disabled).toBe(true)
  })

  it('applies once the tolerance is back in range', async () => {
    applyTimer()
    await open([PALE])
    act(() => applyButton().click())
    act(() => void vi.runAllTimers())
    expect(onApply).not.toHaveBeenCalled()

    setTolerance(10)
    act(() => applyButton().click())
    act(() => void vi.runAllTimers())
    expect(onApply).toHaveBeenCalledWith('AA')
  })

  it('only says so, and still applies, when a small part of the subject stays', async () => {
    applyTimer()
    await open([PALE, DARK])
    expect(sentence()?.textContent === LABELS.cutoutAlmostAll).toBe(true)
    expect(sentence()!.className).toBe('gs-imgdlg-note')
    expect(sentence()!.getAttribute('role')).toBe('status')
    expect(stage().classList.contains('failed')).toBe(false)
    expect(stage().getAttribute('aria-describedby')).toBe(sentence()!.id)
    expect(applyButton().disabled).toBe(false)
    act(() => applyButton().click())
    act(() => void vi.runAllTimers())
    expect(onApply).toHaveBeenCalledTimes(1)
  })

  it('leaves a very small subject on a plain background alone', async () => {
    // 36 of 40 000 pixels stay: 99.91% of the picture is removed
    await open([{ x: 97, y: 97, w: 6, h: 6, grey: 250 }])
    expect(sentence()).toBeNull()
    expect(applyButton().disabled).toBe(false)
    setTolerance(50)
    expect(sentence()).toBeNull()
    expect(applyButton().disabled).toBe(false)
    // the subject itself is within this tolerance: nothing would be left
    setTolerance(52)
    expect(sentence()?.className).toBe('gs-imgdlg-error')
    expect(applyButton().disabled).toBe(true)
  })

  it('judges the result itself when Apply gets ahead of the preview', async () => {
    applyTimer()
    await open([PALE])
    setTolerance(19)
    expect(applyButton().disabled).toBe(false)
    // the slider moves, and Apply is pressed before the frame that draws the preview
    vi.stubGlobal('requestAnimationFrame', () => 1)
    setTolerance(30)
    expect(applyButton().disabled).toBe(false)
    act(() => applyButton().click())
    act(() => void vi.runAllTimers())
    expect(onApply).not.toHaveBeenCalled()
    expect(sentence()?.className).toBe('gs-imgdlg-error')
    expect(applyButton().disabled).toBe(true)
  })

  it('does not refuse a subject that only the scaled-down preview has lost', async () => {
    applyTimer()
    // 36 pixels of the picture, none of its preview
    await open([], [{ x: 297, y: 297, w: 6, h: 6, grey: 250 }])
    expect(sentence()?.className).toBe('gs-imgdlg-note')
    expect(applyButton().disabled).toBe(false)
    act(() => applyButton().click())
    act(() => void vi.runAllTimers())
    expect(onApply).toHaveBeenCalledTimes(1)
  })

  it('refuses at Apply when the picture itself would keep nothing', async () => {
    applyTimer()
    await open([], [{ x: 297, y: 297, w: 6, h: 6, grey: 250 }])
    // the subject itself is within this tolerance
    setTolerance(52)
    expect(applyButton().disabled).toBe(false)
    act(() => applyButton().click())
    act(() => void vi.runAllTimers())
    expect(onApply).not.toHaveBeenCalled()
    expect(sentence()?.className).toBe('gs-imgdlg-error')
    expect(applyButton().disabled).toBe(true)
  })

  it('still refuses a large picture that is all background', async () => {
    await open([], [])
    expect(sentence()?.className).toBe('gs-imgdlg-error')
    expect(applyButton().disabled).toBe(true)
  })
})
