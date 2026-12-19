import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { waitForMeasurementResources } from '../src/renderer/editor/model-measure-presentation'

let root: HTMLElement
const previousFonts = Object.getOwnPropertyDescriptor(document, 'fonts')
beforeEach(() => {
  root = document.createElement('div')
  root.className = 'ProseMirror measuring-natural'
  document.body.append(root)
  Object.defineProperty(document, 'fonts', {
    configurable: true,
    value: { ready: Promise.resolve() },
  })
})
afterEach(() => {
  root.remove()
  if (previousFonts) Object.defineProperty(document, 'fonts', previousFonts)
  else Reflect.deleteProperty(document, 'fonts')
})

function image() {
  const img = document.createElement('img')
  img.src = 'photo.png'
  img.width = 16
  img.style.height = '12.5px'
  const computed = vi.fn(() => ({ unit: 'px', value: 16 }))
  Object.defineProperty(img, 'computedStyleMap', {
    configurable: true,
    value: () => ({ get: computed }),
  })
  const decode = vi.fn().mockResolvedValue(undefined)
  img.decode = decode
  Object.defineProperties(img, {
    complete: { configurable: true, value: false },
    naturalWidth: { configurable: true, value: 16 },
    naturalHeight: { configurable: true, value: 12 },
  })
  root.append(img)
  return { img, computed, decode }
}

it('awaits pending sized resources and accepts a previously loaded bitmap without decoding', async () => {
  const { img, decode } = image()
  const listen = vi.spyOn(img, 'addEventListener')
  const ready = waitForMeasurementResources(root, new AbortController().signal)
  const listeners = (listen.mock.calls[0][2] as AddEventListenerOptions).signal!
  const completed = vi.fn()
  void ready.then(completed)
  await new Promise((resolve) => setTimeout(resolve, 0))
  expect(completed).not.toHaveBeenCalled()
  expect(listeners.aborted).toBe(false)
  Object.defineProperty(img, 'complete', { value: true })
  img.dispatchEvent(new Event('load'))
  await ready
  expect(listeners.aborted).toBe(true)
  await waitForMeasurementResources(root, new AbortController().signal)
  expect(decode).not.toHaveBeenCalled()
})

it('measures a loaded fixed-size image whose pixel decode can fail', async () => {
  const { img, decode } = image()
  Object.defineProperty(img, 'complete', { value: true })
  decode.mockRejectedValue(new DOMException('Pixel decode failed', 'EncodingError'))
  await expect(
    waitForMeasurementResources(root, new AbortController().signal),
  ).resolves.toBeUndefined()
  expect(decode).not.toHaveBeenCalled()
})

it.each([
  'detached',
  'visible',
  'lazy',
  'intrinsic',
  'percentage',
  'cascade-auto',
  'cascade-zero',
  'no-typed-css',
])('decodes normally for %s', async (kind) => {
  const { img, computed, decode } = image()
  if (kind === 'detached') root.remove()
  if (kind === 'visible') root.classList.remove('measuring-natural')
  if (kind === 'lazy') img.loading = 'lazy'
  if (kind === 'intrinsic') img.removeAttribute('width')
  if (kind === 'percentage') img.style.width = '100%'
  if (kind === 'cascade-auto') computed.mockReturnValueOnce({ unit: '', value: 0 })
  if (kind === 'cascade-zero') computed.mockReturnValueOnce({ unit: 'px', value: 0 })
  if (kind === 'no-typed-css') Object.defineProperty(img, 'computedStyleMap', { value: undefined })
  await waitForMeasurementResources(root, new AbortController().signal)
  expect(decode).toHaveBeenCalledOnce()
})

it.each(['error', 'broken', 'abort'])(
  'rejects %s and removes pending sibling image listeners',
  async (kind) => {
    const sibling = image()
    const listen = vi.spyOn(sibling.img, 'addEventListener')
    const { img, decode } = image()
    if (kind === 'broken')
      Object.defineProperties(img, { complete: { value: true }, naturalWidth: { value: 0 } })
    const run = new AbortController()
    const ready = waitForMeasurementResources(root, run.signal)
    if (kind === 'error') img.dispatchEvent(new Event('error'))
    if (kind === 'abort') run.abort()
    await expect(ready).rejects.toHaveProperty(
      'name',
      kind === 'abort' ? 'AbortError' : 'EncodingError',
    )
    expect((listen.mock.calls[0][2] as AddEventListenerOptions).signal?.aborted).toBe(true)
    expect(decode).not.toHaveBeenCalled()
  },
)

it.each(['loaded', 'error', 'broken', 'abort'])('settles a print image on %s', async (kind) => {
  const { img, decode } = image()
  img.loading = 'lazy'
  if (kind === 'broken')
    Object.defineProperties(img, { complete: { value: true }, naturalWidth: { value: 0 } })
  const job = new AbortController()
  const ready = waitForMeasurementResources(root, job.signal, 'output')
  expect(img.loading).toBe('eager')
  if (kind === 'abort') {
    job.abort()
    await expect(ready).rejects.toHaveProperty('name', 'AbortError')
  } else {
    if (kind === 'error') img.dispatchEvent(new Event('error'))
    if (kind === 'loaded') {
      Object.defineProperty(img, 'complete', { value: true })
      img.dispatchEvent(new Event('load'))
    }
    await ready
  }
  expect(decode).not.toHaveBeenCalled()
})
