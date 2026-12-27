import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

// drawing a slide needs a canvas
vi.mock('react-konva', () => ({}))
vi.mock('konva', () => ({ default: {} }))

import { FormatPane } from '../src/renderer/components/FormatPane'
import { t } from '../src/renderer/i18n/locale'
import { createIdRenewal } from '../src/renderer/renewed-ids'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

describe("the Size section while the picture's id is renewed", () => {
  let root: Root
  let host: HTMLElement
  beforeEach(() => {
    host = document.body.appendChild(document.createElement('div'))
    root = createRoot(host)
  })
  afterEach(() => {
    act(() => root.unmount())
    host.remove()
  })

  const picture = (sourceId: string, durableId: string) => ({
    type: 'picture',
    sourceId,
    durableId,
    dataUrl: 'data:,x',
    box: { x: 0, y: 0, w: 576, h: 320, rotationDeg: 0 },
  })
  const show = (node: unknown, onTransform: unknown) =>
    act(async () =>
      root.render(
        createElement(FormatPane as never, {
          node,
          onTransform,
          onAspectLock: () => {},
          onClose: () => {},
          viewScale: 1,
          sectionRequest: { section: 'size', nonce: 1 },
        }),
      ),
    )
  const scaleHeight = () =>
    [...host.querySelectorAll('.fp-prow')]
      .find((row) => row.textContent!.includes(t('paneSizeScaleH')))!
      .querySelector('input')!
  const type = (input: HTMLInputElement, value: string) =>
    act(async () => {
      input.focus()
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })

  it('keeps what is being typed, and sends it to the new id', async () => {
    const onTransform = vi.fn()
    await show(picture('pic_1', 'e_4'), onTransform)
    const input = scaleHeight()
    expect(input.value).toBe('100%')
    await type(input, '150')
    // the lock ticked just before lands now
    await show(picture('pic_2', 'e_4'), onTransform)
    expect(scaleHeight()).toBe(input)
    expect(input.value).toBe('150')
    expect(document.activeElement).toBe(input)
    await act(async () => input.blur())
    expect(onTransform).toHaveBeenCalledTimes(1)
    expect(onTransform.mock.calls[0]![0]).toBe('pic_2')
    expect(onTransform.mock.calls[0]![1]).toMatchObject({ h: 480 })
  })

  it('another picture starts with its own value', async () => {
    const onTransform = vi.fn()
    await show(picture('pic_1', 'e_4'), onTransform)
    await type(scaleHeight(), '150')
    await show(picture('pic_7', 'e_9'), onTransform)
    expect(scaleHeight().value).toBe('100%')
  })
})

describe('createIdRenewal', () => {
  const later = <T>() => {
    let done!: (value: T) => void
    let fail!: (error: Error) => void
    const promise = new Promise<T>((resolve, reject) => {
      done = resolve
      fail = reject
    })
    return { promise, done, fail }
  }
  type Ids = ReadonlyMap<string, string>

  it('an edit sent before the new id is here waits for it', async () => {
    const ids = createIdRenewal()
    expect(await ids.resolve('pic_1')).toBe('pic_1')
    const lock = later<Ids>()
    const tracked = ids.track(lock.promise)
    const sent = vi.fn()
    void ids.resolve('pic_1').then(sent)
    void ids.resolve('other').then(sent)
    await Promise.resolve()
    expect(sent).not.toHaveBeenCalled()
    lock.done(new Map([['pic_1', 'pic_2']]))
    await tracked
    expect(sent.mock.calls.flat().sort()).toEqual(['other', 'pic_2'])
    // landed: an id that is used again is not led anywhere
    expect(await ids.resolve('pic_1')).toBe('pic_1')
  })

  it('leads through two edits in a row', async () => {
    const ids = createIdRenewal()
    const [first, second] = [later<Ids>(), later<Ids>()]
    const both = [ids.track(first.promise), ids.track(second.promise)]
    const old = ids.resolve('pic_1')
    second.done(new Map([['pic_2', 'pic_3']]))
    first.done(new Map([['pic_1', 'pic_2']]))
    await Promise.all(both)
    expect(await old).toBe('pic_3')
  })

  it('an edit that fails holds nothing up', async () => {
    const ids = createIdRenewal()
    const lock = later<Ids>()
    const tracked = ids.track(lock.promise)
    const sent = ids.resolve('pic_1')
    lock.fail(new Error('no'))
    await expect(tracked).rejects.toThrow('no')
    expect(await sent).toBe('pic_1')
  })
})
