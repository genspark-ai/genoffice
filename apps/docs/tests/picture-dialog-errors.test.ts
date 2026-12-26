/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { CropDialog, CutoutDialog } from '../src/renderer/components/PictureDialogs'

const URL = 'data:image/png;base64,AAAA'
let root: Root
let host: HTMLElement
let shown: HTMLImageElement
beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  // the page already shows the picture
  shown = document.createElement('img')
  shown.setAttribute('src', URL)
  Object.defineProperties(shown, { naturalWidth: { value: 1040 }, naturalHeight: { value: 520 } })
  host = document.createElement('div')
  document.body.append(shown, host)
  root = createRoot(host)
  vi.stubGlobal(
    'Image',
    class {
      onerror: (() => void) | null = null
      set src(_: string) {
        queueMicrotask(() => this.onerror?.())
      }
    },
  )
})
afterEach(() => {
  act(() => root.unmount())
  host.remove()
  shown.remove()
  vi.unstubAllGlobals()
})

const mount = (dialog: typeof CropDialog | typeof CutoutDialog) =>
  act(async () =>
    root.render(createElement(dialog, { dataUrl: URL, onApply: () => {}, onCancel: () => {} })),
  )

describe('a picture that cannot be read', () => {
  it.each([
    ['Crop', CropDialog],
    ['Remove Background', CutoutDialog],
  ])('%s says so once, under the preview, which names it', async (_name, dialog) => {
    await mount(dialog)
    const stage = host.querySelector('.picture-stage')!
    const sentence = host.querySelector('[role="alert"]')!
    expect(stage.contains(sentence)).toBe(false)
    expect(stage.nextElementSibling!.contains(sentence)).toBe(true)
    expect(stage.classList.contains('failed')).toBe(true)
    expect(stage.getAttribute('aria-describedby')).toBe(sentence.id)
  })

  it('keeps the room of the picture', async () => {
    await mount(CutoutDialog)
    const canvas = host.querySelector('canvas')!
    expect([canvas.width, canvas.height]).toEqual([520, 260])
    expect(canvas.style.visibility).toBe('hidden')
  })
})
