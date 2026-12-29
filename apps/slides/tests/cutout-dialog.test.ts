/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { CutoutDialog } from '../src/renderer/components/CutoutDialog'

let root: Root
let host: HTMLElement
beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})
afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
})

it('a picture that cannot be read keeps its room, with one sentence under the preview', async () => {
  vi.stubGlobal(
    'Image',
    class {
      onerror: (() => void) | null = null
      set src(_: string) {
        queueMicrotask(() => this.onerror?.())
      }
    },
  )
  await act(async () =>
    root.render(
      createElement(CutoutDialog, {
        dataUrl: 'data:,x',
        size: { width: 1040, height: 520 },
        onApply: () => {},
        onCancel: () => {},
      }),
    ),
  )
  const stage = host.querySelector('.cutout-preview')!
  const sentence = host.querySelector('[role="alert"]')!
  expect(stage.contains(sentence)).toBe(false)
  expect(stage.nextElementSibling!.contains(sentence)).toBe(true)
  expect(stage.classList.contains('failed')).toBe(true)
  expect(stage.getAttribute('aria-describedby')).toBe(sentence.id)
  const canvas = host.querySelector('canvas')!
  expect([canvas.width, canvas.height, canvas.hidden]).toEqual([520, 260, false])
})
