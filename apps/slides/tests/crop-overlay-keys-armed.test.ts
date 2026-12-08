/** The crop overlay answers Enter, Escape and an outside press from the moment it is in the page. */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { CropOverlay } from '../src/renderer/CropOverlay'
import { useEscOverlayOpen } from '../src/renderer/esc-overlay'

const box = { x: 10, y: 10, w: 100, h: 50 }
let mounted: { root: Root; container: HTMLElement } | null = null
afterEach(() => {
  mounted?.root.unmount()
  mounted?.container.remove()
  mounted = null
})

/** Renders without `act`, and runs `then` in the microtask after the overlay enters the page: before any later task. */
function whenFirstInPage(
  props: { onConfirm: () => void; onCancel: () => void },
  then: () => void,
): Promise<void> {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  mounted = { root, container }
  return new Promise((resolve) => {
    const seen = new MutationObserver(() => {
      if (!container.querySelector('.crop-overlay')) return
      seen.disconnect()
      then()
      resolve()
    })
    seen.observe(container, { childList: true, subtree: true })
    root.render(createElement(CropOverlay, { box, fullBox: box, ...props }))
  })
}

describe('the crop overlay, as soon as it is shown', () => {
  it('takes Enter', async () => {
    const onConfirm = vi.fn()
    await whenFirstInPage({ onConfirm, onCancel: vi.fn() }, () =>
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', cancelable: true })),
    )
    expect(onConfirm).toHaveBeenCalledTimes(1)
  })

  it('takes Escape', async () => {
    const onCancel = vi.fn()
    await whenFirstInPage({ onConfirm: vi.fn(), onCancel }, () =>
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', cancelable: true })),
    )
    expect(onCancel).toHaveBeenCalledTimes(1)
  })

  it('takes a press outside it', async () => {
    const onConfirm = vi.fn()
    await whenFirstInPage({ onConfirm, onCancel: vi.fn() }, () =>
      document.body.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })),
    )
    expect(onConfirm).toHaveBeenCalledTimes(1)
  })

  it('is on the Escape stack, so the global shortcuts leave the key to it', async () => {
    let open = false
    const Probe = (): null => {
      open = useEscOverlayOpen()
      return null
    }
    const probeAt = document.createElement('div')
    const probe = createRoot(probeAt)
    probe.render(createElement(Probe))
    await new Promise((r) => setTimeout(r, 0))
    let atMount = false
    await whenFirstInPage({ onConfirm: vi.fn(), onCancel: vi.fn() }, () => {
      atMount = open
    })
    // the store's subscribers render synchronously: by the microtask the probe has seen it
    expect(atMount).toBe(true)
    probe.unmount()
  })
})
