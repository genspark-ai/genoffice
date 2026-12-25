/**
 * StampDialog / SignatureDialog accessibility: dialog semantics, Escape/backdrop
 * close, and focus-first-field with return-focus on unmount.
 */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'
import { StampDialog } from '../src/renderer/StampDialog'
import { SignatureDialog } from '../src/renderer/SignatureDialog'
import { SealDialog } from '../src/renderer/SealDialog'
import type { TFunc } from '../src/renderer/i18n/locale'

// Identity translator: keeps the test independent of locale data
const t = ((key: string) => key) as unknown as TFunc

let root: Root | null = null
let container: HTMLDivElement | null = null

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

afterEach(async () => {
  if (root) await act(async () => root?.unmount())
  container?.remove()
  root = null
  container = null
})

async function renderDialog(onCancel: () => void) {
  container = document.createElement('div')
  document.body.appendChild(container)
  root = createRoot(container)
  await act(async () => {
    root!.render(createElement(StampDialog, { t, onCancel, onApply: () => {} }))
    await Promise.resolve()
  })
  return container
}

describe('StampDialog a11y', () => {
  it('exposes dialog semantics labelled by the existing title key', async () => {
    const dialog = await renderDialog(() => {})
    const node = dialog.querySelector('[role="dialog"]')
    expect(node).not.toBeNull()
    expect(node!.getAttribute('aria-modal')).toBe('true')
    expect(node!.getAttribute('aria-label')).toBe('stampTitle')
  })

  it('closes on Escape and on backdrop click', async () => {
    const onCancel = vi.fn()
    const dialog = await renderDialog(onCancel)
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
      await Promise.resolve()
    })
    expect(onCancel).toHaveBeenCalledTimes(1)
    const mask = dialog.querySelector<HTMLElement>('.pdf-modal-mask')!
    await act(async () => {
      mask.dispatchEvent(new MouseEvent('click', { bubbles: true }))
      await Promise.resolve()
    })
    expect(onCancel).toHaveBeenCalledTimes(2)
  })

  it('focuses the first field on mount and returns focus on unmount', async () => {
    const opener = document.createElement('button')
    opener.textContent = 'opener'
    document.body.appendChild(opener)
    opener.focus()
    expect(document.activeElement).toBe(opener)
    try {
      const dialog = await renderDialog(() => {})
      const node = dialog.querySelector('[role="dialog"]')!
      const active = document.activeElement
      expect(active).not.toBeNull()
      expect(node.contains(active)).toBe(true)
      await act(async () => root!.unmount())
      root = null
      expect(document.activeElement).toBe(opener)
    } finally {
      opener.remove()
    }
  })
})

describe('SignatureDialog a11y', () => {
  beforeAll(() => {
    ;(window as unknown as { pdfApi: unknown }).pdfApi = {
      listSavedSignatures: () => Promise.resolve([]),
      removeSavedSignature: () => Promise.resolve(),
      addSavedSignature: () => Promise.resolve(),
    }
  })

  async function renderSign(onCancel: () => void) {
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
    await act(async () => {
      root!.render(
        createElement(SignatureDialog, { t, color: [0, 0, 0], onCancel, onConfirm: () => {} }),
      )
      await Promise.resolve()
    })
    return container
  }

  it('is a labelled modal that takes focus and closes on Escape', async () => {
    const opener = document.createElement('button')
    document.body.appendChild(opener)
    opener.focus()
    const onCancel = vi.fn()
    try {
      const host = await renderSign(onCancel)
      const node = host.querySelector('[role="dialog"]')!
      expect(node.getAttribute('aria-modal')).toBe('true')
      expect(node.getAttribute('aria-label')).toBe('signTitle')
      expect(node.contains(document.activeElement)).toBe(true)
      await act(async () => {
        window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
      })
      expect(onCancel).toHaveBeenCalledTimes(1)
      await act(async () => root!.unmount())
      root = null
      expect(document.activeElement).toBe(opener)
    } finally {
      opener.remove()
    }
  })

  it('exposes the image upload affordance as a button in image mode', async () => {
    const host = await renderSign(() => {})
    const tabs = host.querySelectorAll<HTMLButtonElement>('.pdf-sign-tab')
    await act(async () => {
      tabs[2]!.click()
    })
    const box = host.querySelector('.pdf-sign-imgbox')
    expect(box?.tagName).toBe('BUTTON')
  })
})

describe('SealDialog', () => {
  const picture = { kind: 'image', image: 'aGVsbG8=', width: 200, height: 100 } as const
  const added = vi.fn(() => Promise.resolve([]))

  beforeAll(() => {
    ;(window as unknown as { pdfApi: unknown }).pdfApi = {
      listSavedSignatures: () =>
        Promise.resolve([
          { id: 'sig', createdAt: 2, data: picture },
          { id: 'seal', createdAt: 1, data: { ...picture, sealWidthMm: 42 } },
        ]),
      removeSavedSignature: () => Promise.resolve(),
      addSavedSignature: added,
    }
  })

  async function renderSeal(props: {
    pageCount?: number
    onCancel?: () => void
    onConfirm?: (seal: unknown, pagingPages?: number[]) => void
  }) {
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
    await act(async () => {
      root!.render(
        createElement(SealDialog, {
          t,
          pageCount: props.pageCount ?? 5,
          onCancel: props.onCancel ?? (() => {}),
          onConfirm: props.onConfirm ?? (() => {}),
        }),
      )
      await Promise.resolve()
    })
    return container
  }

  it('is a labelled modal that closes on Escape', async () => {
    const onCancel = vi.fn()
    const host = await renderSeal({ onCancel })
    const node = host.querySelector('[role="dialog"]')!
    expect(node.getAttribute('aria-modal')).toBe('true')
    expect(node.getAttribute('aria-label')).toBe('sealTitle')
    // the hidden file input cannot take focus: it lands on the control that opens the picker
    expect(document.activeElement).toBe(node.querySelector('.pdf-sign-imgbox'))
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(onCancel).toHaveBeenCalledTimes(1)
  })

  it('lists saved seals only, and places one at its saved width', async () => {
    const onConfirm = vi.fn()
    const host = await renderSeal({ onConfirm })
    const picks = host.querySelectorAll<HTMLButtonElement>('.pdf-sign-saved-pick')
    expect(picks).toHaveLength(1)
    const place = host.querySelector<HTMLButtonElement>('.pdf-modal-btn.primary')!
    expect(place.disabled).toBe(true)
    await act(async () => picks[0]!.click())
    expect(host.querySelector<HTMLInputElement>('input[type="number"]')!.value).toBe('42')
    expect(place.disabled).toBe(false)
    await act(async () => place.click())
    expect(onConfirm).toHaveBeenCalledWith({ ...picture, sealWidthMm: 42 }, undefined)
    expect(added).toHaveBeenCalledWith({ ...picture, sealWidthMm: 42 })
  })

  const setValue = async (input: HTMLInputElement, value: string) => {
    const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
    await act(async () => {
      set.call(input, value)
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
  }

  it('offers a cross-page seal over all pages, or over the pages typed', async () => {
    const onConfirm = vi.fn()
    const host = await renderSeal({ onConfirm })
    await act(async () => host.querySelector<HTMLButtonElement>('.pdf-sign-saved-pick')!.click())
    const boxes = host.querySelectorAll<HTMLInputElement>('input[type="checkbox"]')
    await act(async () => boxes[1]!.click())
    const pages = host.querySelector<HTMLInputElement>('input:not([type])')!
    expect(pages.value).toBe('1-5')
    const place = host.querySelector<HTMLButtonElement>('.pdf-modal-btn.primary')!
    await setValue(pages, '3')
    expect(place.disabled).toBe(true)
    expect(pages.getAttribute('aria-invalid')).toBe('true')
    await setValue(pages, '2-4')
    await act(async () => place.click())
    expect(onConfirm).toHaveBeenCalledWith({ ...picture, sealWidthMm: 42 }, [2, 3, 4])
  })

  it('has no cross-page seal to offer on a one-page document', async () => {
    const host = await renderSeal({ pageCount: 1 })
    expect(host.querySelectorAll<HTMLInputElement>('input[type="checkbox"]')[1]!.disabled).toBe(
      true,
    )
  })

  it('keeps seals out of the signature list', async () => {
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
    await act(async () => {
      root!.render(
        createElement(SignatureDialog, {
          t,
          color: [0, 0, 0],
          onCancel: () => {},
          onConfirm: () => {},
        }),
      )
      await Promise.resolve()
    })
    expect(container.querySelectorAll('.pdf-sign-saved-pick')).toHaveLength(1)
  })
})
