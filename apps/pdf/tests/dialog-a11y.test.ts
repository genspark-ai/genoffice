/**
 * StampDialog / SignatureDialog accessibility: dialog semantics, Escape
 * closes and a press outside does not, and focus-first-field with return-focus on unmount.
 */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'
import { StampDialog } from '../src/renderer/StampDialog'
import { SignatureDialog } from '../src/renderer/SignatureDialog'
import { SealDialog } from '../src/renderer/SealDialog'
import { DEFAULT_HEADER_FOOTER, DEFAULT_WATERMARK } from '../src/renderer/stamps'
import type { HeaderFooterConfig, WatermarkConfig } from '../src/renderer/stamps'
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

/** the error stands right after the wrong field's label, in the field's column, and the field names it */
const explains = (field: Element): string | null => {
  const line = field.closest('.dlg-field')!.nextElementSibling!
  expect(line.classList.contains('pdf-field-error')).toBe(true)
  expect(field.getAttribute('aria-invalid')).toBe('true')
  expect(field.getAttribute('aria-describedby')!.split(' ')).toContain(line.id)
  return line.querySelector('[role="alert"]')?.textContent ?? null
}

async function setValue(input: HTMLInputElement, value: string) {
  const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
  await act(async () => {
    set.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
}

async function renderDialog(
  onCancel: () => void,
  onApply: (wm: WatermarkConfig | null, hf: HeaderFooterConfig | null) => void = () => {},
) {
  container = document.createElement('div')
  document.body.appendChild(container)
  root = createRoot(container)
  await act(async () => {
    root!.render(createElement(StampDialog, { t, onCancel, onApply }))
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

  it('closes on Escape, not on a press outside', async () => {
    const onCancel = vi.fn()
    const dialog = await renderDialog(onCancel)
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
      await Promise.resolve()
    })
    expect(onCancel).toHaveBeenCalledTimes(1)
    const mask = dialog.querySelector<HTMLElement>('.modal-backdrop')!
    await act(async () => {
      mask.dispatchEvent(new MouseEvent('click', { bubbles: true }))
      await Promise.resolve()
    })
    expect(onCancel).toHaveBeenCalledTimes(1)
  })

  it('waits for a usable start number', async () => {
    const onApply = vi.fn()
    const dialog = await renderDialog(() => {}, onApply)
    const start = dialog.querySelector<HTMLInputElement>('input[type="number"]')!
    const ok = dialog.querySelector<HTMLButtonElement>('.btn-primary')!
    const [watermark, headerFooter] = dialog.querySelectorAll<HTMLElement>('[role="tab"]')
    await act(async () => headerFooter!.click())
    await setValue(start, '0')
    expect(explains(start)).toBe('numberMinErr')
    expect(dialog.textContent).toContain('hfTokenHint')
    expect(ok.disabled).toBe(true)
    // from the other tab, where the message is out of sight, OK leads to the field
    await act(async () => watermark!.click())
    expect(ok.disabled).toBe(false)
    await act(async () => ok.click())
    expect(onApply).not.toHaveBeenCalled()
    expect(headerFooter!.getAttribute('aria-selected')).toBe('true')
    expect(document.activeElement).toBe(start)
    await setValue(start, '5')
    await act(async () => ok.click())
    expect(onApply).toHaveBeenCalledWith(null, { ...DEFAULT_HEADER_FOOTER, startAt: 5 })
  })

  it('counts from the start number only while something shows it', async () => {
    const onApply = vi.fn()
    const dialog = await renderDialog(() => {}, onApply)
    await act(async () => dialog.querySelectorAll<HTMLElement>('[role="tab"]')[1]!.click())
    const start = () => dialog.querySelector<HTMLInputElement>('input[type="number"]')
    const ok = dialog.querySelector<HTMLButtonElement>('.btn-primary')!
    const header = dialog.querySelectorAll<HTMLInputElement>('.dlg-field > input')[1]!
    await setValue(start()!, '-5')
    await act(async () => dialog.querySelector<HTMLInputElement>('[type="checkbox"]')!.click())
    await setValue(header, 'Page {page}')
    expect(explains(start()!)).toBe('numberMinErr')
    expect(ok.disabled).toBe(true)
    await setValue(start()!, '5')
    await act(async () => ok.click())
    const text = { ...DEFAULT_HEADER_FOOTER, pageNumber: false }
    expect(onApply).toHaveBeenLastCalledWith(null, {
      ...text,
      headerLeft: 'Page {page}',
      startAt: 5,
    })
    // nothing shows a number any more: the wrong one is out of sight and out of use
    await setValue(start()!, '-5')
    await setValue(header, 'Draft')
    expect(start()).toBeNull()
    await act(async () => ok.click())
    expect(onApply).toHaveBeenLastCalledWith(null, { ...text, headerLeft: 'Draft', startAt: 1 })
  })

  it('applies the text and the picked colour in the form the stamps take', async () => {
    const onApply = vi.fn()
    const dialog = await renderDialog(() => {}, onApply)
    await setValue(dialog.querySelector<HTMLInputElement>('.dlg-field > input')!, 'DRAFT')
    await act(async () => dialog.querySelector<HTMLButtonElement>('.color-dd .gs-dd-btn')!.click())
    await setValue(dialog.querySelector<HTMLInputElement>('input[type="color"]')!, '#00ab7f')
    await act(async () => dialog.querySelector<HTMLButtonElement>('.btn-primary')!.click())
    expect(onApply).toHaveBeenCalledWith(
      { ...DEFAULT_WATERMARK, text: 'DRAFT', color: '#00ab7f' },
      DEFAULT_HEADER_FOOTER,
    )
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

  async function renderSign(onCancel: () => void, onConfirm: (sig: unknown) => void = () => {}) {
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
    await act(async () => {
      root!.render(createElement(SignatureDialog, { t, color: [0, 0, 0], onCancel, onConfirm }))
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
    const tabs = host.querySelectorAll<HTMLButtonElement>('[role="tab"]')
    await act(async () => {
      tabs[2]!.click()
    })
    const box = host.querySelector('.sign-image')
    expect(box?.tagName).toBe('BUTTON')
  })

  it('can place a drawing only while the pad holds one', async () => {
    const context = vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
      clearRect: () => {},
      beginPath: () => {},
      moveTo: () => {},
      lineTo: () => {},
      stroke: () => {},
    } as unknown as RenderingContext)
    const capture = HTMLCanvasElement.prototype.setPointerCapture
    HTMLCanvasElement.prototype.setPointerCapture = () => {}
    try {
      const host = await renderSign(() => {})
      const place = host.querySelector<HTMLButtonElement>('.btn-primary')!
      const pad = host.querySelector('canvas')!
      const point = (type: string, clientX: number) =>
        act(async () => {
          pad.dispatchEvent(new MouseEvent(type, { bubbles: true, clientX, clientY: 20 }))
        })
      expect(place.disabled).toBe(true)
      await point('pointerdown', 10)
      expect(place.disabled).toBe(true)
      await point('pointermove', 60)
      await point('pointerup', 60)
      expect(place.disabled).toBe(false)
      const clear = host.querySelector<HTMLButtonElement>('.modal-actions button')!
      expect(clear.textContent).toBe('signClear')
      await act(async () => clear.click())
      expect(place.disabled).toBe(true)
    } finally {
      context.mockRestore()
      HTMLCanvasElement.prototype.setPointerCapture = capture
    }
  })

  it('confirms a typed signature exactly once on Enter', async () => {
    const context = vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
      clearRect: () => {},
      fillText: () => {},
      measureText: () => ({
        actualBoundingBoxLeft: 0,
        actualBoundingBoxRight: 300,
        actualBoundingBoxAscent: 150,
        actualBoundingBoxDescent: 40,
      }),
    } as unknown as RenderingContext)
    const bitmap = vi
      .spyOn(HTMLCanvasElement.prototype, 'toDataURL')
      .mockReturnValue('data:image/png;base64,AAAA')
    try {
      const onConfirm = vi.fn()
      const host = await renderSign(() => {}, onConfirm)
      await act(async () => host.querySelectorAll<HTMLButtonElement>('[role="tab"]')[1]!.click())
      const input = host.querySelector<HTMLInputElement>('input.dlg-input')!
      expect(document.activeElement).toBe(input)
      await setValue(input, 'Ada')
      await act(async () => {
        input.dispatchEvent(
          new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }),
        )
      })
      expect(onConfirm).toHaveBeenCalledTimes(1)
      expect(onConfirm).toHaveBeenCalledWith(
        expect.objectContaining({ kind: 'image', image: 'AAAA' }),
      )
    } finally {
      context.mockRestore()
      bitmap.mockRestore()
    }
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
    expect(document.activeElement).toBe(node.querySelector('.sign-image'))
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(onCancel).toHaveBeenCalledTimes(1)
  })

  it('lists saved seals only, and places one at its saved width', async () => {
    const onConfirm = vi.fn()
    const host = await renderSeal({ onConfirm })
    const picks = host.querySelectorAll<HTMLButtonElement>('.sign-saved-pick')
    expect(picks).toHaveLength(1)
    const place = host.querySelector<HTMLButtonElement>('.modal-actions .btn-primary')!
    expect(place.disabled).toBe(true)
    await act(async () => picks[0]!.click())
    expect(host.querySelector<HTMLInputElement>('input[type="number"]')!.value).toBe('42')
    expect(place.disabled).toBe(false)
    await act(async () => place.click())
    expect(onConfirm).toHaveBeenCalledWith({ ...picture, sealWidthMm: 42 }, undefined)
    expect(added).toHaveBeenCalledWith({ ...picture, sealWidthMm: 42 })
  })

  it('offers a cross-page seal over all pages, or over the pages typed', async () => {
    const onConfirm = vi.fn()
    const host = await renderSeal({ onConfirm })
    await act(async () => host.querySelector<HTMLButtonElement>('.sign-saved-pick')!.click())
    const boxes = host.querySelectorAll<HTMLInputElement>('input[type="checkbox"]')
    await act(async () => boxes[1]!.click())
    const pages = host.querySelector<HTMLInputElement>('input:not([type])')!
    expect(pages.value).toBe('1-5')
    const place = host.querySelector<HTMLButtonElement>('.modal-actions .btn-primary')!
    await setValue(pages, '3')
    expect(place.disabled).toBe(true)
    expect(explains(pages)).toBe('sealPagingErr')
    expect(host.querySelector('.pdf-dlg-note')!.textContent).toBe('sealPagingHint')
    const width = host.querySelector<HTMLInputElement>('input[type="number"]')!
    await setValue(width, '900')
    expect(explains(width)).toBe('sealWidthErr')
    expect(host.querySelectorAll('[role="alert"]')).toHaveLength(1)
    await setValue(width, '42')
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
    expect(container.querySelectorAll('.sign-saved-pick')).toHaveLength(1)
  })
})
