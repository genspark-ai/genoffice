/** Page tools, Bates, measure scale and picture dialogs: keyboard contract and the values they report */
import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'
import { BatesDialog } from '../src/renderer/BatesDialog'
import { CropDialog, CutoutDialog, pngSize } from '../src/renderer/ImageDialogs'
import { MeasureScaleDialog } from '../src/renderer/MeasureScaleDialog'
import {
  MergePagesDialog,
  PageRangeDialog,
  PageSizeDialog,
  SplitFileDialog,
  SplitPagesDialog,
} from '../src/renderer/PageToolDialogs'
import { StaticTextDialog } from '../src/renderer/StaticTextDialog'
import type { TFunc } from '../src/renderer/i18n/locale'

const t = ((key: string) => key) as unknown as TFunc
const noop = (): void => {}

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
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
})

async function render(element: ReactElement): Promise<HTMLElement> {
  container = document.createElement('div')
  document.body.appendChild(container)
  root = createRoot(container)
  await act(async () => root!.render(element))
  return container.querySelector<HTMLElement>('[role="dialog"]')!
}

const press = (key: string, target: EventTarget = document.activeElement!) =>
  act(async () => {
    target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }))
  })

const type = (input: HTMLInputElement, value: string) =>
  act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })

/** the error stands right after the wrong field, and the field names it */
const explains = (field: Element): string | null => {
  const line = field.closest('.dlg-field')!.nextElementSibling!
  expect(line.classList.contains('pdf-field-error')).toBe(true)
  expect(field.getAttribute('aria-invalid')).toBe('true')
  expect(field.getAttribute('aria-describedby')!.split(' ')).toContain(line.id)
  return line.querySelector('[role="alert"]')?.textContent ?? null
}

const primary = (dialog: HTMLElement) =>
  dialog.querySelector<HTMLButtonElement>('.modal-actions .btn-primary')!

const range = (props: Partial<Parameters<typeof PageRangeDialog>[0]> = {}) =>
  createElement(PageRangeDialog, {
    t,
    title: 'extractRangeTitle',
    hint: 'extractRangeHint',
    pageCount: 6,
    value: '1',
    onChange: noop,
    onConfirm: noop,
    onCancel: noop,
    ...props,
  })

const splitFile = (props: Partial<Parameters<typeof SplitFileDialog>[0]> = {}) =>
  createElement(SplitFileDialog, {
    t,
    pageCount: 6,
    value: '1',
    onChange: noop,
    onConfirm: noop,
    onCancel: noop,
    ...props,
  })

const merge = (props: Partial<Parameters<typeof MergePagesDialog>[0]> = {}) =>
  createElement(MergePagesDialog, {
    t,
    pageCount: 8,
    count: '2',
    direction: 'vertical',
    separator: false,
    onCount: noop,
    onDirection: noop,
    onSeparator: noop,
    onConfirm: noop,
    onCancel: noop,
    ...props,
  })

const staticText = (props: Partial<Parameters<typeof StaticTextDialog>[0]> = {}) =>
  createElement(StaticTextDialog, {
    t,
    title: 'insertTextTitle',
    text: 'Hello',
    undrawable: false,
    size: 14,
    color: '#111111',
    align: 'left',
    onText: noop,
    onSize: noop,
    onColor: noop,
    onAlign: noop,
    onConfirm: noop,
    onCancel: noop,
    ...props,
  })

describe('every dialog', () => {
  const dialogs: [string, (cancel: () => void) => ReactElement][] = [
    ['insertTextTitle', (onCancel) => staticText({ onCancel })],
    ['extractRangeTitle', (onCancel) => range({ onCancel })],
    ['splitDlgTitle', (onCancel) => splitFile({ onCancel })],
    ['mergePages', (onCancel) => merge({ onCancel })],
    [
      'pageSize',
      (onCancel) => createElement(PageSizeDialog, { t, pageCount: 3, onPick: noop, onCancel }),
    ],
    [
      'splitPages',
      (onCancel) => createElement(SplitPagesDialog, { t, pageCount: 3, onPick: noop, onCancel }),
    ],
    [
      'batesTitle',
      (onClose) => createElement(BatesDialog, { t, pageCount: 3, onApply: noop, onClose }),
    ],
    [
      'measureScaleTitle',
      (onClose) => createElement(MeasureScaleDialog, { t, drawnPts: 72, onApply: noop, onClose }),
    ],
    [
      'imageCrop',
      (onCancel) => createElement(CropDialog, { t, image: '', onApply: noop, onCancel }),
    ],
    [
      'imageCutout',
      (onCancel) => createElement(CutoutDialog, { t, image: '', onApply: noop, onCancel }),
    ],
  ]

  it.each(dialogs)(
    '%s is a labelled modal that only Escape and Cancel close',
    async (name, make) => {
      const onCancel = vi.fn()
      const dialog = await render(make(onCancel))
      expect(dialog.getAttribute('aria-modal')).toBe('true')
      expect(dialog.getAttribute('aria-label')).toBe(name)
      expect(dialog.contains(document.activeElement)).toBe(true)
      await act(async () => dialog.parentElement!.click())
      expect(onCancel).not.toHaveBeenCalled()
      await press('Escape')
      expect(onCancel).toHaveBeenCalledTimes(1)
      const cancel = [...dialog.querySelectorAll<HTMLButtonElement>('.modal-actions button')].find(
        (b) => b.textContent === 'cancel',
      )!
      await act(async () => cancel.click())
      expect(onCancel).toHaveBeenCalledTimes(2)
    },
  )
})

describe('page tools', () => {
  it('confirms a range once on Enter', async () => {
    const onConfirm = vi.fn()
    const dialog = await render(range({ onConfirm }))
    const input = dialog.querySelector('input')!
    expect(document.activeElement).toBe(input)
    expect(input.closest('label')!.textContent).toBe('printPagesRange')
    expect(input.placeholder).toBe('1-6')
    expect(dialog.querySelector(`#${input.getAttribute('aria-describedby')}`)!.textContent).toBe(
      'extractRangeHint',
    )
    expect(input.getAttribute('aria-invalid')).toBe('false')
    await press('Enter')
    expect(onConfirm).toHaveBeenCalledTimes(1)
  })

  it('names the pages per file and the numbers it takes', async () => {
    const dialog = await render(splitFile())
    const input = dialog.querySelector('input')!
    expect(input.closest('label')!.querySelector('.dlg-label')!.textContent).toBe('splitDlgCount')
    expect([input.min, input.max]).toEqual(['1', '5'])
    expect(dialog.querySelector('#pdf-range-hint')!.textContent).toBe('1–5')
  })

  it('cannot split a file of one page', async () => {
    expect(primary(await render(splitFile({ pageCount: 1 }))).disabled).toBe(true)
  })

  it.each([
    ['range', (onConfirm: () => void) => range({ value: ' ', onConfirm })],
    ['split', (onConfirm: () => void) => splitFile({ value: '', onConfirm })],
    ['merge', (onConfirm: () => void) => merge({ count: '', onConfirm })],
  ])('%s cannot be confirmed while its field is empty', async (_name, make) => {
    const onConfirm = vi.fn()
    const dialog = await render(make(onConfirm))
    expect(primary(dialog).disabled).toBe(true)
    await press('Enter', dialog.querySelector('input')!)
    expect(onConfirm).not.toHaveBeenCalled()
  })

  it.each([
    ['9', true],
    ['0', true],
    ['3-2', true],
    ['x', true],
    ['2-', false],
    ['', false],
  ])('range %j: marked %j, never confirmed', async (value, marked) => {
    const onConfirm = vi.fn()
    const dialog = await render(range({ value, onConfirm }))
    const input = dialog.querySelector('input')!
    expect(input.getAttribute('aria-invalid')).toBe(String(marked))
    if (marked) expect(explains(input)).toBe('pagesRangeErr')
    else expect(dialog.querySelector('[role="alert"]')).toBeNull()
    expect(dialog.querySelector('.pdf-dlg-note')!.textContent).toBe('extractRangeHint')
    expect(primary(dialog).disabled).toBe(true)
    await press('Enter')
    expect(onConfirm).not.toHaveBeenCalled()
  })

  it.each([
    ['split 6', (onConfirm: () => void) => splitFile({ value: '6', onConfirm })],
    ['split 1.5', (onConfirm: () => void) => splitFile({ value: '1.5', onConfirm })],
    ['merge 1', (onConfirm: () => void) => merge({ count: '1', onConfirm })],
    ['merge 17', (onConfirm: () => void) => merge({ count: '17', onConfirm })],
  ])('%s is marked with its reason and cannot be confirmed', async (_name, make) => {
    const onConfirm = vi.fn()
    const dialog = await render(make(onConfirm))
    const input = dialog.querySelector('input')!
    expect(input.getAttribute('aria-invalid')).toBe('true')
    expect(explains(input)).toBe('numberRangeErr')
    expect(dialog.querySelector('#pdf-range-hint')!.textContent).toMatch(/^\d+–\d+$/)
    await press('Enter')
    expect(onConfirm).not.toHaveBeenCalled()
  })

  it('reports the merge options', async () => {
    const onCount = vi.fn()
    const onDirection = vi.fn()
    const onSeparator = vi.fn()
    const dialog = await render(merge({ onCount, onDirection, onSeparator }))
    await type(dialog.querySelector<HTMLInputElement>('input[type="number"]')!, '4')
    expect(onCount).toHaveBeenCalledWith('4')
    await act(async () => dialog.querySelector<HTMLInputElement>('input[type="radio"]')!.click())
    expect(onDirection).toHaveBeenCalledWith('horizontal')
    await act(async () => dialog.querySelector<HTMLInputElement>('input[type="checkbox"]')!.click())
    expect(onSeparator).toHaveBeenCalledWith(true)
  })

  it('applies a paper size at once and offers no OK', async () => {
    const onPick = vi.fn()
    const dialog = await render(
      createElement(PageSizeDialog, { t, pageCount: 3, onPick, onCancel: noop }),
    )
    const sizes = [...dialog.querySelectorAll<HTMLButtonElement>('.pdf-page-choices button')]
    expect(sizes.map((b) => b.textContent)).toEqual(['A3', 'A4', 'A5', 'Letter', 'Legal'])
    await act(async () => sizes[1]!.click())
    expect(onPick).toHaveBeenCalledWith(595, 842)
    expect(primary(dialog)).toBeNull()
  })
})

describe('StaticTextDialog', () => {
  it('keeps Enter in the text and needs some text to confirm', async () => {
    const onConfirm = vi.fn()
    const dialog = await render(staticText({ text: '  ', onConfirm }))
    expect(document.activeElement).toBe(dialog.querySelector('textarea'))
    await press('Enter')
    expect(onConfirm).not.toHaveBeenCalled()
    expect(primary(dialog).disabled).toBe(true)
  })

  it('explains a text no font can draw, and waits for another one', async () => {
    const onConfirm = vi.fn()
    const dialog = await render(staticText({ undrawable: true, onConfirm }))
    const field = dialog.querySelector('textarea')!
    const line = field.nextElementSibling!
    expect(line.querySelector('[role="alert"]')!.textContent).toBe('textNoFontErr')
    expect(field.getAttribute('aria-describedby')).toBe(line.id)
    expect(primary(dialog).disabled).toBe(true)
    await act(async () => root!.render(staticText({ text: 'Hi', onConfirm })))
    expect(dialog.querySelector('[role="alert"]')).toBeNull()
    await act(async () => primary(dialog).click())
    expect(onConfirm).toHaveBeenCalledTimes(1)
  })

  it('reports the colour as #rrggbb', async () => {
    const onColor = vi.fn()
    const onCancel = vi.fn()
    const dialog = await render(staticText({ onColor, onCancel }))
    const trigger = dialog.querySelector<HTMLButtonElement>('[aria-label="formTextColor"]')!
    expect(trigger.dataset.value).toBe('111111')
    await act(async () => trigger.click())
    await press('Escape')
    expect(onCancel).not.toHaveBeenCalled()
    await act(async () => trigger.click())
    await type(dialog.querySelector<HTMLInputElement>('input[type="color"]')!, '#ab12cd')
    expect(onColor).toHaveBeenLastCalledWith('#ab12cd')
  })
})

describe('BatesDialog', () => {
  it('hands back the configuration, with the default ink untouched', async () => {
    const onApply = vi.fn()
    const dialog = await render(
      createElement(BatesDialog, { t, pageCount: 3, onApply, onClose: noop }),
    )
    const prefix = dialog.querySelector<HTMLInputElement>('input[type="text"]')!
    await type(prefix, 'AB-')
    expect(dialog.querySelector('.pdf-bates-preview')!.textContent).toBe('AB-000001 … AB-000003')
    await press('Enter', prefix)
    expect(onApply).toHaveBeenCalledTimes(1)
    expect(onApply).toHaveBeenCalledWith({
      prefix: 'AB-',
      start: 1,
      digits: 6,
      fontSize: 10,
      color: [0.1, 0.1, 0.12],
      position: 'bottom-right',
      firstPage: 1,
      lastPage: null,
    })
  })

  it('cannot be applied while a number is missing', async () => {
    const dialog = await render(
      createElement(BatesDialog, { t, pageCount: 3, onApply: noop, onClose: noop }),
    )
    const start = dialog.querySelectorAll<HTMLInputElement>('input[type="number"]')[2]!
    await type(start, '')
    expect(primary(dialog).disabled).toBe(true)
    await type(start, '0')
    expect(primary(dialog).disabled).toBe(false)
  })

  it('says what is wrong and marks the field', async () => {
    const onApply = vi.fn()
    const dialog = await render(
      createElement(BatesDialog, { t, pageCount: 3, onApply, onClose: noop }),
    )
    const digits = dialog.querySelectorAll<HTMLInputElement>('input[type="number"]')[1]!
    await type(digits, '99')
    expect(primary(dialog).disabled).toBe(true)
    await press('Enter', digits)
    expect(onApply).not.toHaveBeenCalled()
    expect(explains(digits)).toBe('batesErrDigits')
    expect(dialog.querySelectorAll('.pdf-field-error')).toHaveLength(3)
    expect(dialog.querySelector('.pdf-dlg-note')!.textContent).toBe('batesHint')
    await type(digits, '6')
    expect(dialog.querySelector('[role="alert"]')).toBeNull()
    // the document has three pages
    const last = dialog.querySelectorAll<HTMLInputElement>('input[type="number"]')[4]!
    await type(last, '4')
    expect(explains(last)).toBe('numberRangeErr')
    expect(primary(dialog).disabled).toBe(true)
    // a wrong field further up is explained instead; both stay marked, and Enter goes to it
    const start = dialog.querySelectorAll<HTMLInputElement>('input[type="number"]')[2]!
    await type(start, '-1')
    expect(explains(start)).toBe('batesErrStart')
    expect(dialog.querySelectorAll('[role="alert"]')).toHaveLength(1)
    expect(last.getAttribute('aria-invalid')).toBe('true')
    last.focus()
    await press('Enter')
    expect(document.activeElement).toBe(start)
  })
})

describe('MeasureScaleDialog', () => {
  it('needs a length, then applies the scale once', async () => {
    const onApply = vi.fn()
    const dialog = await render(
      createElement(MeasureScaleDialog, { t, drawnPts: 100, onApply, onClose: noop }),
    )
    const [length, unit] = dialog.querySelectorAll('input')
    expect(primary(dialog).disabled).toBe(true)
    expect(dialog.querySelector('[role="alert"]')).toBeNull()
    await press('Enter')
    expect(onApply).not.toHaveBeenCalled()
    await type(length!, '-2')
    expect(primary(dialog).disabled).toBe(true)
    expect(explains(length!)).toBe('measureScaleErr')
    expect(dialog.querySelector('.pdf-dlg-note')!.textContent).toBe('measureScalePrompt')
    await type(length!, '5')
    expect(dialog.querySelector('[role="alert"]')).toBeNull()
    await type(unit!, ' ')
    expect(primary(dialog).disabled).toBe(true)
    // the empty unit is marked, and Enter leads to it
    expect(unit!.getAttribute('aria-invalid')).toBe('true')
    await press('Enter', length!)
    expect(document.activeElement).toBe(unit)
    await type(unit!, 'm')
    await press('Enter')
    expect(onApply).toHaveBeenCalledTimes(1)
    expect(onApply).toHaveBeenCalledWith(20, 'm')
  })
})

/** the sentence stands under the preview, never on it, and the preview names it */
function expectUnderPreview(dialog: HTMLElement) {
  const stage = dialog.querySelector('.pdf-picture-stage')!
  const sentence = dialog.querySelector('[role="alert"]')!
  expect(stage.contains(sentence)).toBe(false)
  expect(stage.nextElementSibling!.contains(sentence)).toBe(true)
  expect(stage.classList.contains('failed')).toBe(true)
  expect(sentence.id).not.toBe('')
  expect(stage.getAttribute('aria-describedby')).toBe(sentence.id)
}

/** the header of a 1040 x 520 PNG */
const PNG_HEAD = 'iVBORw0KGgoAAAANSUhEUgAABBAAAAIICAYAAAA='

describe('pngSize', () => {
  it('reads the header, and nothing from other bytes', () => {
    expect(pngSize(PNG_HEAD)).toEqual({ width: 1040, height: 520 })
    expect(pngSize('')).toBeNull()
    expect(pngSize('/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAgG')).toBeNull()
  })
})

describe('CropDialog', () => {
  async function renderCrop(onApply: () => void, onCancel: () => void, windowHeight = 768) {
    class LoadedImage {
      naturalWidth = 1000
      naturalHeight = 1000
      onload: (() => void) | null = null
      set src(_: string) {
        queueMicrotask(() => this.onload?.())
      }
    }
    vi.stubGlobal('Image', LoadedImage)
    vi.stubGlobal('innerHeight', windowHeight)
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
      drawImage: noop,
    } as never)
    vi.spyOn(HTMLCanvasElement.prototype, 'toDataURL').mockReturnValue('data:image/png;base64,AA')
    return render(
      createElement(CropDialog, {
        t,
        image: '',
        title: 'cropPages',
        extraFooter: createElement('input', { type: 'checkbox' }),
        onApply,
        onCancel,
      }),
    )
  }

  it('applies once on Enter wherever the focus is but on another button', async () => {
    const onApply = vi.fn()
    const onCancel = vi.fn()
    const dialog = await renderCrop(onApply, onCancel)
    expect(dialog.getAttribute('aria-label')).toBe('cropPages')
    expect(document.activeElement).toBe(primary(dialog))
    await press('Enter', dialog.querySelector('input[type="checkbox"]')!)
    expect(onApply).toHaveBeenCalledTimes(1)
    expect(onApply).toHaveBeenCalledWith('AA', { l: 0, t: 0, r: 1, b: 1 })
    dialog.focus()
    await press('Enter')
    expect(onApply).toHaveBeenCalledTimes(2)
    await press('Enter', document.body)
    expect(onApply).toHaveBeenCalledTimes(3)
    // left to the browser, which presses the button
    const enter = new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true })
    await act(async () => dialog.querySelector('.modal-actions button')!.dispatchEvent(enter))
    expect(enter.defaultPrevented).toBe(false)
    expect(onApply).toHaveBeenCalledTimes(3)
    expect(onCancel).not.toHaveBeenCalled()
  })

  it('takes no Enter while another dialog lies over it', async () => {
    const onApply = vi.fn()
    await renderCrop(onApply, noop)
    const over = document.body.appendChild(document.createElement('div'))
    const overRoot = createRoot(over)
    await act(async () => overRoot.render(range()))
    await press('Enter', document.body)
    expect(onApply).not.toHaveBeenCalled()
    await act(async () => overRoot.unmount())
    over.remove()
    await press('Enter', document.body)
    expect(onApply).toHaveBeenCalledTimes(1)
  })

  it('keeps the picture and turns Apply off when the crop fails', async () => {
    const onApply = vi.fn()
    const dialog = await renderCrop(onApply, noop)
    vi.spyOn(HTMLCanvasElement.prototype, 'toDataURL').mockImplementation(() => {
      throw new Error('no memory')
    })
    await act(async () => primary(dialog).click())
    expect(dialog.querySelector('[role="alert"]')!.textContent).toBe('imageProcessFail')
    expectUnderPreview(dialog)
    expect(dialog.querySelector('.pdf-crop-view img')).not.toBeNull()
    expect(primary(dialog).disabled).toBe(true)
    expect(onApply).not.toHaveBeenCalled()
  })

  it('drags a handle in fractions of a preview that fits a 480px window', async () => {
    const onApply = vi.fn()
    const dialog = await renderCrop(onApply, noop, 480)
    const view = dialog.querySelector<HTMLElement>('.pdf-crop-view')!
    const height = parseFloat(view.style.height)
    expect(height).toBeGreaterThan(160)
    expect(height).toBeLessThan(230)
    await act(async () => {
      dialog
        .querySelector('[data-handle="nw"]')!
        .dispatchEvent(new MouseEvent('mousedown', { bubbles: true, clientX: 0, clientY: 0 }))
      window.dispatchEvent(
        new MouseEvent('mousemove', { clientX: height / 2, clientY: height / 4 }),
      )
      window.dispatchEvent(new MouseEvent('mouseup'))
    })
    await act(async () => primary(dialog).click())
    expect(onApply).toHaveBeenCalledWith('AA', { l: 0.5, t: 0.25, r: 1, b: 1 })
  })
})

describe('CutoutDialog', () => {
  it('cannot be cancelled while it is being applied', async () => {
    vi.stubGlobal(
      'Image',
      class {
        naturalWidth = 2
        naturalHeight = 2
        onload: (() => void) | null = null
        set src(_: string) {
          queueMicrotask(() => this.onload?.())
        }
      },
    )
    vi.stubGlobal('ImageData', class {})
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
      drawImage: noop,
      putImageData: noop,
      getImageData: () => ({ data: new Uint8ClampedArray(16) }),
    } as never)
    vi.spyOn(HTMLCanvasElement.prototype, 'toDataURL').mockReturnValue('data:image/png;base64,AA')
    const onApply = vi.fn()
    const onCancel = vi.fn()
    const dialog = await render(createElement(CutoutDialog, { t, image: '', onApply, onCancel }))
    await act(async () => primary(dialog).click())
    await press('Escape')
    expect(onCancel).not.toHaveBeenCalled()
    await vi.waitFor(() => expect(onApply).toHaveBeenCalledWith('AA'))
  })

  it('leaves out the percentage when the picture cannot be read', async () => {
    vi.stubGlobal(
      'Image',
      class {
        onerror: (() => void) | null = null
        set src(_: string) {
          queueMicrotask(() => this.onerror?.())
        }
      },
    )
    const dialog = await render(
      createElement(CutoutDialog, { t, image: PNG_HEAD, onApply: noop, onCancel: noop }),
    )
    expectUnderPreview(dialog)
    const canvas = dialog.querySelector('canvas')!
    expect([canvas.width, canvas.height, canvas.hidden]).toEqual([520, 260, false])
    expect(canvas.style.visibility).toBe('hidden')
    expect(dialog.querySelector('[role="alert"]')!.textContent).toBe('imageLoadFail')
    const removed = [...dialog.querySelectorAll<HTMLElement>('.pdf-dlg-note span')]
    expect(removed.map((e) => [e.textContent, e.style.visibility])).toEqual([
      ['imageCutoutRemoved', 'hidden'],
    ])
    expect(primary(dialog).disabled).toBe(true)
  })
})
