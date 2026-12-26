// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'

import { AllowEditRangesDialog } from '../src/renderer/AllowEditRangesDialog'
import { ChangeWorkbookPasswordDialog } from '../src/renderer/ChangeWorkbookPasswordDialog'
import { EncryptedWorkbookPasswordDialog } from '../src/renderer/EncryptedWorkbookPasswordDialog'
import { FillSeriesDialog } from '../src/renderer/FillSeriesDialog'
import { GoalSeekDialog } from '../src/renderer/GoalSeekDialog'
import { GoToDialog } from '../src/renderer/GoToDialog'
import { PivotDialog } from '../src/renderer/PivotDialog'
import { ProtectSheetDialog } from '../src/renderer/ProtectSheetDialog'
import { ScreenshotDialog } from '../src/renderer/ScreenshotDialog'
import { ZoomDialog } from '../src/renderer/ZoomDialog'

let root: Root | null = null

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

afterEach(async () => {
  await act(async () => root?.unmount())
  root = null
  document.body.innerHTML = ''
  vi.unstubAllGlobals()
})

async function mount(element: React.ReactElement): Promise<void> {
  root = createRoot(document.body.appendChild(document.createElement('div')))
  await act(async () => root!.render(element))
}

const fields = (): HTMLInputElement[] => [
  ...document.querySelectorAll<HTMLInputElement>('.dlg-body input'),
]
const primary = (): HTMLButtonElement => document.querySelector('.modal-actions .primary')!
const problem = (): string | null => document.querySelector('[role="alert"]')?.textContent ?? null
const click = (element: HTMLElement): Promise<void> => act(async () => element.click())
const type = (input: HTMLInputElement, value: string): Promise<void> =>
  act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
/// False when the key was taken.
async function press(target: Element, key: string, init: KeyboardEventInit = {}): Promise<boolean> {
  let passed = true
  await act(async () => {
    passed = target.dispatchEvent(
      new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...init }),
    )
  })
  return passed
}

describe('Enter in a field', () => {
  const nothing = (): void => undefined
  const DIALOGS: readonly [string, () => React.ReactElement][] = [
    ['Go To', () => createElement(GoToDialog, { names: [], onGo: () => null, onClose: nothing })],
    [
      'Protect Sheet',
      () =>
        createElement(ProtectSheetDialog, {
          mode: 'unprotect',
          onProtect: async () => null,
          onUnprotect: async () => null,
          onClose: nothing,
        }),
    ],
    [
      'Allow Edit Ranges',
      () =>
        createElement(AllowEditRangesDialog, {
          ranges: [],
          defaultRef: 'A1',
          onApply: () => null,
          onClose: nothing,
        }),
    ],
    [
      'Change Password',
      () =>
        createElement(ChangeWorkbookPasswordDialog, {
          onSubmit: async () => null,
          onClose: nothing,
        }),
    ],
    [
      'Password',
      () =>
        createElement(EncryptedWorkbookPasswordDialog, {
          failure: null,
          onSubmit: nothing,
          onClose: nothing,
        }),
    ],
  ]

  it.each(DIALOGS)('%s: goes no further, the opener has the focus by then', async (_name, make) => {
    await mount(make())
    expect(await press(fields().at(-1)!, 'Enter')).toBe(false)
  })
})

describe('keys of an IME', () => {
  it('neither confirm nor close', async () => {
    const onGo = vi.fn(() => null)
    const onClose = vi.fn()
    await mount(createElement(GoToDialog, { names: [], onGo, onClose }))
    const input = fields()[0]!
    await type(input, 'A1')
    for (const init of [{ isComposing: true }, { keyCode: 229 }])
      expect(await press(input, 'Enter', init)).toBe(true)
    await press(input, 'Escape', { isComposing: true })
    expect(onGo).not.toHaveBeenCalled()
    expect(onClose).not.toHaveBeenCalled()
    await press(input, 'Enter')
    expect(onGo).toHaveBeenCalledWith('A1')
    expect(onClose).toHaveBeenCalledOnce()
  })

  it('also not in a dialog that handles Enter on its card', async () => {
    const onCommand = vi.fn()
    await mount(createElement(ZoomDialog, { zoomPercent: 90, onCommand, onClose: () => {} }))
    const input = fields().at(-1)!
    await press(input, 'Enter', { isComposing: true })
    expect(onCommand).not.toHaveBeenCalled()
    await press(input, 'Enter')
    expect(onCommand).toHaveBeenCalledWith('zoom:90')
  })
})

describe('a refused value', () => {
  it('Create PivotTable names the destination it cannot use', async () => {
    const onCreate = vi.fn(() => null)
    await mount(
      createElement(PivotDialog, {
        hasFields: true,
        sourceRange: 'A1:B4',
        onCreate,
        onClose: () => {},
      }),
    )
    const target = fields()[1]!
    expect(primary().disabled).toBe(false)
    await click(primary())
    expect(problem()).toBeTruthy()
    expect(target.getAttribute('aria-invalid')).toBe('true')
    await type(target, 'Sheet2!A1')
    expect(problem()).toBeNull()
    await click(primary())
    expect(problem()).toContain('SHEET2!A1')
    expect(onCreate).not.toHaveBeenCalled()
    await type(target, 'f1')
    await click(primary())
    expect(onCreate).toHaveBeenCalledWith({ sourceRange: 'A1:B4', targetCell: 'F1' })
  })

  it('Goal Seek accepts $ and marks the wrong field', async () => {
    const onSolve = vi.fn(async () => ({ found: true, reached: 1, solution: 1, iterations: 1 }))
    await mount(
      createElement(GoalSeekDialog, { initialSetCell: '$B$5', onSolve, onClose: () => {} }),
    )
    const [, value, changing] = fields()
    await click(primary())
    expect(value!.getAttribute('aria-invalid')).toBe('true')
    await type(value!, '40')
    await type(changing!, 'B0')
    await click(primary())
    expect(changing!.getAttribute('aria-invalid')).toBe('true')
    expect(problem()).toContain('B0')
    expect(onSolve).not.toHaveBeenCalled()
    await type(changing!, '$b$2')
    await click(primary())
    expect(onSolve).toHaveBeenCalledWith('$B$5', 40, '$B$2')
  })

  it('Series says which value is no number', async () => {
    const onApply = vi.fn(() => null)
    await mount(
      createElement(FillSeriesDialog, {
        context: { direction: 'columns', date1904: false } as Parameters<
          typeof FillSeriesDialog
        >[0]['context'],
        defaultType: 'linear',
        onApply,
        onClose: () => {},
      }),
    )
    const [step, stop] = document.querySelectorAll<HTMLInputElement>('.series-values input')
    await type(step!, 'abc')
    await click(primary())
    expect(step!.getAttribute('aria-invalid')).toBe('true')
    expect(problem()).toBeTruthy()
    await type(step!, '2')
    await type(stop!, 'x')
    await click(primary())
    expect(stop!.getAttribute('aria-invalid')).toBe('true')
    expect(onApply).not.toHaveBeenCalled()
    await type(stop!, '')
    await click(primary())
    expect(onApply).toHaveBeenCalledWith(expect.objectContaining({ step: 2, stop: null }))
  })
})

it('Screenshot keeps saying that a capture failed', async () => {
  const source = { id: 'w1', name: 'Window', kind: 'window', thumbnail: '' }
  vi.stubGlobal('desktopApi', {
    captureScreenSources: async () => ({ status: 'ok', sources: [source] }),
    captureScreenSource: async () => null,
  })
  await mount(createElement(ScreenshotDialog, { onInsert: () => {}, onClose: () => {} }))
  await click(document.querySelector<HTMLButtonElement>('.screenshot-grid button')!)
  expect(problem()).toBeTruthy()
  await click(document.querySelector<HTMLButtonElement>('.modal-actions button')!)
  expect(problem()).toBeNull()
})
