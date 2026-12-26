/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'

import { SelectDataDialog } from '../src/renderer/ChartPanels'
import { ChartEditor } from '../src/renderer/WorkbookVisuals'

type DialogProps = Parameters<typeof SelectDataDialog>[0]
type EditorProps = Parameters<typeof ChartEditor>[0]

let root: Root | null = null

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

afterEach(async () => {
  await act(async () => root?.unmount())
  root = null
  document.body.innerHTML = ''
})

const chart = {
  title: 'Sales',
  chartTypes: ['barChart'],
  series: [
    { name: 'Units', values: [1, 2], valuesRef: 'S!$B$2:$B$3', categoriesRef: 'S!$A$2:$A$3' },
    { name: 'Price', values: [3, 4], valuesRef: 'S!$C$2:$C$3', categoriesRef: 'S!$A$2:$A$3' },
  ].map((series) => ({ ...series, categories: ['a', 'b'] })),
} as unknown as DialogProps['chart'] & EditorProps['chart']

/// Reads every range but the ones that start with "zz".
const readVector = vi.fn(async (range: string) => {
  if (range.startsWith('zz')) throw new Error(`Invalid range: ${range}`)
  return { vector: [7, 8], ref: `S!${range}` }
})

async function mount(element: React.ReactElement): Promise<void> {
  root = createRoot(document.body.appendChild(document.createElement('div')))
  await act(async () => root!.render(element))
}

const type = (input: HTMLInputElement, value: string): Promise<void> =>
  act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
const click = (element: HTMLElement): Promise<void> => act(async () => element.click())

/// The field keeps `text`, is marked and names the sentence under it.
function expectWrong(input: HTMLInputElement, text: string): void {
  expect(input.value).toBe(text)
  expect(input.getAttribute('aria-invalid')).toBe('true')
  const line = document.getElementById(input.getAttribute('aria-describedby')!)
  expect(line?.querySelector('[role="alert"]')?.textContent).toBeTruthy()
}

describe('Select Data Source with a range that cannot be read', () => {
  const onApply = vi.fn()
  const onClose = vi.fn()
  const field = (index: number): HTMLInputElement =>
    document.querySelectorAll<HTMLInputElement>('.select-data-dialog .dlg-field input')[index]!
  const series = (index: number): HTMLButtonElement =>
    document.querySelectorAll<HTMLButtonElement>('.series-side .dlg-list button')[index]!
  const ok = (): HTMLButtonElement => document.querySelector('.modal-actions .primary')!
  const open = async (): Promise<void> => {
    onApply.mockClear()
    onClose.mockClear()
    await mount(
      createElement(SelectDataDialog, { chart, supported: true, readVector, onApply, onClose }),
    )
  }

  it('keeps the typed text and waits for another one', async () => {
    await open()
    await type(field(1), 'zz')
    await click(ok())
    expectWrong(field(1), 'zz')
    expect(ok().disabled).toBe(true)
    expect(onApply).not.toHaveBeenCalled()

    await type(field(1), 'D2:D3')
    expect(document.querySelector('[role="alert"]')).toBeNull()
    expect(ok().disabled).toBe(false)
    await click(ok())
    expect(onApply.mock.calls[0]![0].seriesSet[0]).toMatchObject({
      values: [7, 8],
      valuesRef: 'S!D2:D3',
    })
    expect(onClose).toHaveBeenCalledOnce()
  })

  it('marks every wrong field, also of the series that is not shown', async () => {
    await open()
    await type(field(2), 'zz1')
    await click(series(1))
    await type(field(1), 'zz2')
    await type(field(0), 'Renamed')
    await click(ok())
    // the shown series is wrong itself, so it stays
    expectWrong(field(1), 'zz2')
    expect(series(0).className).toContain('wrong')

    await type(field(1), 'D2:D3')
    expect(ok().disabled).toBe(true)
    await click(series(0))
    expectWrong(field(2), 'zz1')
    await type(field(2), 'E2:E3')
    expect(ok().disabled).toBe(false)
    await click(ok())
    expect(onApply.mock.calls[0]![0].seriesSet).toMatchObject([
      { name: 'Units', categoriesRef: 'S!E2:E3' },
      { name: 'Renamed', valuesRef: 'S!D2:D3' },
    ])
  })

  it('shows the series that is wrong, and the mark moves and goes with it', async () => {
    await open()
    await click(series(1))
    await type(field(1), 'zz')
    await click(series(0))
    await click(ok())
    expectWrong(field(1), 'zz')
    const [up] = document.querySelectorAll<HTMLButtonElement>('.series-head button')
    await click(up!)
    expect(series(0).className).toContain('wrong')
    expectWrong(field(1), 'zz')
    const [, remove] = document.querySelectorAll<HTMLButtonElement>('.series-tools button')
    await click(remove!)
    expect(ok().disabled).toBe(false)
  })
})

describe('the panel beside the chart with a range that cannot be read', () => {
  it('keeps the typed text and waits for another one', async () => {
    const onApply = vi.fn()
    await mount(
      createElement(ChartEditor, {
        chart,
        isPie: false,
        convertible: null,
        pendingType: undefined,
        readVector,
        onApply,
        onCancel: () => {},
      }),
    )
    const fields = document.querySelectorAll<HTMLInputElement>('.chart-editor-range')
    const apply = document.querySelector<HTMLButtonElement>('.chart-editor-apply')!
    await type(fields[0]!, 'zz1')
    await type(fields[3]!, 'zz2')
    await click(apply)
    expectWrong(fields[0]!, 'zz1')
    expectWrong(fields[3]!, 'zz2')
    expect(apply.disabled).toBe(true)
    expect(onApply).not.toHaveBeenCalled()

    await type(fields[0]!, 'D2:D3')
    expect(apply.disabled).toBe(true)
    await type(fields[3]!, 'E2:E3')
    expect(apply.disabled).toBe(false)
    await click(apply)
    expect(onApply.mock.calls[0]![0].series).toMatchObject([
      { index: 0, valuesRef: 'S!D2:D3' },
      { index: 1, categoriesRef: 'S!E2:E3' },
    ])
  })
})
