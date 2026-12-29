// @vitest-environment jsdom
import { act, createElement, useState } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, beforeEach, describe, expect, it } from 'vitest'

import type { ChartVisualState } from '@genoffice/xlsx-gateway/domain/chart-visual'
import { ChartFormatPane } from '../src/renderer/ChartPanels'
import type { ChartEditData } from '../src/renderer/WorkbookVisuals'

let root: Root
let host: HTMLDivElement
let edits: ChartEditData[]

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})
beforeEach(() => {
  edits = []
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})
afterEach(() => {
  act(() => root.unmount())
  host.remove()
})

/** The pane over a chart that takes each edit, as the workbook does. */
function Pane({ min }: { min: number }) {
  const [axis, setAxis] = useState<{ min?: number | undefined }>({ min })
  const chart = {
    chartTypes: ['barChart'],
    title: 'Sales',
    series: [{ name: 'Sales', categories: ['A'], values: [1] }],
    valueAxis: axis,
  } as unknown as ChartVisualState
  return createElement(ChartFormatPane, {
    chart,
    element: null,
    onClose: () => {},
    onEdit: (edit: ChartEditData) => {
      edits.push(edit)
      if (edit.valueAxis) setAxis({ min: edit.valueAxis.min ?? undefined })
    },
  })
}
const mount = (min: number) => act(() => root.render(createElement(Pane, { min })))
/** the lower bound, the first number field of the pane */
const field = () => host.querySelector<HTMLInputElement>('input[type=number]')!
const press = (direction: 'up' | 'down') =>
  act(() =>
    field().closest('label')!.querySelector<HTMLElement>(`[data-step=${direction}]`)!.click(),
  )

describe('the axis bounds of the chart pane', () => {
  it('apply each step of the arrows at once and keep the focus', () => {
    mount(5)
    const input = field()
    press('up')
    press('up')
    press('down')
    expect(edits).toEqual([6, 7, 6].map((min) => ({ valueAxis: { min } })))
    expect(field()).toBe(input)
    expect(document.activeElement).toBe(input)
    act(() => input.blur())
    expect(edits).toHaveLength(3)
  })

  it('apply a step of the arrow keys', () => {
    mount(5)
    act(() => {
      field().dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowUp', bubbles: true }))
    })
    expect(edits).toEqual([{ valueAxis: { min: 6 } }])
  })

  it('take typed text only on leaving the field, and nothing typed as automatic', () => {
    mount(5)
    const input = field()
    act(() => input.focus())
    input.value = '12'
    act(() => {
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
    expect(edits).toEqual([])
    act(() => input.blur())
    act(() => input.focus())
    input.value = ''
    act(() => input.blur())
    expect(edits).toEqual([{ valueAxis: { min: 12 } }, { valueAxis: { min: null } }])
    expect(input.value).toBe('')
  })
})
