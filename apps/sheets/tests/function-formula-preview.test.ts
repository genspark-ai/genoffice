/**
 * @vitest-environment jsdom
 */
// Insert Function shows the formula being built in its target cell
// (genspark-ai/genoffice#3172): `=` while the catalog is open, then the call
// as the arguments are filled; Cancel stops drawing it and OK writes it.
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import { InsertFunctionFlow } from '../src/renderer/InsertFunctionFlow'
import { previewCellContent } from '../src/renderer/function-formula-preview'
import type {
  FunctionArgumentsHost,
  FunctionTarget,
} from '../src/renderer/function-arguments-runtime'

const actEnvironment = globalThis as typeof globalThis & { IS_REACT_ACT_ENVIRONMENT?: boolean }
actEnvironment.IS_REACT_ACT_ENVIRONMENT = true

const target = (formula = '', caret = 0): FunctionTarget => ({
  unitId: 'book',
  sheetId: 'sheet1',
  sheetName: 'Sheet1',
  row: 4,
  col: 2,
  label: 'C5',
  formula,
  caret,
  editorText: null,
})

/** a host that records what the target cell is asked to show */
function recordingHost() {
  const previews: Array<string | null> = []
  const host: FunctionArgumentsHost = {
    readTarget: async () => null,
    write: vi.fn(() => null),
    evaluate: async (_t, expressions) => expressions.map(() => undefined),
    observeRangePick: () => () => {},
    listExternalPickTargets: async () => [],
    pickExternalRange: () => () => {},
    preview: (_t, formula) => previews.push(formula),
    cancel: vi.fn(),
  }
  return { host, previews, shown: () => previews.at(-1) }
}

let container: HTMLDivElement
let root: Root
beforeEach(() => {
  container = document.createElement('div')
  document.body.append(container)
  root = createRoot(container)
})
afterEach(() => {
  act(() => root.unmount())
  container.remove()
})

function open(host: FunctionArgumentsHost, at: FunctionTarget, onClose = vi.fn()) {
  act(() =>
    root.render(
      createElement(InsertFunctionFlow, {
        functions: [],
        target: at,
        initialCategory: 'All',
        host,
        onClose,
      }),
    ),
  )
  return onClose
}

const sumRow = () =>
  Array.from(container.querySelectorAll<HTMLButtonElement>('.fn-row')).find(
    (row) => row.querySelector('strong')?.textContent === 'SUM',
  )!

function type(input: HTMLInputElement, value: string): void {
  const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
  act(() => {
    setter.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
}

describe('the target cell while inserting a function', () => {
  it('shows = with the catalog open, then the call as it is filled in', () => {
    const { host, shown } = recordingHost()
    open(host, target())
    expect(shown()).toBe('=')

    act(() => sumRow().dispatchEvent(new MouseEvent('dblclick', { bubbles: true })))
    expect(shown()).toBe('=SUM()')

    const first = container.querySelector<HTMLInputElement>('.fn-args-row input')!
    type(first, 'A1:A3')
    expect(shown()).toBe('=SUM(A1:A3)')
  })

  it('shows the formula being edited when opened over one', () => {
    const { host, shown } = recordingHost()
    // fx with the caret inside SUM(…) of an existing formula
    open(host, target('=SUM(A1)+1', 6))
    expect(shown()).toBe('=SUM(A1)+1')
  })

  it('stops drawing on Cancel and when the flow closes', () => {
    const { host, shown } = recordingHost()
    const onClose = open(host, target())
    const cancel = Array.from(
      container.querySelectorAll<HTMLButtonElement>('.modal-actions button'),
    ).find((button) => !button.classList.contains('primary'))!
    act(() => cancel.click())
    expect(host.cancel).toHaveBeenCalledOnce()
    expect(onClose).toHaveBeenCalledOnce()
    act(() => root.render(null))
    expect(shown()).toBeNull()
  })
})

describe('previewCellContent', () => {
  it('shows the formula as plain text, keeping the cell style', () => {
    expect(previewCellContent({ v: 42, t: 2, s: 'bold', p: null }, '=SUM(A1)')).toEqual({
      v: '=SUM(A1)',
      t: 1,
      s: 'bold',
      p: null,
    })
    expect(previewCellContent(null, '=')).toEqual({ v: '=', t: 1, p: null })
  })

  it('drops the formula the cell already holds', () => {
    const stored = { v: 3, t: 2, f: '=A1+A2', si: 'shared', p: null }
    expect(previewCellContent(stored, '=SUM(A1)')).toEqual({ v: '=SUM(A1)', t: 1, p: null })
    expect(stored.f).toBe('=A1+A2')
  })
})
