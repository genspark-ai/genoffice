// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'

import type { PreviewValue } from '../src/renderer/function-arguments'
import type {
  FunctionArgumentsHost,
  FunctionTarget,
} from '../src/renderer/function-arguments-runtime'
import type { FunctionSpec } from '../src/renderer/function-catalog'
import { FunctionArgumentsDialog } from '../src/renderer/FunctionArgumentsDialog'

let root: Root | null = null

beforeEach(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
  vi.useFakeTimers()
})

afterEach(async () => {
  await act(async () => root?.unmount())
  root = null
  document.body.innerHTML = ''
  vi.useRealTimers()
})

const param = (name: string, require = true) => ({ name, detail: '', require, repeat: false })

const settle = (): Promise<void> =>
  act(async () => {
    await vi.advanceTimersByTimeAsync(2_000)
  })

/// Opens the dialog over an engine that answers from `values`, #N/A for the rest.
async function open(
  name: string,
  params: FunctionSpec['params'],
  values: Record<string, PreviewValue>,
): Promise<ReturnType<typeof vi.fn>> {
  const evaluate = vi.fn(async (_target: unknown, expressions: readonly string[]) =>
    expressions.map((expression) => values[expression] ?? '#N/A'),
  )
  const host = {
    evaluate,
    observeRangePick: () => () => {},
    listExternalPickTargets: async () => [],
    pickExternalRange: () => () => {},
  } as unknown as FunctionArgumentsHost
  const spec = { name, category: 'Math', syntax: '', abstract: '', description: '', params }
  root = createRoot(document.body.appendChild(document.createElement('div')))
  await act(async () =>
    root!.render(
      createElement(FunctionArgumentsDialog, {
        spec,
        target: {} as FunctionTarget,
        initialArgs: [],
        host,
        error: null,
        onCancel: () => {},
        onOk: () => {},
      }),
    ),
  )
  await settle()
  return evaluate
}

async function fill(index: number, value: string): Promise<void> {
  const input = document.querySelector<HTMLInputElement>(`#fn-arg-${index}`)!
  await act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
  await settle()
}

/// Both places of the result; their rows stay when they are blank.
const results = (): (string | null)[] => [
  document.querySelector('.fn-args-call-result')!.textContent,
  document.querySelector('.fn-args-result strong')!.textContent,
]

const POWER = [param('number'), param('power')]

it('empty: both results are blank and nothing is computed', async () => {
  const evaluate = await open('POWER', POWER, {})
  expect(results()).toEqual(['', ''])
  expect(document.querySelector('.fn-args-result')!.textContent!.trim()).not.toBe('')
  expect(evaluate).not.toHaveBeenCalled()
})

it('partly filled: the argument has its value, the results stay blank', async () => {
  const evaluate = await open('POWER', POWER, { '2': 2 })
  await fill(0, '2')
  expect(results()).toEqual(['', ''])
  expect(document.querySelector('.fn-args-row output')!.textContent).toBe('= 2')
  expect(evaluate.mock.calls.flatMap(([, expressions]) => expressions)).toEqual(['2'])
})

it('filled: computed as soon as the last required argument has a text, blank again without it', async () => {
  await open('POWER', [...POWER, param('extra', false)], { '2': 2, '3': 3, 'POWER(2, 3)': 8 })
  await fill(0, '2')
  await fill(1, '3')
  expect(results()).toEqual(['= 8', '8'])
  await fill(1, ' ')
  expect(results()).toEqual(['', ''])
})

it('a real error is still shown', async () => {
  await open('POWER', POWER, { 'POWER(A1, 3)': '#VALUE!' })
  await fill(0, 'A1')
  await fill(1, '3')
  expect(results()).toEqual(['= #VALUE!', '#VALUE!'])
})

it('a function without required arguments is computed at once', async () => {
  await open('TODAY', [], { 'TODAY()': 46015 })
  expect(results()).toEqual(['= 46015', '46015'])
})
