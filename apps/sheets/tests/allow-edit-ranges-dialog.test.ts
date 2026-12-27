// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'

import { AllowEditRangesDialog, type AllowEditRange } from '../src/renderer/AllowEditRangesDialog'
import { t } from '../src/renderer/i18n/locale'

let root: Root | null = null

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

afterEach(async () => {
  await act(async () => root?.unmount())
  root = null
  document.body.innerHTML = ''
})

type Apply = (ranges: readonly AllowEditRange[]) => string | null | Promise<string | null>

/// The dialog on a sheet whose active cell is C3.
async function open(ranges: readonly AllowEditRange[] = [], apply: Apply = () => null) {
  const onApply = vi.fn(apply)
  const onClose = vi.fn()
  root = createRoot(document.body.appendChild(document.createElement('div')))
  await act(async () =>
    root!.render(
      createElement(AllowEditRangesDialog, { ranges, defaultRef: 'C3', onApply, onClose }),
    ),
  )
  return { onApply, onClose, applied: () => onApply.mock.calls.map(([list]) => list) }
}

const fields = (): HTMLInputElement[] => [
  ...document.querySelectorAll<HTMLInputElement>('.edit-ranges-dlg .dlg-grid input'),
]
const title = (): HTMLInputElement => fields()[0]!
const reference = (): HTMLInputElement => fields()[1]!
const password = (): HTMLInputElement => fields()[2]!
const ok = (): HTMLButtonElement => document.querySelector('.modal-actions .primary')!
const addButton = (): HTMLButtonElement => document.querySelector('.dlg-beside .dlg-btn')!
const deleteButton = (): HTMLButtonElement => document.querySelector('.edit-ranges-delete')!
const rows = (): string[][] =>
  [...document.querySelectorAll('.dlg-table tbody tr')].map((row) =>
    [...row.querySelectorAll('td')].map((cell) => cell.textContent ?? ''),
  )
const problem = (): string | null => document.querySelector('[role="alert"]')?.textContent ?? null
const wrong = (): Element[] => [...document.querySelectorAll('[aria-invalid="true"]')]

const click = (element: HTMLElement): Promise<void> => act(async () => element.click())
const type = (input: HTMLInputElement, value: string): Promise<void> =>
  act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
const enter = (target: Element): Promise<void> =>
  act(async () => {
    target.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }),
    )
  })

const BUDGET: AllowEditRange = { name: 'Budget', sqref: 'A1:B4' }
const LOCKED: AllowEditRange = { name: 'Totals', sqref: 'D1:D9', hasPassword: true, locked: true }

describe('Allow Edit Ranges: OK with an entry still in the inputs', () => {
  it('opens with a title and the active cell of its own', async () => {
    await open([BUDGET])
    expect(fields().map((input) => input.value)).toEqual(['Range2', 'C3', ''])
  })

  it('adds the entry and applies the list in one step', async () => {
    const { applied, onClose } = await open([BUDGET])
    await type(reference(), 'e5:f9')
    await click(ok())
    expect(applied()).toEqual([[BUDGET, { name: 'Range2', sqref: 'E5:F9' }]])
    expect(onClose).toHaveBeenCalledOnce()
  })

  it('adds an entry with its title and password', async () => {
    const { applied } = await open()
    await type(title(), 'Inputs')
    await type(reference(), '$B$2')
    await type(password(), 'secret')
    await click(ok())
    expect(applied()).toEqual([[{ name: 'Inputs', sqref: 'B2', password: 'secret' }]])
  })

  it('adds an entry on the active cell once its title or password was typed', async () => {
    const titled = await open()
    await type(title(), 'Inputs')
    await click(ok())
    expect(titled.applied()).toEqual([[{ name: 'Inputs', sqref: 'C3' }]])
    await act(async () => root!.unmount())

    const guarded = await open()
    await type(password(), 'secret')
    await click(ok())
    expect(guarded.applied()).toEqual([[{ name: 'Range1', sqref: 'C3', password: 'secret' }]])
  })

  it('applies the list as it is when the inputs were not touched', async () => {
    const { applied, onClose } = await open([BUDGET])
    await click(ok())
    expect(applied()).toEqual([[BUDGET]])
    expect(onClose).toHaveBeenCalledOnce()
  })

  it('applies the list as it is when the inputs were put back or emptied', async () => {
    const restored = await open([BUDGET])
    await type(reference(), 'E5')
    await type(reference(), 'c3')
    await click(ok())
    expect(restored.applied()).toEqual([[BUDGET]])
    await act(async () => root!.unmount())

    const emptied = await open([BUDGET])
    await type(password(), 'secret')
    await type(password(), '')
    await type(reference(), '')
    await type(title(), '')
    await click(ok())
    expect(emptied.applied()).toEqual([[BUDGET]])
    expect(emptied.onClose).toHaveBeenCalledOnce()
  })

  it('says that the range is missing, under the range, and applies nothing', async () => {
    const { onApply, onClose } = await open([BUDGET])
    await type(title(), 'Inputs')
    await type(reference(), '')
    await click(ok())
    expect(onApply).not.toHaveBeenCalled()
    expect(onClose).not.toHaveBeenCalled()
    expect(problem()).toBe(t('dlgRangeRefInvalid'))
    expect(wrong()).toEqual([reference()])
    expect(document.getElementById(reference().getAttribute('aria-describedby')!)).toBe(
      document.querySelector('[role="alert"]')!.closest('.dlg-error-slot'),
    )
    // the entry is still there to be finished
    expect(fields().map((input) => input.value)).toEqual(['Inputs', '', ''])
    expect(rows()).toEqual([['Budget', 'A1:B4']])

    await type(reference(), 'E5')
    expect(problem()).toBeNull()
    await click(ok())
    expect(onApply.mock.calls).toEqual([[[BUDGET, { name: 'Inputs', sqref: 'E5' }]]])
    expect(onClose).toHaveBeenCalledOnce()
  })

  it('says that a range is none, under the range', async () => {
    const { onApply } = await open()
    await type(reference(), 'E5:')
    await click(ok())
    expect(onApply).not.toHaveBeenCalled()
    expect(problem()).toBe(t('dlgRangeRefInvalid'))
    expect(wrong()).toEqual([reference()])
  })

  it('says that the title is in use or missing, under the title', async () => {
    const { onApply } = await open([BUDGET])
    await type(title(), 'Budget')
    await type(reference(), 'E5')
    await click(ok())
    expect(onApply).not.toHaveBeenCalled()
    expect(problem()).toBe(t('dlgRangeNameTaken'))
    expect(wrong()).toEqual([title()])

    await type(title(), '')
    expect(problem()).toBeNull()
    await click(ok())
    expect(onApply).not.toHaveBeenCalled()
    expect(problem()).toBe(t('dlgRangeNameTaken'))
    expect(wrong()).toEqual([title()])
  })

  it('lets a password that is taken back clear the entry and its error', async () => {
    const { applied } = await open([BUDGET])
    await type(reference(), '')
    await type(password(), 'secret')
    await click(ok())
    expect(wrong()).toEqual([reference()])
    await type(password(), '')
    expect(problem()).toBeNull()
    await click(ok())
    expect(applied()).toEqual([[BUDGET]])
  })

  it('applies deletions together with the entry', async () => {
    const { applied } = await open([BUDGET, { name: 'Notes', sqref: 'H1' }])
    await click(document.querySelector<HTMLElement>('.dlg-table tbody tr')!)
    await click(deleteButton())
    await type(reference(), 'E5')
    await click(ok())
    expect(applied()).toEqual([
      [
        { name: 'Notes', sqref: 'H1' },
        { name: 'Range3', sqref: 'E5' },
      ],
    ])
  })

  it('keeps the entry in the list when applying fails, and does not add it twice', async () => {
    let failure: string | null = 'The sheet could not be written.'
    const { applied, onClose } = await open([BUDGET], async () => failure)
    await type(reference(), 'E5')
    await click(ok())
    expect(onClose).not.toHaveBeenCalled()
    expect(problem()).toBe('The sheet could not be written.')
    expect(wrong()).toEqual([])
    expect(ok().disabled).toBe(false)
    expect(rows()).toEqual([
      ['Budget', 'A1:B4'],
      ['Range2', 'E5'],
    ])
    expect(fields().map((input) => input.value)).toEqual(['Range3', '', ''])

    failure = null
    await click(ok())
    const entry = { name: 'Range2', sqref: 'E5' }
    expect(applied()).toEqual([
      [BUDGET, entry],
      [BUDGET, entry],
    ])
    expect(onClose).toHaveBeenCalledOnce()
  })
})

describe('Allow Edit Ranges: what it did before', () => {
  it('Add puts the entry into the list and starts the next one', async () => {
    const { onApply, applied } = await open()
    await type(reference(), 'e5')
    await click(addButton())
    expect(onApply).not.toHaveBeenCalled()
    expect(rows()).toEqual([['Range1', 'E5']])
    expect(fields().map((input) => input.value)).toEqual(['Range2', '', ''])
    // nothing more is in the inputs, so OK applies what Add took
    await click(ok())
    expect(applied()).toEqual([[{ name: 'Range1', sqref: 'E5' }]])
  })

  it('Enter in the range or the password adds, and does not apply', async () => {
    const { onApply } = await open()
    await type(reference(), 'E5')
    await enter(reference())
    await type(reference(), 'F6')
    await type(password(), 'secret')
    await enter(password())
    expect(rows()).toEqual([
      ['Range1', 'E5'],
      ['Range2', 'F6'],
    ])
    expect(onApply).not.toHaveBeenCalled()
  })

  it('Add names what is wrong and stays off until the input changes', async () => {
    await open([BUDGET])
    await type(reference(), 'nowhere')
    await click(addButton())
    expect(problem()).toBe(t('dlgRangeRefInvalid'))
    expect(wrong()).toEqual([reference()])
    expect(addButton().disabled).toBe(true)
    await type(reference(), 'E5')
    expect(addButton().disabled).toBe(false)
    expect(problem()).toBeNull()
  })

  it('offers a free title after an Add, whatever the list holds', async () => {
    await open([{ name: 'Range3', sqref: 'A1' }])
    expect(title().value).toBe('Range2')
    await type(reference(), 'E5')
    await click(addButton())
    expect(title().value).toBe('Range4')
  })

  it('deletes the picked range, but not one that carries a password of the file', async () => {
    const { applied } = await open([BUDGET, LOCKED])
    const [first, second] = [...document.querySelectorAll<HTMLElement>('.dlg-table tbody tr')]
    expect(deleteButton().disabled).toBe(true)
    await click(second!)
    expect(deleteButton().disabled).toBe(true)
    await click(first!)
    expect(deleteButton().disabled).toBe(false)
    await click(deleteButton())
    expect(rows().map(([name]) => name)).toEqual(['Totals'])
    await click(ok())
    expect(applied()).toEqual([[LOCKED]])
  })

  it('Cancel applies nothing', async () => {
    const { onApply, onClose } = await open([BUDGET])
    await type(reference(), 'E5')
    await click(document.querySelector<HTMLElement>('.modal-actions button:not(.primary)')!)
    expect(onApply).not.toHaveBeenCalled()
    expect(onClose).toHaveBeenCalledOnce()
  })
})
