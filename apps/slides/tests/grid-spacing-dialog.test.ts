import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { GridOptionsDialog } from '../src/renderer/components/GridOptionsDialog'
import {
  connectMeasurementUnit,
  resetMeasurementUnitForTests,
} from '../src/renderer/measurement-unit'
import type { GridOptions } from '../src/renderer/use-grid-guides'

const roots: Array<{ root: Root; container: HTMLElement }> = []
afterEach(() => {
  for (const { root, container } of roots.splice(0)) {
    act(() => root.unmount())
    container.remove()
  }
  resetMeasurementUnitForTests()
})

async function open(gridSpacingEmu: number, unit: 'cm' | 'mm' | 'in' = 'cm') {
  const off = connectMeasurementUnit({
    get: () => Promise.resolve({ unit, explicit: true }),
    onChanged: () => () => {},
  })
  await new Promise((r) => setTimeout(r, 0))
  off()
  const onApply = vi.fn<(o: GridOptions) => void>()
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  act(() =>
    root.render(
      createElement(GridOptionsDialog, {
        options: {
          snapToGrid: true,
          showGrid: false,
          showGuides: false,
          smartGuides: true,
          gridSpacingEmu,
        },
        onApply,
        onClose: vi.fn(),
      }),
    ),
  )
  roots.push({ root, container })
  const set = (el: HTMLInputElement | HTMLSelectElement, value: string) =>
    act(() => {
      const proto = el instanceof HTMLSelectElement ? HTMLSelectElement : HTMLInputElement
      Object.getOwnPropertyDescriptor(proto.prototype, 'value')!.set!.call(el, value)
      el.dispatchEvent(
        new Event(el instanceof HTMLSelectElement ? 'change' : 'input', { bubbles: true }),
      )
    })
  return {
    onApply,
    set,
    choice: container.querySelector<HTMLSelectElement>('select[name="grid-spacing-choice"]'),
    field: container.querySelector<HTMLInputElement>('.grid-options-spacing input')!,
    ok: container.querySelector<HTMLButtonElement>('.modal-actions button.primary')!,
  }
}
const applied = (onApply: { mock: { calls: Array<[GridOptions]> } }) =>
  onApply.mock.calls.at(-1)![0].gridSpacingEmu

describe('the Spacing pop-up carries its exact value to OK', () => {
  // 360000 EMU to the centimetre: 8, 6 and 3 to the cm are not whole hundredths of one
  it.each([
    ['per-8', 45000],
    ['per-6', 60000],
    ['per-3', 120000],
    ['per-5', 72000],
    ['cm-2', 720000],
  ])('%s applies %i EMU, not the rounded number the field shows', async (key, emu) => {
    const { choice, set, ok, onApply } = await open(76200)
    expect(choice!.value).toBe('custom')
    set(choice!, key)
    expect(choice!.value).toBe(key)
    act(() => ok.click())
    expect(applied(onApply)).toBe(emu)
  })

  it('opens on the entry the file has, and leaves that spacing untouched', async () => {
    const { choice, ok, onApply, field } = await open(45000)
    expect(choice!.value).toBe('per-8')
    expect(field.value).toBe('0.13')
    act(() => ok.click())
    expect(applied(onApply)).toBe(45000)
  })

  it('a value typed after a pick is what is applied, and the pop-up says Custom', async () => {
    const { choice, field, set, ok, onApply } = await open(45000)
    set(choice!, 'per-6')
    set(field, '0.3')
    expect(choice!.value).toBe('custom')
    act(() => ok.click())
    expect(applied(onApply)).toBe(108000)
  })

  it('in millimetres the same picks are exact too; in inches there is the field alone', async () => {
    const mm = await open(76200, 'mm')
    mm.set(mm.choice!, 'per-8')
    act(() => mm.ok.click())
    expect(applied(mm.onApply)).toBe(45000)
    const inch = await open(76200, 'in')
    expect(inch.choice).toBeNull()
  })
})
