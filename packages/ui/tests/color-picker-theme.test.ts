// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { ColorPicker, ColorPickerThemeContext, type ThemePaletteCell } from '../src/color-picker'

const strings = { themeColors: 'Theme Colors', standardColors: 'Standard Colors' }
let root: Root | null = null

const palette: ThemePaletteCell[][] = [
  [
    { scheme: 'bg1', hex: '#FFFFFF' },
    { scheme: 'accent1', hex: '#123456' },
  ],
  [
    { scheme: 'bg1', lumMod: 95000, hex: '#F2F2F2' },
    { scheme: 'accent1', lumMod: 60000, lumOff: 40000, hex: '#7FA3C8' },
  ],
]

function mount(onPick = vi.fn(), value: string | null = null): HTMLElement {
  const container = document.createElement('div')
  document.body.appendChild(container)
  root = createRoot(container)
  act(() =>
    root!.render(
      createElement(
        ColorPickerThemeContext.Provider,
        { value: palette },
        createElement(ColorPicker, { value, strings, onPick }),
      ),
    ),
  )
  return container
}

afterEach(() => {
  act(() => root?.unmount())
  document.body.innerHTML = ''
})

const themeSwatches = (c: HTMLElement) => [
  ...c.querySelectorAll<HTMLButtonElement>(
    '.gcp-theme-base .gcp-swatch, .gcp-theme-shades .gcp-swatch',
  ),
]

describe('ColorPicker with the document theme', () => {
  it('shows the theme grid it is given instead of the Office defaults', () => {
    const c = mount()
    expect(themeSwatches(c).map((b) => b.title)).toEqual([
      '#FFFFFF',
      '#123456',
      '#F2F2F2',
      '#7FA3C8',
    ])
  })

  it('a theme cell gives its link with the colour', () => {
    const onPick = vi.fn()
    const c = mount(onPick)
    act(() => themeSwatches(c)[3]!.click())
    expect(onPick).toHaveBeenCalledWith('#7FA3C8', {
      scheme: 'accent1',
      lumMod: 60000,
      lumOff: 40000,
    })
  })

  it('a standard colour stays a plain colour', () => {
    const onPick = vi.fn()
    const c = mount(onPick)
    act(() => c.querySelector<HTMLButtonElement>('.gcp-standard-row .gcp-swatch')!.click())
    expect(onPick.mock.calls[0]![1]).toBeUndefined()
  })

  it('marks the cell of the current colour', () => {
    const c = mount(vi.fn(), '#7fa3c8')
    expect(themeSwatches(c).filter((b) => b.getAttribute('aria-selected') === 'true')).toHaveLength(
      1,
    )
  })
})
