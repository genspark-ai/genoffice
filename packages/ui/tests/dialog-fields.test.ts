/** @vitest-environment jsdom */
import { act, createElement, useState, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { ColorDropdown } from '../src/color-dropdown'
import { ColorPickerThemeContext } from '../src/color-picker'
import { dialogTitle, fieldLabel } from '../src/dialog-labels'
import { NumberSpin } from '../src/number-spin'
import { SpinField } from '../src/spin-field'

let host: HTMLDivElement
let root: Root

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
})

const render = (element: ReactElement) => act(() => root.render(element))
const click = (selector: string) =>
  act(() =>
    host
      .querySelector<HTMLElement>(selector)!
      .dispatchEvent(new MouseEvent('click', { bubbles: true })),
  )
const press = (el: Element, key: string) =>
  act(() => {
    el.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }))
  })

describe('SpinField', () => {
  it('steps from its arrows and from the arrow keys', () => {
    const onStep = vi.fn()
    render(createElement(SpinField, { unit: 'pt', onStep, children: createElement('input') }))
    expect(host.querySelector('.spin-unit')!.textContent).toBe('pt')
    click('[data-step="up"]')
    click('[data-step="down"]')
    press(host.querySelector('input')!, 'ArrowUp')
    expect(onStep.mock.calls).toEqual([[1], [-1], [1]])
    expect(document.activeElement).toBe(host.querySelector('input'))
  })

  it('without onStep sends the key to the field itself', () => {
    const onKeyDown = vi.fn()
    render(createElement(SpinField, { children: createElement('input', { onKeyDown }) }))
    click('[data-step="down"]')
    expect(onKeyDown.mock.calls[0]![0].key).toBe('ArrowDown')
  })
})

describe('NumberSpin', () => {
  it("steps within the input's own bounds and reports it as typed text", () => {
    const seen: string[] = []
    const Field = () => {
      const [value, setValue] = useState('8')
      return createElement(NumberSpin, {
        children: createElement('input', {
          type: 'number',
          min: 1,
          max: 9,
          value,
          onChange: (e: { target: HTMLInputElement }) => {
            seen.push(e.target.value)
            setValue(e.target.value)
          },
        }),
      })
    }
    render(createElement(Field))
    click('[data-step="up"]')
    click('[data-step="up"]')
    click('[data-step="down"]')
    expect(seen).toEqual(['9', '8'])
  })

  it.each([
    ['180', ['190']],
    ['Auto', ['10']],
  ])('steps an empty field from its default %s when that is a number', (placeholder, out) => {
    const seen: string[] = []
    const Field = () => {
      const [value, setValue] = useState('')
      return createElement(NumberSpin, {
        children: createElement('input', {
          type: 'number',
          min: 0,
          step: 10,
          placeholder,
          value,
          onChange: (e: { target: HTMLInputElement }) => {
            seen.push(e.target.value)
            setValue(e.target.value)
          },
        }),
      })
    }
    render(createElement(Field))
    click('[data-step="up"]')
    expect(seen).toEqual(out)
  })

  it('goes by one and keeps the fraction in a field that takes any number', () => {
    const seen: string[] = []
    const Field = () => {
      const [value, setValue] = useState('2.25')
      return createElement(NumberSpin, {
        children: createElement('input', {
          type: 'number',
          min: 1,
          max: 3.5,
          step: 'any',
          value,
          onChange: (e: { target: HTMLInputElement }) => {
            seen.push(e.target.value)
            setValue(e.target.value)
          },
        }),
      })
    }
    render(createElement(Field))
    click('[data-step="up"]')
    click('[data-step="up"]')
    click('[data-step="down"]')
    click('[data-step="down"]')
    click('[data-step="down"]')
    expect(seen).toEqual(['3.25', '3.5', '2.5', '1.5', '1'])
  })
})

describe('ColorDropdown', () => {
  const strings = { themeColors: 'Theme', standardColors: 'Standard', moreColors: 'More' }
  const mount = (value: string | null, onPick = vi.fn()) => {
    render(
      createElement(ColorDropdown, {
        value,
        autoLabel: 'Automatic',
        ariaLabel: 'Color',
        strings,
        paletteClassName: 'app-pop',
        onPick,
      }),
    )
    return onPick
  }

  it('shows the choice, and opens a palette in the words it was given', () => {
    mount(null)
    expect(host.querySelector('.gs-dd-value')!.textContent).toBe('Automatic')
    expect(host.querySelector('.gcp-palette')).toBeNull()
    click('.gs-dd-btn')
    expect(host.querySelector('.gcp-palette.app-pop')!.textContent).toContain('Standard')
  })

  it('picks RRGGBB or null, closes and gives the focus back', () => {
    const onPick = mount('00B050')
    click('.gs-dd-btn')
    click('.gcp-swatch[title="Red"]')
    expect(host.querySelector('.gcp-palette')).toBeNull()
    expect(document.activeElement).toBe(host.querySelector('.gs-dd-btn'))
    click('.gs-dd-btn')
    click('.gcp-auto')
    expect(onPick.mock.calls).toEqual([['FF0000'], [null]])
  })

  const palette = () => host.querySelector('.gcp-palette')
  const focus = (el: HTMLElement) => act(() => el.focus())

  it('closes when the focus goes to another control, not within the list', () => {
    const other = document.body.appendChild(document.createElement('button'))
    mount('00B050')
    click('.gs-dd-btn')
    focus(host.querySelector<HTMLElement>('.gs-dd-btn')!)
    focus(host.querySelector<HTMLElement>('.gcp-swatch')!)
    expect(palette()).not.toBeNull()
    focus(other)
    expect(palette()).toBeNull()
    expect(document.activeElement).toBe(other)
    other.remove()
  })

  it('outlives the system colour panel, which takes the focus away', () => {
    const other = document.body.appendChild(document.createElement('button'))
    const onPick = mount('00B050')
    click('.gs-dd-btn')
    const input = host.querySelector<HTMLInputElement>('input[type="color"]')!
    focus(input)
    click('input[type="color"]')
    act(() => input.blur())
    expect(palette()).not.toBeNull()
    act(() => {
      // past React's own setter, as the browser changes it
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(
        input,
        '#123abc',
      )
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
    expect(onPick.mock.calls).toEqual([['123ABC']])
    // back in the dialog, leaving the list closes it as ever
    focus(input)
    focus(other)
    expect(palette()).toBeNull()
    other.remove()
  })

  it('a press between the swatches keeps the focus where it is', () => {
    mount('00B050')
    click('.gs-dd-btn')
    const down = (selector: string) => {
      const e = new MouseEvent('mousedown', { bubbles: true, cancelable: true })
      act(() => void host.querySelector(selector)!.dispatchEvent(e))
      return e.defaultPrevented
    }
    expect(down('.gcp-section-title')).toBe(true)
    expect(down('input[type="color"]')).toBe(false)
  })

  it('hands on the theme link of a cell of the document theme', () => {
    const onPick = vi.fn()
    const list = createElement(ColorDropdown, { value: null, ariaLabel: 'Color', strings, onPick })
    render(
      createElement(
        ColorPickerThemeContext.Provider,
        { value: [[{ hex: '#156082', scheme: 'accent1', lumMod: 75000 }]] },
        list,
      ),
    )
    click('.gs-dd-btn')
    click('.gcp-swatch[title="#156082"]')
    click('.gs-dd-btn')
    click('.gcp-swatch[title="Red"]')
    expect(onPick.mock.calls).toEqual([
      ['156082', { scheme: 'accent1', lumMod: 75000 }],
      ['FF0000'],
    ])
  })

  it('closes on Escape', () => {
    mount('00B050')
    click('.gs-dd-btn')
    press(document.body, 'Escape')
    expect(host.querySelector('.gcp-palette')).toBeNull()
  })
})

describe('dialog labels', () => {
  it('drops the colon of a label and the dots of a menu item', () => {
    expect(fieldLabel('Font:')).toBe('Font')
    expect(fieldLabel('\u5b57\u4f53\uff1a')).toBe('\u5b57\u4f53')
    expect(dialogTitle('Split Cells…')).toBe('Split Cells')
    expect(dialogTitle('Split Cells...')).toBe('Split Cells')
  })
})
