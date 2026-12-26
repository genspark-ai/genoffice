/** Find stays shut while a modal dialog is open: what counts as one */
import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { Dropdown } from '@genoffice/ui'
import { LinkDialog } from '../src/renderer/LinkDialog'
import { PageRangeDialog } from '../src/renderer/PageToolDialogs'
import { ProtectionDialog } from '../src/renderer/ProtectionDialog'
import type { TFunc } from '../src/renderer/i18n/locale'
import { isModalOpen } from '../src/renderer/modal-open'

const t = ((key: string) => key) as unknown as TFunc
const nothing = (): void => {}

let root: Root
let host: HTMLElement

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  host = document.body.appendChild(document.createElement('div'))
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
})

const show = (element: ReactElement | null) => act(() => root.render(element))

describe('isModalOpen', () => {
  it.each<[string, ReactElement]>([
    [
      'Extract Pages',
      createElement(PageRangeDialog, {
        t,
        title: 'extractRangeTitle',
        hint: 'extractRangeHint',
        pageCount: 6,
        value: '1',
        onChange: nothing,
        onConfirm: nothing,
        onCancel: nothing,
      }),
    ],
    ['Link', createElement(LinkDialog, { t, pageCount: 6, onCancel: nothing, onApply: nothing })],
    [
      'Protection',
      createElement(ProtectionDialog, {
        t,
        hasPassword: false,
        permissions: { printing: true, modifying: true, annotating: true, copying: true },
        onApply: nothing,
        onRemove: nothing,
        onClose: nothing,
      }),
    ],
  ])('sees %s, and not once it is closed', (_name, dialog) => {
    expect(isModalOpen()).toBe(false)
    show(dialog)
    expect(isModalOpen()).toBe(true)
    show(null)
    expect(isModalOpen()).toBe(false)
  })

  it('leaves an open list alone', () => {
    show(
      createElement(Dropdown, {
        value: 'a',
        options: [{ value: 'a', label: 'A' }],
        onPick: nothing,
      }),
    )
    act(() => host.querySelector('button')!.click())
    expect(host.querySelector('[role="listbox"]')).not.toBeNull()
    expect(isModalOpen()).toBe(false)
  })
})
