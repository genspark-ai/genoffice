/**
 * Insert / chart modals share PrintDialog's contract: role=dialog, aria-modal,
 * heading label, Escape closes, first control focused, opener refocused.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'

import { ChartTypeDialog } from '../src/renderer/components/ChartTypeDialog'
import { AutoCorrectDialog } from '../src/renderer/components/FileToolsDialogs'
import { TableInsertDialog } from '../src/renderer/components/InsertDialogs'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const roots: Array<{ root: Root; container: HTMLElement }> = []
afterEach(() => {
  for (const { root, container } of roots.splice(0)) {
    act(() => root.unmount())
    container.remove()
  }
  document.body.innerHTML = ''
})

async function mount(element: ReactElement) {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  await act(async () => {
    root.render(element)
  })
  roots.push({ root, container })
  return { container, root }
}

function expectDialogSemantics(container: HTMLElement) {
  const dlg = container.querySelector<HTMLElement>('.modal')!
  expect(dlg.getAttribute('role')).toBe('dialog')
  expect(dlg.getAttribute('aria-modal')).toBe('true')
  const titleId = dlg.getAttribute('aria-labelledby')
  expect(titleId).toBeTruthy()
  expect(dlg.querySelector('h2')?.id).toBe(titleId)
  expect(dlg.contains(document.activeElement)).toBe(true)
  return dlg
}

describe('slides modal semantics', () => {
  it('ChartTypeDialog is a labelled modal that closes on Escape', async () => {
    const onClose = vi.fn()
    const { container } = await mount(
      createElement(ChartTypeDialog, {
        info: {
          kind: 'bar',
          presetKind: 'bar',
          legendPos: 'b',
          dataLabels: false,
          gridlines: true,
        },
        onConfirm: () => {},
        onClose,
      }),
    )
    expectDialogSemantics(container)
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }))
    })
    expect(onClose).toHaveBeenCalledTimes(1)
  })

  it('ChartTypeDialog opens on the category of the chart and confirms a kind of another one', async () => {
    const onConfirm = vi.fn()
    const { container } = await mount(
      createElement(ChartTypeDialog, {
        info: {
          kind: 'pie',
          presetKind: 'pie',
          legendPos: 'b',
          dataLabels: false,
          gridlines: true,
        },
        onConfirm,
        onClose: () => {},
      }),
    )
    const pressed = () => container.querySelectorAll('.chart-type-card[aria-pressed="true"]')
    expect(pressed()).toHaveLength(1)
    const tabs = container.querySelectorAll<HTMLElement>('[role="tab"]')
    expect(tabs[0]!.getAttribute('aria-selected')).toBe('false')
    await act(async () => tabs[0]!.click())
    expect(pressed()).toHaveLength(0)
    await act(async () => container.querySelector<HTMLElement>('.chart-type-card')!.click())
    await act(async () => container.querySelector<HTMLElement>('button.primary')!.click())
    expect(onConfirm).toHaveBeenCalledWith('bar')
  })

  it('AutoCorrect Exceptions stands beside the dialog under it and keeps Escape and Tab to itself', async () => {
    const onClose = vi.fn()
    const { container } = await mount(
      createElement(AutoCorrectDialog, {
        prefs: {
          twoInitialCaps: true,
          capitalize: true,
          capitalizeDays: true,
          replaceText: true,
          hyperlinks: true,
          smartQuotes: true,
        },
        entries: [['(c)', '\u00a9']],
        exceptions: { firstLetter: ['corp.'], initialCaps: [] },
        onApply: () => {},
        onClose,
      }),
    )
    const outer = expectDialogSemantics(container)
    await act(async () =>
      container.querySelector<HTMLElement>('button[name="ac-exceptions"]')!.click(),
    )
    const top = container.querySelector<HTMLElement>('.ac-exceptions')!
    expect(outer.contains(top)).toBe(false)
    expect(top.contains(document.activeElement)).toBe(true)
    const ok = top.querySelector<HTMLElement>('button[name="ac-exception-ok"]')!
    ok.focus()
    await act(async () => {
      ok.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'Tab', bubbles: true, cancelable: true }),
      )
    })
    expect(document.activeElement).toBe(top.querySelector('[role="tab"]'))
    await act(async () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }))
    })
    expect(container.querySelector('.ac-exceptions')).toBeNull()
    expect(onClose).not.toHaveBeenCalled()
  })

  it('TableInsertDialog focuses a control on open and hands focus back on close', async () => {
    const opener = document.createElement('button')
    document.body.appendChild(opener)
    opener.focus()
    const { container, root } = await mount(
      createElement(TableInsertDialog, { onInsert: () => {}, onClose: () => {} }),
    )
    expectDialogSemantics(container)
    await act(async () => root.unmount())
    roots.pop()
    container.remove()
    expect(document.activeElement).toBe(opener)
  })
})
