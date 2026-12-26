// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

import { FormatCellsDialog } from '../src/renderer/FormatCellsDialog'
import type { FormatSummary } from '../src/renderer/format-summary'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

describe('Format Cells dialog', () => {
  let host: HTMLDivElement
  let root: Root
  let commands: string[]

  beforeEach(() => {
    host = document.createElement('div')
    document.body.append(host)
    root = createRoot(host)
    commands = []
  })
  afterEach(() => {
    act(() => root.unmount())
    host.remove()
  })

  const open = (format: FormatSummary | null): void =>
    act(() =>
      root.render(
        createElement(FormatCellsDialog, {
          readFormat: () => format,
          anchorValue: 12,
          onCommand: (command: string) => commands.push(command),
          onClose: () => undefined,
        }),
      ),
    )
  const click = (element: Element | null | undefined): void => {
    if (!element) throw new Error('nothing to click')
    act(() => (element as HTMLElement).click())
  }
  const ok = (): void => click(host.querySelector('.modal-actions .primary'))
  const border = (value: string): Element | null => host.querySelector(`[data-border="${value}"]`)
  const panel = (index: number): Element => host.querySelectorAll('[role="tabpanel"]')[index]!

  it('emits nothing when nothing was changed', () => {
    open({ bold: true, fillColor: '#FFFF00', fontColor: '#FF0000' })
    ok()
    expect(commands).toEqual([])
  })

  it('applies the picked border with its line style', () => {
    open(null)
    click(border('outer'))
    click(host.querySelector('[data-line-style="double"]'))
    ok()
    expect(commands).toEqual(['border:outer:#000000:double'])
  })

  it('goes back to unchanged when the active border is clicked again', () => {
    open(null)
    click(border('top'))
    expect(border('top')?.getAttribute('aria-pressed')).toBe('true')
    click(border('top'))
    expect(border('top')?.getAttribute('aria-pressed')).toBe('false')
    ok()
    expect(commands).toEqual([])
  })

  const style = (index: number): Element | undefined =>
    panel(2).querySelectorAll('[role="listbox"]')[1]!.querySelectorAll('button')[index]

  it('picks bold and italic as one font style and writes only what differs', () => {
    open({ bold: false, italic: true, fontFamily: 'Calibri', fontSize: 11 })
    expect(style(1)?.getAttribute('aria-selected')).toBe('true')
    click(style(3))
    ok()
    expect(commands).toEqual(['bold:on'])
  })

  it('offers unchanged for a mixed font style and goes back to it', () => {
    open({ bold: true })
    click(style(1))
    click(style(0))
    ok()
    expect(commands).toEqual([])
  })

  it('shows the borders the cells have until one is picked', () => {
    const line = { style: 'medium', color: '#ff0000' }
    open({ borders: { top: line, bottom: line, left: line, right: line } })
    expect(border('outer')?.getAttribute('aria-pressed')).toBe('true')
    ok()
    expect(commands).toEqual([])
  })

  it('clears a fill through the choice without a colour', () => {
    open({ fillColor: '#FFFF00' })
    click(panel(4).querySelector('.gs-dd-btn'))
    click(panel(4).querySelector('.gcp-auto'))
    ok()
    expect(commands).toEqual(['fill:none'])
  })

  it('keeps No Fill over mixed fills when the shown entry is picked again', () => {
    open({ fillColor: undefined })
    const noFill = panel(4).querySelector<HTMLInputElement>('.fc-no-fill input')!
    click(noFill)
    click(panel(4).querySelector('.gs-dd-btn'))
    click(panel(4).querySelector('.gcp-auto'))
    expect(noFill.checked).toBe(true)
    ok()
    expect(commands).toEqual(['fill:none'])
  })
})
