// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'

import { useFontFamilies } from '../src/renderer/useFontFamilies'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

let root: Root | null = null
let host: HTMLElement | null = null

afterEach(() => {
  act(() => root?.unmount())
  host?.remove()
  root = null
  host = null
})

describe('useFontFamilies', () => {
  it('lists the installed families once, the first time they are needed', async () => {
    const listFontFamilies = vi.fn(async () => ['Arial', 'Georgia'])
    ;(window as unknown as { pdfApi: unknown }).pdfApi = { listFontFamilies }
    let families: string[] = []
    const Harness = ({ needed }: { needed: boolean }) => {
      families = useFontFamilies(needed)
      return null
    }
    host = document.createElement('div')
    document.body.append(host)
    root = createRoot(host)
    const render = (needed: boolean) =>
      act(async () => root!.render(createElement(Harness, { needed })))

    await render(false)
    expect(listFontFamilies).not.toHaveBeenCalled()
    expect(families).toEqual([])

    await render(true)
    expect(listFontFamilies).toHaveBeenCalledTimes(1)
    expect(families).toEqual(['Arial', 'Georgia'])

    await render(false)
    await render(true)
    expect(listFontFamilies).toHaveBeenCalledTimes(1)
    expect(families).toEqual(['Arial', 'Georgia'])
  })
})
