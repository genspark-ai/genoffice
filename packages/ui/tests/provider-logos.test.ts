/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { ProviderLogo } from '../src/provider-logos'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>
beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})
afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.restoreAllMocks()
})

function renderLogo(id: string): string {
  act(() => root.render(createElement(ProviderLogo, { id })))
  return host.innerHTML
}

it('renders a distinct mark for every provider id', () => {
  // the map is typed over AiProviderId, so a missing entry is a type error
  // rather than a runtime gap; this asserts the mark is not the fallback
  const marks = new Set<string>()
  for (const id of [
    'genspark',
    'opendesign',
    'commandcode',
    'siliconflow',
    'ppio',
    'cloudgpu',
    'hunyuan',
    'ling',
  ]) {
    const markup = renderLogo(id)
    expect(markup).toContain('<svg')
    marks.add(markup)
  }
  // every provider gets its own glyph, not the shared custom fallback
  expect(marks.size).toBe(8)
})

it('falls back to the custom mark for an unknown id', () => {
  expect(renderLogo('not-a-provider')).toBe(renderLogo('custom'))
})
