import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'

import type { WebContentsView } from 'electron'
import { beforeEach, describe, expect, it, vi } from 'vitest'

const theme = vi.hoisted(() => ({ shouldUseDarkColors: false }))
vi.mock('electron', () => ({ nativeTheme: theme }))

import { paintThemeSurfaceWhileLoading, themeSurface } from '../src/view-background'

const tokens = readFileSync(resolve(__dirname, '../../ui/src/tokens.css'), 'utf8')

function surfaceIn(selector: string): string | undefined {
  return new RegExp(`${selector}\\s*\\{[^}]*?--surface:\\s*(#[0-9a-fA-F]{3,8})\\s*;`).exec(
    tokens,
  )?.[1]
}

function fakeView() {
  const colors: string[] = []
  const listeners = new Map<string, () => void>()
  const view = {
    setBackgroundColor: (color: string) => colors.push(color),
    webContents: { on: (event: string, fn: () => void) => listeners.set(event, fn) },
  } as unknown as WebContentsView
  return { view, colors, reload: () => listeners.get('did-start-loading')?.() }
}

describe('themeSurface', () => {
  it('matches --surface in tokens.css for both themes', () => {
    expect(surfaceIn(':root')?.toLowerCase()).toBe(themeSurface(false))
    expect(surfaceIn("\\[data-theme='dark'\\]")?.toLowerCase()).toBe(themeSurface(true))
  })
})

describe('paintThemeSurfaceWhileLoading', () => {
  beforeEach(() => {
    theme.shouldUseDarkColors = false
  })

  it('gives a new view the dark surface in the dark theme, before any page has painted', () => {
    theme.shouldUseDarkColors = true
    const { view, colors } = fakeView()
    paintThemeSurfaceWhileLoading(view)
    expect(colors).toEqual([themeSurface(true)])
  })

  it('follows a theme switch on the next load', () => {
    const { view, colors, reload } = fakeView()
    paintThemeSurfaceWhileLoading(view)
    theme.shouldUseDarkColors = true
    reload()
    expect(colors).toEqual([themeSurface(false), themeSurface(true)])
  })
})
