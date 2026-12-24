import { useEffect, useState } from 'react'

// The dark board follows Docs' dark page: on where the document page theme is dark until
// switched off, and that choice is kept; where it is light, a dark board lasts the session.
export const DARK_BOARD_KEY = 'whiteboard.darkBoard'

export function readDarkBoardPref(): boolean | null {
  const raw = globalThis.localStorage?.getItem(DARK_BOARD_KEY)
  return raw === '1' ? true : raw === '0' ? false : null
}

export function writeDarkBoardPref(value: boolean): void {
  globalThis.localStorage?.setItem(DARK_BOARD_KEY, value ? '1' : '0')
}

export function resolveDarkBoard(themeDark: boolean): boolean {
  return themeDark ? (readDarkBoardPref() ?? true) : false
}

// the shell's document page theme where it is pinned (data-doc-theme), else the UI theme
function boardThemeIsDark(): boolean {
  const root = document.documentElement
  const theme = root.getAttribute('data-doc-theme') ?? root.getAttribute('data-theme')
  if (theme) return theme === 'dark'
  return window.matchMedia?.('(prefers-color-scheme: dark)').matches ?? false
}

export function useBoardThemeIsDark(): boolean {
  const [dark, setDark] = useState(boardThemeIsDark)
  useEffect(() => {
    const update = () => setDark(boardThemeIsDark())
    const watch = new MutationObserver(update)
    watch.observe(document.documentElement, { attributeFilter: ['data-theme', 'data-doc-theme'] })
    const system = window.matchMedia?.('(prefers-color-scheme: dark)')
    system?.addEventListener('change', update)
    return () => {
      watch.disconnect()
      system?.removeEventListener('change', update)
    }
  }, [])
  return dark
}
