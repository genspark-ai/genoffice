import { useEffect, useState } from 'react'

/** Persisted View ▸ Night mode choice. Only consulted in the dark UI theme: absent = on. */
export const NIGHT_MODE_KEY = 'aipdf.nightMode'

export function readNightModePref(): boolean | null {
  const raw = globalThis.localStorage?.getItem(NIGHT_MODE_KEY)
  if (raw === '1') return true
  if (raw === '0') return false
  return null
}

export function writeNightModePref(value: boolean): void {
  globalThis.localStorage?.setItem(NIGHT_MODE_KEY, value ? '1' : '0')
}

export function resolveNightMode(themeDark: boolean): boolean {
  return themeDark ? (readNightModePref() ?? true) : false
}

export function uiThemeIsDark(): boolean {
  const attr = document.documentElement.getAttribute('data-theme')
  if (attr === 'dark') return true
  if (attr === 'light') return false
  return window.matchMedia?.('(prefers-color-scheme: dark)').matches ?? false
}

export function useUiThemeIsDark(): boolean {
  const [dark, setDark] = useState(uiThemeIsDark)
  useEffect(() => {
    // main.tsx registers its data-theme listener first, so the attribute is current here
    const update = (): void => setDark(uiThemeIsDark())
    const off = window.pdfApi?.onThemeChanged?.(update)
    const mq = window.matchMedia?.('(prefers-color-scheme: dark)')
    mq?.addEventListener('change', update)
    return () => {
      off?.()
      mq?.removeEventListener('change', update)
    }
  }, [])
  return dark
}
