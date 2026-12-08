import { useEffect, useRef, useState } from 'react'

/** Installed families for the font menu, asked for once, the first time `needed`
 *  is true: listing them makes the main process scan every system font */
export function useFontFamilies(needed: boolean): string[] {
  const [families, setFamilies] = useState<string[]>([])
  const requested = useRef(false)
  useEffect(() => {
    if (!needed || requested.current) return
    requested.current = true
    window.pdfApi
      .listFontFamilies()
      .then(setFamilies)
      .catch(() => {
        /* the menu keeps the built-in faces only */
      })
  }, [needed])
  return families
}
