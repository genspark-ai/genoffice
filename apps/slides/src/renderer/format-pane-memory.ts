import { useCallback, useState } from 'react'

export const PANE_WIDTH_KEY = 'ai-slides-format-pane-width'

export type ShapeTab = 'fill' | 'effects' | 'size' | 'picture'
export type TextTab = 'fill' | 'effects' | 'textbox'

interface FormatPaneMemory {
  paneTab: 'shape' | 'text'
  shapeSub: ShapeTab
  textSub: TextTab
  fill: boolean
  line: boolean
  size: boolean
  seriesOptions: boolean
  position: boolean
  picture: boolean
  textBox: boolean
  shadow: boolean
  reflection: boolean
  glow: boolean
  softEdges: boolean
  bevel: boolean
  rotation: boolean
  artistic: boolean
}

/**
 * The tabs and open sections stay as they were left, from object to object and when the
 * pane reopens. The effect sections start closed.
 */
const kept: FormatPaneMemory = {
  paneTab: 'shape',
  shapeSub: 'fill',
  textSub: 'textbox',
  fill: true,
  line: true,
  size: true,
  seriesOptions: true,
  position: true,
  picture: true,
  textBox: true,
  shadow: false,
  reflection: false,
  glow: false,
  softEdges: false,
  bevel: false,
  rotation: false,
  artistic: false,
}

type Next<T> = T | ((now: T) => T)

/** useState whose value outlives the pane */
export function useKept<K extends keyof FormatPaneMemory>(
  key: K,
): [FormatPaneMemory[K], (next: Next<FormatPaneMemory[K]>) => void] {
  const [value, setValue] = useState<FormatPaneMemory[K]>(() => kept[key])
  const keep = useCallback(
    (next: Next<FormatPaneMemory[K]>) => {
      kept[key] = typeof next === 'function' ? next(kept[key]) : next
      setValue(kept[key])
    },
    [key],
  )
  return [value, keep]
}
