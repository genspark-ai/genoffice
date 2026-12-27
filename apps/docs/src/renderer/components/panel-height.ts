import { useRef, useState } from 'react'

/** Word's tabs share one height: the panel keeps the tallest seen, so the buttons stay under the pointer */
export function usePanelHeight() {
  const ref = useRef<HTMLDivElement>(null)
  const [height, setHeight] = useState(0)
  return {
    ref,
    style: height ? { minHeight: height } : undefined,
    /** call before another tab shows */
    hold: () => setHeight(Math.max(height, ref.current?.offsetHeight ?? 0)),
  }
}
