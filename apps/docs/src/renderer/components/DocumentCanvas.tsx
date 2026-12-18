import { useLayoutEffect, useRef, type ComponentProps } from 'react'

/** The scroll container reserves the painted size. The paper and its text
 * always lay out in document units, independently of the displayed scale. */
export function DocumentCanvas({
  paperScale,
  style,
  ...props
}: ComponentProps<'div'> & {
  paperScale?: number
}) {
  const slot = useRef<HTMLDivElement>(null)
  const canvas = useRef<HTMLDivElement>(null)
  useLayoutEffect(() => {
    const box = slot.current
    const paper = canvas.current
    if (!paperScale || !paper || !box) return
    const reserve = (width: number, height: number) => {
      box.style.width = width * paperScale + 'px'
      box.style.height = height * paperScale + 'px'
    }
    const rect = paper.getBoundingClientRect()
    reserve(rect.width / paperScale, rect.height / paperScale)
    const observer = new ResizeObserver(([entry]) => {
      const size = entry.borderBoxSize[0]
      if (size) reserve(size.inlineSize, size.blockSize)
    })
    observer.observe(paper, { box: 'border-box' })
    return () => {
      observer.disconnect()
      box.style.removeProperty('width')
      box.style.removeProperty('height')
    }
  }, [paperScale])
  return (
    <div ref={slot} className={paperScale ? 'doc-scale-slot' : 'doc-fluid-slot'}>
      <div
        {...props}
        ref={canvas}
        style={paperScale ? { ...style, zoom: undefined, scale: String(paperScale) } : style}
      />
    </div>
  )
}
