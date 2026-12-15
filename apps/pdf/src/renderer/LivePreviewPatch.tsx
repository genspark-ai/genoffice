import { useEffect, useState } from 'react'
import type { CSSProperties } from 'react'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import { pictureRegionMask, recordPictureQuads } from './night-picture-regions'
import type { PageRect } from './night-picture-regions'

/** The re-rendered region of a page with pending edits; at night its pictures keep their colors like the page's */
export function LivePreviewPatch({
  className,
  png,
  style,
  night,
  doc,
  pageNo,
  rotationDelta,
  view,
  hidden,
}: {
  className: string
  png: string
  style: CSSProperties
  night: boolean
  doc: PDFDocumentProxy
  pageNo: number
  rotationDelta: number
  /** the part of the page the patch shows */
  view: PageRect
  /** pictures a pending edit moved or removed */
  hidden: readonly PageRect[]
}) {
  const [mask, setMask] = useState<string | null>(null)
  const viewKey = view.join(',')
  const hiddenKey = hidden.map((r) => r.join(',')).join(';')
  useEffect(() => {
    if (!night) {
      setMask(null)
      return
    }
    let cancelled = false
    void doc
      .getPage(pageNo)
      .then((page) => recordPictureQuads(page, (page.rotate + rotationDelta) % 360))
      .then((quads) => {
        if (!cancelled) setMask(pictureRegionMask(quads, view, hidden))
      })
      .catch(() => {})
    return () => {
      cancelled = true
    }
    // view and hidden are compared by value
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [night, doc, pageNo, rotationDelta, viewKey, hiddenKey])
  const src = `data:image/png;base64,${png}`
  return (
    <>
      <img className={className} src={src} alt="" style={style} />
      {mask && (
        <img
          className={`${className} pdf-livepreview-pictures`}
          src={src}
          alt=""
          style={{ ...style, maskImage: mask, maskSize: '100% 100%' }}
        />
      )}
    </>
  )
}
