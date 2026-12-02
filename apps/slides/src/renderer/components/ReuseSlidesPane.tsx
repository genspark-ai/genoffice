/**
 * Reuse Slides: the pages of another presentation in a pane beside the slide.
 * A click on a page puts it in after the current slide; Insert All takes them all.
 */
import { useEffect, useState } from 'react'
import type { RenderSlide } from '@genoffice/pptx-render'
import { useI18n } from '../i18n/locale'
import { SlideThumb } from '../SlideThumb'
import { createImageLoader } from '../image-loader'
import { collectSlideImageUrls } from '../slide-image-urls'
import { baseName } from '../../shared/base-name'
import { IconSidebarCollapse } from './icons'

const THUMB_WIDTH = 256

export function ReuseSlidesPane({
  path,
  slides,
  onInsert,
  onClose,
}: {
  path: string
  slides: RenderSlide[]
  /** resolves once the pages are in: the next click then lands after them */
  onInsert: (slideIndexes: number[], keepSource: boolean) => Promise<void>
  onClose: () => void
}) {
  const { t } = useI18n()
  const [keepSource, setKeepSource] = useState(false)
  const [busy, setBusy] = useState(false)
  const [images, setImages] = useState<Map<string, HTMLImageElement>>(new Map())

  useEffect(() => {
    const loader = createImageLoader((entries) =>
      setImages((prev) => {
        const next = new Map(prev)
        for (const [url, img] of entries) next.set(url, img)
        return next
      }),
    )
    loader.load(collectSlideImageUrls(slides))
    return () => loader.dispose()
  }, [slides])

  const insert = (indexes: number[]) => {
    if (busy) return
    setBusy(true)
    void onInsert(indexes, keepSource).finally(() => setBusy(false))
  }

  return (
    <aside className="comments-pane reuse-pane">
      <div className="ai-panel-header">
        <span className="ai-panel-title">{t('ribbonReuseTitle')}</span>
        <div className="ai-panel-header-actions">
          <button
            className="ai-header-btn"
            onClick={onClose}
            data-tip={t('paneReuseClose')}
            aria-label={t('paneReuseClose')}
          >
            <IconSidebarCollapse size={15} />
          </button>
        </div>
      </div>
      <div className="reuse-source" data-tip={path}>
        {baseName(path)}
      </div>
      <div className="reuse-bar">
        <button
          className="selection-pane-btn"
          disabled={busy}
          onClick={() => insert(slides.map((_, i) => i))}
        >
          {t('ribbonReuseInsertAll')}
        </button>
        <label className="reuse-keep">
          <input
            type="checkbox"
            checked={keepSource}
            onChange={(e) => setKeepSource(e.target.checked)}
          />
          {t('ribbonReuseKeepSource')}
        </label>
      </div>
      <div className="reuse-list" role="list">
        {slides.map((slide, index) => (
          <button
            key={index}
            type="button"
            role="listitem"
            className="reuse-thumb"
            disabled={busy}
            aria-label={String(index + 1)}
            onClick={() => insert([index])}
          >
            <SlideThumb slide={slide} images={images} width={THUMB_WIDTH} />
            <span className="reuse-thumb-no">{index + 1}</span>
          </button>
        ))}
      </div>
    </aside>
  )
}
