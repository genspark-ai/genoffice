// View: App passes its state and handlers in `h`.
import { PdfGlyph } from './pdf-glyphs'
import type { PdfRibbonHost } from './host'
import type { SharedGroups } from './shared-groups'

export function ViewTab({ h, g }: { h: PdfRibbonHost; g: SharedGroups }) {
  const { ocrRunning, startOcrPass, status, t } = h
  const { pageZoomGroup, viewNavGroup } = g
  return (
    <>
      {viewNavGroup}
      <div className="ribbon-sep" />
      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className="rb-big"
            disabled={status !== 'ready' || ocrRunning}
            data-tip={t('ocrRecognizeTip')}
            onClick={() => startOcrPass(null, 0, Number.POSITIVE_INFINITY)}
          >
            <span className="rb-big-icon">
              <PdfGlyph name="recognizeText" />
            </span>
            <span>{t('ocrRecognize')}</span>
          </button>
        </div>
      </div>
      <div className="ribbon-sep" />
      {pageZoomGroup}
    </>
  )
}
