// App passes its state and handlers in `h`.
import { MAX_SCALE, MIN_SCALE } from '../view-config'
import { FluentIcon } from './fluent-icon'
import type { PdfRibbonHost } from './host'
import { formDesignStatus } from './tab-form-design'

/** Page readout and zoom at the foot of the window: Docs' Word status bar (same -, slider, +, %). */
export function PdfStatusBar({ h }: { h: PdfRibbonHost }) {
  const { applyScale, currentPage, pageCount, scale, t, zoomIn, zoomOut } = h
  return (
    <footer className="status-bar">
      <div className="status-left">
        <span className="status-item">
          {t('appPageOf', { current: currentPage, total: pageCount })}
        </span>
        {h.ribbonTab === 'formDesign' && !h.readOnly && (
          <span className="status-item status-hint" role="status">
            {formDesignStatus(h)}
          </span>
        )}
      </div>
      <div className="status-right">
        <button
          className="zoom-btn"
          data-tip={t('zoomOut')}
          aria-label={t('zoomOut')}
          onClick={zoomOut}
        >
          <FluentIcon name="zoomOut" size={12} />
        </button>
        <input
          className="zoom-slider"
          type="range"
          min={MIN_SCALE * 100}
          max={MAX_SCALE * 100}
          step={5}
          value={Math.round(scale * 100)}
          onChange={(e) => applyScale(Number(e.target.value) / 100, null)}
        />
        <button
          className="zoom-btn"
          data-tip={t('zoomIn')}
          aria-label={t('zoomIn')}
          onClick={zoomIn}
        >
          <FluentIcon name="zoomIn" size={12} />
        </button>
        <span className="zoom-value">{Math.round(scale * 100)}%</span>
      </div>
    </footer>
  )
}
