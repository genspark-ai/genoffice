import { useMemo, useRef, useState } from 'react'
import type { ReactElement } from 'react'
import { flushSync } from 'react-dom'
import { ColorDropdown, NumberSpin, dialogTitle, fieldLabel, rangeAt } from '@genoffice/ui'
import { DEFAULT_HEADER_FOOTER, DEFAULT_WATERMARK, renderWatermark } from './stamps'
import type { HeaderFooterConfig, WatermarkConfig } from './stamps'
import type { TFunc } from './i18n/locale'
import { FieldError } from './field-error'
import { useModalDialog } from './modal-dialog'
import { isWrongInteger } from './view-config'

type HeaderFooterText =
  'headerLeft' | 'headerCenter' | 'headerRight' | 'footerLeft' | 'footerCenter' | 'footerRight'

/** An A4 sheet, small enough to stand beside the fields in a 480px-high window */
const SHEET_W = 170
const SHEET_H = 240
const LINES = 17

/** The watermark on a page, drawn by the code that draws the stamps */
function WatermarkPreview({ wm }: { wm: WatermarkConfig }): ReactElement {
  const { text, angle, color, sizeRatio } = wm
  const image = useMemo(
    // half the size in points: the bitmap has four pixels to a point
    () => renderWatermark({ text, angle, color, sizeRatio, opacity: 1 }, SHEET_W / 2, SHEET_H / 2),
    [text, angle, color, sizeRatio],
  )
  return (
    <div className="dlg-page">
      <svg
        width={SHEET_W}
        height={SHEET_H}
        viewBox={`0 0 ${SHEET_W} ${SHEET_H}`}
        aria-hidden="true"
      >
        <rect className="dlg-page-paper" x={0.5} y={0.5} width={SHEET_W - 1} height={SHEET_H - 1} />
        {Array.from({ length: LINES }, (_, i) => (
          <rect
            key={i}
            className="dlg-page-gutter"
            x={20}
            y={23 + i * 12}
            width={i % 6 === 5 ? 72 : SHEET_W - 40}
            height={2}
          />
        ))}
        {image && (
          <image
            href={`data:image/png;base64,${image}`}
            width={SHEET_W}
            height={SHEET_H}
            opacity={wm.opacity}
          />
        )}
      </svg>
    </div>
  )
}

/** Watermark / header-footer config dialog; on confirm App generates stamps and marks unsaved changes */
export function StampDialog({
  t,
  onCancel,
  onApply,
}: {
  t: TFunc
  onCancel: () => void
  onApply: (wm: WatermarkConfig | null, hf: HeaderFooterConfig | null) => void
}): ReactElement {
  const [tab, setTab] = useState<'watermark' | 'hf'>('watermark')
  const [wm, setWm] = useState<WatermarkConfig>(DEFAULT_WATERMARK)
  const [hf, setHf] = useState<HeaderFooterConfig>(DEFAULT_HEADER_FOOTER)
  const [startText, setStartText] = useState(String(DEFAULT_HEADER_FOOTER.startAt))
  const startRef = useRef<HTMLInputElement>(null)
  const dialogRef = useModalDialog(onCancel)

  const texts = [
    hf.headerLeft,
    hf.headerCenter,
    hf.headerRight,
    hf.footerLeft,
    hf.footerCenter,
    hf.footerRight,
  ]
  const hfUsed = hf.pageNumber || texts.some((s) => s.trim())
  // {page} counts from the start number too
  const startUsed = hf.pageNumber || texts.some((s) => s.includes('{page}'))
  const startWrong = startUsed && isWrongInteger(startText, 1)
  const startMissing = startUsed && startText.trim() === ''
  const startBad = startWrong || startMissing
  // a start number that stops OK can be on the other tab: there OK leads to it
  const canApply = (wm.text.trim().length > 0 || hfUsed) && !(startBad && tab === 'hf')
  const apply = () => {
    if (startBad) {
      flushSync(() => setTab('hf'))
      startRef.current?.focus()
      return
    }
    const startAt = startUsed ? Number(startText) : DEFAULT_HEADER_FOOTER.startAt
    onApply(wm.text.trim() ? wm : null, hfUsed ? { ...hf, startAt } : null)
  }

  const field = (key: HeaderFooterText, label: string): ReactElement => (
    <label className="dlg-field">
      <span className="dlg-label">{fieldLabel(label)}</span>
      <input value={hf[key]} onChange={(e) => setHf({ ...hf, [key]: e.target.value })} />
    </label>
  )

  const range = (
    label: string,
    unit: string,
    [min, max]: [number, number],
    value: number,
    onChange: (value: number) => void,
  ): ReactElement => (
    <label className="dlg-field">
      <span className="dlg-label">{fieldLabel(label)}</span>
      <span className="stamp-range">
        <input
          type="range"
          min={min}
          max={max}
          value={value}
          style={rangeAt(value, min, max)}
          onChange={(e) => onChange(Number(e.target.value))}
        />
        <span className="stamp-range-value">
          {value}
          {unit}
        </span>
      </span>
    </label>
  )

  const tabs = [
    ['watermark', t('watermark')],
    ['hf', t('headerFooter')],
  ] as const

  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-one pdf-stamp-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={t('stampTitle')}
      >
        <h2>{dialogTitle(t('stampTitle'))}</h2>
        <div className="dlg-tabs" role="tablist">
          {tabs.map(([id, label]) => (
            <button
              key={id}
              type="button"
              role="tab"
              aria-selected={tab === id}
              className={tab === id ? 'active' : ''}
              onClick={() => setTab(id)}
            >
              {label}
            </button>
          ))}
        </div>

        {/* both tabs are laid out, so the dialog is as high as the higher one */}
        <div className="dlg-body pdf-tabs stamp-tabs">
          <div className="stamp-watermark" inert={tab !== 'watermark'}>
            <div className="dlg-panel">
              <div className="dlg-group">
                <div className="dlg-grid">
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('watermarkText'))}</span>
                    <input
                      value={wm.text}
                      placeholder={t('watermarkPlaceholder')}
                      onChange={(e) => setWm({ ...wm, text: e.target.value })}
                    />
                  </label>
                  {range(t('watermarkSize'), '%', [4, 22], Math.round(wm.sizeRatio * 100), (v) =>
                    setWm({ ...wm, sizeRatio: v / 100 }),
                  )}
                  {range(t('watermarkOpacity'), '%', [5, 100], Math.round(wm.opacity * 100), (v) =>
                    setWm({ ...wm, opacity: v / 100 }),
                  )}
                  {/* not a label: a press on the palette's blank area would reach the field */}
                  <div className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('drawColor'))}</span>
                    <ColorDropdown
                      value={wm.color.slice(1).toUpperCase()}
                      ariaLabel={t('drawColor')}
                      strings={{
                        themeColors: t('themeColors'),
                        standardColors: t('standardColors'),
                        moreColors: t('moreColors'),
                      }}
                      onPick={(hex) => {
                        if (hex) setWm((prev) => ({ ...prev, color: `#${hex.toLowerCase()}` }))
                      }}
                    />
                  </div>
                  {range(t('watermarkAngle'), '°', [-90, 90], wm.angle, (v) =>
                    setWm({ ...wm, angle: v }),
                  )}
                </div>
              </div>
            </div>
            <WatermarkPreview wm={wm} />
          </div>
          <div inert={tab !== 'hf'}>
            <div className="dlg-panel">
              <div className="dlg-group">
                <div className="dlg-grid">
                  {field('headerLeft', t('hfHeaderLeft'))}
                  {field('headerCenter', t('hfHeaderCenter'))}
                  {field('headerRight', t('hfHeaderRight'))}
                </div>
              </div>
              <div className="dlg-group">
                <div className="dlg-grid">
                  {field('footerLeft', t('hfFooterLeft'))}
                  {field('footerCenter', t('hfFooterCenter'))}
                  {field('footerRight', t('hfFooterRight'))}
                </div>
              </div>
              <div className="dlg-group">
                <div className="dlg-check-list">
                  <label className="dlg-check">
                    <input
                      type="checkbox"
                      checked={hf.pageNumber}
                      onChange={(e) => setHf({ ...hf, pageNumber: e.target.checked })}
                    />
                    {t('hfPageNumber')}
                  </label>
                </div>
                {startUsed && (
                  <div className="dlg-grid">
                    <label className="dlg-field">
                      <span className="dlg-label">{fieldLabel(t('hfStartAt'))}</span>
                      <NumberSpin>
                        <input
                          ref={startRef}
                          type="number"
                          min={1}
                          value={startText}
                          aria-invalid={startWrong}
                          aria-describedby={startWrong ? 'pdf-stamp-start-error' : undefined}
                          onChange={(e) => setStartText(e.target.value)}
                        />
                      </NumberSpin>
                    </label>
                    <FieldError
                      id="pdf-stamp-start-error"
                      error={startWrong ? t('numberMinErr', { min: 1 }) : null}
                      reserve={[t('numberMinErr', { min: 1 })]}
                    />
                  </div>
                )}
                <p className="pdf-dlg-note">{t('hfTokenHint')}</p>
              </div>
            </div>
          </div>
        </div>

        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button type="button" className="btn-primary" disabled={!canApply} onClick={apply}>
            {t('ok')}
          </button>
        </div>
      </div>
    </div>
  )
}
