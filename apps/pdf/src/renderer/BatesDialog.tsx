import { useState } from 'react'
import { ColorDropdown, Dropdown, NumberSpin, dialogTitle, fieldLabel } from '@genoffice/ui'
import type { TFunc } from './i18n/locale'
import { errorSlot } from './field-error'
import { useModalDialog } from './modal-dialog'
import { isWrongInteger } from './view-config'
import {
  BATES_MAX_FONT,
  BATES_MIN_FONT,
  formatBates,
  validateBates,
  type BatesConfig,
  type BatesPosition,
} from './bates'

const POSITIONS: BatesPosition[] = [
  'top-left',
  'top-center',
  'top-right',
  'bottom-left',
  'bottom-center',
  'bottom-right',
]

const POSITION_LABEL: Record<
  BatesPosition,
  | 'batesPosTopLeft'
  | 'batesPosTopCenter'
  | 'batesPosTopRight'
  | 'batesPosBottomLeft'
  | 'batesPosBottomCenter'
  | 'batesPosBottomRight'
> = {
  'top-left': 'batesPosTopLeft',
  'top-center': 'batesPosTopCenter',
  'top-right': 'batesPosTopRight',
  'bottom-left': 'batesPosBottomLeft',
  'bottom-center': 'batesPosBottomCenter',
  'bottom-right': 'batesPosBottomRight',
}

type Rgb = [number, number, number]

const DEFAULT_COLOR: Rgb = [0.1, 0.1, 0.12]

/** 0..1 channels to RRGGBB */
const toHex = (rgb: Rgb): string =>
  rgb
    .map((v) =>
      Math.round(v * 255)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase()

const fromHex = (hex: string): Rgb => {
  const channel = (at: number): number => parseInt(hex.slice(at, at + 2), 16) / 255
  return [channel(0), channel(2), channel(4)]
}

/**
 * Review → Bates: sequential page identifiers through the text-insert pipeline.
 * The preview shows where the number lands on the page. The dialog hands back the
 * configuration only; the caller builds the inserts from the real page geometry.
 */
export function BatesDialog({
  t,
  pageCount,
  onApply,
  onClose,
}: {
  t: TFunc
  pageCount: number
  onApply: (config: BatesConfig) => void
  onClose: () => void
}): React.JSX.Element {
  const dialogRef = useModalDialog(onClose)
  const [prefix, setPrefix] = useState('')
  const [start, setStart] = useState('1')
  const [digits, setDigits] = useState('6')
  const [fontSize, setFontSize] = useState('10')
  const [color, setColor] = useState<Rgb>(DEFAULT_COLOR)
  const [position, setPosition] = useState<BatesPosition>('bottom-right')
  const [firstPage, setFirstPage] = useState('1')
  const [lastPage, setLastPage] = useState('')

  const cfg: BatesConfig = {
    prefix,
    start: Number(start),
    digits: Number(digits),
    fontSize: Number(fontSize),
    color,
    position,
    firstPage: Number(firstPage),
    lastPage: lastPage.trim() === '' ? null : Number(lastPage),
  }
  const missing = [start, digits, fontSize, firstPage].some((v) => v.trim() === '')
  // the last page cannot come before the first one, once that is usable itself
  const from =
    firstPage.trim() !== '' && !isWrongInteger(firstPage, 1, pageCount) ? cfg.firstPage : 1
  const firstPageErr = t('numberRangeErr', { min: 1, max: pageCount })
  const lastPageErr = t('numberRangeErr', { min: from, max: pageCount })
  const wrong = {
    fontSize:
      fontSize.trim() !== '' && !(cfg.fontSize >= BATES_MIN_FONT && cfg.fontSize <= BATES_MAX_FONT),
    digits: isWrongInteger(digits, 1, 15),
    start: isWrongInteger(start, 0),
    firstPage: isWrongInteger(firstPage, 1, pageCount),
    lastPage: isWrongInteger(lastPage, from, pageCount),
  }
  type NumberField = keyof typeof wrong
  const errorId = (field: NumberField): string =>
    `pdf-bates-${field === 'fontSize' ? 'look' : field === 'firstPage' || field === 'lastPage' ? 'pages' : 'number'}-error`
  // in reading order: only the first wrong field is explained
  const explained = (Object.keys(wrong) as NumberField[]).find((field) => wrong[field])
  const previewFont = Math.min(Math.max(Number(fontSize) || 10, 6), 20)
  // the page keeps showing a number that can be stamped while a field is wrong
  const previewStart = wrong.start ? 1 : cfg.start
  const previewDigits = wrong.digits ? 6 : cfg.digits
  const sample =
    formatBates(prefix, previewStart, previewDigits) +
    (pageCount > 1 ? ` … ${formatBates(prefix, previewStart + pageCount - 1, previewDigits)}` : '')
  const previewNumber = (
    <div
      className="pdf-bates-preview-number"
      style={{
        color: `#${toHex(color)}`,
        fontSize: previewFont,
        textAlign: position.endsWith('center')
          ? 'center'
          : position.endsWith('right')
            ? 'right'
            : 'left',
      }}
    >
      {sample}
    </div>
  )

  const numberInput = (
    value: string,
    onChange: (v: string) => void,
    field: NumberField,
    props: { min?: number; max?: number; placeholder?: string } = {},
  ): React.JSX.Element => (
    <NumberSpin>
      <input
        type="number"
        value={value}
        {...props}
        aria-invalid={wrong[field]}
        aria-describedby={explained === field ? errorId(field) : undefined}
        onChange={(e) => onChange(e.target.value)}
      />
    </NumberSpin>
  )

  /** the error line of a group; `last` is its last field that can be wrong */
  const groupError = (last: NumberField, texts: Partial<Record<NumberField, string>>) => {
    const text = explained && texts[explained]
    return errorSlot(
      errorId(last),
      last,
      Object.values(texts),
      explained && text ? { field: explained, text } : null,
    )
  }
  const lookError = groupError('fontSize', { fontSize: t('batesErrFontSize') })
  const numberError = groupError('start', {
    digits: t('batesErrDigits'),
    start: t('batesErrStart'),
  })
  const pagesError = groupError('lastPage', { firstPage: firstPageErr, lastPage: lastPageErr })

  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-one pdf-bates-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={dialogTitle(t('batesTitle'))}
      >
        <h2>{dialogTitle(t('batesTitle'))}</h2>
        <div className="dlg-body">
          <p className="pdf-dlg-note">{t('batesHint')}</p>
          <div className="pdf-bates-main">
            <div className="dlg-panel">
              <div className="dlg-group">
                <div className="dlg-grid">
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('batesPosition'))}</span>
                    <Dropdown
                      ariaLabel={t('batesPosition')}
                      value={position}
                      options={POSITIONS.map((value) => ({
                        value,
                        label: t(POSITION_LABEL[value]),
                      }))}
                      onPick={setPosition}
                    />
                  </label>
                  <div className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('batesColor'))}</span>
                    <ColorDropdown
                      value={toHex(color)}
                      ariaLabel={t('batesColor')}
                      strings={{
                        themeColors: t('themeColors'),
                        standardColors: t('standardColors'),
                        moreColors: t('moreColors'),
                      }}
                      onPick={(hex) => hex && setColor(fromHex(hex))}
                    />
                  </div>
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('batesFontSize'))}</span>
                    {numberInput(fontSize, setFontSize, 'fontSize', {
                      min: BATES_MIN_FONT,
                      max: BATES_MAX_FONT,
                    })}
                  </label>
                  {lookError('fontSize')}
                </div>
              </div>
              <div className="dlg-group">
                <div className="dlg-grid">
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('batesPrefix'))}</span>
                    <input
                      type="text"
                      value={prefix}
                      placeholder="ACME-"
                      onChange={(e) => setPrefix(e.target.value)}
                    />
                  </label>
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('batesDigits'))}</span>
                    {numberInput(digits, setDigits, 'digits', { min: 1, max: 15 })}
                  </label>
                  {numberError('digits')}
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('batesStart'))}</span>
                    {numberInput(start, setStart, 'start', { min: 0 })}
                  </label>
                  {numberError('start')}
                </div>
              </div>
              <div className="dlg-group">
                <div className="dlg-grid">
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('batesFirstPage'))}</span>
                    {numberInput(firstPage, setFirstPage, 'firstPage', { min: 1 })}
                  </label>
                  {pagesError('firstPage')}
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('batesLastPage'))}</span>
                    {numberInput(lastPage, setLastPage, 'lastPage', {
                      placeholder: t('batesLastPageHint'),
                    })}
                  </label>
                  {pagesError('lastPage')}
                </div>
              </div>
            </div>
            <div
              className="dlg-sheet pdf-bates-preview"
              role="group"
              aria-label={fieldLabel(t('batesPreview'))}
            >
              {position.startsWith('top') && previewNumber}
              <div className="pdf-bates-preview-lines" />
              {position.startsWith('bottom') && previewNumber}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="btn-primary"
            disabled={missing || explained !== undefined || validateBates(cfg) !== null}
            onClick={() => onApply(cfg)}
          >
            {t('batesApply')}
          </button>
        </div>
      </div>
    </div>
  )
}
