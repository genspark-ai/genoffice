import type { ReactNode } from 'react'
import { NumberSpin, dialogTitle, fieldLabel } from '@genoffice/ui'
import type { TFunc } from './i18n/locale'
import { FieldError, errorSlot } from './field-error'
import { useModalDialog } from './modal-dialog'
import { PAPER_SIZES, isWrongInteger, isWrongPageRange, parsePageRanges } from './view-config'

function PageDialog({
  t,
  title,
  className,
  ready = true,
  onConfirm,
  onCancel,
  children,
}: {
  t: TFunc
  title: string
  className: string
  /** false while a required field is empty or wrong */
  ready?: boolean
  /** left out when the dialog's own buttons apply at once: only Cancel remains */
  onConfirm?: () => void
  onCancel: () => void
  children: ReactNode
}): React.JSX.Element {
  const dialogRef = useModalDialog(onCancel)
  const heading = dialogTitle(title)
  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className={`modal dlg pdf-one ${className}`}
        role="dialog"
        aria-modal="true"
        aria-label={heading}
      >
        <h2>{heading}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-group">{children}</div>
          </div>
        </div>
        <div className="modal-actions">
          {/* without an OK, a repeating Enter from the opener must not land on a choice */}
          <button type="button" autoFocus={!onConfirm} onClick={onCancel}>
            {t('cancel')}
          </button>
          {onConfirm && (
            <button type="button" className="btn-primary" disabled={!ready} onClick={onConfirm}>
              {t('ok')}
            </button>
          )}
        </div>
      </div>
    </div>
  )
}

/** Which pages: the extract and replace dialogs */
export function PageRangeDialog({
  t,
  title,
  hint,
  pageCount,
  value,
  onChange,
  onConfirm,
  onCancel,
}: {
  t: TFunc
  title: string
  /** how to write the pages, and how many there are */
  hint: string
  pageCount: number
  value: string
  onChange: (value: string) => void
  onConfirm: () => void
  onCancel: () => void
}): React.JSX.Element {
  const wrong = isWrongPageRange(value, pageCount)
  return (
    <PageDialog
      t={t}
      title={title}
      className="pdf-range-dialog"
      ready={parsePageRanges(value, pageCount) !== null}
      onConfirm={onConfirm}
      onCancel={onCancel}
    >
      <p className="pdf-dlg-note" id="pdf-range-hint">
        {hint}
      </p>
      <div className="dlg-grid">
        <label className="dlg-field">
          <span className="dlg-label">{fieldLabel(t('printPagesRange'))}</span>
          <input
            aria-invalid={wrong}
            aria-describedby={`pdf-range-hint${wrong ? ' pdf-range-error' : ''}`}
            value={value}
            placeholder={pageCount > 1 ? `1-${pageCount}` : '1'}
            onChange={(e) => onChange(e.target.value)}
          />
        </label>
        <FieldError
          id="pdf-range-error"
          error={wrong ? t('pagesRangeErr', { n: pageCount }) : null}
          reserve={[t('pagesRangeErr', { n: pageCount })]}
        />
      </div>
    </PageDialog>
  )
}

/** Every so many pages become a file of their own */
export function SplitFileDialog({
  t,
  pageCount,
  value,
  onChange,
  onConfirm,
  onCancel,
}: {
  t: TFunc
  pageCount: number
  value: string
  onChange: (value: string) => void
  onConfirm: () => void
  onCancel: () => void
}): React.JSX.Element {
  // one page fewer than the document: the split has to give two files
  const most = Math.max(1, pageCount - 1)
  const wrong = isWrongInteger(value, 1, most)
  return (
    <PageDialog
      t={t}
      title={t('splitDlgTitle')}
      className="pdf-range-dialog"
      ready={pageCount > 1 && value.trim() !== '' && !wrong}
      onConfirm={onConfirm}
      onCancel={onCancel}
    >
      <div className="dlg-grid">
        <label className="dlg-field">
          <span className="dlg-label">{fieldLabel(t('splitDlgCount'))}</span>
          <span className="pdf-number-row">
            <NumberSpin>
              <input
                type="number"
                min={1}
                max={most}
                aria-invalid={wrong}
                aria-describedby={`pdf-range-hint${wrong ? ' pdf-range-error' : ''}`}
                value={value}
                onChange={(e) => onChange(e.target.value)}
              />
            </NumberSpin>
            <span id="pdf-range-hint" aria-hidden="true">
              {most > 1 ? `1–${most}` : '1'}
            </span>
          </span>
        </label>
        <FieldError
          id="pdf-range-error"
          error={wrong ? t('numberRangeErr', { min: 1, max: most }) : null}
          reserve={[t('numberRangeErr', { min: 1, max: most })]}
        />
      </div>
    </PageDialog>
  )
}

export type MergeDirection = 'horizontal' | 'vertical'

export const MERGE_MIN = 2
export const MERGE_MAX = 16

/** Several pages on one sheet */
export function MergePagesDialog({
  t,
  pageCount,
  count,
  direction,
  separator,
  onCount,
  onDirection,
  onSeparator,
  onConfirm,
  onCancel,
}: {
  t: TFunc
  pageCount: number
  count: string
  direction: MergeDirection
  separator: boolean
  onCount: (count: string) => void
  onDirection: (direction: MergeDirection) => void
  onSeparator: (separator: boolean) => void
  onConfirm: () => void
  onCancel: () => void
}): React.JSX.Element {
  const wrong = isWrongInteger(count, MERGE_MIN, MERGE_MAX)
  const countErr = t('numberRangeErr', { min: MERGE_MIN, max: MERGE_MAX })
  const errorLine = errorSlot<'count' | 'sequence'>(
    'pdf-range-error',
    'sequence',
    [countErr],
    wrong ? { field: 'count', text: countErr } : null,
  )
  const directions = [
    ['horizontal', t('seqHorizontal')],
    ['vertical', t('seqVertical')],
  ] as const
  return (
    <PageDialog
      t={t}
      title={t('mergePages')}
      className="pdf-merge-pages-dialog"
      ready={count.trim() !== '' && !wrong}
      onConfirm={onConfirm}
      onCancel={onCancel}
    >
      <p className="pdf-dlg-note">{t('mergePagesHint', { total: pageCount })}</p>
      <div className="dlg-grid">
        <label className="dlg-field">
          <span className="dlg-label">{fieldLabel(t('mergePagesCount'))}</span>
          <span className="pdf-number-row">
            <NumberSpin>
              <input
                type="number"
                min={MERGE_MIN}
                max={MERGE_MAX}
                aria-invalid={wrong}
                aria-describedby={`pdf-range-hint${wrong ? ' pdf-range-error' : ''}`}
                value={count}
                onChange={(e) => onCount(e.target.value)}
              />
            </NumberSpin>
            <span id="pdf-range-hint" aria-hidden="true">
              {`${MERGE_MIN}–${MERGE_MAX}`}
            </span>
          </span>
        </label>
        {errorLine('count')}
        <div className="dlg-field">
          <span className="dlg-label">{fieldLabel(t('mergePagesSeq'))}</span>
          <div className="pdf-merge-seq" role="radiogroup" aria-label={t('mergePagesSeq')}>
            {directions.map(([value, label]) => (
              <label key={value} className="dlg-check">
                <input
                  type="radio"
                  name="merge-seq"
                  checked={direction === value}
                  onChange={() => onDirection(value)}
                />
                {label}
              </label>
            ))}
          </div>
        </div>
        {errorLine('sequence')}
      </div>
      <div className="dlg-check-list">
        <label className="dlg-check">
          <input
            type="checkbox"
            checked={separator}
            onChange={(e) => onSeparator(e.target.checked)}
          />
          {t('mergePagesSeparator')}
        </label>
      </div>
    </PageDialog>
  )
}

/** A paper size applies as soon as its button is pressed */
export function PageSizeDialog({
  t,
  pageCount,
  onPick,
  onCancel,
}: {
  t: TFunc
  pageCount: number
  /** points, portrait */
  onPick: (width: number, height: number) => void
  onCancel: () => void
}): React.JSX.Element {
  return (
    <PageDialog t={t} title={t('pageSize')} className="pdf-page-choice-dialog" onCancel={onCancel}>
      <p className="pdf-dlg-note">{t('pageSizeHint', { total: pageCount })}</p>
      <div className="pdf-page-choices">
        {PAPER_SIZES.map((p) => (
          <button
            key={p.label}
            type="button"
            className="dlg-options"
            onClick={() => onPick(p.w, p.h)}
          >
            {p.label}
          </button>
        ))}
      </div>
    </PageDialog>
  )
}

/** A grid applies as soon as its button is pressed */
export function SplitPagesDialog({
  t,
  pageCount,
  onPick,
  onCancel,
}: {
  t: TFunc
  pageCount: number
  onPick: (perPage: 2 | 4 | 9) => void
  onCancel: () => void
}): React.JSX.Element {
  return (
    <PageDialog
      t={t}
      title={t('splitPages')}
      className="pdf-page-choice-dialog"
      onCancel={onCancel}
    >
      <p className="pdf-dlg-note">{t('splitPagesHint', { total: pageCount })}</p>
      <div className="pdf-page-choices">
        {([2, 4, 9] as const).map((n) => (
          <button key={n} type="button" className="dlg-options" onClick={() => onPick(n)}>
            {t('splitNLabel', { n })}
          </button>
        ))}
      </div>
    </PageDialog>
  )
}
