/**
 * The Insert tab's three dialogs: hyperlink / header & footer / equation.
 * Reuses SettingsModal's .modal-backdrop/.modal styles.
 */
import React, { useMemo, useState } from 'react'
import { latexToOmml, ommlToMathML } from '@genoffice/docx-engine/math'
import { useModalDialog } from './modal-dialog'
import { Dropdown } from '@genoffice/ui'
import type { LinkTargetOp, PageHeaderFooter } from '../../shared/ipc'
import { EQUATION_GALLERY } from '../insert-presets'
import { useI18n } from '../i18n/locale'

// ── Hyperlink ─────────────────────────────────────────────────────────────

interface LinkDialogProps {
  /** Current link (for display; null = none) */
  initial: LinkTargetOp | null
  /** Document page count (page-jump dropdown) */
  slideCount: number
  currentSlide: number
  onApply: (target: LinkTargetOp | null) => void
  onClose: () => void
}

export function LinkDialog({
  initial,
  slideCount,
  currentSlide,
  onApply,
  onClose,
}: LinkDialogProps) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [mode, setMode] = useState<'url' | 'slide'>(initial?.kind === 'slide' ? 'slide' : 'url')
  const [url, setUrl] = useState(initial?.kind === 'url' ? initial.url : 'https://')
  const [slideIndex, setSlideIndex] = useState(
    initial?.kind === 'slide' ? initial.slideIndex : (currentSlide + 1) % Math.max(slideCount, 1),
  )

  const apply = () => {
    if (mode === 'url') {
      const trimmed = url.trim()
      if (!trimmed || trimmed === 'https://') return
      onApply({ kind: 'url', url: trimmed })
    } else {
      onApply({ kind: 'slide', slideIndex })
    }
  }

  return (
    // data-keep-edit: opening over a text-edit session must not commit it — the run-level
    // link applies to the saved editor selection after the dialog closes
    <div className="modal-backdrop" data-keep-edit="" onClick={onClose}>
      <div className="modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonDlgHyperlink')}</h2>
        <div className="dlg-radio-row">
          <label className="dlg-radio">
            <input type="radio" checked={mode === 'url'} onChange={() => setMode('url')} />
            {t('ribbonDlgWebAddress')}
          </label>
          <label className="dlg-radio">
            <input type="radio" checked={mode === 'slide'} onChange={() => setMode('slide')} />
            {t('ribbonDlgPlaceInDoc')}
          </label>
        </div>
        {mode === 'url' ? (
          <label>
            {t('ribbonDlgAddress')}
            <input
              type="text"
              value={url}
              autoFocus
              onChange={(e) => setUrl(e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && apply()}
              placeholder="https://example.com"
            />
          </label>
        ) : (
          <label>
            {t('ribbonDlgGoTo')}
            <Dropdown
              value={String(slideIndex)}
              ariaLabel={t('ribbonDlgGoTo')}
              options={Array.from({ length: slideCount }, (_, i) => ({
                value: String(i),
                label:
                  t('ribbonSlideN', { n: i + 1 }) +
                  (i === currentSlide ? t('ribbonCurrentSlideSuffix') : ''),
              }))}
              onPick={(v) => setSlideIndex(Number(v))}
            />
          </label>
        )}
        <div className="modal-actions">
          {initial && (
            <button className="dlg-danger" onClick={() => onApply(null)}>
              {t('ribbonRemoveLink')}
            </button>
          )}
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

// ── Header & footer ───────────────────────────────────────────────────────

interface HeaderFooterDialogProps {
  onApply: (opts: {
    footer: string | null
    slideNum: boolean
    date: string | null
    dateAuto: boolean
  }) => void
  /** Apply to All on the Notes and Handouts tab */
  onApplyPages: (settings: PageHeaderFooter) => void
  onClose: () => void
  /** Display: current page state, and the notes and handouts' */
  initial: {
    footer: string | null
    slideNum: boolean
    date: string | null
    pages?: PageHeaderFooter
  }
}

export function HeaderFooterDialog({
  initial,
  onApply,
  onApplyPages,
  onClose,
}: HeaderFooterDialogProps) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [tab, setTab] = useState<'slide' | 'pages'>('slide')
  const today = new Date().toLocaleDateString()
  const [dateOn, setDateOn] = useState(!!initial.date)
  const [dateAuto, setDateAuto] = useState(true)
  const [dateText, setDateText] = useState(initial.date ?? today)
  const [numOn, setNumOn] = useState(initial.slideNum)
  const [footerOn, setFooterOn] = useState(!!initial.footer)
  const [footerText, setFooterText] = useState(initial.footer ?? '')
  const pages = initial.pages
  const [pDateOn, setPDateOn] = useState(pages ? pages.date !== null : false)
  const [pDateAuto, setPDateAuto] = useState(pages?.date == null || !!pages.dateAuto)
  const [pDateText, setPDateText] = useState(pages?.date && !pages.dateAuto ? pages.date : today)
  const [pHeaderOn, setPHeaderOn] = useState(pages ? pages.header !== null : false)
  const [pHeaderText, setPHeaderText] = useState(pages?.header ?? '')
  const [pNumOn, setPNumOn] = useState(pages?.pageNumber ?? true)
  const [pFooterOn, setPFooterOn] = useState(pages ? pages.footer !== null : false)
  const [pFooterText, setPFooterText] = useState(pages?.footer ?? '')

  const dateRows = (
    auto: boolean,
    setAuto: (v: boolean) => void,
    text: string,
    setText: (v: string) => void,
  ) => (
    <div className="dlg-indent">
      <label className="dlg-check">
        <input type="checkbox" checked={auto} onChange={(e) => setAuto(e.target.checked)} />
        {t('ribbonDlgAutoUpdate')}
      </label>
      <input
        type="text"
        value={text}
        onChange={(e) => setText(e.target.value)}
        placeholder={t('ribbonDlgDateExample')}
      />
    </div>
  )
  const check = (on: boolean, set: (v: boolean) => void, label: string) => (
    <label className="dlg-check">
      <input type="checkbox" checked={on} onChange={(e) => set(e.target.checked)} />
      {label}
    </label>
  )

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonDlgHeaderFooter')}</h2>
        {pages && (
          <div className="dlg-tabs" role="tablist">
            {(
              [
                ['slide', 'ribbonDlgHfTabSlide'],
                ['pages', 'ribbonDlgHfTabNotes'],
              ] as const
            ).map(([key, label]) => (
              <button
                key={key}
                type="button"
                role="tab"
                aria-selected={tab === key}
                onClick={() => setTab(key)}
              >
                {t(label)}
              </button>
            ))}
          </div>
        )}
        {tab === 'slide' ? (
          <div role="tabpanel">
            {check(dateOn, setDateOn, t('ribbonDlgDateTime'))}
            {dateOn && dateRows(dateAuto, setDateAuto, dateText, setDateText)}
            {check(numOn, setNumOn, t('ribbonDlgSlideNum'))}
            {check(footerOn, setFooterOn, t('ribbonDlgFooter'))}
            {footerOn && (
              <div className="dlg-indent">
                <input
                  type="text"
                  value={footerText}
                  autoFocus
                  onChange={(e) => setFooterText(e.target.value)}
                  placeholder={t('ribbonDlgFooterPlaceholder')}
                />
              </div>
            )}
          </div>
        ) : (
          <div role="tabpanel">
            {check(pDateOn, setPDateOn, t('ribbonDlgDateTime'))}
            {pDateOn && dateRows(pDateAuto, setPDateAuto, pDateText, setPDateText)}
            {check(pHeaderOn, setPHeaderOn, t('appMasterPhHeader'))}
            {pHeaderOn && (
              <div className="dlg-indent">
                <input
                  type="text"
                  value={pHeaderText}
                  autoFocus
                  aria-label={t('appMasterPhHeader')}
                  onChange={(e) => setPHeaderText(e.target.value)}
                />
              </div>
            )}
            {check(pNumOn, setPNumOn, t('appMasterPhPageNumber'))}
            {check(pFooterOn, setPFooterOn, t('ribbonDlgFooter'))}
            {pFooterOn && (
              <div className="dlg-indent">
                <input
                  type="text"
                  value={pFooterText}
                  aria-label={t('ribbonDlgFooter')}
                  onChange={(e) => setPFooterText(e.target.value)}
                  placeholder={t('ribbonDlgFooterPlaceholder')}
                />
              </div>
            )}
          </div>
        )}
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button
            className="primary"
            onClick={() =>
              tab === 'slide'
                ? onApply({
                    footer: footerOn && footerText.trim() ? footerText.trim() : null,
                    slideNum: numOn,
                    date: dateOn && dateText.trim() ? dateText.trim() : null,
                    dateAuto,
                  })
                : onApplyPages({
                    header: pHeaderOn ? pHeaderText.trim() : null,
                    footer: pFooterOn ? pFooterText.trim() : null,
                    date: pDateOn ? (pDateAuto ? '' : pDateText.trim()) : null,
                    ...(pDateOn && pDateAuto ? { dateAuto: true } : {}),
                    pageNumber: pNumOn,
                  })
            }
          >
            {t('ribbonApplyToAllBtn')}
          </button>
        </div>
      </div>
    </div>
  )
}

// ── Equation ───────────────────────────────────────────────────────

/** The formula as MathML for the preview, or why it cannot be written. */
function previewOf(latex: string): { mathml: string } | { error: string } | null {
  if (!latex.trim()) return null
  try {
    const mathml = ommlToMathML(`<m:oMath>${latexToOmml(latex)}</m:oMath>`)
    return mathml ? { mathml } : { error: latex }
  } catch (error) {
    return { error: error instanceof Error ? error.message : String(error) }
  }
}

interface EquationDialogProps {
  /** the formula of the equation being changed; absent for a new one */
  initial?: string
  onInsert: (latex: string) => void
  onClose: () => void
}

export function EquationDialog({ initial, onInsert, onClose }: EquationDialogProps) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [latex, setLatex] = useState(initial ?? '')
  const preview = useMemo(() => previewOf(latex), [latex])
  const ok = preview !== null && 'mathml' in preview
  const submit = () => ok && onInsert(latex.trim())

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div
        className="modal modal-wide equation-dlg"
        {...dialogProps}
        onClick={(e) => e.stopPropagation()}
      >
        <h2 id={titleId}>{t(initial ? 'ribbonDlgEditEquation' : 'ribbonDlgInsertEquation')}</h2>
        <div className="eq-gallery">
          {EQUATION_GALLERY.map((eq) => {
            const drawn = previewOf(eq.latex)
            return (
              <button
                key={eq.key}
                className="eq-item"
                data-tip={eq.label}
                onClick={() => setLatex(eq.latex)}
              >
                {drawn && 'mathml' in drawn && (
                  <span className="eq-preview" dangerouslySetInnerHTML={{ __html: drawn.mathml }} />
                )}
                <span className="eq-label">{eq.label}</span>
              </button>
            )
          })}
        </div>
        <label>
          {t('ribbonDlgEquationLabel')}
          <input
            type="text"
            className="eq-latex"
            value={latex}
            autoFocus
            spellCheck={false}
            onChange={(e) => setLatex(e.target.value)}
            onKeyDown={(e) => e.key === 'Enter' && submit()}
            placeholder={t('ribbonDlgEquationPlaceholder')}
          />
        </label>
        <div className="eq-live" aria-live="polite">
          {preview !== null && 'error' in preview && (
            <span className="eq-error">{preview.error}</span>
          )}
          {preview !== null && 'mathml' in preview && (
            <span dangerouslySetInnerHTML={{ __html: preview.mathml }} />
          )}
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={!ok} onClick={submit}>
            {t(initial ? 'ribbonOk' : 'ribbonInsert')}
          </button>
        </div>
      </div>
    </div>
  )
}

// ── Insert table (explicit size beyond the 8×10 hover grid) ──────────────

const MAX_TABLE_SIDE = 50

export function TableInsertDialog({
  onInsert,
  onClose,
}: {
  onInsert: (rows: number, cols: number) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [cols, setCols] = useState(5)
  const [rows, setRows] = useState(2)

  const insert = () => onInsert(rows, cols)

  const countInput = (label: string, value: number, set: (v: number) => void, focus = false) => (
    <label>
      {label}
      <input
        type="number"
        min={1}
        max={MAX_TABLE_SIDE}
        value={value}
        autoFocus={focus}
        onChange={(e) => {
          const v = Math.round(Number(e.target.value))
          set(Number.isFinite(v) ? Math.min(MAX_TABLE_SIDE, Math.max(1, v)) : 1)
        }}
        onKeyDown={(e) => e.key === 'Enter' && insert()}
      />
    </label>
  )

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonTableInsertDialog')}</h2>
        <div className="dlg-two-col">
          {countInput(t('ribbonTableColsLabel'), cols, setCols, true)}
          {countInput(t('ribbonTableRowsLabel'), rows, setRows)}
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" onClick={insert}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
