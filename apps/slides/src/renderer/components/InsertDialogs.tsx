/**
 * The Insert tab's dialogs: hyperlink / header & footer / equation / table.
 */
import React, { useEffect, useId, useMemo, useRef, useState } from 'react'
import { latexToOmml, ommlToMathML } from '@genoffice/docx-engine/math'
import { FieldError } from './FieldError'
import { useModalDialog } from './modal-dialog'
import { NumberSpin, dialogTitle, fieldLabel } from '@genoffice/ui'
import type { LinkTargetOp, PageHeaderFooter } from '../../shared/ipc'
import { EQUATION_GALLERY } from '../insert-presets'
import { useI18n } from '../i18n/locale'
import { slideLabel } from '../slide-label'
import { onEnter, PickList } from './PickList'

// ── Hyperlink ─────────────────────────────────────────────────────────────

interface LinkDialogProps {
  /** Current link (for display; null = none) */
  initial: LinkTargetOp | null
  /** Document page count (page-jump dropdown) */
  slideCount: number
  /** shown beside the slide numbers; '' for a slide without a title */
  slideTitles?: readonly string[]
  currentSlide: number
  onApply: (target: LinkTargetOp | null) => void
  onClose: () => void
}

export function LinkDialog({
  initial,
  slideCount,
  slideTitles = [],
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

  // the address is judged once it was typed in, or OK pressed
  const [askedUrl, setAskedUrl] = useState(false)
  const urlField = useRef<HTMLInputElement>(null)
  const errorId = useId()
  const address = url.trim()
  const ready = mode === 'slide' ? slideIndex < slideCount : !!address && address !== 'https://'
  const addressMissing = askedUrl && mode === 'url' && !ready
  const linkToSlide = (index: number) => onApply({ kind: 'slide', slideIndex: index })
  const apply = () => {
    if (!ready) {
      if (mode === 'url') {
        setAskedUrl(true)
        urlField.current?.focus()
      }
      return
    }
    if (mode === 'url') onApply({ kind: 'url', url: address })
    else linkToSlide(slideIndex)
  }

  return (
    // data-keep-edit: opening over a text-edit session must not commit it — the run-level
    // link applies to the saved editor selection after the dialog closes
    <div className="modal-backdrop" data-keep-edit="">
      <div className="modal dlg ins ins-one link-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonDlgHyperlink')}</h2>
        <div className="dlg-tabs" role="tablist">
          {(
            [
              ['url', 'ribbonDlgWebAddress'],
              ['slide', 'ribbonDlgPlaceInDoc'],
            ] as const
          ).map(([key, label]) => (
            <button
              key={key}
              type="button"
              role="tab"
              aria-selected={mode === key}
              className={mode === key ? 'active' : undefined}
              onClick={() => setMode(key)}
            >
              {t(label)}
            </button>
          ))}
        </div>
        {/* both tabs lie on each other, so the dialog has one size */}
        <div className="dlg-body" onKeyDown={onEnter(apply)}>
          <div className={mode === 'url' ? 'dlg-panel' : 'dlg-panel link-off'} role="tabpanel">
            <label className="dlg-field">
              <span className="dlg-label">{fieldLabel(t('ribbonDlgAddress'))}</span>
              <input
                ref={urlField}
                type="text"
                value={url}
                autoFocus={mode === 'url'}
                onChange={(e) => {
                  setUrl(e.target.value)
                  setAskedUrl(true)
                }}
                placeholder="https://example.com"
                aria-invalid={addressMissing}
                aria-describedby={addressMissing ? errorId : undefined}
              />
            </label>
            <FieldError
              id={errorId}
              error={addressMissing ? t('ribbonFieldAddress') : null}
              place="end"
            />
          </div>
          <div
            className={mode === 'slide' ? 'link-places' : 'link-places link-off'}
            role="tabpanel"
          >
            <span className="dlg-label ins-above">{t('ribbonLinkSelectPlace')}</span>
            <PickList
              label={fieldLabel(t('ribbonDlgGoTo'))}
              autoFocus={initial?.kind === 'slide'}
              items={Array.from(
                { length: slideCount },
                (_, i) =>
                  slideLabel(t, i, slideTitles[i]) +
                  (i === currentSlide ? t('ribbonCurrentSlideSuffix') : ''),
              )}
              picked={slideIndex}
              onPick={setSlideIndex}
              onSubmit={linkToSlide}
            />
          </div>
        </div>
        <div className="modal-actions">
          {initial && (
            <>
              <button className="dlg-danger" onClick={() => onApply(null)}>
                {t('ribbonRemoveLink')}
              </button>
              <span className="dlg-actions-gap" />
            </>
          )}
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button
            className="primary"
            disabled={mode === 'url' ? addressMissing : !ready}
            onClick={apply}
          >
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

// ── Header & footer ───────────────────────────────────────────────────────

/** The page with the boxes the dialog switches: outlined while off, filled once on. */
function HfPreview({
  size: [w, h],
  areas,
  boxes,
}: {
  size: readonly [number, number]
  /** what the page holds besides, dashed: x, y, width, height */
  areas: ReadonlyArray<readonly [number, number, number, number]>
  boxes: ReadonlyArray<{ on: boolean; at: readonly [number, number, number, number] }>
}) {
  const { t } = useI18n()
  return (
    <div className="hf-preview">
      <span className="dlg-label">{fieldLabel(t('ribbonPreview'))}</span>
      <div className="dlg-page">
        <svg width={w} height={h} viewBox={`0 0 ${w} ${h}`} aria-hidden="true">
          <rect className="dlg-page-paper" x="0.5" y="0.5" width={w - 1} height={h - 1} />
          {areas.map(([x, y, width, height], i) => (
            <rect key={i} className="hf-area" x={x} y={y} width={width} height={height} />
          ))}
          {boxes.map(({ on, at: [x, y, width, height] }, i) => (
            <rect
              key={i}
              className={on ? 'hf-box on' : 'hf-box'}
              x={x}
              y={y}
              width={width}
              height={height}
            />
          ))}
        </svg>
      </div>
    </div>
  )
}

/** A check box with its text field under it; ticking the box goes on to the field. */
function CheckedText({
  label,
  on,
  setOn,
  text,
  setText,
}: {
  label: string
  on: boolean
  setOn: (v: boolean) => void
  text: string
  setText: (v: string) => void
}) {
  const field = useRef<HTMLInputElement>(null)
  const wasOn = useRef(on)
  useEffect(() => {
    if (on && !wasOn.current) field.current?.focus()
    wasOn.current = on
  }, [on])
  return (
    <>
      <label className="dlg-check">
        <input type="checkbox" checked={on} onChange={(e) => setOn(e.target.checked)} />
        {label}
      </label>
      <div className="ins-under">
        <input
          ref={field}
          type="text"
          className="dlg-input"
          aria-label={label}
          value={text}
          disabled={!on}
          onChange={(e) => setText(e.target.value)}
        />
      </div>
    </>
  )
}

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

  const radios = useId()
  const dateRows = (
    group: string,
    on: boolean,
    setOn: (v: boolean) => void,
    auto: boolean,
    setAuto: (v: boolean) => void,
    text: string,
    setText: (v: string) => void,
  ) => {
    const radio = (value: boolean, label: string) => (
      <label className="dlg-check">
        <input
          type="radio"
          name={`${radios}-${group}`}
          checked={auto === value}
          disabled={!on}
          onChange={() => setAuto(value)}
        />
        {label}
      </label>
    )
    return (
      <>
        {check(on, setOn, t('ribbonDlgDateTime'))}
        <div className="ins-under" role="radiogroup" aria-label={t('ribbonDlgDateTime')}>
          {radio(true, t('ribbonDlgAutoUpdate'))}
          {radio(false, t('ribbonDlgDateFixed'))}
          <div className="ins-under">
            <input
              type="text"
              className="dlg-input"
              aria-label={t('ribbonDlgDateFixed')}
              value={text}
              disabled={!on || auto}
              onChange={(e) => setText(e.target.value)}
              placeholder={t('ribbonDlgDateExample')}
            />
          </div>
        </div>
      </>
    )
  }
  const check = (on: boolean, set: (v: boolean) => void, label: string) => (
    <label className="dlg-check">
      <input type="checkbox" checked={on} onChange={(e) => set(e.target.checked)} />
      {label}
    </label>
  )

  const apply = () =>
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

  // both tabs lie on each other, so the dialog has one size
  const panel = (key: typeof tab, content: React.ReactNode) => (
    <div
      className={tab === key ? 'dlg-panel' : 'dlg-panel hf-off'}
      role={pages ? 'tabpanel' : undefined}
    >
      {content}
    </div>
  )

  return (
    <div className="modal-backdrop">
      <div className="modal dlg ins hf-dlg" {...dialogProps}>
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
                className={tab === key ? 'active' : undefined}
                onClick={() => setTab(key)}
              >
                {t(label)}
              </button>
            ))}
          </div>
        )}
        <div className="dlg-body" onKeyDown={onEnter(apply)}>
          {panel(
            'slide',
            <>
              <HfPreview
                size={[176, 99]}
                areas={[
                  [12.5, 9.5, 151, 18],
                  [12.5, 33.5, 151, 44],
                ]}
                boxes={[
                  { on: dateOn, at: [12.5, 84.5, 40, 7] },
                  { on: footerOn, at: [61.5, 84.5, 53, 7] },
                  { on: numOn, at: [123.5, 84.5, 40, 7] },
                ]}
              />
              <div className="dlg-check-list">
                {dateRows('slide', dateOn, setDateOn, dateAuto, setDateAuto, dateText, setDateText)}
                {check(numOn, setNumOn, t('ribbonDlgSlideNum'))}
                <CheckedText
                  label={t('ribbonDlgFooter')}
                  on={footerOn}
                  setOn={setFooterOn}
                  text={footerText}
                  setText={setFooterText}
                />
              </div>
            </>,
          )}
          {pages &&
            panel(
              'pages',
              <>
                <HfPreview
                  size={[90, 120]}
                  areas={[
                    [14.5, 21.5, 61, 34],
                    [14.5, 61.5, 61, 38],
                  ]}
                  boxes={[
                    { on: pHeaderOn, at: [7.5, 7.5, 34, 7] },
                    { on: pDateOn, at: [48.5, 7.5, 34, 7] },
                    { on: pFooterOn, at: [7.5, 105.5, 34, 7] },
                    { on: pNumOn, at: [48.5, 105.5, 34, 7] },
                  ]}
                />
                <div className="dlg-check-list">
                  {dateRows(
                    'pages',
                    pDateOn,
                    setPDateOn,
                    pDateAuto,
                    setPDateAuto,
                    pDateText,
                    setPDateText,
                  )}
                  <CheckedText
                    label={t('appMasterPhHeader')}
                    on={pHeaderOn}
                    setOn={setPHeaderOn}
                    text={pHeaderText}
                    setText={setPHeaderText}
                  />
                  <CheckedText
                    label={t('ribbonDlgFooter')}
                    on={pFooterOn}
                    setOn={setPFooterOn}
                    text={pFooterText}
                    setText={setPFooterText}
                  />
                  {check(pNumOn, setPNumOn, t('appMasterPhPageNumber'))}
                </div>
              </>,
            )}
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" onClick={apply}>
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
  const error = preview !== null && 'error' in preview ? preview.error : null
  const errorId = useId()
  const submit = () => {
    if (ok) onInsert(latex.trim())
  }

  return (
    <div className="modal-backdrop">
      <div className="modal dlg ins ins-one equation-dlg" {...dialogProps}>
        <h2 id={titleId}>{t(initial ? 'ribbonDlgEditEquation' : 'ribbonDlgInsertEquation')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="eq-gallery">
              {EQUATION_GALLERY.map((eq) => {
                const drawn = previewOf(eq.latex)
                return (
                  <button
                    key={eq.key}
                    type="button"
                    className="eq-item"
                    data-tip={eq.label}
                    onClick={() => setLatex(eq.latex)}
                  >
                    {drawn && 'mathml' in drawn && (
                      <span
                        className="eq-preview"
                        dangerouslySetInnerHTML={{ __html: drawn.mathml }}
                      />
                    )}
                    <span className="eq-label">{eq.label}</span>
                  </button>
                )
              })}
            </div>
            <label className="dlg-field">
              <span className="dlg-label">{fieldLabel(t('ribbonDlgEquationLabel'))}</span>
              <input
                type="text"
                className="eq-latex"
                value={latex}
                autoFocus
                spellCheck={false}
                onChange={(e) => setLatex(e.target.value)}
                onKeyDown={onEnter(submit)}
                placeholder={t('ribbonDlgEquationPlaceholder')}
                aria-invalid={error !== null}
                aria-describedby={error !== null ? errorId : undefined}
              />
            </label>
            <FieldError id={errorId} error={error} />
            <div className="eq-live dlg-preview" aria-live="polite">
              {preview !== null && 'mathml' in preview && (
                <span dangerouslySetInnerHTML={{ __html: preview.mathml }} />
              )}
            </div>
          </div>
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

  const countInput = (label: string, value: number, set: (v: number) => void) => (
    <label className="dlg-field">
      <span className="dlg-label">{fieldLabel(label)}</span>
      <NumberSpin>
        <input
          type="number"
          min={1}
          max={MAX_TABLE_SIDE}
          value={value}
          onChange={(e) => {
            const v = Math.round(Number(e.target.value))
            set(Number.isFinite(v) ? Math.min(MAX_TABLE_SIDE, Math.max(1, v)) : 1)
          }}
        />
      </NumberSpin>
    </label>
  )

  return (
    <div className="modal-backdrop">
      <div className="modal dlg ins ins-one table-insert-dlg" {...dialogProps}>
        <h2 id={titleId}>{dialogTitle(t('ribbonTableInsertDialog'))}</h2>
        <div className="dlg-body" onKeyDown={onEnter(insert)}>
          <div className="dlg-panel">
            {countInput(t('ribbonTableColsLabel'), cols, setCols)}
            {countInput(t('ribbonTableRowsLabel'), rows, setRows)}
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" onClick={insert}>
            {t('ribbonInsert')}
          </button>
        </div>
      </div>
    </div>
  )
}
