// Annotate: App passes its state and handlers in `h`.
import { PdfGroup } from './group'
import { ColorPickerPopover } from '../ColorPicker'
import { DRAW_TOOLS, REDACT_PATTERN_LABELS } from './host'
import { RbCaret } from './caret'
import { WordGlyph } from '@genoffice/ui/word-glyph'
import { REDACT_GLYPHS } from './menu-glyphs'
import { DocsGlyph, PdfGlyph } from './pdf-glyphs'
import { REDACT_PATTERNS } from '../redact-patterns'
import { STROKE_WIDTHS } from '../draw-prefs'
import { cssRgb } from '../DrawLayer'
import { hexToRgb, rgbToHex } from '../text-edit-preview'
import { isSeal } from '../seal'
import type { PdfRibbonHost } from './host'
import type { SharedGroups } from './shared-groups'

export function AnnotateTab({ h, g }: { h: PdfRibbonHost; g: SharedGroups }) {
  const {
    colorOpen,
    digitalSignatures,
    drawColor,
    drawColorWrapRef,
    drawTool,
    drawWidth,
    drawWidthWrapRef,
    keepMeasureRecalibrateRef,
    measureRecalibrateRef,
    openCertSignDialog,
    openSignatureDialog,
    pendingSign,
    protectionEditable,
    readOnly,
    redactFindOpen,
    redactFindWrapRef,
    redactionCopyInFlight,
    redactions,
    requestRedactionSaveAs,
    runAiPreset,
    runRedactFind,
    setColorOpen,
    setDrawColor,
    setDrawTool,
    setDrawWidth,
    setEditImageMode,
    setEditTextMode,
    setImagePick,
    setPendingSign,
    setPendingTextInsert,
    setProtectionDlg,
    setRedactFindOpen,
    setRedactions,
    setSignaturesDlg,
    setTextDraft,
    setWidthOpen,
    status,
    t,
    widthOpen,
  } = h
  const { markupGroup } = g
  return (
    <>
      <PdfGroup name="ai">
        <button
          data-fit-row
          className="rb-big ai-entry"
          data-tip={t('aiReviewSummaryBtn')}
          onClick={() => runAiPreset(t('aiReviewSummaryPrompt'))}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="aiSummary" />
          </span>
          <span>{t('aiReviewSummaryBtn')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big ai-entry"
          disabled={readOnly}
          data-tip={t('aiProcessNotesBtn')}
          onClick={() => runAiPreset(t('aiProcessNotesPrompt'))}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="reviewAiComments" />
          </span>
          <span>{t('aiProcessNotesBtn')}</span>
        </button>
      </PdfGroup>
      <div className="ribbon-sep" />
      {markupGroup}
      <div className="ribbon-sep" />
      <PdfGroup name="draw">
        {DRAW_TOOLS.map((d) => (
          <button
            key={d.tool}
            // three stay big, so the other six stand three to a column
            data-fit-row={['ink', 'eraser', 'measure'].includes(d.tool) ? undefined : ''}
            className={`rb-big${drawTool === d.tool ? ' active armed' : ''}`}
            disabled={readOnly}
            data-tip={t(d.key)}
            onClick={() => {
              setEditTextMode(false)
              setTextDraft(null)
              setPendingTextInsert(null)
              setImagePick(null)
              setEditImageMode(false)
              if (d.tool === 'measure' && drawTool === 'measure') {
                // a second click disarms the tool like every other
                // one and asks the next measure line to re-open the
                // scale dialog, so a wrong first entry is never
                // stuck for the session
                measureRecalibrateRef.current = true
                keepMeasureRecalibrateRef.current = true
              }
              setDrawTool((v) => (v === d.tool ? null : d.tool))
            }}
          >
            <span className="rb-big-icon">
              {d.docs ? (
                // the pen's stroke and nib take its ink while it is drawing, as on Docs
                <DocsGlyph
                  name={d.docs}
                  accent={d.tool === 'ink' && drawTool === 'ink' ? cssRgb(drawColor) : undefined}
                />
              ) : (
                <PdfGlyph name={d.glyph} />
              )}
            </span>
            <span>{t(d.key)}</span>
          </button>
        ))}
      </PdfGroup>
      <div className="ribbon-sep" />
      <PdfGroup name="redact" keep={redactions.length > 0}>
        <button
          data-fit-row
          className={`rb-big${drawTool === 'redact' ? ' active armed' : ''}`}
          disabled={readOnly}
          data-tip={t('redactHint')}
          onClick={() => {
            setEditTextMode(false)
            setTextDraft(null)
            setEditImageMode(false)
            setDrawTool((tool) => (tool === 'redact' ? null : 'redact'))
          }}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="redact" />
          </span>
          <span>{t('redact')}</span>
        </button>
        <div data-fit-row className="rb-drop-wrap" ref={redactFindWrapRef}>
          <button
            className={`rb-big${redactFindOpen ? ' active' : ''}`}
            aria-haspopup="menu"
            aria-expanded={redactFindOpen}
            disabled={readOnly || redactionCopyInFlight}
            data-tip={t('redactFindHint')}
            onClick={() => setRedactFindOpen((v) => !v)}
          >
            <span className="rb-big-icon">
              <PdfGlyph name="redactFind" />
              <RbCaret />
            </span>
            <span>{t('redactFind')}</span>
          </button>
          {redactFindOpen && (
            <div className="rb-drop layout-menu rb-icon-menu" role="menu">
              {REDACT_PATTERNS.map((p) => (
                <button key={p} role="menuitem" onClick={() => runRedactFind([p])}>
                  <WordGlyph glyph={REDACT_GLYPHS[p]} />
                  {t(REDACT_PATTERN_LABELS[p])}
                </button>
              ))}
              <div className="rb-menu-sep" />
              <button role="menuitem" onClick={() => runRedactFind(REDACT_PATTERNS)}>
                <WordGlyph glyph={REDACT_GLYPHS.all} />
                {t('redactFindAll')}
              </button>
            </div>
          )}
        </div>
        {redactions.length > 0 && (
          <>
            <button
              className="rb-big"
              data-tip={t('redactClear')}
              onClick={() => setRedactions([])}
            >
              {t('redactClear')}
            </button>
            <button className="rb-big" data-tip={t('redactApply')} onClick={requestRedactionSaveAs}>
              {t('redactApply')}
            </button>
          </>
        )}
      </PdfGroup>
      <div className="ribbon-sep" />
      <PdfGroup name="protect">
        <button
          className={`rb-big${pendingSign && !isSeal(pendingSign) ? ' active armed' : ''}`}
          disabled={readOnly}
          data-tip={t('signTitle')}
          onClick={() => {
            if (pendingSign && !isSeal(pendingSign)) setPendingSign(null)
            else openSignatureDialog(null)
          }}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="sign" />
          </span>
          <span>{t('sign')}</span>
        </button>
        <button
          data-fit-row
          className={`rb-big${pendingSign && isSeal(pendingSign) ? ' active armed' : ''}`}
          disabled={readOnly}
          data-tip={t('sealTitle')}
          onClick={() => {
            if (pendingSign && isSeal(pendingSign)) setPendingSign(null)
            else openSignatureDialog(null, true)
          }}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="seal" />
          </span>
          <span>{t('seal')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={readOnly || status !== 'ready'}
          data-tip={t('certSignHint')}
          onClick={openCertSignDialog}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="certificate" />
          </span>
          <span>{t('certSign')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={!protectionEditable || status !== 'ready'}
          data-tip={t('protectHint')}
          onClick={() => setProtectionDlg(true)}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="reviewProtect" />
          </span>
          <span>{t('protect')}</span>
        </button>
        {digitalSignatures.length > 0 && (
          <button
            data-fit-row
            className="rb-big"
            data-tip={t('sigPanelHint')}
            onClick={() => setSignaturesDlg(true)}
          >
            <span className="rb-big-icon">
              <PdfGlyph name="signaturePanel" />
            </span>
            <span>{t('sigPanel')}</span>
          </button>
        )}
      </PdfGroup>
      <div className="ribbon-sep" />
      <PdfGroup name="line">
        <div data-fit-row ref={drawColorWrapRef} className="rb-drop-wrap">
          <button
            className={`rb-big${colorOpen ? ' active' : ''}`}
            aria-haspopup="dialog"
            aria-expanded={colorOpen}
            disabled={readOnly}
            data-tip={t('drawColor')}
            onClick={() => setColorOpen((v) => !v)}
          >
            <span className="rb-big-icon">
              <PdfGlyph name="drawColor" accent={cssRgb(drawColor)} />
              <RbCaret />
            </span>
            <span>{t('drawColor')}</span>
          </button>
          {colorOpen && (
            <ColorPickerPopover
              className="rb-drop"
              value={rgbToHex(drawColor)}
              onPick={(hex) => setDrawColor(hexToRgb(hex))}
              onClose={() => setColorOpen(false)}
            />
          )}
        </div>
        <div data-fit-row ref={drawWidthWrapRef} className="rb-drop-wrap">
          <button
            className={`rb-big${widthOpen ? ' active' : ''}`}
            aria-haspopup="menu"
            aria-expanded={widthOpen}
            disabled={readOnly}
            data-tip={t('drawWidth')}
            onClick={() => setWidthOpen((v) => !v)}
          >
            <span className="rb-big-icon">
              <PdfGlyph name="lineWidth" />
              <RbCaret />
            </span>
            <span>{t('drawWidth')}</span>
          </button>
          {widthOpen && (
            <div className="rb-drop layout-menu rb-icon-menu" role="menu">
              {STROKE_WIDTHS.map((w) => (
                <button
                  key={w}
                  role="menuitemradio"
                  aria-checked={drawWidth === w}
                  className={`rb-width-item${drawWidth === w ? ' active' : ''}`}
                  onClick={() => {
                    setDrawWidth(w)
                    setWidthOpen(false)
                  }}
                >
                  <span className="rb-menu-check" aria-hidden="true" />
                  <span className="rb-width-line" style={{ height: w }} />
                  {w} pt
                </button>
              ))}
            </div>
          )}
        </div>
      </PdfGroup>
    </>
  )
}
