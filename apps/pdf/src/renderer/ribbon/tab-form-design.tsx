// App passes its state and handlers in `h`.
import { Fragment } from 'react'
import { WordGlyph } from '@genoffice/ui/word-glyph'
import { PdfGroup } from './group'
import { RbCaret } from './caret'
import { ARRANGE_BLOCKS, ARRANGE_GLYPHS } from './menu-glyphs'
import { DocsGlyph, PdfGlyph } from './pdf-glyphs'
import type { PdfRibbonHost } from './host'

/** what to do next on the page, or what is waiting to be saved: shown in the status bar */
export function formDesignStatus(h: PdfRibbonHost): string {
  const { formDesignPreview, formDesignTool, formFields, formWidgetEdits, t } = h
  if (formDesignPreview) return t('formDesignPreviewOn')
  if (formDesignTool) return t('formDesignPlaceHint')
  const count = formFields.length + formWidgetEdits.size
  return count > 0 ? t('formDesignPending', { count }) : t('formDesignEmptyHint')
}

export function FormDesignTab({ h }: { h: PdfRibbonHost }) {
  const {
    arrangeItems,
    arrangeOpen,
    arrangeSelected,
    arrangeWrapRef,
    deleteSelectedFormFields,
    detectFields,
    detectingFields,
    doc,
    formDesignKeepTool,
    formDesignPreview,
    formDesignTool,
    readOnly,
    selectedFormFieldIds,
    setArrangeOpen,
    setFormDesignKeepTool,
    setFormDesignPreview,
    setFormDesignTool,
    setFreshFormFieldId,
    setSelectedFormFieldId,
    startFormDesignTool,
    t,
  } = h

  return (
    <>
      <PdfGroup name="fields">
        {(
          [
            ['text', <PdfGlyph name="fieldText" />, 'formDesignText', 'formDesignTextHint'],
            ['date', <PdfGlyph name="dateField" />, 'formDesignDate', 'formDesignDateHint'],
            [
              'checkbox',
              <PdfGlyph name="fieldCheckbox" />,
              'formDesignCheckbox',
              'formDesignCheckboxHint',
            ],
            ['radio', <PdfGlyph name="fieldRadio" />, 'formDesignRadio', 'formDesignRadioHint'],
            ['choice', <PdfGlyph name="fieldChoice" />, 'formDesignChoice', 'formDesignChoiceHint'],
            [
              'signature',
              <PdfGlyph name="fieldSignature" />,
              'formDesignSignature',
              'formDesignSignatureHint',
            ],
          ] as const
        ).map(([kind, fieldIcon, labelKey, hintKey]) => (
          <button
            key={kind}
            data-fit-row={kind !== 'text' ? '' : undefined}
            className={`rb-big${formDesignTool === kind ? ' active armed' : ''}`}
            disabled={readOnly}
            data-tip={t(hintKey)}
            aria-pressed={formDesignTool === kind}
            onClick={() => startFormDesignTool(kind)}
          >
            <span className="rb-big-icon">{fieldIcon}</span>
            <span>{t(labelKey)}</span>
          </button>
        ))}
      </PdfGroup>
      <div className="ribbon-sep" />
      <PdfGroup name="tools">
        <button
          className={`rb-big${formDesignKeepTool ? ' active' : ''}`}
          disabled={readOnly}
          data-tip={t('formDesignKeepToolHint')}
          aria-pressed={formDesignKeepTool}
          onClick={() => setFormDesignKeepTool((v) => !v)}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="fieldKeep" />
          </span>
          <span>{t('formDesignKeepTool')}</span>
        </button>
        <button
          className={`rb-big${formDesignPreview ? ' active' : ''}`}
          disabled={readOnly}
          data-tip={t('formDesignPreviewHint')}
          aria-pressed={formDesignPreview}
          onClick={() => {
            setFormDesignTool(null)
            setSelectedFormFieldId(null)
            setFreshFormFieldId(null)
            setFormDesignPreview((v) => !v)
          }}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="preview" />
          </span>
          <span>{t('formDesignPreview')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={readOnly || detectingFields || !doc}
          data-tip={t('formDesignDetectHint')}
          onClick={() => void detectFields()}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="fieldDetect" />
          </span>
          <span>{detectingFields ? t('formDesignDetecting') : t('formDesignDetect')}</span>
        </button>
        <div data-fit-row className="rb-drop-wrap" ref={arrangeWrapRef}>
          <button
            className={`rb-big${arrangeOpen ? ' active' : ''}`}
            aria-haspopup="menu"
            aria-expanded={arrangeOpen}
            disabled={selectedFormFieldIds.length < 2}
            data-tip={t('formDesignArrangeHint')}
            onClick={() => setArrangeOpen((v) => !v)}
          >
            <span className="rb-big-icon">
              <DocsGlyph name="arrangeAlign" />
              <RbCaret />
            </span>
            <span>{t('formDesignArrange')}</span>
          </button>
          {arrangeOpen && (
            <div className="rb-drop layout-menu rb-icon-menu">
              {arrangeItems.map(([how, label, min]) => (
                <Fragment key={how}>
                  {ARRANGE_BLOCKS.has(how) && <div className="rb-menu-sep" />}
                  <button
                    disabled={selectedFormFieldIds.length < min}
                    onClick={() => {
                      setArrangeOpen(false)
                      arrangeSelected(how)
                    }}
                  >
                    <WordGlyph glyph={ARRANGE_GLYPHS[how]} />
                    {label}
                  </button>
                </Fragment>
              ))}
            </div>
          )}
        </div>
        <button
          data-fit-row
          className="rb-big"
          disabled={selectedFormFieldIds.length === 0}
          data-tip={t('formDesignDelete')}
          onClick={deleteSelectedFormFields}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="delete32" />
          </span>
          <span>{t('formDesignDelete')}</span>
        </button>
      </PdfGroup>
    </>
  )
}
