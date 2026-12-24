// App passes its state and handlers in `h`.
import { PdfGroup } from './group'
import { DocsGlyph, PdfGlyph } from './pdf-glyphs'
import type { PdfRibbonHost } from './host'

export function FillFormTab({ h }: { h: PdfRibbonHost }) {
  const {
    activeFormIndex,
    activeFormWidget,
    completeForm,
    firstSignatureWidget,
    formWidgetSigned,
    formWidgets,
    hasFillableForm,
    imagePick,
    openSignatureDialog,
    pendingStaticFill,
    pickInsertImage,
    readOnly,
    runAiPreset,
    setImagePick,
    setPendingTextInsert,
    setStaticText,
    setStaticTextDialog,
    setStaticTextEditTarget,
    setStaticTextPurpose,
    startStaticFormMark,
    stepFormWidget,
    t,
  } = h

  return (
    <>
      <PdfGroup name="fill">
        <button
          className="rb-big ai-entry"
          disabled={readOnly}
          data-tip={t('aiFillFormBtn')}
          onClick={() => runAiPreset(t('aiFillFormPrompt'))}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="formAiFill" />
          </span>
          <span>{t('aiFillFormBtn')}</span>
        </button>
        <button
          data-fit-row
          className={`rb-big${pendingStaticFill === 'text' ? ' active armed' : ''}`}
          disabled={readOnly}
          data-tip={t('formAddTextHint')}
          onClick={() => {
            setImagePick(null)
            setPendingTextInsert(null)
            setStaticTextEditTarget(null)
            setStaticTextPurpose('form')
            setStaticText('')
            setStaticTextDialog(true)
          }}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="textBox" />
          </span>
          <span>{t('formAddText')}</span>
        </button>
        <button
          data-fit-row
          className={`rb-big${pendingStaticFill === 'check' ? ' active armed' : ''}`}
          disabled={readOnly}
          data-tip={t('formAddCheckHint')}
          onClick={() => startStaticFormMark('check')}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="checkMark" />
          </span>
          <span>{t('formAddCheck')}</span>
        </button>
        <button
          data-fit-row
          className={`rb-big${pendingStaticFill === 'cross' ? ' active armed' : ''}`}
          disabled={readOnly}
          data-tip={t('formAddCrossHint')}
          onClick={() => startStaticFormMark('cross')}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="crossMark" />
          </span>
          <span>{t('formAddCross')}</span>
        </button>
      </PdfGroup>
      <div className="ribbon-sep" />
      {hasFillableForm && (
        <>
          <PdfGroup name="fields">
            <button
              data-fit-row
              className="rb-big"
              data-tip={t('formPreviousField')}
              onClick={() => stepFormWidget(-1)}
            >
              <span className="rb-big-icon">
                <PdfGlyph name="prevField" />
              </span>
              <span>{t('formPreviousField')}</span>
            </button>
            <button
              data-fit-row
              className="rb-big"
              data-tip={t('formNextField')}
              onClick={() => stepFormWidget(1)}
            >
              <span className="rb-big-icon">
                <PdfGlyph name="nextField" />
              </span>
              <span>{t('formNextField')}</span>
            </button>
            <span className="form-ribbon-progress">
              {t('formFieldProgress', {
                current: activeFormIndex >= 0 ? activeFormIndex + 1 : 0,
                total: formWidgets.length,
              })}
            </span>
          </PdfGroup>
          <div className="ribbon-sep" />
        </>
      )}
      <PdfGroup name="insert">
        <button
          data-fit-row
          className="rb-big"
          disabled={readOnly}
          data-tip={t('signTitle')}
          onClick={() =>
            openSignatureDialog(
              activeFormWidget?.kind === 'signature' && !formWidgetSigned(activeFormWidget)
                ? activeFormWidget
                : firstSignatureWidget,
            )
          }
        >
          <span className="rb-big-icon">
            <PdfGlyph name="sign" />
          </span>
          <span>{t('sign')}</span>
        </button>
        <button
          data-fit-row
          className={`rb-big${imagePick && !pendingStaticFill ? ' active armed' : ''}`}
          disabled={readOnly}
          data-tip={t('insertImageHint')}
          onClick={() => (imagePick ? setImagePick(null) : pickInsertImage())}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="picture" />
          </span>
          <span>{t('insertImage')}</span>
        </button>
      </PdfGroup>
      <div className="ribbon-sep" />
      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button className="rb-big" onClick={completeForm}>
            <span className="rb-big-icon">
              <PdfGlyph name="completeForm" />
            </span>
            <span>{t('formComplete')}</span>
          </button>
        </div>
      </div>
    </>
  )
}
