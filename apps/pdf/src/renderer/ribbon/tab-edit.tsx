// App passes its state and handlers in `h`.
import { PdfGroup } from './group'
import { DocsGlyph, PdfGlyph } from './pdf-glyphs'
import type { PdfRibbonHost } from './host'
import type { SharedGroups } from './shared-groups'

export function EditTab({ h, g }: { h: PdfRibbonHost; g: SharedGroups }) {
  const {
    drawTool,
    editImageMode,
    imagePick,
    pendingStaticFill,
    pickInsertImage,
    readOnly,
    setDrawTool,
    setEditImageMode,
    setEditTextMode,
    setImagePick,
    setPendingSign,
    setPendingTextInsert,
    setStampDlg,
    setTextDraft,
    t,
  } = h
  const { editTextBtn, insertTextBtn } = g
  return (
    <>
      <PdfGroup name="edit">
        {editTextBtn}
        {insertTextBtn}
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
        <button
          data-fit-row
          className={`rb-big${editImageMode ? ' active armed' : ''}`}
          disabled={readOnly}
          data-tip={t('editImageHint')}
          onClick={() => {
            setEditTextMode(false)
            setTextDraft(null)
            setDrawTool(null)
            setPendingSign(null)
            setImagePick(null)
            setPendingTextInsert(null)
            setEditImageMode((v) => !v)
          }}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="editImage" />
          </span>
          <span>{t('editImage')}</span>
        </button>
        <button
          data-fit-row
          className={`rb-big${drawTool === 'link' ? ' active armed' : ''}`}
          disabled={readOnly}
          data-tip={t('editLinkHint')}
          onClick={() => {
            setEditTextMode(false)
            setTextDraft(null)
            setPendingTextInsert(null)
            setPendingSign(null)
            setImagePick(null)
            setEditImageMode(false)
            setDrawTool((tool) => (tool === 'link' ? null : 'link'))
          }}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="link" />
          </span>
          <span>{t('editLink')}</span>
        </button>
      </PdfGroup>
      <div className="ribbon-sep" />
      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className="rb-big"
            disabled={readOnly}
            data-tip={t('stampTitle')}
            onClick={() => setStampDlg(true)}
          >
            <span className="rb-big-icon">
              <DocsGlyph name="designWatermark" />
            </span>
            <span>{t('watermark')}</span>
          </button>
        </div>
      </div>
    </>
  )
}
