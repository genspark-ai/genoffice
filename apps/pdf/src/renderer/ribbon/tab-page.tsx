// Pages: App passes its state and handlers in `h`.
import { PdfGroup } from './group'
import { DocsGlyph, PdfGlyph } from './pdf-glyphs'
import type { PdfRibbonHost } from './host'

export function PageTab({ h }: { h: PdfRibbonHost }) {
  const {
    curOrigIdx,
    deletePage,
    insertBlankPage,
    insertPdf,
    mergePdf,
    openExtractDlg,
    openMergePagesDlg,
    openPageCrop,
    openReplaceDlg,
    openSplitDlg,
    pageCount,
    readOnly,
    reduceFileSize,
    reversePages,
    rotateAllPages,
    rotatePage,
    setBatesDlg,
    setPageSizeDlg,
    setSplitPagesDlg,
    status,
    t,
  } = h

  return (
    <>
      <PdfGroup name="rotate">
        <button
          className="rb-big"
          disabled={curOrigIdx < 0 || readOnly}
          onClick={() => rotatePage(curOrigIdx, -90)}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="rotateLeft" />
          </span>
          <span>{t('rotateLeft')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={curOrigIdx < 0 || readOnly}
          onClick={() => rotatePage(curOrigIdx, 90)}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="rotateRight" />
          </span>
          <span>{t('rotateRight')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={pageCount === 0 || readOnly}
          onClick={() => rotateAllPages(90)}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="rotateAll" />
          </span>
          <span>{t('rotateAllPages')}</span>
        </button>
      </PdfGroup>
      <div className="ribbon-sep" />
      <PdfGroup name="pages">
        <button
          className="rb-big"
          disabled={curOrigIdx < 0 || pageCount <= 1 || readOnly}
          onClick={() => deletePage(curOrigIdx)}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="deletePage" />
          </span>
          <span>{t('deletePage')}</span>
        </button>
        <button className="rb-big" disabled={curOrigIdx < 0 || readOnly} onClick={openExtractDlg}>
          <span className="rb-big-icon">
            <PdfGlyph name="extractPage" />
          </span>
          <span>{t('extractPage')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={readOnly}
          onClick={() => void insertPdf(curOrigIdx)}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="insertPdf" />
          </span>
          <span>{t('insertPdf')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={status !== 'ready' || readOnly}
          data-tip={t('reduceHint')}
          onClick={() => void reduceFileSize()}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="reduce" />
          </span>
          <span>{t('reduce')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={readOnly}
          onClick={() => insertBlankPage(curOrigIdx)}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="blankPage" />
          </span>
          <span>{t('insertBlankPage')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={readOnly || pageCount === 0}
          data-tip={t('batesHint')}
          onClick={() => setBatesDlg(true)}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="bates" />
          </span>
          <span>{t('bates')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={curOrigIdx < 0 || readOnly}
          onClick={openReplaceDlg}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="replacePages" />
          </span>
          <span>{t('replacePages')}</span>
        </button>
      </PdfGroup>
      <div className="ribbon-sep" />
      <PdfGroup name="pageSize">
        <button
          data-fit-row
          className="rb-big"
          disabled={curOrigIdx < 0 || readOnly}
          onClick={() => void openPageCrop(curOrigIdx)}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="crop" />
          </span>
          <span>{t('cropPages')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={pageCount === 0 || readOnly}
          onClick={() => setPageSizeDlg(true)}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="layoutSize" />
          </span>
          <span>{t('pageSize')}</span>
        </button>
      </PdfGroup>
      <div className="ribbon-sep" />
      <PdfGroup name="organize">
        <button className="rb-big" disabled={pageCount <= 1 || readOnly} onClick={reversePages}>
          <span className="rb-big-icon">
            <PdfGlyph name="reversePages" />
          </span>
          <span>{t('reversePages')}</span>
        </button>
        <button className="rb-big" disabled={pageCount <= 1 || readOnly} onClick={openSplitDlg}>
          <span className="rb-big-icon">
            <PdfGlyph name="splitPdf" />
          </span>
          <span>{t('splitPdf')}</span>
        </button>
        <button data-fit-row className="rb-big" disabled={readOnly} onClick={() => void mergePdf()}>
          <span className="rb-big-icon">
            <PdfGlyph name="mergePdf" />
          </span>
          <span>{t('mergePdf')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={pageCount <= 1 || readOnly}
          onClick={openMergePagesDlg}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="mergePages" />
          </span>
          <span>{t('mergePages')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          disabled={pageCount === 0 || readOnly}
          onClick={() => setSplitPagesDlg(true)}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="splitPages" />
          </span>
          <span>{t('splitPages')}</span>
        </button>
      </PdfGroup>
    </>
  )
}
