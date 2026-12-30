// Home: App passes its state and handlers in `h`.
import { PdfGroup } from './group'
import { IconAiKeyPoints, IconAiSummarize } from '@genoffice/ui/chrome-icons'
import { RbCaret } from './caret'
import { AiSplit } from './ai-split'
import { WordGlyph } from '@genoffice/ui/word-glyph'
import { CONVERT_GLYPHS } from './menu-glyphs'
import { DocsGlyph, PdfGlyph } from './pdf-glyphs'
import { platformShortcuts } from '@genoffice/i18n'
import type { PdfRibbonHost } from './host'
import type { SharedGroups } from './shared-groups'

/** Genspark on a card of its own beside the band, on every tab: one split button, as in Docs */
export function AiCard({ h }: { h: PdfRibbonHost }) {
  const { aiCollapsed, aiSelection, runAiPreset, setAiCollapsed, t } = h
  return (
    <div className="ribbon-body ribbon-ai-card">
      <AiSplit
        open={!aiCollapsed}
        tip={t('aiOpenAssistant')}
        onToggle={() => setAiCollapsed((v) => !v)}
        items={[
          {
            label: t('aiSummarizeBtn'),
            icon: <IconAiSummarize />,
            run: () =>
              runAiPreset(t(aiSelection ? 'aiQuickSummarySelPrompt' : 'aiQuickSummaryPrompt')),
          },
          {
            label: t('aiKeyPointsBtn'),
            icon: <IconAiKeyPoints />,
            run: () =>
              runAiPreset(t(aiSelection ? 'aiQuickKeyPointsSelPrompt' : 'aiQuickKeyPointsPrompt')),
          },
        ]}
      />
    </div>
  )
}

export function HomeTab({ h, g }: { h: PdfRibbonHost; g: SharedGroups }) {
  const {
    convertBusy,
    convertOpen,
    convertTo,
    convertWrapRef,
    exportImages,
    exporting,
    print,
    setConvertOpen,
    setPropsDlg,
    t,
  } = h
  const { editTextBtn, insertTextBtn, markupGroup, pageZoomGroup, searchBtn } = g
  return (
    <>
      {markupGroup}
      <div className="ribbon-sep" />
      {/* Edit entries lead; Search moved after page/zoom (⌘F is the common path) */}
      <PdfGroup name="edit">
        {editTextBtn}
        {insertTextBtn}
      </PdfGroup>
      <div className="ribbon-sep" />
      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <div className="rb-drop-wrap" ref={convertWrapRef}>
            <button
              className={`rb-big${convertOpen ? ' active' : ''}`}
              aria-haspopup="menu"
              aria-expanded={convertOpen}
              data-tip={t('convertPdfTip')}
              disabled={convertBusy || exporting !== null}
              onClick={() => setConvertOpen((v) => !v)}
            >
              <span className="rb-big-icon">
                <DocsGlyph name="convert" />
                <RbCaret />
              </span>
              <span>{exporting ? t('exporting') : t('convertPdf')}</span>
            </button>
            {convertOpen && (
              <div className="rb-drop layout-menu rb-icon-menu" role="menu">
                <button role="menuitem" onClick={() => void convertTo('docx')}>
                  <WordGlyph glyph={CONVERT_GLYPHS.docx} />
                  {t('convertToWord')}
                </button>
                <button role="menuitem" onClick={() => void convertTo('xlsx')}>
                  <WordGlyph glyph={CONVERT_GLYPHS.xlsx} />
                  {t('convertToExcel')}
                </button>
                <button role="menuitem" onClick={() => void convertTo('pptx')}>
                  <WordGlyph glyph={CONVERT_GLYPHS.pptx} />
                  {t('convertToPpt')}
                </button>
                <button role="menuitem" onClick={() => void convertTo('md')}>
                  <WordGlyph glyph={CONVERT_GLYPHS.md} />
                  {t('convertToMarkdown')}
                </button>
                <button role="menuitem" onClick={() => void convertTo('html')}>
                  <WordGlyph glyph={CONVERT_GLYPHS.html} />
                  {t('convertToHtml')}
                </button>
                <div className="rb-menu-sep" />
                <button
                  role="menuitem"
                  title={t('exportImagesAll')}
                  onClick={() => {
                    setConvertOpen(false)
                    void exportImages(true)
                  }}
                >
                  <WordGlyph glyph={CONVERT_GLYPHS.png} />
                  {t('exportImages')}
                </button>
                <button
                  role="menuitem"
                  title={t('exportImagesAllJpg')}
                  onClick={() => {
                    setConvertOpen(false)
                    void exportImages(true, 'jpg')
                  }}
                >
                  <WordGlyph glyph={CONVERT_GLYPHS.jpg} />
                  {t('exportImagesJpg')}
                </button>
              </div>
            )}
          </div>
        </div>
      </div>
      <div className="ribbon-sep" />
      {pageZoomGroup}
      <div className="ribbon-sep" />
      <PdfGroup name="document">
        {searchBtn}
        <button
          data-fit-row
          className="rb-big"
          data-tip={`${t('print')} (${platformShortcuts('⌘P')})`}
          disabled={print.printing}
          onClick={print.openPrintDlg}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="print" />
          </span>
          <span>{print.printing ? t('printPreparing') : t('print')}</span>
        </button>
        <button
          data-fit-row
          className="rb-big"
          data-tip={t('propsTitle')}
          onClick={() => setPropsDlg(true)}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="documentProperties" />
          </span>
          <span>{t('props')}</span>
        </button>
      </PdfGroup>
    </>
  )
}
