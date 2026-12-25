// The groups more than one tab shows; App passes its state and handlers in `h`.
import { PdfGroup } from './group'
import { ColorPickerPopover } from '../ColorPicker'
import { RbCaret } from './caret'
import { FL_STACK, FluentIcon } from './fluent-icon'
import { DocsGlyph, PdfGlyph } from './pdf-glyphs'
import { cssRgb } from '../DrawLayer'
import { hexToRgb, rgbToHex } from '../text-edit-preview'
import { platformShortcuts } from '@genoffice/i18n'
import type { PdfRibbonHost } from './host'

/** The groups more than one tab shows (Highlight..., page / zoom, Search, Edit / Insert Text, View ▸ navigation). */
export function sharedGroups(h: PdfRibbonHost) {
  const {
    aiRegionMode,
    aiSidebarEnabled,
    applyMarkup,
    closeSearch,
    commitPageInput,
    editTextMode,
    fitModeRef,
    handTool,
    highlightColor,
    highlightColorOpen,
    highlightWrapRef,
    nightMode,
    openSearch,
    outline,
    pageCount,
    pageInput,
    pendingTextInsert,
    readOnly,
    recomputeFit,
    scale,
    searchOpen,
    setAiRegionMode,
    setDrawTool,
    setEditImageMode,
    setEditTextMode,
    setHandTool,
    setHighlightColor,
    setHighlightColorOpen,
    setImagePick,
    setPageInput,
    setPendingSign,
    setPendingStaticFill,
    setPendingTextInsert,
    setSidebar,
    setSignatureTarget,
    setSpread,
    setStaticText,
    setStaticTextDialog,
    setStaticTextPurpose,
    setTextDraft,
    setTextInsertEditId,
    sidebar,
    spread,
    status,
    t,
    toggleNightMode,
    zoomIn,
    zoomOut,
  } = h
  // ── shared ribbon groups (rendered on more than one tab) ──
  // mousedown preventDefault: the browser clears the text selection the instant the button is pressed, so applyMarkup would lose it
  const markupGroup = (
    <PdfGroup name="markup" onMouseDown={(e) => e.preventDefault()}>
      {/* Highlight is a split button like Word's highlighter: the glyph runs
            the command in the pen colour, the ⌄ picks the colour (Docs' pill) */}
      <div
        ref={highlightWrapRef}
        className="rb-drop-wrap rb-split-wrap rb-big-split rb-highlight-split"
      >
        <button
          className="rb-big rb-highlight-main"
          disabled={readOnly}
          data-tip={t('highlight')}
          // the glyph half closes the colour popover its own wrapper keeps open
          onClick={() => {
            setHighlightColorOpen(false)
            applyMarkup('highlight')
          }}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="highlight" accent={cssRgb(highlightColor)} />
          </span>
          <span>{t('highlight')}</span>
        </button>
        <button
          className={`rb-big-split-caret rb-highlight-caret${highlightColorOpen ? ' active' : ''}`}
          disabled={readOnly}
          aria-label={t('drawColor')}
          aria-haspopup="dialog"
          aria-expanded={highlightColorOpen}
          data-tip={t('drawColor')}
          onClick={() => setHighlightColorOpen((open) => !open)}
        >
          <RbCaret />
        </button>
        {highlightColorOpen && (
          <ColorPickerPopover
            className="rb-drop"
            value={rgbToHex(highlightColor)}
            onPick={(hex) => setHighlightColor(hexToRgb(hex))}
            onClose={() => setHighlightColorOpen(false)}
          />
        )}
      </div>
      <button
        data-fit-row
        className="rb-big"
        disabled={readOnly}
        data-tip={t('underline')}
        onClick={() => applyMarkup('underline')}
      >
        <span className="rb-big-icon">
          <DocsGlyph name="underline" />
        </span>
        <span>{t('underline')}</span>
      </button>
      <button
        data-fit-row
        className="rb-big"
        disabled={readOnly}
        data-tip={t('squiggly')}
        onClick={() => applyMarkup('squiggly')}
      >
        <span className="rb-big-icon">
          <PdfGlyph name="squiggly" />
        </span>
        <span>{t('squiggly')}</span>
      </button>
      <button
        data-fit-row
        className="rb-big"
        disabled={readOnly}
        data-tip={t('strikeout')}
        onClick={() => applyMarkup('strikeout')}
      >
        <span className="rb-big-icon">
          <DocsGlyph name="strike" />
        </span>
        <span>{t('strikeout')}</span>
      </button>
    </PdfGroup>
  )

  const pageZoomGroup = (
    <PdfGroup name="zoom" icon={<DocsGlyph name="viewPageWidth" />}>
      <div className="rb-col">
        <div className="rb-row">
          <input
            className="tb-page-input"
            value={pageInput}
            onChange={(e) => setPageInput(e.target.value)}
            onKeyDown={(e) => e.key === 'Enter' && commitPageInput()}
            onBlur={commitPageInput}
          />
          <span className="tb-page-total">{t('pageOf', { total: pageCount })}</span>
        </div>
        <div className="rb-row">
          <button
            className="rb-icon"
            data-tip={t('zoomOut')}
            aria-label={t('zoomOut')}
            onClick={zoomOut}
          >
            <FluentIcon name="zoomOut" size={FL_STACK} />
          </button>
          <span className="tb-zoom">{Math.round(scale * 100)}%</span>
          <button
            className="rb-icon"
            data-tip={t('zoomIn')}
            aria-label={t('zoomIn')}
            onClick={zoomIn}
          >
            <FluentIcon name="zoomIn" size={FL_STACK} />
          </button>
        </div>
      </div>
      <button
        data-fit-row
        className="rb-big"
        onClick={() => {
          fitModeRef.current = 'width'
          recomputeFit()
        }}
      >
        <span className="rb-big-icon">
          <DocsGlyph name="viewPageWidth" />
        </span>
        <span>{t('fitWidth')}</span>
      </button>
      <button
        data-fit-row
        className="rb-big"
        onClick={() => {
          fitModeRef.current = 'page'
          recomputeFit()
        }}
      >
        <span className="rb-big-icon">
          <DocsGlyph name="viewOnePage" />
        </span>
        <span>{t('fitPage')}</span>
      </button>
    </PdfGroup>
  )

  const searchBtn = (
    <button
      className={`rb-big${searchOpen ? ' active' : ''}`}
      data-tip={`${t('search')} (${platformShortcuts('⌘F')})`}
      onClick={() => (searchOpen ? closeSearch() : openSearch())}
    >
      <span className="rb-big-icon">
        <PdfGlyph name="search" />
      </span>
      <span>{t('search')}</span>
    </button>
  )

  const editTextBtn = (
    <button
      className={`rb-big${editTextMode ? ' active armed' : ''}`}
      disabled={readOnly}
      data-tip={t('editTextHint')}
      onClick={() => {
        setTextDraft(null)
        setPendingTextInsert(null)
        setDrawTool(null)
        setPendingSign(null)
        setImagePick(null)
        setEditImageMode(false)
        setEditTextMode((v) => !v)
      }}
    >
      <span className="rb-big-icon">
        <PdfGlyph name="editText" />
      </span>
      <span>{t('editText')}</span>
    </button>
  )

  const insertTextBtn = (
    <button
      className={`rb-big${pendingTextInsert ? ' active armed' : ''}`}
      disabled={readOnly}
      data-tip={t('insertTextHint')}
      onClick={() => {
        if (pendingTextInsert) {
          setPendingTextInsert(null)
          return
        }
        setEditTextMode(false)
        setTextDraft(null)
        setDrawTool(null)
        setPendingSign(null)
        setSignatureTarget(null)
        setImagePick(null)
        setPendingStaticFill(null)
        setEditImageMode(false)
        setTextInsertEditId(null)
        setStaticTextPurpose('insert')
        setStaticText('')
        setStaticTextDialog(true)
      }}
    >
      <span className="rb-big-icon">
        <DocsGlyph name="textBox" />
      </span>
      <span>{t('insertText')}</span>
    </button>
  )

  const viewNavGroup = (
    <>
      <PdfGroup name="panels">
        <button
          className={`rb-big${sidebar === 'thumbs' ? ' active' : ''}`}
          onClick={() => setSidebar((v) => (v === 'thumbs' ? null : 'thumbs'))}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="thumbs" />
          </span>
          <span>{t('thumbs')}</span>
        </button>
        <button
          className={`rb-big${sidebar === 'outline' ? ' active' : ''}`}
          disabled={!outline}
          onClick={() => setSidebar((v) => (v === 'outline' ? null : 'outline'))}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="outline" />
          </span>
          <span>{t('outline')}</span>
        </button>
        <button
          data-fit-row
          className={`rb-big${sidebar === 'comments' ? ' active' : ''}`}
          onClick={() => setSidebar((v) => (v === 'comments' ? null : 'comments'))}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="reviewShowComments" />
          </span>
          <span>{t('commentsPanel')}</span>
        </button>
        <button
          data-fit-row
          className={`rb-big${sidebar === 'compare' ? ' active' : ''}`}
          disabled={status !== 'ready'}
          onClick={() => setSidebar((v) => (v === 'compare' ? null : 'compare'))}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="reviewCompare" />
          </span>
          <span>{t('compare')}</span>
        </button>
        <button
          data-fit-row
          className={`rb-big${sidebar === 'attachments' ? ' active' : ''}`}
          disabled={status !== 'ready'}
          onClick={() => setSidebar((v) => (v === 'attachments' ? null : 'attachments'))}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="attachments" />
          </span>
          <span>{t('attachments')}</span>
        </button>
      </PdfGroup>
      <div className="ribbon-sep" />
      <PdfGroup name="view">
        {searchBtn}
        <button
          data-fit-row
          className={`rb-big${spread === 2 ? ' active' : ''}`}
          data-tip={spread === 2 ? t('singlePage') : t('twoPage')}
          onClick={() => setSpread((v) => (v === 1 ? 2 : 1))}
        >
          <span className="rb-big-icon">
            {spread === 2 ? <PdfGlyph name="singlePage" /> : <DocsGlyph name="viewMultiPage" />}
          </span>
          <span>{spread === 2 ? t('singlePage') : t('twoPage')}</span>
        </button>
        <button
          data-fit-row
          className={`rb-big${handTool ? ' active armed' : ''}`}
          data-tip={t('handTool')}
          aria-pressed={handTool}
          onClick={() => setHandTool((v) => !v)}
        >
          <span className="rb-big-icon">
            <PdfGlyph name="handTool" />
          </span>
          <span>{t('handTool')}</span>
        </button>
        {aiSidebarEnabled && (
          <button
            data-fit-row
            className={`rb-big${aiRegionMode ? ' active armed' : ''}`}
            data-tip={t('aiRegionToolTip')}
            aria-pressed={aiRegionMode}
            onClick={() => {
              setDrawTool(null)
              setAiRegionMode((v) => !v)
            }}
          >
            <span className="rb-big-icon">
              <PdfGlyph name="aiRegion" />
            </span>
            <span>{t('aiRegionTool')}</span>
          </button>
        )}
        <button
          data-fit-row
          className={`rb-big${nightMode ? ' active' : ''}`}
          data-tip={t('nightMode')}
          aria-pressed={nightMode}
          onClick={toggleNightMode}
        >
          <span className="rb-big-icon">
            <DocsGlyph name="viewDarkPage" />
          </span>
          <span>{t('nightMode')}</span>
        </button>
      </PdfGroup>
    </>
  )
  return { markupGroup, pageZoomGroup, searchBtn, editTextBtn, insertTextBtn, viewNavGroup }
}

export type SharedGroups = ReturnType<typeof sharedGroups>
