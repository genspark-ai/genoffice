// Moved out of App.tsx verbatim; App passes its state and handlers in `h`.
import { IconRedo, IconSave, IconUndo } from '@genoffice/ui/chrome-icons'
import { RIBBON_TABS } from './host'
import { RibbonAiButton, RibbonEdgeScroll } from '@genoffice/ui'
import { platformShortcuts } from '@genoffice/i18n'
import type { PdfRibbonHost } from './host'
import { sharedGroups } from './shared-groups'
import { AiCard, HomeTab } from './tab-home'
import { AnnotateTab } from './tab-annotate'
import { EditTab } from './tab-edit'
import { FillFormTab } from './tab-fill-form'
import { FormDesignTab } from './tab-form-design'
import { PageTab } from './tab-page'
import { ViewTab } from './tab-view'

/** The ribbon: quick-access buttons and tabs over the fixed band, one component per tab. */
export function PdfRibbon({ h }: { h: PdfRibbonHost }) {
  const {
    aiCollapsed,
    collapse,
    dirty,
    formHasXfa,
    readOnly,
    redo,
    redoStack,
    ribbonTab,
    save,
    saveError,
    saveState,
    setAiCollapsed,
    setRibbonTab,
    t,
    undo,
    undoStack,
    written,
  } = h
  const g = sharedGroups(h)
  return (
    <div className={`ribbon ${collapse.rootClass}`} ref={collapse.rootRef}>
      <div className="ribbon-tabs" onDoubleClick={collapse.onTabsDoubleClick}>
        <RibbonAiButton
          state={collapse}
          open={!aiCollapsed}
          tip={t('aiOpenAssistant')}
          onToggle={() => setAiCollapsed((v) => !v)}
        />
        <button
          className="qa-btn"
          data-tip={`${t('save')} (${platformShortcuts('⌘S')})`}
          aria-label={t('save')}
          disabled={!dirty || saveState === 'saving'}
          onClick={() => void save()}
        >
          <IconSave />
        </button>
        <button
          className="qa-btn"
          data-tip={`${t('undo')} (${platformShortcuts('⌘Z')})`}
          aria-label={`${t('undo')} (${platformShortcuts('⌘Z')})`}
          disabled={undoStack.length === 0 && written.undo === 0}
          onClick={undo}
        >
          <IconUndo />
        </button>
        <button
          className="qa-btn"
          data-tip={`${t('redo')} (${platformShortcuts('⇧⌘Z')})`}
          aria-label={`${t('redo')} (${platformShortcuts('⇧⌘Z')})`}
          disabled={redoStack.length === 0 && written.redo === 0}
          onClick={redo}
        >
          <IconRedo />
        </button>
        <button
          className="qa-btn qa-versions"
          data-tip={t('versionsHistory')}
          aria-label={t('versionsHistory')}
          onClick={() => void window.pdfApi.versionsToggle()}
        >
          {/* clock with a rewind arrow: version history (same glyph as the
              shell tab-strip entry and the other ribbons, 2026-12-24) */}
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <path
              d="M12 7.5v4.5l3.2 1.9"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
            <path
              d="M20.5 12a8.5 8.5 0 1 1-2.6-6.1"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
            />
            <path
              d="M18.4 2.6v3.6h-3.6"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        </button>
        <span className="qa-sep" />
        {RIBBON_TABS.map(({ id, labelKey }) => (
          <button
            key={id}
            className={`ribbon-tab ${collapse.tabClass(ribbonTab === id)}`}
            data-tip={collapse.tabTip(ribbonTab === id)}
            onClick={() => {
              collapse.onTabPress(ribbonTab === id)
              setRibbonTab(id)
            }}
          >
            {t(labelKey)}
          </button>
        ))}
        {!readOnly && (
          <button
            className={`ribbon-tab ribbon-tab-context ${collapse.tabClass(ribbonTab === 'fillForm')}`}
            data-tip={collapse.tabTip(ribbonTab === 'fillForm')}
            onClick={() => {
              collapse.onTabPress(ribbonTab === 'fillForm')
              setRibbonTab('fillForm')
            }}
          >
            {t('ribbonTabFillForm')}
          </button>
        )}
        {!readOnly && (
          <button
            className={`ribbon-tab ribbon-tab-context ${collapse.tabClass(ribbonTab === 'formDesign')}`}
            data-tip={collapse.tabTip(ribbonTab === 'formDesign')}
            onClick={() => {
              collapse.onTabPress(ribbonTab === 'formDesign')
              setRibbonTab('formDesign')
            }}
          >
            {t('ribbonTabFormDesign')}
          </button>
        )}
        <span className="ribbon-tabs-spacer" />
        {readOnly && <span className="tb-readonly">{t('roEncrypted')}</span>}
        {/* The file on disk is only touched by an explicit save until then. */}
        {saveState === 'saving' ? (
          <span className="tb-save-pending">{t('saving')}</span>
        ) : (
          dirty && saveState !== 'error' && <span className="tb-save-pending">{t('unsaved')}</span>
        )}
        {saveState === 'error' && (
          <span className="tb-save-error" data-tip={saveError}>
            {t('saveFailed')}
          </span>
        )}
        {saveState === 'saved' && <span className="tb-save-ok">{t('savedOk')}</span>}
        {formHasXfa && (
          <span className="tb-form-warning" data-tip={t('formXfaWarning')}>
            XFA
          </span>
        )}
      </div>
      <AiCard h={h} />
      <div className="ribbon-body" data-ribbon-body={ribbonTab}>
        {ribbonTab === 'home' && <HomeTab h={h} g={g} />}
        {ribbonTab === 'annotate' && <AnnotateTab h={h} g={g} />}
        {ribbonTab === 'edit' && <EditTab h={h} g={g} />}
        {ribbonTab === 'fillForm' && <FillFormTab h={h} />}
        {ribbonTab === 'formDesign' && <FormDesignTab h={h} />}
        {ribbonTab === 'page' && <PageTab h={h} />}
        {ribbonTab === 'view' && <ViewTab h={h} g={g} />}
      </div>
      <RibbonEdgeScroll />
    </div>
  )
}
