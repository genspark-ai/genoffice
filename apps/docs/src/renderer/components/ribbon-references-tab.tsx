import { RibbonGroup } from '@genoffice/ui/ribbon-group'
import { useState } from 'react'
import {
  CITATION_STYLES,
  citationText,
  type CitationStyleId,
  type SourceInfo,
} from '@genoffice/docx-engine'
import { Dropdown } from '@genoffice/ui'
import { useI18n, type StringKey } from '../i18n/locale'
import type { ActionCommandId } from '../../shared/commands'
import { DEFAULT_CITATION_STYLE } from '../editor/source-citations'
import { useModalKeys } from './modal-keys'
import { RbCommand, useRunCommand } from './ribbon-command'
import { IconCaret } from './icons'
import { WordIcon } from './word-icons'

/** icon size for the big icon-over-label ribbon buttons (slides ribbon parity) */
import { TabProps, toggleDropdown } from './ribbon-tabs'

const SOURCE_TYPES: Array<{ key: string; nameKey: StringKey }> = [
  { key: 'Book', nameKey: 'ribbonSourceBook' },
  { key: 'JournalArticle', nameKey: 'ribbonSourceJournal' },
  { key: 'InternetSite', nameKey: 'ribbonSourceWebsite' },
  { key: 'Report', nameKey: 'ribbonSourceReport' },
  { key: 'Misc', nameKey: 'ribbonSourceMisc' },
]

/** Create Source dialog for the citation manager */
export function SourceModal({
  sources,
  onAdd,
  onClose,
}: {
  sources: SourceInfo[]
  onAdd: (source: SourceInfo) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  const [type, setType] = useState('Book')
  const [author, setAuthor] = useState('')
  const [title, setTitle] = useState('')
  const [year, setYear] = useState('')
  const [publisher, setPublisher] = useState('')
  const [url, setUrl] = useState('')

  const add = () => {
    if (!title.trim()) return
    // unique tag derived from author/title initials + year
    const base = (author.trim() || title.trim()).replace(/[\s,，、]+/g, '').slice(0, 8) || 'Src'
    let tag = `${base}${year.trim()}`
    let n = 1
    while (sources.some((s) => s.tag === tag)) tag = `${base}${year.trim()}_${++n}`
    onAdd({
      tag,
      type,
      author: author.trim(),
      title: title.trim(),
      year: year.trim(),
      ...(publisher.trim() ? { publisher: publisher.trim() } : {}),
      ...(url.trim() ? { url: url.trim() } : {}),
    })
    onClose()
  }

  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <div
        className="modal dlg ins ins-one source-dialog"
        role="dialog"
        aria-label={t('ribbonSourceCreateTitle')}
      >
        <h2>{t('ribbonSourceCreateTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-grid">
              <label className="dlg-field">
                <span className="dlg-label">{t('ribbonSourceType')}</span>
                <Dropdown
                  value={type}
                  ariaLabel={t('ribbonSourceType')}
                  options={SOURCE_TYPES.map((s) => ({ value: s.key, label: t(s.nameKey) }))}
                  onPick={setType}
                />
              </label>
              <label className="dlg-field">
                <span className="dlg-label">{t('ribbonSourceAuthor')}</span>
                <input
                  value={author}
                  onChange={(e) => setAuthor(e.target.value)}
                  placeholder={t('ribbonSourceAuthorPh')}
                />
              </label>
              <label className="dlg-field">
                <span className="dlg-label">{t('ribbonSourceTitle')}</span>
                <input
                  value={title}
                  onChange={(e) => setTitle(e.target.value)}
                  placeholder={t('ribbonSourceTitlePh')}
                />
              </label>
              <label className="dlg-field">
                <span className="dlg-label">{t('ribbonSourceYear')}</span>
                <input value={year} onChange={(e) => setYear(e.target.value)} placeholder="2026" />
              </label>
              <label className="dlg-field">
                <span className="dlg-label">
                  {type === 'JournalArticle'
                    ? t('ribbonSourceJournalName')
                    : type === 'InternetSite'
                      ? t('ribbonSourceSiteName')
                      : t('ribbonSourcePublisher')}
                </span>
                <input value={publisher} onChange={(e) => setPublisher(e.target.value)} />
              </label>
              {type === 'InternetSite' && (
                <label className="dlg-field">
                  <span className="dlg-label">URL</span>
                  <input
                    value={url}
                    onChange={(e) => setUrl(e.target.value)}
                    placeholder="https://…"
                  />
                </label>
              )}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button className="btn-ghost" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button className="btn-primary" disabled={!title.trim()} onClick={add}>
            {t('ribbonAdd')}
          </button>
        </div>
      </div>
    </div>
  )
}

interface ReferencesTabProps extends TabProps {
  sources: SourceInfo[]
  citationStyle: CitationStyleId | null
  onAddSource: (source: SourceInfo) => void
}

export function ReferencesTab({
  hasDoc,
  dropdown,
  setDropdown,
  sources,
  citationStyle,
  onAddSource,
}: ReferencesTabProps) {
  const { t } = useI18n()
  const [sourceOpen, setSourceOpen] = useState(false)
  const runCommand = useRunCommand()
  /** a document that names no style is cited in the default one */
  const shownStyle = citationStyle ?? DEFAULT_CITATION_STYLE
  /** a pick from a menu: run the command, close the menu */
  const pick = (id: ActionCommandId, payload?: string) => {
    runCommand(id, payload)
    setDropdown(() => null)
  }

  return (
    <>
      <RibbonGroup ownItems label={t('ribbonToc')}>
        <div className="ribbon-group-items">
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonTocTip')}
            onClick={() => runCommand('insert-toc')}
          >
            <span className="rb-big-icon">
              <WordIcon name="refToc" />
            </span>
            <span>{t('ribbonToc')}</span>
          </button>
          <div className="rb-col rb-pair">
            <div className="rb-split-wrap">
              <button
                className="rb-small"
                disabled={!hasDoc}
                data-tip={t('ribbonAddText')}
                onClick={() => toggleDropdown(setDropdown, 'add-text')}
              >
                <WordIcon name="refAddText" />
                <span className="rb-small-label">{t('ribbonAddText')}</span>
                <IconCaret />
              </button>
              {dropdown === 'add-text' && (
                <div data-rb-panel="" className="layout-menu">
                  <button onClick={() => pick('toc-add-text', '0')}>
                    {t('ribbonAddTextNone')}
                  </button>
                  {[1, 2, 3].map((n) => (
                    <button key={n} onClick={() => pick('toc-add-text', String(n))}>
                      {t('appParaOutlineLevelN', { n })}
                    </button>
                  ))}
                </div>
              )}
            </div>
            <button
              className="rb-small"
              disabled={!hasDoc}
              data-tip={t('ribbonTocUpdateTip')}
              onClick={() => runCommand('update-toc')}
            >
              <WordIcon name="refUpdateTable" />
              <span className="rb-small-label">{t('ribbonTocUpdate')}</span>
            </button>
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonToc')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonGroupFootnotes')}>
        <div className="ribbon-group-items">
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonFootnoteTip')}
            onClick={() => runCommand('insert-footnote')}
          >
            <span className="rb-big-icon">
              <WordIcon name="refFootnote" />
            </span>
            <span>{t('ribbonFootnote')}</span>
          </button>
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonEndnoteTip')}
            onClick={() => runCommand('insert-endnote')}
          >
            <span className="rb-big-icon">
              <WordIcon name="refEndnote" />
            </span>
            <span>{t('ribbonEndnote')}</span>
          </button>
          <div className="rb-col rb-pair">
            <RbCommand cmd="footnote-next" look="small">
              <WordIcon name="refNextFootnote" />
            </RbCommand>
            <RbCommand cmd="view-footnotes" look="small">
              <WordIcon name="refShowNotes" />
            </RbCommand>
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupFootnotes')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonGroupCitationsBibliography')}>
        <div className="ribbon-group-items">
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={!hasDoc}
              data-tip={t('ribbonCitationTip')}
              onClick={() => toggleDropdown(setDropdown, 'citation')}
            >
              <span className="rb-big-icon">
                <WordIcon name="refCitation" />
                <IconCaret />
              </span>
              <span>{t('ribbonCitation')}</span>
            </button>
            {dropdown === 'citation' && (
              <div data-rb-panel="" className="layout-menu">
                {sources.map((s) => (
                  <button
                    key={s.tag}
                    data-tip={s.title}
                    onClick={() => pick('insert-citation', s.tag)}
                  >
                    {citationText(s)} {s.title.slice(0, 12)}
                  </button>
                ))}
                <button
                  onClick={() => {
                    setSourceOpen(true)
                    setDropdown(() => null)
                  }}
                >
                  {t('ribbonAddNewSource')}
                </button>
              </div>
            )}
          </div>
          <RbCommand cmd="citations-pane" look="big">
            <WordIcon name="refCitationsPane" />
          </RbCommand>
          <div className="rb-col rb-pair">
            <div className="rb-split-wrap">
              <button
                className="rb-small citation-style"
                disabled={!hasDoc}
                data-tip={t('ribbonCitationStyle')}
                aria-haspopup="menu"
                onClick={() => toggleDropdown(setDropdown, 'citation-style')}
              >
                <WordIcon name="refCitationStyle" />
                {/* read out only: like Word, the box shows just the current style */}
                <span className="citation-style-name">{t('ribbonCitationStyle')}</span>
                <span className="citation-style-field">
                  <span className="citation-style-value">
                    {CITATION_STYLES.find((s) => s.id === shownStyle)?.name}
                  </span>
                  <svg viewBox="0 0 8 12" fill="none" stroke="currentColor" aria-hidden>
                    <path d="M1.5 4.25 4 1.75l2.5 2.5M1.5 7.75 4 10.25l2.5-2.5" />
                  </svg>
                </span>
              </button>
              {dropdown === 'citation-style' && (
                <div data-rb-panel="" className="layout-menu" role="menu">
                  {CITATION_STYLES.map((style) => (
                    <button
                      key={style.id}
                      role="menuitemradio"
                      aria-checked={style.id === shownStyle}
                      onClick={() => pick('citation-style', style.id)}
                    >
                      {style.name}
                      {style.id === shownStyle ? ' ✓' : ''}
                    </button>
                  ))}
                </div>
              )}
            </div>
            <button
              className="rb-small"
              disabled={!hasDoc}
              data-tip={t('ribbonBibliographyTip')}
              onClick={() => pick('insert-bibliography')}
            >
              <WordIcon name="refBibliography" />
              <span className="rb-small-label">{t('ribbonBibliography')}</span>
            </button>
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupCitationsBibliography')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonGroupCaptions')}>
        <div className="ribbon-group-items">
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonCaptionTip')}
            onClick={() => runCommand('insert-caption')}
          >
            <span className="rb-big-icon">
              <WordIcon name="refCaption" />
            </span>
            <span>{t('ribbonInsertCaption')}</span>
          </button>
          <RbCommand cmd="insert-table-of-figures" look="big">
            <WordIcon name="refTableOfFigures" />
          </RbCommand>
          <div className="rb-col rb-pair">
            <RbCommand cmd="update-table-of-figures" look="small">
              <WordIcon name="refUpdateTable" />
            </RbCommand>
            <RbCommand cmd="insert-cross-reference" look="small">
              <WordIcon name="refCrossRef" />
            </RbCommand>
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupCaptions')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonIndex')}>
        <div className="ribbon-group-items">
          <RbCommand cmd="mark-index-entry" look="big">
            <WordIcon name="refMarkEntry" />
          </RbCommand>
          <div className="rb-col rb-pair">
            <RbCommand cmd="insert-index" look="small">
              <WordIcon name="refIndex" />
            </RbCommand>
            <RbCommand cmd="update-index" look="small">
              <WordIcon name="refUpdateTable" />
            </RbCommand>
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonIndex')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonItAuthorities')}>
        <div className="ribbon-group-items">
          <RbCommand cmd="toa-mark-citation" look="big">
            <WordIcon name="refMarkCitation" />
          </RbCommand>
          <div className="rb-col rb-pair">
            <RbCommand cmd="toa-insert" look="small">
              <WordIcon name="refTableOfAuthorities" />
            </RbCommand>
            <RbCommand cmd="toa-update" look="small">
              <WordIcon name="refUpdateTable" />
            </RbCommand>
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonItAuthorities')}</div>
      </RibbonGroup>

      {sourceOpen && (
        <SourceModal sources={sources} onAdd={onAddSource} onClose={() => setSourceOpen(false)} />
      )}
    </>
  )
}

/* ================= Review ================= */
