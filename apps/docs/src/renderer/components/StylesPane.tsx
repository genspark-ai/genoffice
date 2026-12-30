import { useEffect, useMemo, useState, type MouseEvent as ReactMouseEvent } from 'react'
import type { Editor } from '@tiptap/core'
import type { DocDefaults, StyleInfo, StyleUpsert } from '@genoffice/docx-engine'
import { useI18n } from '../i18n/locale'
import {
  activeStyleKey,
  allStyleEntries,
  collectAllUsedStyleIds,
  collectUsedStyleIds,
  offeredQuickStyles,
  styleKeyOf,
  styleLabel,
  stylePreviewCss,
  type StyleMap,
} from '../style-gallery'
import { directFormatting } from '../editor/direct-format'
import { PaneDropdown, PaneHead } from './format-pane-parts'
import type { RibbonFormatState } from './ribbon-format-state'
import { clearAllFormatting } from './ribbon-tabs'
import { StyleGuides, guideColour, styleGuideNumbers } from './StyleGuides'
import { useStyleMenu } from './style-menu'

type Show = 'recommended' | 'all' | 'inUse'

/**
 * Word for Mac's Styles pane: body text at the pane's 13px, a heading only a
 * step or two larger (Heading 1 at 16pt reads ~16px), never past 17px.
 */
const panePx = (pt: number) => Math.min(17, Math.max(12, Math.round(13 + (pt - 11) * 0.6)))

/** Show styles guides, as left when the pane was last closed */
let guidesWereOn = false

/** the direct formatting at the caret, kept up as the caret moves within one style */
function useDirectFormatting(editor: Editor, styles: StyleMap, defaults: DocDefaults | undefined) {
  const { t } = useI18n()
  const [text, setText] = useState('')
  useEffect(() => {
    const read = () => {
      if (!editor.isDestroyed)
        setText(directFormatting(editor.state, styles, defaults, t).join(', '))
    }
    read()
    editor.on('transaction', read)
    return () => void editor.off('transaction', read)
  }, [editor, styles, defaults, t])
  return text
}

interface Props {
  editor: Editor
  styles: StyleMap | undefined
  /** Word's own styles the document does not define: listed all the same */
  builtIns: StyleMap
  docDefaults?: DocDefaults
  fs: RibbonFormatState
  canEdit: boolean
  /** definitions already queued for the save (the live map catches up asynchronously) */
  pending: Readonly<Record<string, StyleUpsert>>
  /** the document's zoom: the styles guides follow the text it moves */
  zoom: number
  onApply: (info: StyleInfo) => void
  /** pending style definition, written to styles.xml on save; returns an error message or null */
  onUpsert: (up: StyleUpsert) => string | null
  onNotice: (message: string) => void
  onClose: () => void
}

/**
 * Word for Mac's Styles pane: the current style, New Style / Select All, the
 * style list (Clear Formatting first) filtered by Recommended / All / In use,
 * right-click to modify, update from the selection or select every instance.
 */
export function StylesPane({
  editor,
  styles,
  builtIns,
  docDefaults,
  fs,
  canEdit,
  pending,
  zoom,
  onApply,
  onUpsert,
  onNotice,
  onClose,
}: Props) {
  const { t } = useI18n()
  const [query, setQuery] = useState('')
  const [show, setShow] = useState<Show>('recommended')
  const { map, known, menu, offers, showMenu, selectInstances, newStyle, overlay } = useStyleMenu({
    editor,
    styles,
    builtIns,
    fs,
    canEdit,
    pending,
    onUpsert,
    onNotice,
  })
  const used = useMemo(() => collectUsedStyleIds(fs.doc, map), [fs.doc, map])
  const entries = useMemo(() => {
    if (show === 'recommended') return offeredQuickStyles(map, builtIns, used)
    const all = allStyleEntries(known)
    if (show === 'all') return all
    const inUse = collectAllUsedStyleIds(fs.doc, known)
    return all.filter((s) => inUse.has(s.styleId))
  }, [map, builtIns, known, show, used, fs.doc])
  const needle = query.trim().toLowerCase()
  const shown = needle
    ? entries.filter(
        (s) =>
          styleLabel(s, t).toLowerCase().includes(needle) ||
          s.name.toLowerCase().includes(needle) ||
          s.styleId.toLowerCase().includes(needle),
      )
    : entries
  const active = activeStyleKey(fs, styles)
  const current = useMemo(
    () => [...known.values()].find((s) => styleKeyOf(s) === active) ?? null,
    [known, active],
  )
  const direct = useDirectFormatting(fs.sub ?? editor, known, docDefaults)
  const currentName = current ? styleLabel(current, t) : active.slice(active.indexOf(':') + 1)
  const currentText = direct ? `${currentName} + ${direct}` : currentName

  const [guides, setGuides] = useState(guidesWereOn)
  const numbers = useMemo(
    () => (guides ? styleGuideNumbers(fs.doc, known) : null),
    [guides, fs.doc, known],
  )
  const guideTag = (info: StyleInfo | null) => {
    if (!numbers) return null
    const n = info && info.type !== 'character' ? numbers.get(info.styleId) : undefined
    return (
      <span
        className="style-guide-tag"
        style={n ? { background: guideColour(n) } : undefined}
        aria-hidden="true"
      >
        {n}
      </span>
    )
  }

  const clearFormatting = () => clearAllFormatting(editor, fs.sub, map)

  const openMenu = (e: ReactMouseEvent, info: StyleInfo) => {
    e.preventDefault()
    showMenu({ x: e.clientX, y: e.clientY, info })
  }

  /** as in Word for Mac: an arrow at the right edge of the hovered or current style drops its menu */
  const menuButton = (info: StyleInfo, from: 'current' | 'list') => {
    if (!offers(info)) return null
    const open = menu?.from === from && menu.info === info
    return (
      <button
        type="button"
        className={`style-pane-drop${open ? ' open' : ''}`}
        aria-label={styleLabel(info, t)}
        aria-haspopup="menu"
        aria-expanded={open}
        onMouseDown={(e) => e.preventDefault()}
        onClick={(e) => {
          const row = e.currentTarget.parentElement!.getBoundingClientRect()
          showMenu({ x: row.left, y: row.bottom + 2, info, from })
        }}
      >
        <svg width="11" height="11" viewBox="0 0 24 24" fill="none" aria-hidden="true">
          <path
            d="M5.5 9.25 12 15.75l6.5-6.5"
            stroke="currentColor"
            strokeWidth="2.6"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
      </button>
    )
  }

  const pane = (
    <aside className="styles-pane gs-controls gs-controls-side">
      <PaneHead title={t('appStylesTitle')} onClose={onClose} />
      <div className="styles-pane-section">{t('ribbonStylesCurrent')}</div>
      <div
        className="style-pane-item styles-pane-current"
        onContextMenu={(e) => current && openMenu(e, current)}
      >
        <div className="style-card style-pane-row" aria-live="polite">
          {guideTag(current)}
          <span className="style-card-preview" title={direct && currentText}>
            {currentText}
          </span>
        </div>
        {current && menuButton(current, 'current')}
      </div>
      <div className="styles-pane-actions">
        <button
          className="gs-btn styles-pane-new"
          disabled={!canEdit || !!fs.sub}
          onClick={() => newStyle('paragraph')}
        >
          {t('ribbonStyleNew')}
        </button>
        <button
          className="gs-btn styles-pane-new"
          disabled={!canEdit || !!fs.sub || !current}
          onClick={() => current && selectInstances(current)}
        >
          {t('ribbonSelectAll')}
        </button>
      </div>
      <div className="styles-pane-section">{t('ribbonStylesApply')}</div>
      <input
        className="dlg-input styles-pane-search"
        type="search"
        placeholder={t('ribbonStylesSearch')}
        aria-label={t('ribbonStylesSearch')}
        value={query}
        onChange={(e) => setQuery(e.target.value)}
      />
      <div className="styles-pane-list" role="listbox" aria-label={t('appStylesTitle')}>
        {!needle && (
          <button
            role="option"
            aria-selected={false}
            className="style-card style-pane-row styles-pane-clear"
            disabled={!canEdit}
            onMouseDown={(e) => e.preventDefault()}
            onClick={clearFormatting}
          >
            <span className="style-card-preview">{t('ribbonClearFormatting')}</span>
          </button>
        )}
        {shown.map((info) => {
          const key = styleKeyOf(info)
          const label = styleLabel(info, t)
          return (
            <div key={key} className="style-pane-item">
              <button
                role="option"
                aria-selected={active === key}
                className={`style-card style-pane-card${active === key ? ' active' : ''}`}
                disabled={!canEdit || (info.type !== 'character' && !!fs.sub)}
                data-style-id={info.styleId}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onApply(info)}
                onContextMenu={(e) => openMenu(e, info)}
              >
                {guideTag(info)}
                <span
                  className="style-card-preview"
                  style={stylePreviewCss(info, docDefaults, panePx, label)}
                >
                  {label}
                </span>
              </button>
              {menuButton(info, 'list')}
            </div>
          )
        })}
        {shown.length === 0 && (
          <div className="styles-pane-empty">
            {t(needle ? 'ribbonStylesNoMatch' : 'ribbonStylesNone')}
          </div>
        )}
      </div>
      <div className="styles-pane-foot">
        <span>{t('ribbonStylesList')}</span>
        <PaneDropdown<Show>
          wide
          value={show}
          options={[
            { value: 'recommended', label: t('ribbonStylesShowRecommended') },
            { value: 'all', label: t('ribbonStylesShowAll') },
            { value: 'inUse', label: t('ribbonStylesShowInUse') },
          ]}
          ariaLabel={t('ribbonStylesList')}
          onPick={setShow}
        />
      </div>
      <label className="pfp-row pfp-check styles-pane-guides">
        <input
          type="checkbox"
          checked={guides}
          onChange={(e) => {
            guidesWereOn = e.target.checked
            setGuides(e.target.checked)
          }}
        />
        {t('ribbonStylesGuides')}
      </label>
      {numbers && <StyleGuides editor={editor} styles={known} numbers={numbers} zoom={zoom} />}
    </aside>
  )
  return (
    <>
      {pane}
      {overlay}
    </>
  )
}
