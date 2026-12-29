import { memo, useEffect, useRef, useState } from 'react'
import {
  RibbonAiButton,
  RibbonCollapseButton,
  RibbonEdgeScroll,
  RibbonExpandButton,
  useDismissablePopover,
  useRibbonCollapse,
} from '@genoffice/ui'
import { RibbonGroup } from '@genoffice/ui/ribbon-group'
import { RIBBON_GROUP_LABELS } from '@genoffice/ui/ribbon-group-labels'
import { useI18n } from '../i18n/locale'
import type { StringKey } from '../i18n/locale'
import { GensparkMark } from '../ai/AiPanel'
import type { InsertKind, InsertOptions } from '../document/insert-presets'
import { installRibbonFit } from './ribbon-fit'
import {
  FL_STACK,
  Fl,
  Glyph,
  IconAiRestyle,
  IconAiSummarize,
  IconAiTheme,
  IconRedo,
  IconSave,
  IconUndo,
  RibbonCaret,
  type HtmlGlyphName,
} from './icons'
import type { SharedGlyphName } from '@genoffice/ui/shared-glyphs'
import type { FluentRibbonIconName } from './fluent-ribbon-icons'

export type ViewMode = 'preview' | 'split' | 'source'

const THEME_DIRECTIONS: StringKey[] = [
  'aiThemeMinimal',
  'aiThemeEditorial',
  'aiThemeTech',
  'aiThemePlayful',
  'aiThemeDark',
]

export const VIEW_MODES: ViewMode[] = ['preview', 'split', 'source']

const VIEW_LABEL: Record<ViewMode, StringKey> = {
  preview: 'viewPreview',
  split: 'viewSplit',
  source: 'viewSource',
}

/** View ▸ Views: Preview reads as Word's Web Layout (the page as a browser shows it) */
const VIEW_GLYPH: Record<ViewMode, HtmlGlyphName | SharedGlyphName> = {
  preview: 'viewWeb',
  split: 'viewSplit',
  source: 'viewSource',
}

interface Props {
  disabled: boolean
  dirty: boolean
  onSave: () => void
  onFind: () => void
  canUndo: boolean
  canRedo: boolean
  onUndo: () => void
  onRedo: () => void
  autoSave: boolean
  onToggleAutoSave: (on: boolean) => void
  view: ViewMode
  onView: (view: ViewMode) => void
  aiOpen: boolean
  onToggleAi: () => void
  canInsert: boolean
  /** images come from a picked file by default; `url` places a remote image instead; tables take the picker's rows × cols */
  onInsert: (kind: InsertKind, opts?: InsertOptions) => void
  /** replace a still-blank page with the document skeleton, in the UI language */
  onInsertSkeleton: () => void
  /** false once the page has content: a skeleton would only duplicate the document */
  canInsertSkeleton: boolean
  /** page-wide AI actions: send this instruction to the assistant right away */
  onAiPreset: (text: string) => void
  canvasMode: CanvasMode
  onPresent: (kind: PresentKind) => void
}

export type CanvasMode = 'edit' | 'present'

/** tab = chrome-free in this view; fullscreen = tab + the whole screen; newTab = a separate present tab/window */
export type PresentKind = 'tab' | 'fullscreen' | 'newTab'
/** Full Screen is the Present button's own function, so it wears the button's
    glyph; the other two ways have their own Fluent glyphs */
const PRESENT_ITEMS: Array<{
  kind: PresentKind
  label: StringKey
  icon: { fluent: FluentRibbonIconName } | { glyph: HtmlGlyphName }
}> = [
  { kind: 'tab', label: 'presentInTab', icon: { fluent: 'presentInTab' } },
  { kind: 'fullscreen', label: 'presentFullscreen', icon: { glyph: 'presentSmall' } },
  { kind: 'newTab', label: 'presentNewTab', icon: { fluent: 'presentNewWindow' } },
]

const INSERT_LABEL: Record<InsertKind, StringKey> = {
  heading: 'insertHeading',
  paragraph: 'insertParagraph',
  list: 'insertList',
  button: 'insertButton',
  image: 'insertImage',
  table: 'insertTable',
  section: 'insertSection',
  divider: 'insertDivider',
}

/** the everyday kinds sit on the ribbon; the rest live under "More" */
const MORE_KINDS: Array<{ kind: InsertKind; glyph: HtmlGlyphName | SharedGlyphName }> = [
  { kind: 'list', glyph: 'bullets' },
  { kind: 'button', glyph: 'insertButton' },
  { kind: 'section', glyph: 'insertSection' },
  { kind: 'divider', glyph: 'insertDivider' },
]

/** which ribbon popover is open: one at a time, as on the Docs ribbon */
type RibbonPopover = 'ai' | 'theme' | 'imageUrl' | 'table' | 'more' | 'present'

const TABLE_PICKER_ROWS = 8
const TABLE_PICKER_COLS = 10

const keep = (e: React.MouseEvent) => e.preventDefault()

export const Ribbon = memo(function Ribbon(p: Props) {
  const { t, lang } = useI18n()
  const groupLabel = RIBBON_GROUP_LABELS[lang]
  const collapse = useRibbonCollapse('htmlapp.ribbonCollapsed', {
    collapse: t('ribbonCollapse'),
    expand: t('ribbonExpand'),
    // ⌥⌘K / Ctrl+Alt+K: the icon-only middle density, as on the Docs ribbon
    compact: t('ribbonCompact'),
    expandFull: t('ribbonExpand'),
  })
  const ribbonRoot = collapse.rootRef
  useEffect(() => {
    const root = ribbonRoot.current
    return root ? installRibbonFit(root) : undefined
  }, [ribbonRoot])

  const [pop, setPop] = useState<RibbonPopover | null>(null)
  const [imageUrl, setImageUrl] = useState('')
  /** hovered table size in the picker grid; 0 × 0 = nothing hovered */
  const [grid, setGrid] = useState({ r: 0, c: 0 })
  const aiRef = useRef<HTMLDivElement>(null)
  const imageRef = useRef<HTMLDivElement>(null)
  const tableRef = useRef<HTMLDivElement>(null)
  const moreRef = useRef<HTMLDivElement>(null)
  const presentRef = useRef<HTMLDivElement>(null)
  const closePop = () => {
    setPop(null)
    setImageUrl('')
    setGrid({ r: 0, c: 0 })
  }
  const togglePop = (next: RibbonPopover) => (pop === next ? closePop() : setPop(next))
  useDismissablePopover(pop !== null, closePop, {
    inside: () => [
      aiRef.current,
      imageRef.current,
      tableRef.current,
      moreRef.current,
      presentRef.current,
    ],
    escape: true,
  })
  const submitImageUrl = () => {
    const url = imageUrl.trim()
    if (!url) return
    closePop()
    p.onInsert('image', { url })
  }
  const insert = (kind: InsertKind, opts?: InsertOptions) => {
    closePop()
    p.onInsert(kind, opts)
  }
  const aiPreset = (text: string) => {
    closePop()
    p.onAiPreset(text)
  }

  const off = p.disabled
  const insertOff = off || !p.canInsert

  return (
    <div className={`ribbon ${collapse.rootClass}`} ref={collapse.rootRef}>
      <div className="ribbon-tabs">
        <RibbonAiButton
          state={collapse}
          open={p.aiOpen}
          tip={t('aiOpenAssistant')}
          disabled={off}
          onToggle={p.onToggleAi}
        />
        <label className={`autosave-toggle${p.autoSave ? ' on' : ''}`} data-tip={t('autoSaveTip')}>
          <span className="autosave-text">{t('autoSave')}</span>
          <span className="autosave-knob" />
          <input
            type="checkbox"
            aria-label={t('autoSave')}
            checked={p.autoSave}
            onChange={(e) => p.onToggleAutoSave(e.target.checked)}
          />
        </label>
        <button
          type="button"
          className="qa-btn"
          data-tip={t('save')}
          aria-label={t('save')}
          disabled={off || !p.dirty}
          onMouseDown={keep}
          onClick={p.onSave}
        >
          <IconSave className="qa-icon" size={16} />
        </button>
        <button
          type="button"
          className="qa-btn"
          data-tip={t('undo')}
          aria-label={t('undo')}
          disabled={off || !p.canUndo}
          onMouseDown={keep}
          onClick={p.onUndo}
        >
          <IconUndo className="qa-icon" size={16} />
        </button>
        <button
          type="button"
          className="qa-btn"
          data-tip={t('redo')}
          aria-label={t('redo')}
          disabled={off || !p.canRedo}
          onMouseDown={keep}
          onClick={p.onRedo}
        >
          <IconRedo className="qa-icon" size={16} />
        </button>
        <button
          type="button"
          className="qa-btn qa-versions"
          data-tip={t('versionsHistory')}
          aria-label={t('versionsHistory')}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => void window.htmlApi.versionsToggle()}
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
        <button
          type="button"
          className="qa-btn"
          data-tip={t('findTip')}
          aria-label={t('findTip')}
          disabled={off}
          onMouseDown={keep}
          onClick={p.onFind}
        >
          <Fl name="search" size={FL_STACK} />
        </button>
        <span className="ribbon-tabs-spacer" />
        <RibbonExpandButton state={collapse} label={t('ribbonExpand')} />
      </div>

      {/* Genspark AI: one split button, as on the Docs ribbon. The glyph half
            opens and closes the panel; the ⌄ lists the page-wide AI actions. */}
      <div className="ribbon-body ribbon-ai-card">
        <div className="ribbon-group rb-ai-group">
          <div className="ribbon-group-items">
            <div className="rb-menu-wrap rb-big-split rb-ai-split" ref={aiRef}>
              <button
                type="button"
                className={`rb-big ai-entry${p.aiOpen ? ' active' : ''}`}
                data-tip={t('aiOpenAssistant')}
                aria-pressed={p.aiOpen}
                disabled={off}
                onMouseDown={keep}
                // inside the menu's own wrapper, where a click does not dismiss
                // the menu: close it here, or it stays open over the panel
                onClick={() => {
                  closePop()
                  p.onToggleAi()
                }}
              >
                <span className="rb-big-icon">
                  <GensparkMark size={26} />
                </span>
                <span>Genspark</span>
              </button>
              <button
                type="button"
                className={`rb-big-split-caret${pop === 'ai' || pop === 'theme' ? ' active' : ''}`}
                aria-label="Genspark"
                aria-haspopup="menu"
                aria-expanded={pop === 'ai' || pop === 'theme'}
                disabled={off}
                onMouseDown={keep}
                onClick={() => (pop === 'ai' || pop === 'theme' ? closePop() : setPop('ai'))}
              >
                <RibbonCaret />
              </button>
              {(pop === 'ai' || pop === 'theme') && (
                <div className="rb-menu rb-ai-menu" role="menu">
                  <button
                    type="button"
                    role="menuitem"
                    onMouseEnter={() => pop === 'theme' && setPop('ai')}
                    onMouseDown={keep}
                    onClick={() => aiPreset(t('aiRestylePrompt'))}
                  >
                    <IconAiRestyle />
                    {t('aiRestyleBtn')}
                  </button>
                  {/* Theme flies out its directions, like Docs' Chart family menu */}
                  <div
                    className={`rb-menu-family${pop === 'theme' ? ' open' : ''}`}
                    role="menuitem"
                    aria-haspopup="menu"
                    aria-expanded={pop === 'theme'}
                    aria-label={t('aiThemeBtn')}
                    tabIndex={0}
                    onMouseEnter={() => setPop('theme')}
                    onFocus={() => setPop('theme')}
                    onKeyDown={(e) => {
                      // a key pressed on a direction inside the fly-out is that
                      // button's own: Enter must run it, not reopen the row
                      if (e.target !== e.currentTarget) return
                      if (e.key === 'ArrowRight' || e.key === 'Enter') {
                        e.preventDefault()
                        setPop('theme')
                        e.currentTarget.querySelector<HTMLButtonElement>('button')?.focus()
                      } else if (e.key === 'ArrowLeft') setPop('ai')
                    }}
                  >
                    <IconAiTheme />
                    <span className="rb-menu-label">{t('aiThemeBtn')}</span>
                    <span className="rb-menu-arrow" aria-hidden>
                      ▶
                    </span>
                    {pop === 'theme' && (
                      <div className="rb-submenu" role="menu">
                        {THEME_DIRECTIONS.map((key) => (
                          <button
                            key={key}
                            type="button"
                            role="menuitem"
                            onMouseDown={keep}
                            onClick={() => aiPreset(t('aiThemePrompt', { direction: t(key) }))}
                          >
                            {t(key)}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                  <button
                    type="button"
                    role="menuitem"
                    onMouseEnter={() => pop === 'theme' && setPop('ai')}
                    onMouseDown={keep}
                    onClick={() => aiPreset(t('aiSummarizePrompt'))}
                  >
                    <IconAiSummarize />
                    {t('aiSummarizeBtn')}
                  </button>
                </div>
              )}
            </div>
          </div>
        </div>
      </div>
      <div className="ribbon-body" data-ribbon-body="">
        {/* Word's Insert: Tables, then Pictures (a split: the glyph places a
            file, the ⌄ a picture from a web address), then the page's own
            blocks. Each button's tip still says what it inserts. */}
        <RibbonGroup id="insert" label={groupLabel.insert}>
          <div className="rb-menu-wrap" ref={tableRef}>
            <button
              type="button"
              className={`rb-big${pop === 'table' ? ' active' : ''}`}
              data-tip={t('insertTable')}
              aria-haspopup="dialog"
              aria-expanded={pop === 'table'}
              disabled={insertOff}
              onMouseDown={keep}
              onClick={() => togglePop('table')}
            >
              <span className="rb-big-icon">
                <Glyph name="table" />
                <RibbonCaret />
              </span>
              <span>{t('insertTable')}</span>
            </button>
            {pop === 'table' && (
              <div
                className="table-picker"
                role="dialog"
                aria-label={t('insertTablePickSize')}
                onMouseLeave={() => setGrid({ r: 0, c: 0 })}
              >
                <div className="table-picker-title">
                  {grid.r > 0
                    ? t('insertTableSize', { r: grid.r, c: grid.c })
                    : t('insertTablePickSize')}
                </div>
                <div className="table-picker-grid">
                  {Array.from({ length: TABLE_PICKER_ROWS }, (_, ri) =>
                    Array.from({ length: TABLE_PICKER_COLS }, (_, ci) => (
                      <button
                        key={`${ri}-${ci}`}
                        type="button"
                        className={`table-cell${ri < grid.r && ci < grid.c ? ' hot' : ''}`}
                        aria-label={t('insertTableSize', { r: ri + 1, c: ci + 1 })}
                        onMouseEnter={() => setGrid({ r: ri + 1, c: ci + 1 })}
                        onMouseDown={keep}
                        onClick={() => insert('table', { rows: ri + 1, cols: ci + 1 })}
                      />
                    )),
                  )}
                </div>
              </div>
            )}
          </div>
          <div className="rb-menu-wrap rb-big-split" ref={imageRef}>
            <button
              type="button"
              className="rb-big"
              data-tip={t('insertImage')}
              disabled={insertOff}
              onMouseDown={keep}
              onClick={() => insert('image')}
            >
              <span className="rb-big-icon">
                <Glyph name="picture" />
              </span>
              <span>{t('insertImage')}</span>
            </button>
            <button
              type="button"
              className={`rb-big-split-caret${pop === 'imageUrl' ? ' active' : ''}`}
              data-tip={t('insertImageUrl')}
              aria-label={t('insertImageUrl')}
              aria-haspopup="dialog"
              aria-expanded={pop === 'imageUrl'}
              disabled={insertOff}
              onMouseDown={keep}
              onClick={() => togglePop('imageUrl')}
            >
              <RibbonCaret />
            </button>
            {pop === 'imageUrl' && (
              <form
                className="rb-menu rb-url-form"
                onSubmit={(e) => {
                  e.preventDefault()
                  submitImageUrl()
                }}
              >
                <input
                  type="url"
                  autoFocus
                  placeholder="https://"
                  value={imageUrl}
                  onChange={(e) => setImageUrl(e.target.value)}
                />
                <button type="submit" className="rb-url-submit" disabled={!imageUrl.trim()}>
                  {t('insertConfirm')}
                </button>
              </form>
            )}
          </div>
          <button
            data-fit-row
            type="button"
            className="rb-big"
            data-tip={t('insertHeading')}
            disabled={insertOff}
            onMouseDown={keep}
            onClick={() => insert('heading')}
          >
            <span className="rb-big-icon">
              <Glyph name="heading" />
            </span>
            <span>{t('insertHeading')}</span>
          </button>
          <button
            data-fit-row
            type="button"
            className="rb-big"
            data-tip={t('insertParagraph')}
            disabled={insertOff}
            onMouseDown={keep}
            onClick={() => insert('paragraph')}
          >
            <span className="rb-big-icon">
              <Glyph name="paragraph" />
            </span>
            <span>{t('insertParagraph')}</span>
          </button>
          <div className="rb-menu-wrap" data-fit-row ref={moreRef}>
            <button
              type="button"
              className={`rb-big${pop === 'more' ? ' active' : ''}`}
              data-tip={t('insertMore')}
              aria-haspopup="menu"
              aria-expanded={pop === 'more'}
              disabled={insertOff}
              onMouseDown={keep}
              onClick={() => togglePop('more')}
            >
              <span className="rb-big-icon">
                <Glyph name="insertMore" />
                <RibbonCaret />
              </span>
              <span>{t('insertMore')}</span>
            </button>
            {pop === 'more' && (
              <div className="rb-menu" role="menu">
                {MORE_KINDS.map(({ kind, glyph }) => (
                  <button
                    key={kind}
                    type="button"
                    role="menuitem"
                    onMouseDown={keep}
                    onClick={() => insert(kind)}
                  >
                    <Glyph name={glyph} />
                    {t(INSERT_LABEL[kind])}
                  </button>
                ))}
                <button
                  type="button"
                  role="menuitem"
                  disabled={!p.canInsertSkeleton}
                  onMouseDown={keep}
                  onClick={() => {
                    closePop()
                    p.onInsertSkeleton()
                  }}
                >
                  <Glyph name="insertSkeleton" />
                  {t('insertSkeleton')}
                </button>
              </div>
            )}
          </div>
        </RibbonGroup>

        <div className="ribbon-sep" />

        {/* Word's View ▸ Views: one big button per view, the current one on
            the grey pressed plate */}
        <RibbonGroup id="view" label={groupLabel.view} itemsRole="tablist">
          {VIEW_MODES.map((mode) => (
            <button
              key={mode}
              data-fit-row={mode === 'preview' ? undefined : ''}
              type="button"
              role="tab"
              className={`rb-big rb-view${p.view === mode ? ' active' : ''}`}
              aria-selected={p.view === mode}
              data-tip={t(VIEW_LABEL[mode])}
              onMouseDown={keep}
              onClick={() => p.onView(mode)}
            >
              <span className="rb-big-icon">
                <Glyph name={VIEW_GLYPH[mode]} />
              </span>
              <span>{t(VIEW_LABEL[mode])}</span>
            </button>
          ))}
        </RibbonGroup>

        <div className="ribbon-sep" />

        <div className="ribbon-group">
          <div className="ribbon-group-items">
            <div className="rb-menu-wrap" ref={presentRef}>
              <button
                type="button"
                className={`rb-big${p.canvasMode === 'present' || pop === 'present' ? ' active' : ''}`}
                data-tip={t('modePresent')}
                aria-haspopup="menu"
                aria-expanded={pop === 'present'}
                disabled={off}
                onMouseDown={keep}
                onClick={() => togglePop('present')}
              >
                <span className="rb-big-icon">
                  <Glyph name="present" />
                  <RibbonCaret />
                </span>
                <span>{t('modePresent')}</span>
              </button>
              {pop === 'present' && (
                <div className="rb-menu" role="menu">
                  {PRESENT_ITEMS.map(({ kind, label, icon }) => (
                    <button
                      key={kind}
                      type="button"
                      role="menuitem"
                      onMouseDown={keep}
                      onClick={() => {
                        closePop()
                        p.onPresent(kind)
                      }}
                    >
                      {'glyph' in icon ? (
                        <Glyph name={icon.glyph} />
                      ) : (
                        <Fl name={icon.fluent} size={FL_STACK} />
                      )}
                      {t(label)}
                    </button>
                  ))}
                </div>
              )}
            </div>
          </div>
        </div>
      </div>
      <RibbonEdgeScroll />
      <RibbonCollapseButton state={collapse} label={t('ribbonCollapse')} />
    </div>
  )
})
