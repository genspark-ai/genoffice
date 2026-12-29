import {
  forwardRef,
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
  type MouseEvent as ReactMouseEvent,
  type ReactNode,
} from 'react'
import type { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import {
  pendingHeadingLevel,
  type DocDefaults,
  type StyleInfo,
  type StyleUpsert,
} from '@genoffice/docx-engine'
import { useI18n } from '../i18n/locale'
import {
  activeStyleKey,
  allStyleEntries,
  collectAllUsedStyleIds,
  collectUsedStyleIds,
  defaultParagraphStyleId,
  offeredQuickStyles,
  styleInstanceRanges,
  styleKeyOf,
  styleLabel,
  stylePreviewCss,
  type StyleMap,
} from '../style-gallery'
import { directFormatting } from '../editor/direct-format'
import { addMultiSelectRanges, clearMultiSelect } from '../editor/multi-select'
import { unstyleDocument } from '../editor/style-delete'
import { PaneDropdown, PaneHead } from './format-pane-parts'
import type { RibbonFormatState } from './ribbon-format-state'
import { activeParaAttrs, applyParagraphStyleId, clearAllFormatting } from './ribbon-tabs'
import { StyleGuides, guideColour, styleGuideNumbers } from './StyleGuides'
import { StyleDialog, formValuesOf, upsertFromForm, type StyleFormValues } from './StyleDialog'
import { sampleTextOf } from './dialog-preview'

type Show = 'recommended' | 'all' | 'inUse'

/**
 * Word for Mac's Styles pane: body text at the pane's 13px, a heading only a
 * step or two larger (Heading 1 at 16pt reads ~16px), never past 17px.
 */
const panePx = (pt: number) => Math.min(17, Math.max(12, Math.round(13 + (pt - 11) * 0.6)))

/** the style menu and a little air: one opened low in the list stays in the window */
const MENU_HEIGHT = 190

/** Show styles guides, as left when the pane was last closed */
let guidesWereOn = false

const FORMAT_FIELDS = new Set<keyof StyleFormValues>([
  'font',
  'eastAsiaFont',
  'sizePt',
  'bold',
  'italic',
  'color',
  'align',
  'spaceBeforePt',
  'spaceAfterPt',
  'lineSpacing',
])

/** what the selection looks like (direct formatting over its styles), as dialog values */
function selectionFormValues(
  editor: Editor,
  fs: RibbonFormatState,
  styles: StyleMap,
  type: StyleFormValues['type'],
): StyleFormValues {
  const para = activeParaAttrs(fs.sub ?? editor)
  const paraStyle = styles.get(
    typeof para.styleId === 'string' ? para.styleId : (defaultParagraphStyleId(styles) ?? ''),
  )
  const charStyle = fs.charStyleId ? styles.get(fs.charStyleId) : undefined
  const pd = paraStyle?.display ?? {}
  const cd = charStyle?.display ?? {}
  const twips = (v: unknown, fallback: number | undefined): number | null => {
    const n = typeof v === 'number' ? v : fallback
    return n === undefined ? null : Math.round((n / 20) * 10) / 10
  }
  const color = fs.textColor ?? cd.color ?? pd.color
  const direct = para.align
  const align =
    (direct === 'left' || direct === 'center' || direct === 'right' || direct === 'justify'
      ? direct
      : pd.align) ?? null
  return {
    name: '',
    type,
    basedOn: type === 'paragraph' ? (paraStyle?.styleId ?? null) : null,
    font: fs.fontLatin ?? '',
    eastAsiaFont: fs.fontEastAsia ?? '',
    sizePt: fs.fontSizePt,
    bold: fs.bold || !!(cd.bold ?? pd.bold),
    italic: fs.italic || !!(cd.italic ?? pd.italic),
    color: color && color !== 'auto' ? color.toUpperCase() : '',
    align: align === 'distribute' ? 'justify' : align,
    spaceBeforePt: twips(para.spaceBefore, pd.spaceBeforeTwips),
    spaceAfterPt: twips(para.spaceAfter, pd.spaceAfterTwips),
    lineSpacing: typeof para.lineSpacing === 'number' ? para.lineSpacing : (pd.lineSpacing ?? null),
  }
}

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

/**
 * A style's menu. It takes the keys while it is open: the arrows move, Return
 * chooses, Escape puts it away. The menu is told by `close` to hand the focus back.
 */
function StyleMenu({
  x,
  y,
  close,
  children,
}: {
  x: number
  y: number
  close: () => void
  children: ReactNode
}) {
  const ref = useRef<HTMLDivElement>(null)
  useEffect(() => ref.current?.focus({ preventScroll: true }), [])
  const onKeyDown = (e: ReactKeyboardEvent) => {
    // none of them is for the document or the ribbon behind the menu
    e.stopPropagation()
    if (e.key === 'Escape' || e.key === 'Tab') {
      e.preventDefault()
      close()
      return
    }
    const items = [...ref.current!.querySelectorAll<HTMLElement>('.ctx-item:enabled')]
    const at = items.indexOf(document.activeElement as HTMLElement)
    const last = items.length - 1
    const to = {
      ArrowDown: at < last ? at + 1 : 0,
      ArrowUp: at > 0 ? at - 1 : last,
      Home: 0,
      End: last,
    }[e.key]
    if (to === undefined) return
    e.preventDefault()
    items[to]?.focus()
  }
  return (
    <div
      className="styles-pane-menu-backdrop"
      onMouseDown={(e) => {
        e.preventDefault()
        close()
      }}
      onContextMenu={(e) => {
        e.preventDefault()
        close()
      }}
    >
      <div
        ref={ref}
        className="ctx-menu"
        role="menu"
        tabIndex={-1}
        style={{
          left: Math.min(x, window.innerWidth - 240),
          top: Math.min(y, window.innerHeight - MENU_HEIGHT),
        }}
        onKeyDown={onKeyDown}
        onMouseDown={(e) => {
          e.preventDefault()
          e.stopPropagation()
        }}
        // one highlight for the pointer and the keys
        onMouseMove={(e) => {
          const item = (e.target as Element).closest<HTMLElement>('.ctx-item:enabled')
          const to = item ?? ref.current
          if (document.activeElement !== to) to?.focus()
        }}
        onMouseLeave={() => ref.current?.focus()}
      >
        {children}
      </div>
    </div>
  )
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

/** Lets the ribbon's Quick Style gallery open the same style menu for one card. */
export interface StylesPaneHandle {
  openMenuFor(info: StyleInfo, x: number, y: number): void
}

/**
 * Word for Mac's Styles pane: the current style, New Style / Select All, the
 * style list (Clear Formatting first) filtered by Recommended / All / In use,
 * right-click to modify, update from the selection or select every instance.
 */
export const StylesPane = forwardRef<StylesPaneHandle, Props>(function StylesPane(
  {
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
  }: Props,
  ref,
) {
  const { t } = useI18n()
  const [query, setQuery] = useState('')
  const [show, setShow] = useState<Show>('recommended')
  const [menu, setMenu] = useState<{
    x: number
    y: number
    info: StyleInfo
    /** the arrow that opened it; none for a right-click */
    from?: 'current' | 'list'
  } | null>(null)
  /** where the focus was when the menu opened */
  const menuHome = useRef<Element | null>(null)
  const showMenu = (to: NonNullable<typeof menu>) => {
    menuHome.current = document.activeElement
    setMenu(to)
  }
  const closeMenu = () => {
    setMenu(null)
    const home = menuHome.current
    if (home instanceof HTMLElement && home.isConnected && home !== document.body)
      home.focus({ preventScroll: true })
    else (fs.sub ?? editor).view.focus()
  }
  useImperativeHandle(
    ref,
    () => ({
      openMenuFor(info, x, y) {
        if (!canEdit || (fs.sub && info.type !== 'character')) return
        showMenu({ x, y, info })
      },
    }),
    [canEdit, fs.sub],
  )
  const [dialog, setDialog] = useState<{
    target: StyleInfo | null
    initial: StyleFormValues
  } | null>(null)
  // a style deleted here is gone at once; the resolved map catches up after
  const map = useMemo<StyleMap>(() => {
    const live = new Map(styles ?? [])
    for (const up of Object.values(pending)) if (up.remove) live.delete(up.styleId)
    return live
  }, [styles, pending])
  const known = useMemo<StyleMap>(() => new Map([...map, ...builtIns]), [map, builtIns])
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

  /** Word's Select All: the live selection takes the first instance, the rest join as added ranges */
  const selectInstances = (info: StyleInfo) => {
    const ranges = fs.sub ? [] : styleInstanceRanges(editor.state.doc, info, known)
    if (ranges.length === 0) {
      onNotice(t('appStyleNoInstances', { name: styleLabel(info, t) }))
      return
    }
    const { view } = editor
    clearMultiSelect(view)
    view.dispatch(
      view.state.tr.setSelection(
        TextSelection.create(view.state.doc, ranges[0].from, ranges[0].to),
      ),
    )
    addMultiSelectRanges(view, ranges.slice(1))
    view.focus()
    onNotice(
      t('appStyleInstancesSelected', { count: String(ranges.length), name: styleLabel(info, t) }),
    )
  }
  const instanceCount = (info: StyleInfo) =>
    fs.sub ? 0 : styleInstanceRanges(editor.state.doc, info, known).length

  /** Word's rule: only a style the user made can go, and never the default one */
  const deletable = (info: StyleInfo | null): info is StyleInfo =>
    !!info && !!info.custom && !info.isDefault && info.type !== 'table'
  const removeStyle = (styleId: string, type: 'paragraph' | 'character') => {
    unstyleDocument(editor, styleId, type)
    onUpsert({ styleId, remove: true })
  }
  const deleteStyle = (info: StyleInfo) => {
    const name = styleLabel(info, t)
    if (!window.confirm(t('appStyleDeleteConfirm', { name }))) return
    removeStyle(info.styleId, info.type === 'character' ? 'character' : 'paragraph')
    onNotice(t('appStyleDeleted', { name }))
  }

  const clearFormatting = () => clearAllFormatting(editor, fs.sub, map)

  const openMenu = (e: ReactMouseEvent, info: StyleInfo) => {
    e.preventDefault()
    // a textbox has no paragraph styles: its selection can only feed character styles
    if (!canEdit || (fs.sub && info.type !== 'character')) return
    showMenu({ x: e.clientX, y: e.clientY, info })
  }
  const updateFromSelection = (info: StyleInfo) => {
    const values = selectionFormValues(
      editor,
      fs,
      map,
      info.type === 'character' ? 'character' : 'paragraph',
    )
    const err = onUpsert(upsertFromForm(info.styleId, values, FORMAT_FIELDS, false))
    if (!err) onNotice(t('appStyleUpdated', { name: styleLabel(info, t) }))
  }
  const submitDialog = (up: StyleUpsert) => {
    const target = dialog?.target ?? null
    setDialog(null)
    const err = onUpsert(up)
    if (err) return
    if (target) {
      onNotice(t('appStyleUpdated', { name: up.name ?? styleLabel(target, t) }))
      return
    }
    if (up.type === 'character')
      (fs.sub ?? editor).chain().focus().setMark('docTextStyle', { styleId: up.styleId }).run()
    else if (!fs.sub) {
      // a style based on a heading is a heading (inherited outline level), as after save/reopen
      const level = pendingHeadingLevel(
        up.styleId,
        (id) => (id === up.styleId ? up : pending[id]),
        (id) => map.get(id),
      )
      applyParagraphStyleId(editor, up.styleId, level ?? null)
    }
    onNotice(t('appStyleCreated', { name: up.name ?? up.styleId }))
  }

  /** as in Word for Mac: an arrow at the right edge of the hovered or current style drops its menu */
  const menuButton = (info: StyleInfo, from: 'current' | 'list') => {
    // a textbox has no paragraph styles: its selection can only feed character styles
    if (!canEdit || (fs.sub && info.type !== 'character')) return null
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
          onClick={() =>
            setDialog({ target: null, initial: selectionFormValues(editor, fs, map, 'paragraph') })
          }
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
      {menu && (
        <StyleMenu x={menu.x} y={menu.y} close={closeMenu}>
          <button
            className="ctx-item"
            role="menuitem"
            disabled={!!fs.sub}
            onClick={() => {
              closeMenu()
              selectInstances(menu.info)
            }}
          >
            <span className="ctx-label">
              {t('ribbonStyleSelectAllInstances', { count: String(instanceCount(menu.info)) })}
            </span>
          </button>
          <div className="ctx-sep" role="separator" />
          <button
            className="ctx-item"
            role="menuitem"
            onClick={() => {
              closeMenu()
              setDialog({ target: menu.info, initial: formValuesOf(menu.info) })
            }}
          >
            <span className="ctx-label">{t('ribbonStyleModify')}</span>
          </button>
          <button
            className="ctx-item"
            role="menuitem"
            name="deleteStyle"
            disabled={!!fs.sub || !deletable(menu.info)}
            onClick={() => {
              closeMenu()
              deleteStyle(menu.info)
            }}
          >
            <span className="ctx-label">{t('ribbonGroupDelete')}</span>
          </button>
          <button
            className="ctx-item"
            role="menuitem"
            onClick={() => {
              closeMenu()
              updateFromSelection(menu.info)
            }}
          >
            <span className="ctx-label">{t('ribbonStyleUpdateFromSelection')}</span>
          </button>
          <div className="ctx-sep" role="separator" />
          <button
            className="ctx-item"
            role="menuitem"
            onClick={() => {
              closeMenu()
              setDialog({
                target: null,
                initial: selectionFormValues(
                  editor,
                  fs,
                  map,
                  menu.info.type === 'character' ? 'character' : 'paragraph',
                ),
              })
            }}
          >
            <span className="ctx-label">{t('ribbonStyleNew')}</span>
          </button>
        </StyleMenu>
      )}
    </aside>
  )
  return (
    <>
      {pane}
      {dialog && (
        <StyleDialog
          target={dialog.target}
          initial={dialog.initial}
          styles={map}
          sampleText={sampleTextOf(editor)}
          pending={pending}
          onSubmit={submitDialog}
          onClose={() => setDialog(null)}
        />
      )}
    </>
  )
})
