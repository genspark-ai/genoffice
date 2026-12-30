import {
  forwardRef,
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
  type ReactNode,
} from 'react'
import type { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { pendingHeadingLevel, type StyleInfo, type StyleUpsert } from '@genoffice/docx-engine'
import { useI18n } from '../i18n/locale'
import {
  defaultParagraphStyleId,
  styleInstanceRanges,
  styleLabel,
  type StyleMap,
} from '../style-gallery'
import { addMultiSelectRanges, clearMultiSelect } from '../editor/multi-select'
import { unstyleDocument } from '../editor/style-delete'
import type { RibbonFormatState } from './ribbon-format-state'
import { activeParaAttrs, applyParagraphStyleId } from './ribbon-tabs'
import { StyleDialog, formValuesOf, upsertFromForm, type StyleFormValues } from './StyleDialog'
import { sampleTextOf } from './dialog-preview'

/** the style menu and a little air: one opened low in the list stays in the window */
const MENU_HEIGHT = 190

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

export interface StyleMenuDeps {
  editor: Editor
  styles: StyleMap | undefined
  /** Word's own styles the document does not define */
  builtIns: StyleMap
  fs: RibbonFormatState
  canEdit: boolean
  /** definitions already queued for the save (the live map catches up asynchronously) */
  pending: Readonly<Record<string, StyleUpsert>>
  /** pending style definition, written to styles.xml on save; returns an error message or null */
  onUpsert: (up: StyleUpsert) => string | null
  onNotice: (message: string) => void
}

interface StyleMenuAt {
  x: number
  y: number
  info: StyleInfo
  /** the arrow that opened it; none for a right-click */
  from?: 'current' | 'list'
}

/**
 * One style's menu (select all instances, modify, delete, update from the
 * selection, new style) and the dialog it opens. The Styles pane and the
 * ribbon's Quick Style cards both show it; `overlay` is what to render.
 */
export function useStyleMenu({
  editor,
  styles,
  builtIns,
  fs,
  canEdit,
  pending,
  onUpsert,
  onNotice,
}: StyleMenuDeps) {
  const { t } = useI18n()
  const [menu, setMenu] = useState<StyleMenuAt | null>(null)
  /** where the focus was when the menu opened */
  const menuHome = useRef<Element | null>(null)
  // a textbox has no paragraph styles: its selection can only feed character styles
  const offers = (info: StyleInfo) => canEdit && !(fs.sub && info.type !== 'character')
  const showMenu = (to: StyleMenuAt) => {
    if (!offers(to.info)) return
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
  const newStyle = (type: StyleFormValues['type']) =>
    setDialog({ target: null, initial: selectionFormValues(editor, fs, map, type) })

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

  const overlay = (
    <>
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
              newStyle(menu.info.type === 'character' ? 'character' : 'paragraph')
            }}
          >
            <span className="ctx-label">{t('ribbonStyleNew')}</span>
          </button>
        </StyleMenu>
      )}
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
  return { map, known, menu, offers, showMenu, selectInstances, newStyle, overlay }
}

export interface StyleCardMenuHandle {
  open(info: StyleInfo, x: number, y: number): void
}

/** The style menu for the ribbon's Quick Style cards, which have no pane around them. */
export const StyleCardMenu = forwardRef<StyleCardMenuHandle, StyleMenuDeps>(
  function StyleCardMenu(deps, ref) {
    const { showMenu, overlay } = useStyleMenu(deps)
    const show = useRef(showMenu)
    show.current = showMenu
    useImperativeHandle(ref, () => ({ open: (info, x, y) => show.current({ x, y, info }) }), [])
    return overlay
  },
)
